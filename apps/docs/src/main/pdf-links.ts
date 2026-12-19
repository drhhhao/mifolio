/**
 * GoTo link annotations for exported PDFs. Chromium only emits an internal
 * link when the fragment resolves to an element with a matching `id` inside
 * the same print job; the paginated preview prints clones without ids and in
 * page chunks, so the renderer measures the links and they are stamped here
 * after the (merged) document exists. Electron-free for unit tests.
 */
import {
  PDFArray,
  PDFDict,
  PDFHexString,
  PDFName,
  PDFNull,
  PDFNumber,
  type PDFDocument,
  type PDFRef,
} from 'pdf-lib'
import type { PdfInternalLink } from '../shared/ipc'

const MAX_LINKS = 20_000
const MAX_BOOKMARKS = 5_000

const frac = (v: unknown): v is number =>
  typeof v === 'number' && Number.isFinite(v) && v >= 0 && v <= 1

const pageIndex = (v: unknown): v is number =>
  typeof v === 'number' && Number.isInteger(v) && v >= 0

/** renderer-supplied links filtered to well-formed, in-range entries */
export function sanitizePdfLinks(links: unknown, pageCount: number): PdfInternalLink[] {
  if (!Array.isArray(links)) return []
  const out: PdfInternalLink[] = []
  for (const l of links as Array<Record<string, unknown>>) {
    if (out.length >= MAX_LINKS) break
    if (!l || typeof l !== 'object') continue
    const { page, x, y, w, h, toPage, toY } = l
    if (!pageIndex(page) || !pageIndex(toPage) || page >= pageCount || toPage >= pageCount) continue
    if (!frac(x) || !frac(y) || !frac(w) || !frac(h) || !frac(toY)) continue
    if (w <= 0 || h <= 0 || x + w > 1.0001 || y + h > 1.0001) continue
    out.push({ page, x, y, w, h, toPage, toY })
  }
  return out
}

export function addPdfInternalLinks(pdf: PDFDocument, links: PdfInternalLink[]): number {
  const pages = pdf.getPages()
  let added = 0
  for (const l of sanitizePdfLinks(links, pages.length)) {
    const page = pages[l.page]
    const target = pages[l.toPage]
    const pw = page.getWidth()
    const ph = page.getHeight()
    const annot = pdf.context.obj({
      Type: 'Annot',
      Subtype: 'Link',
      Rect: [l.x * pw, ph - (l.y + l.h) * ph, (l.x + l.w) * pw, ph - l.y * ph],
      Border: [0, 0, 0],
      Dest: [target.ref, 'XYZ', null, target.getHeight() * (1 - l.toY), null],
    })
    let annots = page.node.lookup(PDFName.of('Annots'))
    if (!(annots instanceof PDFArray)) {
      annots = pdf.context.obj([])
      page.node.set(PDFName.of('Annots'), annots)
    }
    ;(annots as PDFArray).push(pdf.context.register(annot))
    added += 1
  }
  return added
}

// ---- PDF Heading Bookmarks (/Outlines tree for Heading 1-6 hierarchy) ----

export interface PdfHeadingBookmark {
  title: string
  /** Heading level 1..6 */
  level: number
  /** 0-based destination page index */
  page: number
  /** Top-origin vertical fraction (0..1); defaults to 0 (top of page) */
  y?: number
}

export interface BookmarkTreeNode {
  title: string
  level: number
  page: number
  y: number
  children: BookmarkTreeNode[]
}

/** Filter renderer-supplied heading bookmarks to valid, in-range entries. */
export function sanitizePdfBookmarks(bookmarks: unknown, pageCount: number): PdfHeadingBookmark[] {
  if (!Array.isArray(bookmarks) || pageCount <= 0) return []
  const out: PdfHeadingBookmark[] = []
  for (const raw of bookmarks as Array<Record<string, unknown>>) {
    if (out.length >= MAX_BOOKMARKS) break
    if (!raw || typeof raw !== 'object') continue
    const title = typeof raw.title === 'string' ? raw.title.trim() : ''
    if (!title) continue
    const level = raw.level
    const page = raw.page
    if (typeof level !== 'number' || !Number.isInteger(level) || level < 1 || level > 6) continue
    if (!pageIndex(page) || page >= pageCount) continue
    const y = frac(raw.y) ? raw.y : 0
    out.push({ title, level, page, y })
  }
  return out
}

/** Build a hierarchical Heading 1-6 bookmark tree from flat document-order headings. */
export function buildBookmarkTree(bookmarks: readonly PdfHeadingBookmark[]): BookmarkTreeNode[] {
  const roots: BookmarkTreeNode[] = []
  const stack: BookmarkTreeNode[] = []
  for (const b of bookmarks) {
    const node: BookmarkTreeNode = {
      title: b.title,
      level: b.level,
      page: b.page,
      y: b.y ?? 0,
      children: [],
    }
    while (stack.length > 0 && stack[stack.length - 1].level >= node.level) {
      stack.pop()
    }
    if (stack.length === 0) {
      roots.push(node)
    } else {
      stack[stack.length - 1].children.push(node)
    }
    stack.push(node)
  }
  return roots
}

/**
 * Inject a PDF 1.7 /Outlines bookmark tree matching Heading 1-6 hierarchy and
 * destination pages into `pdf`. Returns the number of bookmark entries written.
 */
export function addPdfBookmarks(pdf: PDFDocument, bookmarks: unknown): number {
  const pages = pdf.getPages()
  const clean = sanitizePdfBookmarks(bookmarks, pages.length)
  if (clean.length === 0) return 0

  const roots = buildBookmarkTree(clean)
  const ctx = pdf.context
  const outlinesDict = ctx.obj({
    Type: PDFName.of('Outlines'),
  }) as PDFDict
  const outlinesRef = ctx.register(outlinesDict)

  interface BuiltEntry {
    ref: PDFRef
    dict: PDFDict
    totalCount: number
  }

  const buildLevel = (nodes: readonly BookmarkTreeNode[], parentRef: PDFRef): BuiltEntry[] => {
    const built: BuiltEntry[] = []
    for (const node of nodes) {
      const targetPage = pages[node.page]
      const destY = targetPage.getHeight() * (1 - node.y)
      const dest = ctx.obj([
        targetPage.ref,
        PDFName.of('XYZ'),
        PDFNull,
        PDFNumber.of(destY),
        PDFNull,
      ])
      const dict = ctx.obj({
        Title: PDFHexString.fromText(node.title),
        Parent: parentRef,
        Dest: dest,
      }) as PDFDict
      const ref = ctx.register(dict)
      let descendantCount = 0
      if (node.children.length > 0) {
        const childEntries = buildLevel(node.children, ref)
        dict.set(PDFName.of('First'), childEntries[0].ref)
        dict.set(PDFName.of('Last'), childEntries[childEntries.length - 1].ref)
        descendantCount = childEntries.reduce((sum, c) => sum + c.totalCount, 0)
        // Positive Count means outline node is open by default
        dict.set(PDFName.of('Count'), PDFNumber.of(descendantCount))
      }
      built.push({ ref, dict, totalCount: 1 + descendantCount })
    }
    for (let i = 0; i < built.length; i++) {
      if (i > 0) built[i].dict.set(PDFName.of('Prev'), built[i - 1].ref)
      if (i < built.length - 1) built[i].dict.set(PDFName.of('Next'), built[i + 1].ref)
    }
    return built
  }

  const topEntries = buildLevel(roots, outlinesRef)
  const totalCount = topEntries.reduce((sum, e) => sum + e.totalCount, 0)
  outlinesDict.set(PDFName.of('First'), topEntries[0].ref)
  outlinesDict.set(PDFName.of('Last'), topEntries[topEntries.length - 1].ref)
  outlinesDict.set(PDFName.of('Count'), PDFNumber.of(totalCount))

  pdf.catalog.set(PDFName.of('Outlines'), outlinesRef)
  pdf.catalog.set(PDFName.of('PageMode'), PDFName.of('UseOutlines'))
  return totalCount
}
