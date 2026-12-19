import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { ExportPdfLink, ExportPdfPage } from '../shared/ipc'
import {
  buildPrintDocumentHtml,
  defaultPrintOrientation,
  isHandoutLayout,
  printPageSizeIn,
  type PrintLayout,
  type PrintOrientation,
  type PrintOutlineItem,
} from '../shared/print-html'

export interface PdfExportWindow {
  loadFile(path: string): Promise<void>
  webContents: {
    executeJavaScript(script: string, userGesture?: boolean): Promise<unknown>
    printToPDF(options: Electron.PrintToPDFOptions): Promise<Buffer>
  }
  destroy(): void
}

export type PdfSlideRange = { from: number; to: number } | readonly number[]

export interface ExportSlidesPdfOptions {
  pages: ExportPdfPage[]
  widthPx: number
  heightPx: number
  filePath: string
  /** Per-page clickable link overlays (fractions of the page box), same order as pages */
  links?: ExportPdfLink[][]
  /** @font-face rules for the SVG pages' text (data: URLs) */
  fontCss?: string
  /** PDF page layout: full-page slides (default), handouts (2/3/4/6/9), notes pages, or outline */
  layout?: PrintLayout
  /** Whether to include hidden slides identified in `hiddenIndices` (default false when hiddenIndices provided) */
  includeHidden?: boolean
  /** 0-based indices within `pages` that correspond to hidden slides */
  hiddenIndices?: readonly number[]
  /** Draw a thin border frame around full-page slides and handout thumbnails */
  frameSlides?: boolean
  /** Subset of slides to export: 1-based inclusive `{ from, to }` or 0-based index array */
  slideRange?: PdfSlideRange
  /** Per-slide speaker notes (same order as `pages`) for the `'notes'` layout */
  notes?: string[]
  /** Per-slide outline items (same order as `pages`) for the `'outline'` layout */
  outline?: PrintOutlineItem[]
  /** Page orientation for handouts / notes / outline */
  orientation?: PrintOrientation
  createWindow(): PdfExportWindow
  openExportedPdf(path: string): void
  /** Watchdog for a hung renderer (default 300s, matching the headless export) */
  timeoutMs?: number
}

export interface ExportSlidesPdfResult {
  ok: boolean
  path?: string
  error?: string
}

/**
 * Resolve 0-based slide indices to export after applying `slideRange` and `hiddenIndices`/`includeHidden`.
 */
export function selectPdfSlideIndices(
  totalCount: number,
  opts?: Pick<ExportSlidesPdfOptions, 'slideRange' | 'hiddenIndices' | 'includeHidden'>,
): number[] {
  let base: number[]
  const range = opts?.slideRange
  if (Array.isArray(range)) {
    const seen = new Set<number>()
    base = []
    for (const idx of range) {
      if (Number.isInteger(idx) && idx >= 0 && idx < totalCount && !seen.has(idx)) {
        seen.add(idx)
        base.push(idx)
      }
    }
  } else if (range && typeof range === 'object') {
    const from = Math.max(1, Math.floor((range as { from: number; to: number }).from))
    const to = Math.min(totalCount, Math.floor((range as { from: number; to: number }).to))
    base = []
    if (Number.isFinite(from) && Number.isFinite(to) && from <= to) {
      for (let n = from; n <= to; n++) base.push(n - 1)
    }
  } else {
    base = Array.from({ length: totalCount }, (_, i) => i)
  }

  if (!opts?.includeHidden && opts?.hiddenIndices?.length) {
    const hidden = new Set(opts.hiddenIndices)
    return base.filter((i) => !hidden.has(i))
  }
  return base
}

function escapeAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

/** Fraction (0..1) → CSS percentage; NaN/Infinity would corrupt the markup, so reject the rect. */
function pct(v: number): string | null {
  return Number.isFinite(v) ? `${Math.round(v * 100000) / 1000}%` : null
}

/**
 * Transparent <a> boxes over the page: printToPDF converts them to PDF
 * link annotations (URI actions for URLs, in-document destinations for the
 * "#pgN" page anchors — pages carry matching ids), keeping element and text
 * hyperlinks clickable in the exported PDF like a PowerPoint export.
 */
export function buildPdfLinkOverlays(links: ExportPdfLink[] | undefined): string {
  if (!links?.length) return ''
  return links
    .map((l) => {
      const [x, y, w, h] = [pct(l.x), pct(l.y), pct(l.w), pct(l.h)]
      if (x == null || y == null || w == null || h == null || !l.href) return ''
      return `<a href="${escapeAttr(l.href)}" style="left:${x};top:${y};width:${w};height:${h}"></a>`
    })
    .join('')
}

/** A `</style>` inside the font CSS would end the block early; it cannot occur in valid rules. */
function safeCss(css: string | undefined): string {
  return css ? css.replace(/<\/style/gi, '') : ''
}

function pageMarkup(page: ExportPdfPage): string {
  return 'svg' in page ? page.svg : `<img src="data:image/png;base64,${page.png}">`
}

export function buildPdfExportHtml(
  pages: ExportPdfPage[],
  widthIn: number,
  heightIn: number,
  links?: ExportPdfLink[][],
  fontCss?: string,
  extra?: {
    layout?: PrintLayout
    frameSlides?: boolean
    notes?: string[]
    outline?: PrintOutlineItem[]
    orientation?: PrintOrientation
    numbers?: number[]
  },
): string {
  const layout = extra?.layout ?? 'full'
  if (layout !== 'full') {
    const orientation = extra?.orientation ?? defaultPrintOrientation(layout)
    return buildPrintDocumentHtml({
      srcs: [],
      pages,
      fontCss,
      ratio: heightIn > 0 ? widthIn / heightIn : 16 / 9,
      layout,
      orientation,
      ...(extra?.frameSlides ? { frame: true } : {}),
      ...(extra?.notes ? { notes: extra.notes } : {}),
      ...(extra?.outline ? { outline: extra.outline } : {}),
      ...(isHandoutLayout(layout) && extra?.numbers ? { numbers: extra.numbers } : {}),
    })
  }
  const frameRule = extra?.frameSlides
    ? '\n.page img, .page > svg { border: 1px solid #bbb; box-sizing: border-box; }'
    : ''
  return `<!doctype html><html><head><meta charset="utf-8"><style>
${safeCss(fontCss)}
@page { size: ${widthIn}in ${heightIn}in; margin: 0; }
html, body { margin: 0; padding: 0; }
.page { position: relative; width: ${widthIn}in; height: ${heightIn}in; overflow: hidden; page-break-after: always; }
.page:last-child { page-break-after: auto; }
.page img, .page > svg { display: block; width: 100%; height: 100%; }${frameRule}
.page a { position: absolute; display: block; }
</style></head><body>${pages
    .map(
      (page, i) =>
        `<div class="page" id="pg${i + 1}">${pageMarkup(page)}${buildPdfLinkOverlays(links?.[i])}</div>`,
    )
    .join('')}</body></html>`
}

/**
 * Fonts and every bitmap decoded before printing, or pages print blank. SVG
 * `<image>` elements are not in document.images: decoding the same data URL
 * through an Image primes the shared cache, and two frames let the SVG pick
 * it up.
 */
export const PRINT_READY_SCRIPT = `Promise.all([
  document.fonts.ready,
  ...Array.from(document.images).map((i) => i.decode().catch(() => {})),
  ...Array.from(document.querySelectorAll('svg image')).map((el) => {
    const href = el.getAttribute('href') || el.getAttribute('xlink:href')
    if (!href) return Promise.resolve()
    const img = new Image()
    img.src = href
    return img.decode().catch(() => {})
  }),
]).then(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))))`

/** PDF page size: fixed 7.5in height, width by slide ratio (16:9 -> 13.333in, 4:3 -> 10in).
    Rendered dimensions can be zeroed by a failed capture or non-finite from a
    degenerate transform; dividing them raw yields NaN/Infinity/0in pages, so
    the ratio is normalized to the same bounds as the print path. */
export const PDF_EXPORT_HEIGHT_IN = 7.5

export function exportPageWidthIn(widthPx: number, heightPx: number): number {
  const ratio =
    Number.isFinite(widthPx) && Number.isFinite(heightPx) && heightPx > 0
      ? widthPx / heightPx
      : 16 / 9
  const safe = Number.isFinite(ratio) && ratio > 0 ? Math.min(Math.max(ratio, 0.2), 5) : 16 / 9
  return Math.round(safe * PDF_EXPORT_HEIGHT_IN * 1000) / 1000
}

/** Hidden export window watchdog: a renderer that never settles (a stuck font
 * or bitmap, a wedged print job) must fail the export instead of spinning the
 * button forever and leaking the hidden window + temp dir on every retry.
 * Same budget as the headless export in slides-main.ts. */
export const PDF_EXPORT_TIMEOUT_MS = 300_000

/** Export rendered slide pages via an app-owned temporary HTML file. */
export async function exportSlidesPdf({
  pages,
  widthPx,
  heightPx,
  filePath,
  links,
  fontCss,
  layout = 'full',
  includeHidden,
  hiddenIndices,
  frameSlides,
  slideRange,
  notes,
  outline,
  orientation,
  createWindow,
  openExportedPdf,
  timeoutMs = PDF_EXPORT_TIMEOUT_MS,
}: ExportSlidesPdfOptions): Promise<ExportSlidesPdfResult> {
  const indices = selectPdfSlideIndices(pages.length, { slideRange, hiddenIndices, includeHidden })
  if (indices.length === 0 && layout !== 'outline') {
    return { ok: false, error: 'no slides selected for PDF export' }
  }
  const selectedPages = indices.map((i) => pages[i]!)
  const selectedLinks = links ? indices.map((i) => links[i] ?? []) : undefined
  const selectedNotes = notes ? indices.map((i) => notes[i] ?? '') : undefined
  const selectedOutline = outline
    ? indices.map((i) => outline[i]).filter((x): x is PrintOutlineItem => x != null)
    : undefined
  const selectedNumbers = indices.map((i) => i + 1)

  const slideWidthIn = exportPageWidthIn(widthPx, heightPx)
  const slideHeightIn = PDF_EXPORT_HEIGHT_IN
  const effectiveOrientation = orientation ?? defaultPrintOrientation(layout)
  const pdfSize =
    layout === 'full'
      ? { width: slideWidthIn, height: slideHeightIn }
      : printPageSizeIn(layout, effectiveOrientation, slideWidthIn / slideHeightIn)

  const win = createWindow()
  let tempDir: string | null = null
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    tempDir = await mkdtemp(join(tmpdir(), 'genoffice-slides-pdf-'))
    const htmlPath = join(tempDir, 'slides.html')
    const html = buildPdfExportHtml(
      selectedPages,
      slideWidthIn,
      slideHeightIn,
      selectedLinks,
      fontCss,
      layout === 'full' && !frameSlides
        ? undefined
        : {
            layout,
            frameSlides,
            notes: selectedNotes,
            outline: selectedOutline,
            orientation: effectiveOrientation,
            numbers: selectedNumbers,
          },
    )
    await writeFile(htmlPath, html, 'utf8')
    const result = await Promise.race([
      (async (): Promise<ExportSlidesPdfResult> => {
        await win.loadFile(htmlPath)
        await win.webContents.executeJavaScript(PRINT_READY_SCRIPT, true)
        const pdf = await win.webContents.printToPDF({
          landscape: false, // The page size already carries its landscape dimensions when needed
          printBackground: true,
          pageSize: pdfSize,
          margins: { top: 0, bottom: 0, left: 0, right: 0 },
          preferCSSPageSize: false,
        })
        await writeFile(filePath, pdf)
        openExportedPdf(filePath)
        return { ok: true, path: filePath }
      })(),
      new Promise<never>((_, reject) => {
        timer = setTimeout(
          () => reject(new Error(`slides PDF export timed out after ${timeoutMs}ms`)),
          timeoutMs,
        )
      }),
    ])
    return result
  } catch (err) {
    return { ok: false, error: String(err) }
  } finally {
    if (timer) clearTimeout(timer)
    try {
      win.destroy()
    } finally {
      if (tempDir) await rm(tempDir, { recursive: true, force: true })
    }
  }
}
