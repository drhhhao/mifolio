// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { PDFArray, PDFDict, PDFDocument, PDFHexString, PDFName, PDFNumber } from 'pdf-lib'
import {
  PRINT_PAPER_TWIPS,
  PrintDialog,
  filterPageSubset,
  groupPagesNUp,
  nUpGridDimensions,
  resolvePrintPages,
  resolvePrintPaper,
} from '../src/renderer/components/PrintDialog'
import { addPdfBookmarks, buildBookmarkTree, sanitizePdfBookmarks } from '../src/main/pdf-links'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

afterEach(() => {
  document.body.innerHTML = ''
  delete (window as unknown as { desktop?: unknown }).desktop
  vi.restoreAllMocks()
})

describe('P1-16: PrintDialog odd/even, N-up, orientation, paper & selection slicing', () => {
  it('filters odd and even pages using 1-based page numbers', () => {
    const pages = [0, 1, 2, 3, 4, 5] // Pages 1..6
    expect(filterPageSubset(pages, 'all')).toEqual([0, 1, 2, 3, 4, 5])
    expect(filterPageSubset(pages, 'odd')).toEqual([0, 2, 4]) // Pages 1, 3, 5
    expect(filterPageSubset(pages, 'even')).toEqual([1, 3, 5]) // Pages 2, 4, 6
  })

  it('groups pages into N-up sheets (1, 2, 4, 6) with exact grid dimensions', () => {
    const pages = [0, 1, 2, 3, 4, 5, 6]
    expect(groupPagesNUp(pages, 1)).toHaveLength(7)
    expect(groupPagesNUp(pages, 2)).toEqual([[0, 1], [2, 3], [4, 5], [6]])
    expect(groupPagesNUp(pages, 4)).toEqual([
      [0, 1, 2, 3],
      [4, 5, 6],
    ])
    expect(groupPagesNUp(pages, 6)).toEqual([[0, 1, 2, 3, 4, 5], [6]])
    expect(nUpGridDimensions(1)).toEqual({ cols: 1, rows: 1 })
    expect(nUpGridDimensions(2)).toEqual({ cols: 2, rows: 1 })
    expect(nUpGridDimensions(4)).toEqual({ cols: 2, rows: 2 })
    expect(nUpGridDimensions(6)).toEqual({ cols: 3, rows: 2 })
  })

  it('resolves print paper presets in Portrait and Landscape orientation', () => {
    expect(resolvePrintPaper('a4', 'portrait')).toEqual({
      widthTwips: PRINT_PAPER_TWIPS.a4.widthTwips,
      heightTwips: PRINT_PAPER_TWIPS.a4.heightTwips,
    })
    expect(resolvePrintPaper('letter', 'landscape')).toEqual({
      widthTwips: PRINT_PAPER_TWIPS.letter.heightTwips,
      heightTwips: PRINT_PAPER_TWIPS.letter.widthTwips,
    })
    expect(resolvePrintPaper('legal', 'portrait')?.heightTwips).toBe(20160)
    expect(resolvePrintPaper('a3', 'landscape')?.widthTwips).toBe(23811)
  })

  it('combines rangeMode (all/current/selection/custom) with odd/even subset cleanly', () => {
    expect(
      resolvePrintPages({
        pageCount: 10,
        currentPage: 2,
        rangeMode: 'custom',
        customRange: '2-7',
        selectionPages: [],
        subset: 'odd',
      }),
    ).toEqual([2, 4, 6]) // 1-based pages 3, 5, 7

    expect(
      resolvePrintPages({
        pageCount: 10,
        currentPage: 0,
        rangeMode: 'selection',
        customRange: '',
        selectionPages: [1, 2, 3],
        subset: 'even',
      }),
    ).toEqual([1, 3]) // 1-based pages 2, 4
  })

  it('renders Orientation, Paper Size, Margins, Pages Per Sheet, Page Subset, and Print Selection controls', () => {
    ;(window as unknown as { desktop: unknown }).desktop = {
      listPrinters: vi.fn().mockResolvedValue([]),
      print: vi.fn().mockResolvedValue({ ok: true }),
    }
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    act(() => {
      root.render(
        createElement(PrintDialog, {
          onClose: vi.fn(),
          setStatus: vi.fn(),
          editor: null,
        }),
      )
    })
    expect(host.querySelector('select[aria-label="方向"], select[aria-label="Orientation"]')).not.toBeNull()
    expect(host.querySelector('select[aria-label="纸张大小"], select[aria-label="Paper Size"]')).not.toBeNull()
    expect(host.querySelector('select[aria-label="页边距"], select[aria-label="Margins"]')).not.toBeNull()
    expect(host.querySelector('select[aria-label="每版页数"], select[aria-label="Pages Per Sheet"]')).not.toBeNull()
    expect(host.querySelector('select[aria-label="页面子集"], select[aria-label="Page Subset"]')).not.toBeNull()
    expect(host.textContent).toMatch(/打印所选内容|Print Selection/)
    act(() => root.unmount())
  })
})

describe('P1-16: PDF Heading Bookmarks (/Outlines)', () => {
  it('sanitizes malformed or out-of-range heading bookmarks', () => {
    const clean = sanitizePdfBookmarks(
      [
        { title: ' Chapter 1 ', level: 1, page: 0, y: 0.1 },
        { title: '', level: 1, page: 0 },
        { title: 'Bad level', level: 7, page: 0 },
        { title: 'Out of page', level: 2, page: 5 },
        { title: 'Section 1.1', level: 2, page: 1 },
      ],
      3,
    )
    expect(clean).toEqual([
      { title: 'Chapter 1', level: 1, page: 0, y: 0.1 },
      { title: 'Section 1.1', level: 2, page: 1, y: 0 },
    ])
  })

  it('builds a Heading 1-6 hierarchy tree including skipped levels', () => {
    const tree = buildBookmarkTree([
      { title: 'H1 A', level: 1, page: 0 },
      { title: 'H2 A.1', level: 2, page: 0 },
      { title: 'H4 A.1.0.1', level: 4, page: 1 },
      { title: 'H2 A.2', level: 2, page: 1 },
      { title: 'H1 B', level: 1, page: 2 },
    ])
    expect(tree).toHaveLength(2)
    expect(tree[0].title).toBe('H1 A')
    expect(tree[0].children.map((c) => c.title)).toEqual(['H2 A.1', 'H2 A.2'])
    expect(tree[0].children[0].children.map((c) => c.title)).toEqual(['H4 A.1.0.1'])
    expect(tree[1].title).toBe('H1 B')
  })

  it('injects a valid PDF /Outlines tree with Unicode titles and page destinations', async () => {
    const pdf = await PDFDocument.create()
    const p0 = pdf.addPage([612, 792])
    const p1 = pdf.addPage([612, 792])
    const p2 = pdf.addPage([612, 792])

    const count = addPdfBookmarks(pdf, [
      { title: 'Introduction', level: 1, page: 0, y: 0.1 },
      { title: 'Background', level: 2, page: 0, y: 0.5 },
      { title: 'Deep Dive', level: 3, page: 1, y: 0.25 },
      { title: 'Conclusion — 总结', level: 1, page: 2, y: 0 },
    ])
    expect(count).toBe(4)

    // Verify catalog /Outlines and /PageMode
    expect(pdf.catalog.get(PDFName.of('PageMode'))?.toString()).toBe('/UseOutlines')
    const outlines = pdf.catalog.lookup(PDFName.of('Outlines'), PDFDict)
    expect(outlines.get(PDFName.of('Type'))?.toString()).toBe('/Outlines')
    expect(outlines.lookup(PDFName.of('Count'), PDFNumber).asNumber()).toBe(4)

    const first = outlines.lookup(PDFName.of('First'), PDFDict)
    const last = outlines.lookup(PDFName.of('Last'), PDFDict)
    expect(first.lookup(PDFName.of('Title'), PDFHexString).decodeText()).toBe('Introduction')
    expect(last.lookup(PDFName.of('Title'), PDFHexString).decodeText()).toBe('Conclusion — 总结')
    expect(first.lookup(PDFName.of('Count'), PDFNumber).asNumber()).toBe(2)

    // Check child & grandchild linkage + destination page refs
    const bg = first.lookup(PDFName.of('First'), PDFDict)
    expect(bg.lookup(PDFName.of('Title'), PDFHexString).decodeText()).toBe('Background')
    const bgDest = bg.lookup(PDFName.of('Dest'), PDFArray)
    expect(bgDest.get(0)).toBe(p0.ref)
    expect(Number(bgDest.get(3).toString())).toBeCloseTo(792 * 0.5)

    const deep = bg.lookup(PDFName.of('First'), PDFDict)
    expect(deep.lookup(PDFName.of('Title'), PDFHexString).decodeText()).toBe('Deep Dive')
    const deepDest = deep.lookup(PDFName.of('Dest'), PDFArray)
    expect(deepDest.get(0)).toBe(p1.ref)
    expect(Number(deepDest.get(3).toString())).toBeCloseTo(792 * 0.75)

    const lastDest = last.lookup(PDFName.of('Dest'), PDFArray)
    expect(lastDest.get(0)).toBe(p2.ref)

    // Round-trip save must produce valid PDF bytes
    const bytes = await pdf.save()
    expect(bytes.byteLength).toBeGreaterThan(200)
  })
})
