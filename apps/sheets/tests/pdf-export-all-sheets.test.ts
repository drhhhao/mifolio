/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'

import { PrintDialog } from '../src/renderer/PrintDialog'
import {
  buildWorkbookPdfDocuments,
  buildWorkbookPdfParts,
  resolvePdfExportScope,
  selectExportSheets,
  type PdfExportSheetEntry,
} from '../src/renderer/pdf-export'
import type { PrintPreviewHost } from '../src/renderer/page-layout-actions'
import {
  assemblePrintHtml,
  layoutSheetPrint,
  type PrintWorksheet,
} from '../src/renderer/print-html'
import {
  parsePrintTitleColumnsInput,
  parsePrintTitleRowsInput,
  resolveEffectivePageSetup,
  type EffectivePageSetup,
} from '../src/renderer/print-settings'

afterEach(() => {
  vi.useRealTimers()
  vi.unstubAllGlobals()
})

function makeWorksheet(
  rows: number,
  cols: number,
  prefix: string,
  cellStyle?: { bg?: { rgb: string }; cl?: { rgb: string } },
): PrintWorksheet {
  return {
    getLastRow: () => rows - 1,
    getLastColumn: () => cols - 1,
    getRowHeight: () => 20,
    getColumnWidth: () => 100,
    getMergedRanges: () => [],
    getRange: ((row: number, col: number, numRows?: number, numCols?: number) => ({
      getDisplayValues: () =>
        Array.from({ length: numRows ?? 1 }, (_, r) =>
          Array.from(
            { length: numCols ?? 1 },
            (_, c) => `${prefix}-R${row + r + 1}C${col + c + 1}`,
          ),
        ),
      getValues: () =>
        Array.from({ length: numRows ?? 1 }, (_, r) =>
          Array.from(
            { length: numCols ?? 1 },
            (_, c) => `${prefix}-R${row + r + 1}C${col + c + 1}`,
          ),
        ),
      getCellStyleData: () => cellStyle ?? null,
    })) as PrintWorksheet['getRange'],
  }
}

function makeSetup(overrides: Partial<EffectivePageSetup> = {}): EffectivePageSetup {
  return {
    ...resolveEffectivePageSetup({}, null, null),
    ...overrides,
  }
}

describe('print-html P1-16 rendering options', () => {
  it('honors pageOrder=overThenDown in layoutSheetPrint', () => {
    // 20 cols x 60 rows spans multiple pages both horizontally and vertically.
    const sheet = makeWorksheet(60, 20, 'S1')
    const downDoc = layoutSheetPrint(sheet, makeSetup({ pageOrder: 'downThenOver' }), 'Book', 'S1')
    const overDoc = layoutSheetPrint(sheet, makeSetup({ pageOrder: 'overThenDown' }), 'Book', 'S1')
    expect(downDoc.pages.length).toBe(overDoc.pages.length)
    expect(downDoc.pages.length).toBeGreaterThan(2)
    // In downThenOver page 2 continues down the first column band; in overThenDown page 2 moves right.
    expect(downDoc.pages[1]!.page.colStart).toBe(0)
    expect(downDoc.pages[1]!.page.rowStart).toBeGreaterThan(0)
    expect(overDoc.pages[1]!.page.rowStart).toBe(0)
    expect(overDoc.pages[1]!.page.colStart).toBeGreaterThan(0)
  })

  it('centers content horizontally and vertically when configured', () => {
    const doc = layoutSheetPrint(
      makeWorksheet(2, 2, 'C'),
      makeSetup({ centerHorizontally: true, centerVertically: true }),
      'Book',
      'S1',
    )
    const html = assemblePrintHtml([doc]).html
    expect(html).toContain('display:flex;justify-content:center;align-items:center')
  })

  it('renders blackAndWhite without background fills and with black text, and draft without visuals/gridlines', () => {
    const styledSheet = makeWorksheet(2, 2, 'BW', {
      bg: { rgb: '#1F4E79' },
      cl: { rgb: '#FF0000' },
    })
    const visual = {
      id: 'v1',
      fromRow: 0,
      fromColumn: 0,
      toRow: 1,
      toColumn: 1,
      offsetXPx: 0,
      offsetYPx: 0,
      widthPx: 100,
      heightPx: 50,
      html: '<div class="xlsx-print-visual">Chart</div>',
    }
    const bwHtml = assemblePrintHtml([
      layoutSheetPrint(
        styledSheet,
        makeSetup({ blackAndWhite: true, printGridlines: true }),
        'Book',
        'S1',
        new Map(),
        { visuals: [visual], css: '' },
      ),
    ]).html
    expect(bwHtml).toContain('class="page p0 bw"')
    expect(bwHtml).toContain('color:#000')
    expect(bwHtml).not.toContain('background:#1F4E79')
    expect(bwHtml).toContain('class="pv"')

    const draftHtml = assemblePrintHtml([
      layoutSheetPrint(
        styledSheet,
        makeSetup({ draft: true, printGridlines: true }),
        'Book',
        'S1',
        new Map(),
        { visuals: [visual], css: '' },
      ),
    ]).html
    expect(draftHtml).toContain('class="page p0 draft"')
    expect(draftHtml).not.toContain('background:#1F4E79')
    expect(draftHtml).not.toContain('class="pv"')
    expect(draftHtml).not.toContain('#c0c0c0')
  })

  it('resolves customMargins, printTitleColumns, pageOrder, centering, and bw/draft in print-settings', () => {
    const customMargins = {
      left: 0.4,
      right: 0.5,
      top: 0.6,
      bottom: 0.7,
      header: 0.2,
      footer: 0.25,
    }
    const resolved = resolveEffectivePageSetup(
      {
        pageOrder: 'overThenDown',
        customMargins,
        printTitleColumns: 'A:B',
        centerHorizontally: true,
        centerVertically: true,
        blackAndWhite: true,
        draft: true,
      },
      null,
      null,
    )
    expect(resolved.pageOrder).toBe('overThenDown')
    expect(resolved.margins).toEqual(customMargins)
    expect(resolved.printTitleColumns).toBe('A:B')
    expect(resolved.centerHorizontally).toBe(true)
    expect(resolved.centerVertically).toBe(true)
    expect(resolved.blackAndWhite).toBe(true)
    expect(resolved.draft).toBe(true)

    expect(parsePrintTitleColumnsInput('$a:$c')).toBe('A:C')
    expect(parsePrintTitleColumnsInput('B')).toBe('B:B')
    expect(parsePrintTitleColumnsInput('C:A')).toBeNull()
    expect(parsePrintTitleRowsInput('$1:$3')).toBe('1:3')
    expect(parsePrintTitleRowsInput('2')).toBe('2:2')
    expect(parsePrintTitleRowsInput('5:2')).toBeNull()
  })
})

describe('pdf-export all-visible-sheets support', () => {
  const sheets: PdfExportSheetEntry[] = [
    { id: 's1', name: 'Summary', worksheet: makeWorksheet(2, 2, 'SUM'), setup: makeSetup() },
    {
      id: 's2',
      name: 'HiddenData',
      hidden: true,
      worksheet: makeWorksheet(2, 2, 'HID'),
      setup: makeSetup(),
    },
    { id: 's3', name: 'Detail', worksheet: makeWorksheet(2, 2, 'DET'), setup: makeSetup() },
    {
      id: 's4',
      name: 'Deleted',
      removed: true,
      worksheet: makeWorksheet(2, 2, 'DEL'),
      setup: makeSetup(),
    },
  ]

  it('resolves scope for allSheets, explicit scope, and headless outPath', () => {
    expect(resolvePdfExportScope({ allSheets: true })).toBe('workbook')
    expect(resolvePdfExportScope({ scope: 'workbook' })).toBe('workbook')
    expect(resolvePdfExportScope({ scope: 'selection' })).toBe('selection')
    expect(resolvePdfExportScope({ outPath: '/tmp/out.pdf' })).toBe('workbook')
    expect(resolvePdfExportScope({})).toBe('active')
  })

  it('exports all visible non-removed sheets in workbook order for allSheets / scope=workbook', () => {
    expect(selectExportSheets(sheets, 's1', 'workbook').map((s) => s.id)).toEqual(['s1', 's3'])
    expect(selectExportSheets(sheets, 's3', 'active').map((s) => s.id)).toEqual(['s3'])

    const docs = buildWorkbookPdfDocuments(sheets, 'Report.pdf', { allSheets: true })
    expect(docs.map((d) => d.sheetName)).toEqual(['Summary', 'Detail'])

    const parts = buildWorkbookPdfParts(sheets, 'Report', { scope: 'workbook' })
    expect(parts).toHaveLength(1)
    expect(parts[0]!.fileName).toBe('Report.pdf')
    expect(parts[0]!.html).toContain('SUM-R1C1')
    expect(parts[0]!.html).toContain('DET-R1C1')
    expect(parts[0]!.html).not.toContain('HID-R1C1')
    expect(parts[0]!.html).not.toContain('DEL-R1C1')
  })
})

describe('PrintDialog P1-16 controls', () => {
  it('exposes pageOrder, custom margins, printTitleColumns, centering, and B&W/draft overrides', async () => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
    vi.stubGlobal(
      'ResizeObserver',
      class {
        observe() {}
        disconnect() {}
      },
    )
    vi.useFakeTimers()

    const builtCalls: Array<{ range: string; overrides: Record<string, unknown> }> = []
    const host = {
      setup: makeSetup(),
      marginsPreset: 'normal',
      hasSelection: false,
      sheetCount: 2,
      buildJob: async (range: string, overrides: Record<string, unknown>) => {
        builtCalls.push({ range, overrides })
        return { documents: [], fileName: 'book.pdf', pageCount: 1 }
      },
      listPrinters: async () => [],
      print: async () => 'sent',
      exportPdf: async () => 'saved',
      applySetting: () => {},
      setMessage: () => {},
    } as unknown as PrintPreviewHost

    const container = document.createElement('div')
    document.body.append(container)
    const root = createRoot(container)
    await act(async () => {
      root.render(
        createElement(PrintDialog, {
          host,
          onClose: () => {},
          onPageSetup: () => {},
          revision: 0,
          allSheets: true,
        }),
      )
    })
    await act(async () => {
      await vi.advanceTimersByTimeAsync(200)
    })
    expect(builtCalls.at(-1)?.range).toBe('workbook')

    // Change page order to overThenDown (labels are localized per C-M16).
    const pageOrderSelect = [...container.querySelectorAll<HTMLSelectElement>('select')].find(
      (select) => [...select.options].some((o) => o.value === 'overThenDown'),
    )!
    await act(async () => {
      pageOrderSelect.value = 'overThenDown'
      pageOrderSelect.dispatchEvent(new Event('change', { bubbles: true }))
    })

    // Switch margins to custom and set top margin.
    const marginsSelect = [...container.querySelectorAll('select')].find((select) =>
      [...select.options].some((o) => o.value === 'narrow'),
    )!
    await act(async () => {
      marginsSelect.value = 'custom'
      marginsSelect.dispatchEvent(new Event('change', { bubbles: true }))
    })
    const topInput = container.querySelector<HTMLInputElement>('input[aria-label="Top (in)"]')!
    expect(topInput).not.toBeNull()
    const nativeSetter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
    await act(async () => {
      nativeSetter.call(topInput, '1.25')
      topInput.dispatchEvent(new Event('input', { bubbles: true }))
    })

    // Set print title columns.
    const colsInput = container.querySelector<HTMLInputElement>('input[placeholder="A:B"]')!
    await act(async () => {
      nativeSetter.call(colsInput, 'A:B')
      colsInput.dispatchEvent(new Event('input', { bubbles: true }))
    })

    // Toggle Center horizontally, Center vertically, Black and white, Draft quality.
    const checkLabels = [...container.querySelectorAll('label.dialog-check')]
    // Last 4 dialog-check labels are Center H, Center V, Black & white, Draft quality.
    for (const label of checkLabels.slice(-4)) {
      const checkbox = label.querySelector<HTMLInputElement>('input[type="checkbox"]')!
      await act(async () => {
        checkbox.click()
      })
    }

    await act(async () => {
      await vi.advanceTimersByTimeAsync(200)
    })

    const last = builtCalls.at(-1)!.overrides
    expect(last.pageOrder).toBe('overThenDown')
    expect((last.customMargins as { top: number }).top).toBe(1.25)
    expect(last.printTitleColumns).toBe('A:B')
    expect(last.centerHorizontally).toBe(true)
    expect(last.centerVertically).toBe(true)
    expect(last.blackAndWhite).toBe(true)
    expect(last.draft).toBe(true)

    act(() => root.unmount())
    container.remove()
  })
})
