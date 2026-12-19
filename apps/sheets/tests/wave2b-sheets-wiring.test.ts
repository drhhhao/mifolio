import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import {
  BaselineOffset,
  BooleanNumber,
  BorderStyleTypes,
  BorderType,
  TextDecoration,
  TextDirection,
  WrapStrategy,
} from '@univerjs/core'
import { describe, expect, it, vi } from 'vitest'

import { copyEmfRequestSchema, workbookPageSetupStateSchema } from '../src/shared/desktop-api'
import {
  createEditJournal,
  recordPageSetup,
  toSaveEdits,
  toSavePageSetupStates,
} from '../src/renderer/edit-journal'
import {
  handlePageLayoutCommand,
  type PageLayoutContext,
} from '../src/renderer/page-layout-actions'
import {
  handleRibbonCommand,
  parseStyleCommand,
  type RibbonCommandContext,
} from '../src/renderer/ribbon-actions'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'

const here = dirname(fileURLToPath(import.meta.url))
const read = (rel: string) => readFileSync(join(here, '..', rel), 'utf8')

describe('desktop-api schemas (Wave 2B)', () => {
  it('preserves all styled EMF fields across copyEmfRequestSchema validation', () => {
    const parsed = copyEmfRequestSchema.parse({
      colWidths: [80, 100],
      rowHeights: [24],
      cells: [
        [
          {
            v: 'Total',
            a: 'l',
            bg: '#FFF2CC',
            fg: '#C00000',
            font: 'Calibri',
            size: 12,
            bold: true,
            italic: true,
            underline: true,
            bt: { s: 'thin', c: '#000000' },
            br: { s: 'dashed', c: '#333333' },
            bb: { s: 'double' },
            bl: { s: 'thick', c: '#112233' },
          },
          { v: '42', a: 'r' },
        ],
      ],
      merges: [],
    })
    const cell = parsed.cells[0]![0]!
    expect(cell.bg).toBe('#FFF2CC')
    expect(cell.fg).toBe('#C00000')
    expect(cell.font).toBe('Calibri')
    expect(cell.size).toBe(12)
    expect(cell.bold).toBe(true)
    expect(cell.italic).toBe(true)
    expect(cell.underline).toBe(true)
    expect(cell.bt).toEqual({ s: 'thin', c: '#000000' })
    expect(cell.br).toEqual({ s: 'dashed', c: '#333333' })
    expect(cell.bb).toEqual({ s: 'double' })
    expect(cell.bl).toEqual({ s: 'thick', c: '#112233' })
  })

  it('accepts extended Page Setup fields in workbookPageSetupStateSchema', () => {
    const parsed = workbookPageSetupStateSchema.parse({
      sheetId: 'sheet-1',
      pageOrder: 'overThenDown',
      customMargins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
      printTitleColumns: 'A:B',
      centerHorizontally: true,
      centerVertically: false,
      blackAndWhite: true,
      draft: true,
    })
    expect(parsed.pageOrder).toBe('overThenDown')
    expect(parsed.customMargins?.left).toBe(0.5)
    expect(parsed.printTitleColumns).toBe('A:B')
    expect(parsed.centerHorizontally).toBe(true)
    expect(parsed.centerVertically).toBe(false)
    expect(parsed.blackAndWhite).toBe(true)
    expect(parsed.draft).toBe(true)
  })
})

describe('edit-journal and page-layout-actions extended Page Setup', () => {
  it('records extended Page Setup fields and enforces preset vs customMargins exclusivity', () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 's1', {
      pageOrder: 'overThenDown',
      margins: 'wide',
      printTitleColumns: 'A:C',
      centerHorizontally: true,
      centerVertically: true,
      blackAndWhite: true,
      draft: false,
    })
    recordPageSetup(journal, 's1', {
      customMargins: { top: 0.4, bottom: 0.4, left: 0.5, right: 0.5, header: 0.2, footer: 0.2 },
    })
    const [saved] = toSavePageSetupStates(journal)
    expect(saved).toMatchObject({
      sheetId: 's1',
      pageOrder: 'overThenDown',
      customMargins: { top: 0.4, bottom: 0.4, left: 0.5, right: 0.5, header: 0.2, footer: 0.2 },
      printTitleColumns: 'A:C',
      centerHorizontally: true,
      centerVertically: true,
      blackAndWhite: true,
      draft: false,
    })
    expect(saved?.margins).toBeUndefined()
  })

  it('handles extended page-layout commands cleanly', () => {
    const journal = createEditJournal()
    const lazyState = { editJournal: journal } as unknown as LazyWorkbookState
    const setPendingEdits = vi.fn()
    const setMessage = vi.fn()
    const ctx: PageLayoutContext = {
      univerRef: {
        current: {
          univerAPI: {
            getActiveWorkbook: () => ({
              getActiveSheet: () => ({ getSheetId: () => 's1' }),
              getActiveRange: () => ({
                getRow: () => 0,
                getColumn: () => 0,
                getWidth: () => 2,
                getHeight: () => 2,
              }),
            }),
          },
        } as unknown as UniverRuntime,
      },
      lazyWorkbookRef: { current: lazyState },
      setMessage,
      setPendingEdits,
      runOps: vi.fn().mockResolvedValue({ ok: true }),
    }

    handlePageLayoutCommand(ctx, 'page-order:overThenDown')
    handlePageLayoutCommand(ctx, 'custom-margins:0.5,0.6,0.4,0.3,0.2,0.25')
    handlePageLayoutCommand(ctx, 'print-title-columns:A:B')
    handlePageLayoutCommand(ctx, 'print-titles:1:3')
    handlePageLayoutCommand(ctx, 'center-horizontally:1')
    handlePageLayoutCommand(ctx, 'center-vertically:1')
    handlePageLayoutCommand(ctx, 'black-and-white:1')
    handlePageLayoutCommand(ctx, 'draft:1')

    expect(journal.pageSetup.get('s1')).toMatchObject({
      pageOrder: 'overThenDown',
      customMargins: { top: 0.5, bottom: 0.6, left: 0.4, right: 0.3, header: 0.2, footer: 0.25 },
      printTitleColumns: 'A:B',
      printTitles: '1:3',
      centerHorizontally: true,
      centerVertically: true,
      blackAndWhite: true,
      draft: true,
    })
    expect(setPendingEdits).toHaveBeenCalled()
  })
})

function makeMockRibbonContext(
  options: {
    rangeRows?: number
    rangeCols?: number
    startRow?: number
    startCol?: number
    gridData?: (string | number | boolean | null)[][]
    style?: Record<string, unknown>
  } = {},
) {
  const startRow = options.startRow ?? 0
  const startCol = options.startCol ?? 0
  const height = options.rangeRows ?? 2
  const width = options.rangeCols ?? 2
  const style = options.style ?? {}

  const setValue = vi.fn()
  const setValues = vi.fn()
  const setWrap = vi.fn()
  const setBorder = vi.fn()
  const setBackground = vi.fn()
  const executeCommand = vi.fn().mockResolvedValue(true)

  const rangeMock = {
    getRow: () => startRow,
    getColumn: () => startCol,
    getHeight: () => height,
    getWidth: () => width,
    getCellStyleData: () => style,
    setValue,
    setValues,
    setWrap,
    setBorder,
    setBackground,
    setHorizontalAlignment: vi.fn(),
    setVerticalAlignment: vi.fn(),
    setFontLine: vi.fn(),
  }

  const gridData = options.gridData ?? [
    ['', 'John Smith'],
    ['', 'Jane Doe'],
    ['', 'Alan Turing'],
  ]
  const rangeWrites: { row: number; col: number; values: unknown[][] }[] = []

  const worksheetMock = {
    getSheetId: () => 'sheet-1',
    getSheetName: () => 'Sheet1',
    getMaxRows: () => gridData.length,
    getMaxColumns: () => gridData[0]?.length ?? 5,
    getRange: (r: number, c: number, h: number, w: number) => ({
      getValues: () =>
        Array.from({ length: h }, (_, dr) =>
          Array.from({ length: w }, (_, dc) => gridData[r + dr]?.[c + dc] ?? null),
        ),
      setValues: (values: unknown[][]) => {
        rangeWrites.push({ row: r, col: c, values })
      },
    }),
    getSheet: () => ({
      getCellRaw: () => ({ custom: {} }),
      getConfig: () => ({ mergeData: [] }),
    }),
  }

  const journal = createEditJournal()
  const lazyState = { editJournal: journal } as unknown as LazyWorkbookState
  const ctx = {
    univerRef: {
      current: {
        univer: {
          __getInjector: () => ({
            get: () => ({
              getContextValue: () => false,
              pitchTopUndoElement: () => null,
            }),
          }),
        },
        univerAPI: {
          executeCommand,
          syncExecuteCommand: vi.fn(),
          getActiveWorkbook: () => ({
            getId: () => 'wb-1',
            getActiveSheet: () => worksheetMock,
            getActiveRange: () => rangeMock,
          }),
        },
      } as unknown as UniverRuntime,
    },
    lazyWorkbookRef: { current: lazyState },
    setMessage: vi.fn(),
    setPendingEdits: vi.fn(),
    refreshSelectionFormatRef: { current: vi.fn() },
  } as unknown as RibbonCommandContext

  return {
    ctx,
    journal,
    setValue,
    setValues,
    setWrap,
    setBorder,
    setBackground,
    executeCommand,
    rangeWrites,
  }
}

describe('ribbon-actions extended Format Cells & Flash Fill commands', () => {
  it('parses fill-pattern and fill-gradient as 3-segment style commands', () => {
    expect(parseStyleCommand('fill-pattern:darkGray:#336699')).toEqual({
      name: 'fill-pattern',
      argument: 'darkGray',
      extra: '#336699',
    })
    expect(parseStyleCommand('fill-gradient:horizontal:#ffffff:#4fa16b')).toEqual({
      name: 'fill-gradient',
      argument: 'horizontal',
      extra: '#ffffff:#4fa16b',
    })
  })

  it('handles align:centerContinuous, align:fill, shrink, text-dir, rotate, underline, super/sub, borders, and pattern/gradient fills', () => {
    const mock = makeMockRibbonContext({ rangeRows: 1, rangeCols: 3 })

    handleRibbonCommand(mock.ctx, 'align:centerContinuous')
    expect(mock.setValues).toHaveBeenCalledWith([
      [
        { s: { ht: 2, tb: WrapStrategy.OVERFLOW }, custom: { centerAcrossEnd: 2 } },
        { s: { ht: 2, tb: WrapStrategy.OVERFLOW }, custom: {} },
        { s: { ht: 2, tb: WrapStrategy.OVERFLOW }, custom: {} },
      ],
    ])

    handleRibbonCommand(mock.ctx, 'align:fill')
    expect(mock.setValue).toHaveBeenCalledWith({ s: { ht: 5 } })

    handleRibbonCommand(mock.ctx, 'shrink:on')
    expect(mock.setWrap).toHaveBeenCalledWith(false)
    expect(mock.setValues).toHaveBeenLastCalledWith([
      [
        { custom: { shrinkToFit: true } },
        { custom: { shrinkToFit: true } },
        { custom: { shrinkToFit: true } },
      ],
    ])

    handleRibbonCommand(mock.ctx, 'text-dir:rtl')
    expect(mock.setValue).toHaveBeenLastCalledWith({ s: { td: TextDirection.RIGHT_TO_LEFT } })

    handleRibbonCommand(mock.ctx, 'rotate:35')
    expect(mock.executeCommand).toHaveBeenCalledWith('sheet.command.set-text-rotation', {
      value: 35,
    })

    handleRibbonCommand(mock.ctx, 'underline:singleAccounting')
    expect(mock.setValue).toHaveBeenLastCalledWith({
      s: { ul: { s: BooleanNumber.TRUE, t: TextDecoration.SINGLE } },
    })

    handleRibbonCommand(mock.ctx, 'underline:doubleAccounting')
    expect(mock.setValue).toHaveBeenLastCalledWith({
      s: { ul: { s: BooleanNumber.TRUE, t: TextDecoration.DOUBLE } },
    })

    handleRibbonCommand(mock.ctx, 'superscript:on')
    expect(mock.setValue).toHaveBeenLastCalledWith({ s: { va: BaselineOffset.SUPERSCRIPT } })

    handleRibbonCommand(mock.ctx, 'subscript:on')
    expect(mock.setValue).toHaveBeenLastCalledWith({ s: { va: BaselineOffset.SUBSCRIPT } })

    handleRibbonCommand(mock.ctx, 'border:insideH:#112233:dashed')
    expect(mock.setBorder).toHaveBeenCalledWith(
      BorderType.HORIZONTAL,
      BorderStyleTypes.DASHED,
      '#112233',
    )

    handleRibbonCommand(mock.ctx, 'border:insideV:#112233:thin')
    expect(mock.setBorder).toHaveBeenCalledWith(
      BorderType.VERTICAL,
      BorderStyleTypes.THIN,
      '#112233',
    )

    handleRibbonCommand(mock.ctx, 'border:diagonalUp:#ff0000:medium')
    expect(mock.setValue).toHaveBeenLastCalledWith({
      s: { bd: { bl_tr: { s: BorderStyleTypes.MEDIUM, cl: { rgb: '#ff0000' } } } },
    })

    handleRibbonCommand(mock.ctx, 'border:diagonalDown:#00ff00:double')
    expect(mock.setValue).toHaveBeenLastCalledWith({
      s: { bd: { tl_br: { s: BorderStyleTypes.DOUBLE, cl: { rgb: '#00ff00' } } } },
    })

    handleRibbonCommand(mock.ctx, 'fill-pattern:darkGray:#336699')
    expect(mock.setBackground).toHaveBeenCalledWith('#336699')
    let edits = toSaveEdits(mock.journal)
    expect(edits[0]?.style?.fill).toEqual({ pattern: 'darkGray', fg: '#336699' })

    handleRibbonCommand(mock.ctx, 'fill-gradient:diagonalUp:#ffffff:#4fa16b')
    expect(mock.setBackground).toHaveBeenCalledWith('#FFFFFF')
    edits = toSaveEdits(mock.journal)
    expect(edits[0]?.style?.fill).toEqual({
      gradient: {
        type: 'linear',
        angle: 315,
        stops: [
          { position: 0, color: '#FFFFFF' },
          { position: 1, color: '#4FA16B' },
        ],
      },
    })
  })

  it('supports Flash Fill from right-side source columns (column A filled from column B)', () => {
    const mock = makeMockRibbonContext({
      startRow: 0,
      startCol: 0,
      rangeRows: 1,
      rangeCols: 1,
      gridData: [
        ['John', 'John Smith'],
        ['', 'Jane Doe'],
        ['', 'Alan Turing'],
      ],
    })

    handleRibbonCommand(mock.ctx, 'flash-fill')
    expect(mock.rangeWrites).toEqual([
      {
        row: 0,
        col: 0,
        values: [['John'], ['Jane'], ['Alan']],
      },
    ])
  })
})

describe('Wave 2B Sheets shell, app, and main wiring contracts', () => {
  const shellSrc = read('src/renderer/ExcelShell.tsx')
  const appSrc = read('src/renderer/App.tsx')
  const mainSrc = read('src/main/sheets-main.ts')

  it('wires MiniToolbar, KeyTips, PaneCycle, QatBar, CommandSearchBox, Peek, and Launchers in ExcelShell', () => {
    expect(shellSrc).toContain('<MiniToolbar')
    expect(shellSrc).toContain('useKeyTips(')
    expect(shellSrc).toContain('<KeyTipBadge')
    expect(shellSrc).toContain('usePaneCycle(')
    expect(shellSrc).toContain("useQatPrefs('genoffice-sheets-qat'")
    expect(shellSrc).toContain('<QatBar')
    expect(shellSrc).toContain('<CommandSearchBox')
    expect(shellSrc).toContain('collapse.onTabClick(tab, activeTab, setActiveTab)')
    expect(shellSrc).toContain('ribbon-group-launcher')
    expect(shellSrc).toContain("onLauncher={() => onOpenFormatCells('Font')}")
    expect(shellSrc).toContain("onLauncher={() => onOpenFormatCells('Alignment')}")
    expect(shellSrc).toContain("onLauncher={() => onOpenFormatCells('Number')}")
    expect(shellSrc).toContain('onLauncher={onOpenPageSetup}')
    expect(shellSrc).toContain('<CustomSortDialog')
    expect(shellSrc).toContain('onGoToSpecial={onGoToSpecial}')
  })

  it('wires border drag ops, paste popup shortcuts, Custom Sort, Go To Special, FindReplacePanel, and --all-sheets in App & main', () => {
    expect(appSrc).toContain('installBorderDragOps(runtime.univerAPI, runtime.univer)')
    expect(appSrc).toContain('installPastePopupShortcuts(runtime)')
    expect(appSrc).toContain('applyCustomSort(')
    expect(appSrc).toContain('evaluateGoToSpecial(')
    expect(appSrc).toContain('onSelectAllMatches=')
    expect(appSrc).toContain('onApplyFormatReplace={handleApplyFormatReplace}')
    expect(appSrc).toContain(
      'exportWorkbookPdf(pageLayoutContext(), { allSheets: true, outPath: target })',
    )
    expect(mainSrc).toContain("options?.allSheets ?? process.argv.includes('--all-sheets')")
    expect(mainSrc).toContain("allSheets ? { allSheets: '1' } : undefined")
  })
})
