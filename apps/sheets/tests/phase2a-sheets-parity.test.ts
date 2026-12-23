// @vitest-environment jsdom
import { CellValueType, Direction, RANGE_TYPE, type IRange } from '@univerjs/core'
import { ContextMenuGroup } from '@univerjs/ui'
import { describe, expect, it, vi } from 'vitest'

import {
  defaultUntitledWorkbookName,
  filterPdfLabel,
  formatCloseUnsavedMessage,
  menuNewWorkbookLabel,
  workbookDisplayNameFromPath,
} from '../src/main/close-guard'
import {
  formatCurrentDateForEditor,
  formatCurrentTimeForEditor,
} from '../src/renderer/autosum-copy-above'
import {
  SHEET_COPY_MENU_ID,
  SHEET_CUT_MENU_ID,
  cellContextMenuLayout,
  excelMainContextMenuOverrides,
} from '../src/renderer/cell-context-menu'
import { shouldInterceptClearSelection } from '../src/renderer/clear-selection-keyboard'
import { findAutoCompleteMatch } from '../src/renderer/excel-autocomplete'
import { formatDateTimeForFormulaBar } from '../src/renderer/excel-input-parity'
import { _internals as jumpInternals } from '../src/renderer/excel-jump-nav'
import {
  fillDateSeriesValues,
  fillOrdinalTexts,
  fillQuarterTexts,
  fillTimeValues,
  isPureTimeCell,
  isPureTimePattern,
  linearTrendValues,
  parseOrdinalText,
  parseQuarterText,
} from '../src/renderer/excel-parity/autofill-parity'
import { computeReverseSelectionTarget } from '../src/renderer/excel-shortcuts'
import { buildSheetsKeyTipItems } from '../src/renderer/ExcelShell'
import { expandPasteRangeContiguously } from '../src/renderer/filtered-copy'
import { resolveGlobalShortcut } from '../src/renderer/global-shortcuts'
import { EXCEL_MAX_COLS, EXCEL_MAX_ROWS, ensureWorksheetGridBounds } from '../src/renderer/grid-growth'
import { focusActiveNoteTextarea, resolveFlashFillRowBounds } from '../src/renderer/ribbon-actions'
import { extendRangeFromAnchor, nextSelectionExtensionMode } from '../src/renderer/selection-modes'
import { zh as appZh } from '../src/renderer/i18n/app/zh'
import { zh as dlgZh } from '../src/renderer/i18n/dialogs/zh'

describe('Phase 2A Sheets Parity Regressions', () => {
  describe('I-H4: Backspace single-cell edit vs multi-cell clear', () => {
    const gridTarget = {
      closest: (selector: string) =>
        selector.includes('[contenteditable="true"]') || selector.includes('#univer-container')
          ? {}
          : null,
    }
    const baseEvent = (key: 'Backspace' | 'Delete') => ({
      key,
      metaKey: false,
      ctrlKey: false,
      altKey: false,
      shiftKey: false,
      defaultPrevented: false,
      isComposing: false,
      target: gridTarget,
    })

    it('lets Backspace fall through on single cell so Univer opens empty edit mode', () => {
      expect(shouldInterceptClearSelection(baseEvent('Backspace'), false, false)).toBe(false)
      expect(shouldInterceptClearSelection(baseEvent('Delete'), false, false)).toBe(true)
    })

    it('intercepts Backspace and Delete on multi-cell selections', () => {
      expect(shouldInterceptClearSelection(baseEvent('Backspace'), false, true)).toBe(true)
      expect(shouldInterceptClearSelection(baseEvent('Delete'), false, true)).toBe(true)
    })
  })

  describe('I-M1: AutoComplete contiguous column prefix matching', () => {
    const col: Record<number, { v: string; t?: CellValueType; f?: string }> = {
      1: { v: 'Apple', t: CellValueType.STRING },
      2: { v: 'Banana', t: CellValueType.STRING },
      3: { v: 'Apricot', t: CellValueType.STRING },
      5: { v: 'Avocado', t: CellValueType.STRING },
    }
    const cellAt = (r: number, _c: number) => col[r] ?? null

    it('matches a unique prefix in the contiguous block (case-insensitive)', () => {
      expect(findAutoCompleteMatch('ban', 4, 0, cellAt, 100)).toEqual({
        fullText: 'Banana',
        suffix: 'ana',
      })
      expect(findAutoCompleteMatch('app', 4, 0, cellAt, 100)).toEqual({
        fullText: 'Apple',
        suffix: 'le',
      })
    })

    it('returns null when multiple candidates match the prefix (ambiguous)', () => {
      expect(findAutoCompleteMatch('ap', 4, 0, cellAt, 100)).toBeNull()
    })

    it('stops at blank row boundaries and skips formulas/numbers', () => {
      expect(findAutoCompleteMatch('av', 4, 0, cellAt, 100)).toEqual({
        fullText: 'Avocado',
        suffix: 'ocado',
      })
      expect(findAutoCompleteMatch('av', 0, 0, cellAt, 100)).toBeNull()
      expect(findAutoCompleteMatch('=ap', 4, 0, cellAt, 100)).toBeNull()
      expect(findAutoCompleteMatch('123', 4, 0, cellAt, 100)).toBeNull()
    })
  })

  describe('I-M2 & I-M3: Ready-state Shift+Enter and multi-cell reverse cycling', () => {
    const rangeB4C5: IRange = { startRow: 3, endRow: 4, startColumn: 1, endColumn: 2 }

    it('cycles B4 -> C5 -> C4 -> B5 -> B4 on Shift+Enter', () => {
      const step = (row: number, col: number) =>
        computeReverseSelectionTarget(
          [
            {
              range: rangeB4C5,
              primary: {
                startRow: row,
                endRow: row,
                startColumn: col,
                endColumn: col,
                actualRow: row,
                actualColumn: col,
              },
            },
          ],
          'enter',
        )
      expect(step(3, 1)).toEqual({ selectionIndex: 0, row: 4, column: 2 }) // B4 -> C5
      expect(step(4, 2)).toEqual({ selectionIndex: 0, row: 3, column: 2 }) // C5 -> C4
      expect(step(3, 2)).toEqual({ selectionIndex: 0, row: 4, column: 1 }) // C4 -> B5
      expect(step(4, 1)).toEqual({ selectionIndex: 0, row: 3, column: 1 }) // B5 -> B4
    })

    it('cycles B4 -> C5 -> B5 -> C4 -> B4 on Shift+Tab', () => {
      const step = (row: number, col: number) =>
        computeReverseSelectionTarget(
          [
            {
              range: rangeB4C5,
              primary: {
                startRow: row,
                endRow: row,
                startColumn: col,
                endColumn: col,
                actualRow: row,
                actualColumn: col,
              },
            },
          ],
          'tab',
        )
      expect(step(3, 1)).toEqual({ selectionIndex: 0, row: 4, column: 2 }) // B4 -> C5
      expect(step(4, 2)).toEqual({ selectionIndex: 0, row: 4, column: 1 }) // C5 -> B5
      expect(step(4, 1)).toEqual({ selectionIndex: 0, row: 3, column: 2 }) // B5 -> C4
      expect(step(3, 2)).toEqual({ selectionIndex: 0, row: 3, column: 1 }) // C4 -> B4
    })

    it('returns null for a single-cell selection so caller uses MoveSelectionCommand', () => {
      const single = computeReverseSelectionTarget(
        [
          {
            range: { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 },
            primary: { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 },
          },
        ],
        'enter',
      )
      expect(single).toBeNull()
    })
  })

  describe('I-M4 & I-M5: Logical Excel 1048576 x 16384 bounds in O(1)', () => {
    it('jumps to row 1048576 / col XFD on an empty sheet without iterating 1M rows', () => {
      const emptyMatrix = {
        getLength: () => 0,
        getDataRange: () => ({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }),
        forValue: () => emptyMatrix,
      }
      const fakeWorksheet = {
        getRowCount: () => 1000,
        getColumnCount: () => 26,
        getRowVisible: () => true,
        getColVisible: () => true,
        getCellMatrix: () => emptyMatrix,
        getMergeData: () => [],
        getMatrixWithMergedCells: () => emptyMatrix,
      } as never

      const start: IRange = {
        startRow: 1,
        endRow: 1,
        startColumn: 2,
        endColumn: 2,
        rangeType: RANGE_TYPE.NORMAL,
      }
      const t0 = Date.now()
      const down = jumpInternals.findNextGapRange(start, Direction.DOWN, fakeWorksheet)
      const right = jumpInternals.findNextGapRange(start, Direction.RIGHT, fakeWorksheet)
      const upBack = jumpInternals.findNextGapRange(down, Direction.UP, fakeWorksheet)
      const leftBack = jumpInternals.findNextGapRange(right, Direction.LEFT, fakeWorksheet)
      expect(Date.now() - t0).toBeLessThan(200)

      expect(down.startRow).toBe(EXCEL_MAX_ROWS - 1)
      expect(right.startColumn).toBe(EXCEL_MAX_COLS - 1)
      expect(upBack.startRow).toBe(0)
      expect(leftBack.startColumn).toBe(0)
    })

    it('grows grid bounds on demand via undo-free mutations', () => {
      const calls: Array<{ id: string; params: Record<string, unknown> }> = []
      const grew = ensureWorksheetGridBounds(
        {
          syncExecuteCommand: (id, params) => {
            calls.push({ id, params })
            return true
          },
        },
        null,
        'u1',
        's1',
        1000,
        26,
        EXCEL_MAX_ROWS,
        EXCEL_MAX_COLS,
      )
      expect(grew).toBe(true)
      expect(calls).toEqual([
        {
          id: 'sheet.mutation.set-worksheet-column-count',
          params: { unitId: 'u1', subUnitId: 's1', columnCount: EXCEL_MAX_COLS },
        },
        {
          id: 'sheet.mutation.set-worksheet-row-count',
          params: { unitId: 'u1', subUnitId: 's1', rowCount: EXCEL_MAX_ROWS },
        },
      ])
    })
  })

  describe('I-M7: Formula bar date/time display', () => {
    it('formats dates with locale short date and times with long time', () => {
      // 45356 = 2024-03-05
      expect(formatDateTimeForFormulaBar(45356, 'm"月"d"日"', 'yyyy/m/d')).toBe('2024/3/5')
      expect(formatDateTimeForFormulaBar(45356, 'm/d', 'yyyy/m/d')).toBe('2024/3/5')
      // 12:30 -> 12:30:00
      expect(formatDateTimeForFormulaBar(12.5 / 24, 'h:mm', 'yyyy/m/d')).toBe('12:30:00')
      // 1:02:03 PM -> 13:02:03
      expect(
        formatDateTimeForFormulaBar((13 * 3600 + 2 * 60 + 3) / 86400, 'h:mm:ss AM/PM', 'yyyy/m/d'),
      ).toBe('13:02:03')
      // 2024/3/5 14:30 -> 2024/3/5 14:30:00
      expect(formatDateTimeForFormulaBar(45356 + 14.5 / 24, 'yyyy/m/d h:mm', 'yyyy/m/d')).toBe(
        '2024/3/5 14:30:00',
      )
      // Elapsed duration 25:00 -> 25:00:00
      expect(formatDateTimeForFormulaBar(25 / 24, '[h]:mm:ss', 'yyyy/m/d')).toBe('25:00:00')
      // Plain number returns null
      expect(formatDateTimeForFormulaBar(42, '#,##0.00', 'yyyy/m/d')).toBeNull()
    })
  })

  describe('I-M10: Ctrl+; and Ctrl+Shift+; formatting and edit-mode gate', () => {
    it('formats date in short-date order and time without seconds', () => {
      const d = new Date(2026, 2, 5, 14, 7, 45)
      expect(formatCurrentDateForEditor(d, 'yyyy/m/d')).toBe('2026/3/5')
      expect(formatCurrentDateForEditor(d, 'm/d/yyyy')).toBe('3/5/2026')
      expect(formatCurrentTimeForEditor(d)).toBe('14:07')
    })

    it('allows Ctrl+; and Ctrl+Shift+; both in Ready state and while editing', () => {
      const makeGuards = (cellEditing: boolean) => ({
        isMac: false,
        modalOpen: false,
        cellEditing,
        gridTarget: true,
        formulaBarTarget: false,
      })
      const evDate = {
        code: 'Semicolon',
        ctrlKey: true,
        metaKey: false,
        altKey: false,
        shiftKey: false,
        defaultPrevented: false,
      }
      const evTime = { ...evDate, shiftKey: true }
      expect(resolveGlobalShortcut(evDate, makeGuards(false))).toEqual({
        kind: 'command',
        command: 'insert-now:date',
      })
      expect(resolveGlobalShortcut(evDate, makeGuards(true))).toEqual({
        kind: 'command',
        command: 'insert-now:date',
      })
      expect(resolveGlobalShortcut(evTime, makeGuards(true))).toEqual({
        kind: 'command',
        command: 'insert-now:time',
      })
    })
  })

  describe('I-M12 & I-M13: F8 Extend Selection and Shift+F8 Add to Selection', () => {
    it('toggles extend/add modes and exits on Escape', () => {
      const f8 = {
        code: 'F8',
        key: 'F8',
        ctrlKey: false,
        metaKey: false,
        altKey: false,
        shiftKey: false,
      }
      const shiftF8 = { ...f8, shiftKey: true }
      const esc = { ...f8, code: 'Escape', key: 'Escape' }

      expect(nextSelectionExtensionMode('none', f8)).toEqual({ next: 'extend', consumed: true })
      expect(nextSelectionExtensionMode('extend', f8)).toEqual({ next: 'none', consumed: true })
      expect(nextSelectionExtensionMode('none', shiftF8)).toEqual({ next: 'add', consumed: true })
      expect(nextSelectionExtensionMode('add', shiftF8)).toEqual({ next: 'none', consumed: true })
      expect(nextSelectionExtensionMode('extend', esc)).toEqual({ next: 'none', consumed: true })
      expect(nextSelectionExtensionMode('add', esc)).toEqual({ next: 'none', consumed: true })
      expect(nextSelectionExtensionMode('none', esc)).toEqual({ next: 'none', consumed: false })
    })

    it('computes union range from anchor on click in Extend mode', () => {
      const union = extendRangeFromAnchor(
        { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 },
        { startRow: 4, endRow: 4, startColumn: 3, endColumn: 3 },
      )
      expect(union).toMatchObject({ startRow: 1, endRow: 4, startColumn: 1, endColumn: 3 })
    })
  })

  describe('I-M14: Shift+F2 focuses note editor textarea', () => {
    it('focuses [data-u-comp="note-textarea"] and places caret at end', () => {
      const focus = vi.fn()
      const setSelectionRange = vi.fn()
      const fakeRoot = {
        querySelector: (selector: string) =>
          selector === '[data-u-comp="note-textarea"]'
            ? ({ value: 'hello', focus, setSelectionRange } as unknown as Element)
            : null,
      }
      const prevRaf = globalThis.requestAnimationFrame
      globalThis.requestAnimationFrame = ((cb: FrameRequestCallback) => {
        cb(0)
        return 1
      }) as typeof requestAnimationFrame
      try {
        focusActiveNoteTextarea(3, fakeRoot)
        expect(focus).toHaveBeenCalledTimes(1)
        expect(setSelectionRange).toHaveBeenCalledWith(5, 5)
      } finally {
        globalThis.requestAnimationFrame = prevRaf
      }
    })
  })

  describe('D-M4: Filtered copy-paste contiguous destination expansion', () => {
    it('expands single-cell paste destination E1 contiguously to E1:E6', () => {
      expect(expandPasteRangeContiguously({ rows: [0], cols: [4] }, 3, 6)).toEqual({
        rows: [0, 1, 2, 3, 4, 5],
        cols: [4, 5, 6],
      })
    })
  })

  describe('D-M6, D-M7, D-M18: AutoFill parity (time, dates, linear trend, quarters, ordinals)', () => {
    it('D-M6: pure time increments by +1 hour', () => {
      expect(isPureTimePattern('h:mm')).toBe(true)
      expect(isPureTimePattern('yyyy/m/d')).toBe(false)
      expect(isPureTimeCell({ v: 9 / 24, t: CellValueType.NUMBER }, 'h:mm')).toBe(true)
      expect(isPureTimeCell({ v: 45356, t: CellValueType.NUMBER }, 'yyyy/m/d')).toBe(false)
      const filled = fillTimeValues([9 / 24], 3)
      expect(filled.map((v) => Math.round(v * 24))).toEqual([10, 11, 12])
    })

    it('D-M7: month-end and same-day dates step by calendar months', () => {
      // 2024-01-31 = 45322, 2024-02-29 = 45351 -> 2024-03-31 (45382), 2024-04-30 (45412)
      const filled = fillDateSeriesValues([45322, 45351], 2)
      expect(filled).toEqual([45382, 45412])
    })

    it('D-M7: multi-value numeric defaults to linear trend (1, 2, 4 -> 5.3333..., 6.8333...)', () => {
      const filled = fillDateSeriesValues([10, 20], 2)
      expect(filled).toEqual([30, 40])
      const trend = linearTrendValues([1, 2, 4], 2)
      expect(trend[0]).toBeCloseTo(16 / 3, 6)
      expect(trend[1]).toBeCloseTo(41 / 6, 6)
    })

    it('D-M18: Quarters cycle Q1..Q4 and CJK quarters cycle 1..4', () => {
      const q1 = parseQuarterText('Q1')!
      expect(fillQuarterTexts([q1], 5)).toEqual(['Q2', 'Q3', 'Q4', 'Q1', 'Q2'])

      const zh1 = parseQuarterText('第1季度')!
      expect(fillQuarterTexts([zh1], 4)).toEqual(['第2季度', '第3季度', '第4季度', '第1季度'])

      const zhWord = parseQuarterText('第一季')!
      expect(fillQuarterTexts([zhWord], 4)).toEqual(['第二季', '第三季', '第四季', '第一季'])
    })

    it('D-M18: English ordinals increment properly (1st -> 2nd, 3rd, 4th)', () => {
      const o1 = parseOrdinalText('1st')!
      expect(fillOrdinalTexts([o1], 4)).toEqual(['2nd', '3rd', '4th', '5th'])
      const o10 = parseOrdinalText('10th')!
      expect(fillOrdinalTexts([o10], 4)).toEqual(['11th', '12th', '13th', '14th'])
    })
  })

  describe('D-M12: Flash Fill scans upward and downward across contiguous region', () => {
    it('finds example above active cell when cursor is on I2 below example in I1', () => {
      // Column H (index 7) populated on rows 0..5, cursor at I2 (row 1, col 8)
      const bounds = resolveFlashFillRowBounds(1, 8, 100, 26, (r, col) => col === 7 && r >= 0 && r <= 5)
      expect(bounds).toEqual({ startRow: 0, endRow: 5 })
    })
  })

  describe('C-H2, C-M6, C-M7, C-M8: Multi-level Sheets KeyTips & Alt N T', () => {
    it('registers level-2 scopes for Borders, Format, Orientation, Freeze, and Alt N T -> Create Table', () => {
      const commands: string[] = []
      const items = buildSheetsKeyTipItems({
        isMac: false,
        canSave: true,
        canUndo: true,
        canRedo: true,
        onOpenFileMenu: () => {},
        onSave: () => {},
        onUndo: () => {},
        onRedo: () => {},
        onSelectTab: () => {},
        onCommand: (cmd) => commands.push(cmd),
        onOpenPageSetup: () => {},
        onFocusFontFamily: () => {},
        onFocusFontSize: () => {},
        onOpenFillColor: () => {},
        onOpenFontColor: () => {},
      })

      const find = (scope: string, tip: string) =>
        items.find((i) => i.scope === scope && i.tip.toUpperCase() === tip.toUpperCase())

      // Level-2 dropdown targetScopes (C-H2)
      expect(find('Home', 'B')?.targetScope).toBe('Home:Borders')
      expect(find('Home', 'O')?.targetScope).toBe('Home:Format')
      expect(find('Page Layout', 'O')?.targetScope).toBe('PageLayout:Orientation')
      expect(find('View', 'F')?.targetScope).toBe('View:Freeze')

      // Execute level-2 sequences: Alt H B A, Alt P O L, Alt W F F, Alt H O I
      find('Home:Borders', 'A')?.onSelect?.()
      find('PageLayout:Orientation', 'L')?.onSelect?.()
      find('View:Freeze', 'F')?.onSelect?.()
      find('Home:Format', 'I')?.onSelect?.()
      // C-M8: Alt N T opens Create Table dialog
      find('Insert', 'T')?.onSelect?.()
      // C-M7: Alt M B calculates now
      find('Formulas', 'B')?.onSelect?.()
      expect(commands).toEqual([
        'border:all:#000000',
        'page-layout:orientation:landscape',
        'freeze-here',
        'autofit-col-width',
        'table-create-open',
        'calculate-now',
      ])

      // Verify zero prefix collisions within any scope
      const byScope = new Map<string, string[]>()
      for (const item of items) {
        const list = byScope.get(item.scope) ?? []
        list.push(item.tip.toUpperCase())
        byScope.set(item.scope, list)
      }
      for (const [scope, tips] of byScope) {
        for (let i = 0; i < tips.length; i += 1) {
          for (let j = 0; j < tips.length; j += 1) {
            if (i === j) continue
            expect(
              tips[j]!.startsWith(tips[i]!),
              `Prefix collision in scope ${scope}: ${tips[i]} vs ${tips[j]}`,
            ).toBe(false)
          }
        }
      }
    })
  })

  describe('C-M1, C-M3, C-M11, C-H5: F12 suite, Ctrl+N, named close prompt, PDF filter label', () => {
    it('resolves F12, Shift+F12, Ctrl+F12, Ctrl+Shift+F12, and Ctrl+N', () => {
      const guards = {
        isMac: false,
        modalOpen: false,
        cellEditing: false,
        gridTarget: true,
        formulaBarTarget: false,
      }
      const ev = (code: string, mods: Partial<{ ctrlKey: boolean; shiftKey: boolean }> = {}) => ({
        code,
        ctrlKey: false,
        metaKey: false,
        altKey: false,
        shiftKey: false,
        defaultPrevented: false,
        ...mods,
      })
      expect(resolveGlobalShortcut(ev('F12'), guards)).toEqual({
        kind: 'command',
        command: 'file-save-as',
      })
      expect(resolveGlobalShortcut(ev('F12', { shiftKey: true }), guards)).toEqual({
        kind: 'command',
        command: 'file-save',
      })
      expect(resolveGlobalShortcut(ev('F12', { ctrlKey: true }), guards)).toEqual({
        kind: 'command',
        command: 'file-open',
      })
      expect(resolveGlobalShortcut(ev('F12', { ctrlKey: true, shiftKey: true }), guards)).toEqual({
        kind: 'command',
        command: 'file-print',
      })
      expect(resolveGlobalShortcut(ev('KeyN', { ctrlKey: true }), guards)).toEqual({
        kind: 'command',
        command: 'file-new',
      })
    })

    it('formats unsaved close prompt with workbook filename (C-M11)', () => {
      expect(formatCloseUnsavedMessage('zh', '预算表')).toBe('是否保存对“预算表”的更改？')
      expect(formatCloseUnsavedMessage('en', 'Budget')).toBe(
        'Do you want to save changes to “Budget”?',
      )
      expect(workbookDisplayNameFromPath('C:\\work\\预算表.xlsx', 'zh')).toBe('预算表')
      expect(defaultUntitledWorkbookName('zh', 1)).toBe('工作簿1')
      expect(defaultUntitledWorkbookName('en', 2)).toBe('Book2')
      expect(menuNewWorkbookLabel('zh')).toBe('新建工作簿')
      expect(filterPdfLabel('zh')).toBe('PDF 文档')
    })
  })

  describe('C-M13: Cell context menu order and comment visibility', () => {
    it('places Cut before Copy, moves LAYOUT above DATA and OTHERS, and guards comment actions', () => {
      const overrides = excelMainContextMenuOverrides()
      const quick = overrides[ContextMenuGroup.QUICK] as Record<string, { order?: number }>
      expect(quick[SHEET_CUT_MENU_ID]?.order).toBeLessThan(quick[SHEET_COPY_MENU_ID]?.order ?? 99)
      const orderOf = (group: ContextMenuGroup) =>
        (overrides[group] as { order?: number }).order ?? 99
      expect(orderOf(ContextMenuGroup.LAYOUT)).toBeLessThan(orderOf(ContextMenuGroup.DATA))
      expect(orderOf(ContextMenuGroup.DATA)).toBeLessThan(orderOf(ContextMenuGroup.OTHERS))

      const layout = cellContextMenuLayout()
      for (const id of [
        'mifolio.ctx.reply-comment',
        'mifolio.ctx.delete-comment',
        'mifolio.ctx.resolve-comment',
      ]) {
        expect(layout.find((n) => n.id === id)?.requiresThread).toBe(true)
      }
      expect(layout.find((n) => n.id === 'mifolio.ctx.new-comment')?.requiresThread).toBeUndefined()
    })
  })

  describe('C-M16: Localized zh strings for previously hardcoded English labels', () => {
    it('provides Chinese translations for File menu, Formula audit, Search box, QAT, and Print dialog', () => {
      expect(appZh.appNewFromTemplate).toContain('模板')
      expect(appZh.appSaveAsTemplate).toContain('模板')
      expect(appZh.appEvaluateFormula).toContain('公式')
      expect(appZh.appSearchCommandsPlaceholder).not.toMatch(/[A-Za-z]/)
      expect(appZh.appQatCustomize).not.toMatch(/[A-Za-z]/)
      expect(dlgZh.dlgPrintPageOrder).toBe('页面顺序')
      expect(dlgZh.dlgPrintCenterH).toBe('水平居中')
      expect(dlgZh.dlgPrintBlackAndWhite).toBe('单色打印')
      expect(dlgZh.dlgPrintDraftQuality).toBe('草稿质量')
    })
  })
})
