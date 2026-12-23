/**
 * Excel-standard shortcuts Univer doesn't ship.
 *
 * Univer's KeyCode enum stops at SPACE/arrows — Home, End, PageUp and
 * PageDown don't even have names, so nothing upstream can bind them. The
 * shortcut dispatcher matches on the raw browser keyCode, so registering
 * with the numeric codes works. Everything here reuses the
 * whenSheetEditorFocused precondition: with the cell editor or formula bar
 * active these keys keep their text-editing meaning.
 *
 * - Ctrl/Cmd+PgDn / PgUp: next / previous visible worksheet tab
 *   (mac also Option+←/→, Excel-for-mac parity)
 * - Ctrl/Cmd+Home: first unfrozen cell (A1 without frozen panes)
 * - Ctrl/Cmd+End: last used cell (content or formatting, like Excel)
 * - Home: start of the current row (first unfrozen column)
 * - Ctrl+Space / Shift+Space: select the whole column / row of the
 *   active cell (mac: ⌃Space — ⌘Space belongs to Spotlight)
 * - Ctrl+Shift+= / Ctrl+Numpad+ and Ctrl+- / Ctrl+Numpad-: insert / delete
 *   cells (whole rows/columns act directly, otherwise the dialog opens)
 * - Shift+Home / Ctrl+Shift+Home / Ctrl+Shift+End: extend the selection from
 *   the active cell to the row start / sheet origin / last used cell
 * - Ctrl+Shift+8 (*): select the current region around the selection
 * - Ctrl+2 / 3 / 4: bold / italic / underline (Excel's digit aliases)
 * - Ctrl+Shift+Enter: commit the formula into every selected cell (legacy
 *   array entry; results spill dynamically, so this is the Ctrl+Enter fill)
 * - mac editing keys Excel-for-Mac accepts next to Univer's own: ⌘Enter
 *   fills the selection like ⌃Enter, ⌃⌥Enter / ⌘⌥Enter break the line like
 *   ⌥Enter, ⌘T cycles the reference like F4
 */
import {
  CommandType,
  Direction,
  EDITOR_ACTIVATED,
  FOCUSING_EDITOR_INPUT_FORMULA,
  FOCUSING_EDITOR_STANDALONE,
  FOCUSING_SHEET,
  FOCUSING_UNIVER_EDITOR,
  ICommandService,
  IUniverInstanceService,
  RANGE_TYPE,
  Rectangle,
  UniverInstanceType,
} from '@univerjs/core'
import type { IAccessor, ICommand, IRange, Workbook, Worksheet } from '@univerjs/core'
import { IShortcutService, KeyCode, MetaKeys, PasteCommand } from '@univerjs/ui'
import type { IShortcutItem } from '@univerjs/ui'
import {
  ScrollToCellOperation,
  SelectionMoveType,
  SetColHiddenCommand,
  SetRowHiddenCommand,
  SetSelectionsOperation,
  SetSpecificColsVisibleCommand,
  SetSpecificRowsVisibleCommand,
  SetWorksheetActivateCommand,
  SheetsSelectionsService,
  alignToMergedCellsBorders,
  getCellAtRowCol,
  getSheetCommandTarget,
} from '@univerjs/sheets'
import {
  EditingRenderController,
  IEditorBridgeService,
  IMarkSelectionService,
  ISheetClipboardService,
  MoveSelectionCommand,
  MoveSelectionEnterAndTabCommand,
  SetCellEditVisibleOperation,
  SetRangeBoldCommand,
  SetRangeItalicCommand,
  SetRangeUnderlineCommand,
  whenSheetEditorActivated,
  whenSheetEditorFocused,
} from '@univerjs/sheets-ui'
import { BreakLineCommand } from '@univerjs/docs-ui'
import { ReferenceAbsoluteOperation } from '@univerjs/sheets-formula-ui'
import { DeviceInputEventType, IRenderManagerService } from '@univerjs/engine-render'
import type { IContextService } from '@univerjs/core'
import type { UniverRuntime } from './univer-state'
import { requestCellsAction } from './insert-delete-cells'
import type { CellsMode } from './insert-delete-cells'
import {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  ensureWorksheetGridBounds,
} from './grid-growth'
import { excelCellHasValue } from './excel-jump-nav'
import { SHELL_COMMAND_ID } from './cell-context-menu'

// browser keycodes Univer's KeyCode enum doesn't name
const KEY_PAGE_UP = 33
const KEY_PAGE_DOWN = 34
const KEY_END = 35
const KEY_HOME = 36
const KEY_NUMPAD_ADD = 107
const KEY_NUMPAD_SUBTRACT = 109

const ACTIVATE_ADJACENT_SHEET_ID = 'mifolio.command.activate-adjacent-sheet'
const SELECT_SHEET_HOME_ID = 'mifolio.command.select-sheet-home'
const SELECT_SHEET_END_ID = 'mifolio.command.select-sheet-end'
const SELECT_ROW_HOME_ID = 'mifolio.command.select-row-home'
const SELECT_WHOLE_COLUMN_ID = 'mifolio.command.select-whole-column'
const SELECT_WHOLE_ROW_ID = 'mifolio.command.select-whole-row'
const HIDE_SELECTED_ROWS_ID = 'mifolio.command.hide-selected-rows'
const UNHIDE_SELECTED_ROWS_ID = 'mifolio.command.unhide-selected-rows'
const HIDE_SELECTED_COLS_ID = 'mifolio.command.hide-selected-cols'
const UNHIDE_SELECTED_COLS_ID = 'mifolio.command.unhide-selected-cols'
const INSERT_CELLS_ID = 'mifolio.command.insert-cells'
const DELETE_CELLS_ID = 'mifolio.command.delete-cells'
const EXPAND_ROW_HOME_ID = 'mifolio.command.expand-row-home'
const EXPAND_SHEET_HOME_ID = 'mifolio.command.expand-sheet-home'
const EXPAND_SHEET_END_ID = 'mifolio.command.expand-sheet-end'
const SELECT_CURRENT_REGION_ID = 'mifolio.command.select-current-region'
const EXCEL_SELECT_ALL_ID = 'mifolio.command.excel-select-all'
const ENTER_PASTE_OR_MOVE_ID = 'mifolio.command.enter-paste-or-move'
const READY_REVERSE_MOVE_ID = 'mifolio.command.ready-reverse-move'
const COMMIT_EDIT_REVERSE_ID = 'mifolio.command.commit-edit-reverse'
const AUTOSUM_SHORTCUT_ID = 'mifolio.command.autosum-shortcut'

export const SHIFT_ENTER_KEYCODE = KeyCode.ENTER | MetaKeys.SHIFT
export const SHIFT_TAB_KEYCODE = KeyCode.TAB | MetaKeys.SHIFT

interface ClipboardMarkInternals {
  _copyMarkId?: string | null
  removeMarkSelection?: () => void
}

/** True while an active Copy/Cut marching-ants border is drawn on the grid. */
export function hasActiveClipboardMarchingAnts(accessor: IAccessor): boolean {
  const clipboard = accessor.get(ISheetClipboardService) as unknown as ClipboardMarkInternals | null
  const marks = accessor.get(IMarkSelectionService)
  const copyMarkId = clipboard?._copyMarkId
  return Boolean(copyMarkId && marks?.getShapeMap().has(copyMarkId))
}

/** Removes any active Copy/Cut marching-ants border from the grid. */
export function clearClipboardMarchingAnts(accessor: IAccessor): void {
  const clipboard = accessor.get(ISheetClipboardService) as unknown as ClipboardMarkInternals | null
  const marks = accessor.get(IMarkSelectionService)
  const copyMarkId = clipboard?._copyMarkId
  clipboard?.removeMarkSelection?.()
  if (copyMarkId && marks?.getShapeMap().has(copyMarkId)) {
    marks.removeShape(copyMarkId)
  }
}

/** Maps a reverse-commit keycode (Shift+Enter / Shift+Tab) to its selection move. */
export function reverseMoveForEditCommitKeycode(
  keycode: number | undefined,
): { direction: Direction; keycode: KeyCode } | null {
  if (keycode === SHIFT_ENTER_KEYCODE) {
    return { direction: Direction.UP, keycode: KeyCode.ENTER }
  }
  if (keycode === SHIFT_TAB_KEYCODE) {
    return { direction: Direction.LEFT, keycode: KeyCode.TAB }
  }
  return null
}

interface EditingMoveSelectionController {
  _moveSelection: (keycode: number | undefined, currentUnitId: string, worksheetId: string) => void
  _univerInstanceService: IUniverInstanceService
  _commandService: ICommandService
  _workbookSelections?: {
    getCurrentSelections: () => Array<{
      range: IRange
      primary?: IRange | null
    }>
  }
}

const patchedReverseCommitControllers = new WeakSet<object>()

/**
 * Pure Excel reverse selection cycling for Shift+Enter (column-major reverse)
 * and Shift+Tab (row-major reverse) across one or more selected ranges
 * (I-M2, I-M3). Handles wrap-around from the top-left cell of selection 0 to
 * the bottom-right cell of the last selection without Univer 0.25.1's
 * `selections[-1]` bug.
 */
export function computeReverseSelectionTarget(
  selections: ReadonlyArray<{
    readonly range: IRange
    readonly primary?:
      | {
          readonly startRow: number
          readonly endRow: number
          readonly startColumn: number
          readonly endColumn: number
          readonly actualRow?: number | undefined
          readonly actualColumn?: number | undefined
        }
      | null
      | undefined
      | void
  }>,
  axis: 'enter' | 'tab',
  isRowVisible: (row: number) => boolean = () => true,
  isColVisible: (col: number) => boolean = () => true,
): { readonly selectionIndex: number; readonly row: number; readonly column: number } | null {
  if (selections.length === 0) return null
  const currentIndex = selections.findIndex((s) => Boolean(s.primary))
  if (currentIndex < 0) return null
  const current = selections[currentIndex]!
  const primary = current.primary!
  const { range } = current
  const isSingleCellSelection =
    selections.length === 1 &&
    range.startRow === primary.startRow &&
    range.endRow === primary.endRow &&
    range.startColumn === primary.startColumn &&
    range.endColumn === primary.endColumn
  if (isSingleCellSelection) return null

  const curRow = primary.actualRow ?? primary.startRow
  const curCol = primary.actualColumn ?? primary.startColumn

  const prevVisibleRow = (fromRow: number, minRow: number): number | null => {
    for (let r = fromRow; r >= minRow; r -= 1) if (isRowVisible(r)) return r
    return null
  }
  const prevVisibleCol = (fromCol: number, minCol: number): number | null => {
    for (let c = fromCol; c >= minCol; c -= 1) if (isColVisible(c)) return c
    return null
  }

  if (axis === 'enter') {
    // Shift+Enter: move up within current column; at top of column, wrap to
    // bottom of previous column; at top-left, wrap to bottom-right of previous selection.
    const upRow = prevVisibleRow(curRow - 1, range.startRow)
    if (upRow !== null) return { selectionIndex: currentIndex, row: upRow, column: curCol }
    const leftCol = prevVisibleCol(curCol - 1, range.startColumn)
    if (leftCol !== null) {
      const bottomRow = prevVisibleRow(range.endRow, range.startRow) ?? range.endRow
      return { selectionIndex: currentIndex, row: bottomRow, column: leftCol }
    }
  } else {
    // Shift+Tab: move left within current row; at left of row, wrap to right
    // of previous row; at top-left, wrap to bottom-right of previous selection.
    const leftCol = prevVisibleCol(curCol - 1, range.startColumn)
    if (leftCol !== null) return { selectionIndex: currentIndex, row: curRow, column: leftCol }
    const upRow = prevVisibleRow(curRow - 1, range.startRow)
    if (upRow !== null) {
      const rightCol = prevVisibleCol(range.endColumn, range.startColumn) ?? range.endColumn
      return { selectionIndex: currentIndex, row: upRow, column: rightCol }
    }
  }

  // Wrap to bottom-right of previous selection (modulo selections.length).
  const prevIdx = (currentIndex - 1 + selections.length) % selections.length
  const targetRange = selections[prevIdx]!.range
  const wrapRow = prevVisibleRow(targetRange.endRow, targetRange.startRow) ?? targetRange.endRow
  const wrapCol =
    prevVisibleCol(targetRange.endColumn, targetRange.startColumn) ?? targetRange.endColumn
  return { selectionIndex: prevIdx, row: wrapRow, column: wrapCol }
}

function executeReverseSelectionMove(
  accessor: IAccessor,
  axis: 'enter' | 'tab',
): boolean | Promise<boolean> {
  const commandService = accessor.get(ICommandService)
  const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
  if (!target) return false
  const { workbook, worksheet } = target
  const selectionsService = accessor.get(SheetsSelectionsService)
  const selections = selectionsService.getCurrentSelections()
  if (!selections.length) return false

  const next = computeReverseSelectionTarget(
    selections,
    axis,
    (r) => worksheet.getRowVisible(r),
    (c) => worksheet.getColVisible(c),
  )
  if (!next) {
    // Single-cell selection: move UP (Shift+Enter) or LEFT (Shift+Tab) safely.
    return commandService.executeCommand(MoveSelectionCommand.id, {
      direction: axis === 'enter' ? Direction.UP : Direction.LEFT,
    })
  }
  const cell = getCellAtRowCol(next.row, next.column, worksheet)
  const updatedSelections = selections.map((sel, idx) => ({
    range: Rectangle.clone(sel.range),
    style: sel.style,
    primary:
      idx === next.selectionIndex
        ? {
            startRow: cell.startRow,
            startColumn: cell.startColumn,
            endRow: cell.endRow,
            endColumn: cell.endColumn,
            actualRow: next.row,
            actualColumn: next.column,
            isMerged: cell.isMerged,
            isMergedMainCell: cell.startRow === next.row && cell.startColumn === next.column,
          }
        : null,
  }))
  return commandService.executeCommand(SetSelectionsOperation.id, {
    unitId: workbook.getUnitId(),
    subUnitId: worksheet.getSheetId(),
    selections: updatedSelections,
    type: SelectionMoveType.MOVE_END,
    reveal: true,
  })
}

function reverseMultiCellMode(
  controller: EditingMoveSelectionController,
): 'single' | 'mid-range' | 'wrap-top-left' {
  const selections = controller._workbookSelections?.getCurrentSelections()
  if (!selections?.length) return 'single'
  const idx = selections.findIndex((s) => Boolean(s.primary))
  if (idx < 0) return 'single'
  const sel = selections[idx]
  if (!sel?.primary) return 'single'
  if (selections.length === 1 && Rectangle.equals(sel.range, sel.primary)) return 'single'
  const atTopLeft =
    sel.primary.startRow === sel.range.startRow && sel.primary.startColumn === sel.range.startColumn
  return atTopLeft && idx === 0 ? 'wrap-top-left' : 'mid-range'
}

function patchReverseCommitMove(controller: EditingMoveSelectionController): void {
  if (patchedReverseCommitControllers.has(controller)) return
  patchedReverseCommitControllers.add(controller)
  const origMoveSelection = controller._moveSelection.bind(controller)
  controller._moveSelection = (keycode, currentUnitId, worksheetId) => {
    const rev = reverseMoveForEditCommitKeycode(keycode)
    if (!rev) {
      origMoveSelection(keycode, currentUnitId, worksheetId)
      return
    }
    const currentUnit = controller._univerInstanceService.getCurrentUnitOfType<Workbook>(
      UniverInstanceType.UNIVER_SHEET,
    )
    if (currentUnitId && currentUnit?.getUnitId() !== currentUnitId) {
      controller._univerInstanceService.setCurrentUnitForType(currentUnitId)
    }
    const mode = reverseMultiCellMode(controller)
    if (mode === 'mid-range') {
      void controller._commandService.executeCommand(MoveSelectionEnterAndTabCommand.id, {
        keycode: rev.keycode,
        direction: rev.direction,
      })
      return
    }
    if (mode === 'wrap-top-left') {
      const axis: 'enter' | 'tab' = rev.keycode === KeyCode.ENTER ? 'enter' : 'tab'
      void controller._commandService.executeCommand(READY_REVERSE_MOVE_ID, { axis })
      return
    }
    // Single-cell reverse commit: move directly with MoveSelectionCommand to
    // avoid Univer 0.25.1's `selections[-1]` bug.
    void controller._commandService.executeCommand(MoveSelectionCommand.id, {
      direction: rev.direction,
    })
  }
}

function ensureReverseCommitMovePatched(accessor: IAccessor, unitId?: string): void {
  let editingController: EditingMoveSelectionController | null = null
  try {
    // EditingRenderController is registered as a per-workbook render module on
    // the UNIVER_SHEET render unit, so look it up via IRenderManagerService.
    const renderManager = accessor.get(IRenderManagerService)
    const targetUnitId =
      unitId ??
      accessor
        .get(IUniverInstanceService)
        .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
        ?.getUnitId()
    if (targetUnitId) {
      editingController =
        (renderManager
          ?.getRenderById(targetUnitId)
          ?.with(EditingRenderController) as unknown as EditingMoveSelectionController) ?? null
    }
  } catch {
    editingController = null
  }
  if (!editingController) {
    try {
      // Fallback for unit-test harnesses that bind EditingRenderController in the root injector
      editingController =
        (accessor.get(EditingRenderController) as unknown as EditingMoveSelectionController) ?? null
    } catch {
      editingController = null
    }
  }
  if (editingController && typeof editingController._moveSelection === 'function') {
    patchReverseCommitMove(editingController)
  }
}

/** first visible line at or after `from` (hidden rows/columns are not landing spots) */
function firstVisible(worksheet: Worksheet, axis: 'row' | 'column', from: number): number {
  const count = axis === 'row' ? worksheet.getRowCount() : worksheet.getColumnCount()
  for (let index = from; index < count; index += 1) {
    const visible = axis === 'row' ? worksheet.getRowVisible(index) : worksheet.getColVisible(index)
    if (visible) return index
  }
  return from
}

/** first visible cell outside the frozen panes (Excel's Ctrl+Home target) */
function unfrozenOrigin(worksheet: Worksheet): { row: number; column: number } {
  const freeze = worksheet.getConfig().freeze
  const row = freeze && freeze.ySplit > 0 && freeze.startRow > 0 ? freeze.startRow : 0
  const column = freeze && freeze.xSplit > 0 && freeze.startColumn > 0 ? freeze.startColumn : 0
  return {
    row: firstVisible(worksheet, 'row', row),
    column: firstVisible(worksheet, 'column', column),
  }
}

/**
 * Excel's current region: grow the selection's bounding box until the rows
 * and columns bordering it are all empty.
 */
export function currentRegion(
  seed: IRange,
  hasValue: (row: number, column: number) => boolean,
  rowCount: number,
  columnCount: number,
): IRange {
  let { startRow, endRow, startColumn, endColumn } = seed
  const rowHasValue = (row: number): boolean => {
    for (let c = startColumn; c <= endColumn; c += 1) if (hasValue(row, c)) return true
    return false
  }
  const columnHasValue = (column: number): boolean => {
    for (let r = startRow; r <= endRow; r += 1) if (hasValue(r, column)) return true
    return false
  }
  for (let grew = true; grew;) {
    grew = false
    if (startRow > 0 && rowHasValue(startRow - 1)) {
      startRow -= 1
      grew = true
    }
    if (endRow < rowCount - 1 && rowHasValue(endRow + 1)) {
      endRow += 1
      grew = true
    }
    if (startColumn > 0 && columnHasValue(startColumn - 1)) {
      startColumn -= 1
      grew = true
    }
    if (endColumn < columnCount - 1 && columnHasValue(endColumn + 1)) {
      endColumn += 1
      grew = true
    }
  }
  return { startRow, endRow, startColumn, endColumn }
}

/**
 * Shift+navigation keeps the active cell as the anchor and moves the opposite
 * corner; `null` on an axis leaves that corner coordinate where it is.
 */
export function extendedRange(
  range: IRange,
  anchor: { row: number; column: number },
  corner: { row: number | null; column: number | null },
): IRange {
  // an untouched axis keeps its span; the anchor can sit inside it after a
  // current-region selection
  const span = (lo: number, hi: number, at: number, to: number | null): [number, number] =>
    to === null ? [lo, hi] : [Math.min(at, to), Math.max(at, to)]
  const [startRow, endRow] = span(range.startRow, range.endRow, anchor.row, corner.row)
  const [startColumn, endColumn] = span(
    range.startColumn,
    range.endColumn,
    anchor.column,
    corner.column,
  )
  return { startRow, endRow, startColumn, endColumn }
}

/**
 * The cell to reveal after an extension: the far end of each axis the key
 * moved; an untouched axis stays on the anchor so Shift+Home does not scroll
 * vertically.
 */
export function farCorner(
  range: IRange,
  anchor: { row: number; column: number },
  corner: { row: number | null; column: number | null },
): { row: number; column: number } {
  const far = (lo: number, hi: number, at: number, to: number | null): number =>
    to === null ? at : hi - at >= at - lo ? hi : lo
  return {
    row: far(range.startRow, range.endRow, anchor.row, corner.row),
    column: far(range.startColumn, range.endColumn, anchor.column, corner.column),
  }
}

function selectCell(accessor: IAccessor, row: number, column: number): Promise<boolean> {
  const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
  if (!target) return Promise.resolve(false)
  const { workbook, worksheet } = target
  const destRange = getCellAtRowCol(row, column, worksheet)
  return accessor.get(ICommandService).executeCommand(SetSelectionsOperation.id, {
    unitId: workbook.getUnitId(),
    subUnitId: worksheet.getSheetId(),
    selections: [
      {
        range: Rectangle.clone(destRange),
        primary: {
          startRow: destRange.startRow,
          startColumn: destRange.startColumn,
          endRow: destRange.endRow,
          endColumn: destRange.endColumn,
          actualRow: row,
          actualColumn: column,
          isMerged: destRange.isMerged,
          isMergedMainCell: destRange.startRow === row && destRange.startColumn === column,
        },
      },
    ],
    type: SelectionMoveType.MOVE_END,
    reveal: true,
  })
}

/**
 * `usedEndOf` supplies the file's last used cell for a sheet id (sidecar
 * dimensions) — on streamed workbooks Univer's cell matrix only holds the
 * loaded window, so Ctrl+End takes whichever reaches further per axis.
 */
export function registerExcelShortcuts(
  runtime: UniverRuntime,
  usedEndOf?: (subUnitId: string) => { row: number; column: number } | null,
  openCellsDialog: (mode: CellsMode) => void = () => {},
): void {
  const injector = runtime.univer.__getInjector()
  const commandService = injector.get(ICommandService)
  const shortcutService = injector.get(IShortcutService)

  const usedEnd = (worksheet: Worksheet): { row: number; column: number } => {
    const matrix = worksheet.getCellMatrix()
    const loaded = matrix.getLength() === 0 ? null : matrix.getDataRange()
    const fileEnd = usedEndOf?.(worksheet.getSheetId()) ?? null
    return {
      row: Math.max(loaded?.endRow ?? 0, fileEnd?.row ?? 0, 0),
      column: Math.max(loaded?.endColumn ?? 0, fileEnd?.column ?? 0, 0),
    }
  }

  const activateAdjacentSheet: ICommand<{ step: number }> = {
    id: ACTIVATE_ADJACENT_SHEET_ID,
    type: CommandType.COMMAND,
    handler: (accessor, params) => {
      if (!params) return false
      const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
      if (!target) return false
      const { workbook } = target
      const visible = workbook.getSheets().filter((sheet) => sheet.getConfig().hidden !== 1)
      const activeId = workbook.getActiveSheet()?.getSheetId()
      const index = visible.findIndex((sheet) => sheet.getSheetId() === activeId)
      if (index < 0) return false
      const next = visible[index + params.step]
      if (!next) return false // Excel doesn't wrap at either end
      // SetWorksheetActivateCommand's handler is async — syncExecuteCommand
      // throws on promise-returning handlers. Await it instead; real key
      // repeats flush microtasks between events, so the next press reads the
      // fresh active sheet.
      return accessor.get(ICommandService).executeCommand(SetWorksheetActivateCommand.id, {
        unitId: workbook.getUnitId(),
        subUnitId: next.getSheetId(),
      })
    },
  }

  const selectSheetHome: ICommand = {
    id: SELECT_SHEET_HOME_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => {
      const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
      if (!target) return false
      const origin = unfrozenOrigin(target.worksheet)
      return selectCell(accessor, origin.row, origin.column)
    },
  }

  const selectSheetEnd: ICommand = {
    id: SELECT_SHEET_END_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => {
      const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
      if (!target) return false
      const end = usedEnd(target.worksheet)
      return selectCell(accessor, end.row, end.column)
    },
  }

  const selectRowHome: ICommand = {
    id: SELECT_ROW_HOME_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => {
      const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
      if (!target) return false
      const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
      if (!selection) return false
      const row = selection.primary?.actualRow ?? selection.range.startRow
      return selectCell(accessor, row, unfrozenOrigin(target.worksheet).column)
    },
  }

  const wholeRange = (accessor: IAccessor, kind: 'row' | 'column'): Promise<boolean> => {
    const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
    if (!target) return Promise.resolve(false)
    const { workbook, worksheet } = target
    const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
    if (!selection) return Promise.resolve(false)
    const { range, primary } = selection
    const cmdSvc = accessor.get(ICommandService)
    let renderMgr: IRenderManagerService | null = null
    try {
      renderMgr = accessor.get(IRenderManagerService)
    } catch {
      renderMgr = null
    }
    // Grow grid on demand to Excel's full row/column extent (I-M5).
    ensureWorksheetGridBounds(
      cmdSvc,
      renderMgr,
      workbook.getUnitId(),
      worksheet.getSheetId(),
      worksheet.getRowCount(),
      worksheet.getColumnCount(),
      kind === 'column' ? EXCEL_MAX_ROWS : worksheet.getRowCount(),
      kind === 'row' ? EXCEL_MAX_COLS : worksheet.getColumnCount(),
    )
    const destRange: IRange =
      kind === 'column'
        ? {
            startRow: 0,
            endRow: Math.max(worksheet.getRowCount(), EXCEL_MAX_ROWS) - 1,
            startColumn: range.startColumn,
            endColumn: range.endColumn,
            rangeType: RANGE_TYPE.COLUMN,
          }
        : {
            startRow: range.startRow,
            endRow: range.endRow,
            startColumn: 0,
            endColumn: Math.max(worksheet.getColumnCount(), EXCEL_MAX_COLS) - 1,
            rangeType: RANGE_TYPE.ROW,
          }
    return cmdSvc.executeCommand(SetSelectionsOperation.id, {
      unitId: workbook.getUnitId(),
      subUnitId: worksheet.getSheetId(),
      selections: [{ range: destRange, primary }],
      type: SelectionMoveType.MOVE_END,
    })
  }

  const selectWholeColumn: ICommand = {
    id: SELECT_WHOLE_COLUMN_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => wholeRange(accessor, 'column'),
  }
  const selectWholeRow: ICommand = {
    id: SELECT_WHOLE_ROW_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => wholeRange(accessor, 'row'),
  }

  /**
   * Excel's Ctrl+9/0 hides the rows/columns SPANNED by any selection —
   * Univer's own commands only act on header (ROW/COLUMN-type) selections,
   * so these wrappers convert the span and pass explicit ranges.
   */
  const axisRangeOf = (accessor: IAccessor, kind: 'row' | 'column'): IRange | null => {
    const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
    if (!target) return null
    const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
    if (!selection) return null
    const { range } = selection
    const { worksheet } = target
    return kind === 'row'
      ? {
          startRow: range.startRow,
          endRow: range.endRow,
          startColumn: 0,
          endColumn: worksheet.getColumnCount() - 1,
          rangeType: RANGE_TYPE.ROW,
        }
      : {
          startRow: 0,
          endRow: worksheet.getRowCount() - 1,
          startColumn: range.startColumn,
          endColumn: range.endColumn,
          rangeType: RANGE_TYPE.COLUMN,
        }
  }

  const hideOrUnhide = (
    accessor: IAccessor,
    kind: 'row' | 'column',
    action: 'hide' | 'unhide',
  ): Promise<boolean> => {
    const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
    const axisRange = axisRangeOf(accessor, kind)
    if (!target || !axisRange) return Promise.resolve(false)
    const { workbook, worksheet } = target
    if (action === 'hide') {
      // Excel refuses to hide every row/column; skip the whole-axis case
      const full =
        kind === 'row'
          ? axisRange.startRow === 0 && axisRange.endRow >= worksheet.getRowCount() - 1
          : axisRange.startColumn === 0 && axisRange.endColumn >= worksheet.getColumnCount() - 1
      if (full) return Promise.resolve(false)
    }
    const commandId =
      kind === 'row'
        ? action === 'hide'
          ? SetRowHiddenCommand.id
          : SetSpecificRowsVisibleCommand.id
        : action === 'hide'
          ? SetColHiddenCommand.id
          : SetSpecificColsVisibleCommand.id
    return accessor.get(ICommandService).executeCommand(commandId, {
      unitId: workbook.getUnitId(),
      subUnitId: worksheet.getSheetId(),
      ranges: [axisRange],
    })
  }

  const hideSelectedRows: ICommand = {
    id: HIDE_SELECTED_ROWS_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => hideOrUnhide(accessor, 'row', 'hide'),
  }
  const unhideSelectedRows: ICommand = {
    id: UNHIDE_SELECTED_ROWS_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => hideOrUnhide(accessor, 'row', 'unhide'),
  }
  const hideSelectedCols: ICommand = {
    id: HIDE_SELECTED_COLS_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => hideOrUnhide(accessor, 'column', 'hide'),
  }
  const unhideSelectedCols: ICommand = {
    id: UNHIDE_SELECTED_COLS_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => hideOrUnhide(accessor, 'column', 'unhide'),
  }

  const insertCells: ICommand = {
    id: INSERT_CELLS_ID,
    type: CommandType.COMMAND,
    handler: () => requestCellsAction(runtime, 'insert', openCellsDialog),
  }
  const deleteCells: ICommand = {
    id: DELETE_CELLS_ID,
    type: CommandType.COMMAND,
    handler: () => requestCellsAction(runtime, 'delete', openCellsDialog),
  }

  const setRange = async (
    accessor: IAccessor,
    next: IRange,
    reveal?: { row: number; column: number },
  ): Promise<boolean> => {
    const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
    const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
    if (!target || !selection) return false
    const { workbook, worksheet } = target
    const unitId = workbook.getUnitId()
    const subUnitId = worksheet.getSheetId()
    const range = alignToMergedCellsBorders(next, worksheet, true)
    const applied = await accessor.get(ICommandService).executeCommand(SetSelectionsOperation.id, {
      unitId,
      subUnitId,
      selections: [{ range, primary: selection.primary }],
      type: SelectionMoveType.MOVE_END,
      reveal: !reveal,
    })
    // `reveal` scrolls to the unmoved anchor; bring the moving corner in instead
    if (applied && reveal) {
      accessor.get(ICommandService).syncExecuteCommand(ScrollToCellOperation.id, {
        unitId,
        subUnitId,
        range: {
          startRow: reveal.row,
          endRow: reveal.row,
          startColumn: reveal.column,
          endColumn: reveal.column,
          rangeType: RANGE_TYPE.NORMAL,
        },
      })
    }
    return applied
  }

  const extendTo = (
    accessor: IAccessor,
    cornerOf: (worksheet: Worksheet) => { row: number | null; column: number | null },
  ): Promise<boolean> => {
    const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
    const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
    if (!target || !selection) return Promise.resolve(false)
    const { range, primary } = selection
    const anchor = {
      row: primary?.actualRow ?? range.startRow,
      column: primary?.actualColumn ?? range.startColumn,
    }
    const corner = cornerOf(target.worksheet)
    const next = extendedRange(range, anchor, corner)
    return setRange(accessor, next, farCorner(next, anchor, corner))
  }

  const expandRowHome: ICommand = {
    id: EXPAND_ROW_HOME_ID,
    type: CommandType.COMMAND,
    handler: (accessor) =>
      extendTo(accessor, (worksheet) => ({ row: null, column: unfrozenOrigin(worksheet).column })),
  }
  const expandSheetHome: ICommand = {
    id: EXPAND_SHEET_HOME_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => extendTo(accessor, unfrozenOrigin),
  }
  const expandSheetEnd: ICommand = {
    id: EXPAND_SHEET_END_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => extendTo(accessor, usedEnd),
  }

  const selectCurrentRegion: ICommand = {
    id: SELECT_CURRENT_REGION_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => {
      const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
      const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
      if (!target || !selection) return false
      const { worksheet } = target
      const matrix = worksheet.getCellMatrix()
      return setRange(
        accessor,
        currentRegion(
          selection.range,
          (row, column) => excelCellHasValue(matrix.getValue(row, column) ?? null),
          worksheet.getRowCount(),
          worksheet.getColumnCount(),
        ),
      )
    },
  }

  // Excel two-step Ctrl+A: first press selects CurrentRegion around the active
  // cell; second press (or when already at CurrentRegion / empty cell) selects
  // the full Excel sheet (1,048,576 x 16,384, I-M5).
  const excelSelectAll: ICommand = {
    id: EXCEL_SELECT_ALL_ID,
    type: CommandType.COMMAND,
    handler: (accessor) => {
      const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
      const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
      if (!target || !selection) return false
      const { workbook, worksheet } = target
      const matrix = worksheet.getCellMatrix()
      const dataRange = matrix.getLength() > 0 ? matrix.getDataRange() : null
      const region = currentRegion(
        selection.range,
        (row, column) => excelCellHasValue(matrix.getValue(row, column) ?? null),
        Math.max(worksheet.getRowCount(), (dataRange?.endRow ?? 0) + 1),
        Math.max(worksheet.getColumnCount(), (dataRange?.endColumn ?? 0) + 1),
      )
      const regionDiffers = !Rectangle.equals(region, selection.range)
      if (regionDiffers) {
        return setRange(accessor, region)
      }
      const cmdSvc = accessor.get(ICommandService)
      let renderMgr: IRenderManagerService | null = null
      try {
        renderMgr = accessor.get(IRenderManagerService)
      } catch {
        renderMgr = null
      }
      ensureWorksheetGridBounds(
        cmdSvc,
        renderMgr,
        workbook.getUnitId(),
        worksheet.getSheetId(),
        worksheet.getRowCount(),
        worksheet.getColumnCount(),
        EXCEL_MAX_ROWS,
        EXCEL_MAX_COLS,
      )
      return cmdSvc.executeCommand(SetSelectionsOperation.id, {
        unitId: workbook.getUnitId(),
        subUnitId: worksheet.getSheetId(),
        selections: [
          {
            range: {
              startRow: 0,
              endRow: Math.max(worksheet.getRowCount(), EXCEL_MAX_ROWS) - 1,
              startColumn: 0,
              endColumn: Math.max(worksheet.getColumnCount(), EXCEL_MAX_COLS) - 1,
              rangeType: RANGE_TYPE.ALL,
            },
            primary: selection.primary,
          },
        ],
        type: SelectionMoveType.MOVE_END,
      })
    },
  }

  // Ready-state Shift+Enter / Shift+Tab reverse navigation (I-M2, I-M3).
  const readyReverseMove: ICommand<{ axis: 'enter' | 'tab' }> = {
    id: READY_REVERSE_MOVE_ID,
    type: CommandType.COMMAND,
    handler: (accessor, params) => {
      if (!params) return false
      return executeReverseSelectionMove(accessor, params.axis)
    },
  }

  // Excel's #1 paste workflow: in Ready mode, plain Enter pastes when Copy/Cut
  // marching ants are active and immediately exits copy mode; otherwise it
  // moves down as usual.
  const enterPasteOrMove: ICommand = {
    id: ENTER_PASTE_OR_MOVE_ID,
    type: CommandType.COMMAND,
    handler: async (accessor) => {
      const commandService = accessor.get(ICommandService)
      if (hasActiveClipboardMarchingAnts(accessor)) {
        // Univer's SheetPermissionCheckUIController._permissionCheckByPaste
        // reads `params.value` without null-checking `params`, so pass `{}`.
        const pasted = await commandService.executeCommand(PasteCommand.id, {})
        if (pasted) {
          clearClipboardMarchingAnts(accessor)
          return true
        }
        return false
      }
      return commandService.executeCommand(MoveSelectionEnterAndTabCommand.id, {
        direction: Direction.DOWN,
        keycode: KeyCode.ENTER,
      })
    },
  }

  // Shift+Enter / Shift+Tab while editing a cell: commit the edit and move
  // active cell UP / LEFT (or previous cell within a multi-cell selection).
  const commitEditReverse: ICommand<{ keycode: number }> = {
    id: COMMIT_EDIT_REVERSE_ID,
    type: CommandType.OPERATION,
    handler: (accessor, params) => {
      if (!params) return false
      const bridge = accessor.get(IEditorBridgeService)
      if (!bridge.isVisible().visible) return false
      if (bridge.isForceKeepVisible()) bridge.disableForceKeepVisible()
      const unitId =
        bridge.getEditLocation()?.unitId ??
        accessor
          .get(IUniverInstanceService)
          .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
          ?.getUnitId()
      ensureReverseCommitMovePatched(accessor, unitId)
      return accessor.get(ICommandService).syncExecuteCommand(SetCellEditVisibleOperation.id, {
        visible: false,
        eventType: DeviceInputEventType.Keyboard,
        keycode: params.keycode,
        ...(unitId ? { unitId } : {}),
      })
    },
  }

  // Route Alt+= (and Mac Cmd+Alt+=) to our Excel-parity AutoSum handler so
  // single-cell detection + edit preview works on Windows/Linux/macOS instead
  // of Univer's QuickSumCommand (which no-ops on an empty single cell).
  const autoSumShortcut: ICommand = {
    id: AUTOSUM_SHORTCUT_ID,
    type: CommandType.COMMAND,
    handler: (accessor) =>
      accessor.get(ICommandService).executeCommand(SHELL_COMMAND_ID, { command: 'autofn:SUM' }),
  }

  for (const command of [
    expandRowHome,
    expandSheetHome,
    expandSheetEnd,
    selectCurrentRegion,
    excelSelectAll,
    enterPasteOrMove,
    readyReverseMove,
    commitEditReverse,
    autoSumShortcut,
    activateAdjacentSheet,
    selectSheetHome,
    selectSheetEnd,
    selectRowHome,
    selectWholeColumn,
    selectWholeRow,
    hideSelectedRows,
    unhideSelectedRows,
    hideSelectedCols,
    unhideSelectedCols,
    insertCells,
    deleteCells,
  ]) {
    commandService.registerCommand(command)
  }

  const items: IShortcutItem[] = [
    {
      id: ACTIVATE_ADJACENT_SHEET_ID,
      binding: KEY_PAGE_DOWN | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
      staticParameters: { step: 1 },
    },
    {
      id: ACTIVATE_ADJACENT_SHEET_ID,
      binding: KEY_PAGE_UP | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
      staticParameters: { step: -1 },
    },
    // Excel-for-mac also switches tabs with Option+arrows; the zero base
    // binding makes these mac-only (the dispatcher skips falsy bindings)
    {
      id: ACTIVATE_ADJACENT_SHEET_ID,
      binding: 0,
      mac: KeyCode.ARROW_RIGHT | MetaKeys.ALT,
      preconditions: whenSheetEditorFocused,
      staticParameters: { step: 1 },
    },
    {
      id: ACTIVATE_ADJACENT_SHEET_ID,
      binding: 0,
      mac: KeyCode.ARROW_LEFT | MetaKeys.ALT,
      preconditions: whenSheetEditorFocused,
      staticParameters: { step: -1 },
    },
    {
      id: SELECT_SHEET_HOME_ID,
      binding: KEY_HOME | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: SELECT_SHEET_END_ID,
      binding: KEY_END | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: SELECT_ROW_HOME_ID,
      binding: KEY_HOME,
      preconditions: whenSheetEditorFocused,
    },
    // ⌘Space is Spotlight — Excel for mac uses real Ctrl+Space too
    {
      id: SELECT_WHOLE_COLUMN_ID,
      binding: KeyCode.SPACE | MetaKeys.CTRL_COMMAND,
      mac: KeyCode.SPACE | MetaKeys.MAC_CTRL,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: SELECT_WHOLE_ROW_ID,
      binding: KeyCode.SPACE | MetaKeys.SHIFT,
      preconditions: whenSheetEditorFocused,
    },
    // Excel's hide/unhide: Ctrl+9/0 rows/columns, +Shift restores. Upstream
    // binds Ctrl+9 / Ctrl+Shift+0 to the header-selection-only commands
    // (no-ops on cell selections) and Ctrl+0 to zoom reset (priority 1) —
    // outrank them all; Excel semantics win on these keys.
    {
      id: HIDE_SELECTED_ROWS_ID,
      priority: 100,
      binding: KeyCode.Digit9 | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: UNHIDE_SELECTED_ROWS_ID,
      priority: 100,
      binding: KeyCode.Digit9 | MetaKeys.CTRL_COMMAND | MetaKeys.SHIFT,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: HIDE_SELECTED_COLS_ID,
      priority: 100,
      binding: KeyCode.Digit0 | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: UNHIDE_SELECTED_COLS_ID,
      priority: 100,
      binding: KeyCode.Digit0 | MetaKeys.CTRL_COMMAND | MetaKeys.SHIFT,
      preconditions: whenSheetEditorFocused,
    },
    // Excel's Insert/Delete Cells. Upstream binds Ctrl+= / Ctrl+- to zoom
    // (priority 1); Ctrl+- goes to Excel semantics, plain Ctrl+= stays zoom-in.
    {
      id: INSERT_CELLS_ID,
      priority: 100,
      binding: KeyCode.EQUAL | MetaKeys.CTRL_COMMAND | MetaKeys.SHIFT,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: INSERT_CELLS_ID,
      priority: 100,
      binding: KEY_NUMPAD_ADD | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: DELETE_CELLS_ID,
      priority: 100,
      binding: KeyCode.MINUS | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: DELETE_CELLS_ID,
      priority: 100,
      binding: KEY_NUMPAD_SUBTRACT | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: EXPAND_ROW_HOME_ID,
      binding: KEY_HOME | MetaKeys.SHIFT,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: EXPAND_SHEET_HOME_ID,
      binding: KEY_HOME | MetaKeys.CTRL_COMMAND | MetaKeys.SHIFT,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: EXPAND_SHEET_END_ID,
      binding: KEY_END | MetaKeys.CTRL_COMMAND | MetaKeys.SHIFT,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: SELECT_CURRENT_REGION_ID,
      binding: KeyCode.Digit8 | MetaKeys.CTRL_COMMAND | MetaKeys.SHIFT,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: SetRangeBoldCommand.id,
      binding: KeyCode.Digit2 | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: SetRangeItalicCommand.id,
      binding: KeyCode.Digit3 | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: SetRangeUnderlineCommand.id,
      binding: KeyCode.Digit4 | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    {
      id: SetCellEditVisibleOperation.id,
      binding: KeyCode.ENTER | MetaKeys.CTRL_COMMAND | MetaKeys.SHIFT,
      preconditions: whenCellEditorNotFormulaActivated,
      staticParameters: {
        visible: false,
        eventType: DeviceInputEventType.Keyboard,
        keycode: KeyCode.ENTER | MetaKeys.CTRL_COMMAND,
      },
    },
    // Upstream's ⌃Enter precondition (whenEditorDidNotInputFormulaActivated)
    // is not exported; same context checks.
    {
      id: SetCellEditVisibleOperation.id,
      binding: 0,
      mac: KeyCode.ENTER | MetaKeys.CTRL_COMMAND,
      preconditions: whenCellEditorNotFormulaActivated,
      staticParameters: {
        visible: false,
        eventType: DeviceInputEventType.Keyboard,
        keycode: KeyCode.ENTER | MetaKeys.CTRL_COMMAND,
      },
    },
    {
      id: BreakLineCommand.id,
      binding: 0,
      mac: KeyCode.ENTER | MetaKeys.ALT | MetaKeys.MAC_CTRL,
      preconditions: whenSheetEditorActivated,
    },
    {
      id: BreakLineCommand.id,
      binding: 0,
      mac: KeyCode.ENTER | MetaKeys.ALT | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorActivated,
    },
    {
      id: ReferenceAbsoluteOperation.id,
      binding: 0,
      mac: KeyCode.T | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorActivated,
    },
    // Outrank Univer's SelectAllShortcutItem so second Ctrl+A reaches Excel's 1048576x16384 extent.
    {
      id: EXCEL_SELECT_ALL_ID,
      priority: 100,
      binding: KeyCode.A | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
    },
    // Outrank Univer's MoveSelectionEnterShortcutItem (priority 100) so plain
    // Enter pastes & clears active Copy/Cut marching ants in Ready mode.
    {
      id: ENTER_PASTE_OR_MOVE_ID,
      priority: 110,
      binding: KeyCode.ENTER,
      preconditions: whenSheetEditorFocused,
    },
    // Ready-state Shift+Enter / Shift+Tab reverse navigation and selection wrap (I-M2, I-M3).
    {
      id: READY_REVERSE_MOVE_ID,
      priority: 120,
      binding: SHIFT_ENTER_KEYCODE,
      preconditions: whenSheetEditorFocused,
      staticParameters: { axis: 'enter' },
    },
    {
      id: READY_REVERSE_MOVE_ID,
      priority: 120,
      binding: SHIFT_TAB_KEYCODE,
      preconditions: whenSheetEditorFocused,
      staticParameters: { axis: 'tab' },
    },
    // Commit active cell edit and move UP / LEFT (or previous cell in selection).
    {
      id: COMMIT_EDIT_REVERSE_ID,
      priority: 1000,
      binding: SHIFT_ENTER_KEYCODE,
      preconditions: whenSheetEditorActivated,
      staticParameters: { keycode: SHIFT_ENTER_KEYCODE },
    },
    {
      id: COMMIT_EDIT_REVERSE_ID,
      priority: 1000,
      binding: SHIFT_TAB_KEYCODE,
      preconditions: whenSheetEditorActivated,
      staticParameters: { keycode: SHIFT_TAB_KEYCODE },
    },
    // Outrank Univer's QuickSumShortcut so Alt+= supports single-cell AutoSum preview.
    {
      id: AUTOSUM_SHORTCUT_ID,
      priority: 100,
      binding: KeyCode.EQUAL | MetaKeys.ALT,
      mac: KeyCode.EQUAL | MetaKeys.CTRL_COMMAND | MetaKeys.ALT,
      preconditions: whenSheetEditorFocused,
    },
  ]
  for (const item of items) shortcutService.registerShortcut(item)
}

function whenCellEditorNotFormulaActivated(contextService: IContextService): boolean {
  return (
    contextService.getContextValue(FOCUSING_SHEET) &&
    contextService.getContextValue(FOCUSING_UNIVER_EDITOR) &&
    contextService.getContextValue(EDITOR_ACTIVATED) &&
    !contextService.getContextValue(FOCUSING_EDITOR_INPUT_FORMULA) &&
    !contextService.getContextValue(FOCUSING_EDITOR_STANDALONE)
  )
}

/** exported for tests */
export const _shortcutInternals = {
  ACTIVATE_ADJACENT_SHEET_ID,
  SELECT_SHEET_HOME_ID,
  SELECT_SHEET_END_ID,
  SELECT_ROW_HOME_ID,
  SELECT_WHOLE_COLUMN_ID,
  SELECT_WHOLE_ROW_ID,
  KEY_PAGE_UP,
  KEY_PAGE_DOWN,
  KEY_END,
  KEY_HOME,
  KEY_NUMPAD_ADD,
  KEY_NUMPAD_SUBTRACT,
  INSERT_CELLS_ID,
  DELETE_CELLS_ID,
  EXPAND_ROW_HOME_ID,
  EXPAND_SHEET_HOME_ID,
  EXPAND_SHEET_END_ID,
  SELECT_CURRENT_REGION_ID,
  EXCEL_SELECT_ALL_ID,
  ENTER_PASTE_OR_MOVE_ID,
  READY_REVERSE_MOVE_ID,
  COMMIT_EDIT_REVERSE_ID,
  AUTOSUM_SHORTCUT_ID,
  unfrozenOrigin,
}
