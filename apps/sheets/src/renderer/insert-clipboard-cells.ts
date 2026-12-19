/**
 * Excel's "Insert Cut Cells" and "Insert Copied Cells":
 * - Whole rows/columns insert directly before the target row/column and move or
 *   copy the cells in (removing the original rows/columns when Cut).
 * - Partial ranges prompt for Shift Cells Right / Shift Cells Down, shift the
 *   target range by the source dimensions, write the cells (relocating formulas
 *   only for Copy, never for Cut), clean up the Cut source, and clear the
 *   marching-ants border.
 */
import {
  Direction,
  ICommandService,
  IUniverInstanceService,
  RANGE_TYPE,
  UniverInstanceType,
  type IAccessor,
  type ICellData,
  type IRange,
  type Workbook,
  type Worksheet,
} from '@univerjs/core'
import { LexerTreeBuilder } from '@univerjs/engine-formula'
import {
  DeleteRangeMoveLeftCommand,
  DeleteRangeMoveUpCommand,
  InsertColCommand,
  InsertRangeMoveDownCommand,
  InsertRangeMoveRightCommand,
  InsertRowCommand,
  RemoveColByRangeCommand,
  RemoveRowByRangeCommand,
  SelectionMoveType,
  SetRangeValuesCommand,
  SetSelectionsOperation,
  SheetsSelectionsService,
  getSheetCommandTarget,
} from '@univerjs/sheets'
import { COPY_TYPE, ISheetClipboardService } from '@univerjs/sheets-ui'

import { clearClipboardMarchingAnts, hasActiveClipboardMarchingAnts } from './excel-shortcuts'
import { sharedFormulaResolverFor } from './shared-formula-journal'
import type { UniverRuntime } from './univer-state'

export type ClipboardCopyKind = 'copy' | 'cut'
export type ClipboardSourceShape = 'rows' | 'columns' | 'range'
export type InsertShiftDirection = 'shift-horizontal' | 'shift-vertical'

export interface ActiveClipboardSource {
  readonly copyId: string
  readonly kind: ClipboardCopyKind
  readonly unitId: string
  readonly subUnitId: string
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
  readonly shape: ClipboardSourceShape
}

interface CopyCacheEntry {
  unitId: string
  subUnitId: string
  range: { rows: number[]; cols: number[] }
  matrix: unknown
  copyType: unknown
}

interface CopyCacheInternals {
  get(id: string): CopyCacheEntry | undefined
  set(id: string, entry: CopyCacheEntry): void
  del(id: string): void
  getLastCopyId(): string | null
}

function getCopyCache(accessor: IAccessor): CopyCacheInternals | undefined {
  const service = accessor.get(ISheetClipboardService) as unknown as {
    _copyContentCache?: CopyCacheInternals
    copyContentCache?: () => CopyCacheInternals
  }
  return service.copyContentCache?.() ?? service._copyContentCache
}

export function classifyClipboardSourceShape(
  startRow: number,
  endRow: number,
  startColumn: number,
  endColumn: number,
  sheetRowCount: number,
  sheetColumnCount: number,
): ClipboardSourceShape {
  if (startColumn <= 0 && endColumn >= sheetColumnCount - 1) return 'rows'
  if (startRow <= 0 && endRow >= sheetRowCount - 1) return 'columns'
  return 'range'
}

/** Reads the active Copy/Cut marching-ants source for the active workbook, or null. */
export function readActiveClipboardSource(accessor: IAccessor): ActiveClipboardSource | null {
  if (!hasActiveClipboardMarchingAnts(accessor)) return null
  const cache = getCopyCache(accessor)
  const copyId = cache?.getLastCopyId() ?? null
  const entry = copyId ? cache?.get(copyId) : undefined
  if (!copyId || !entry || entry.matrix == null) return null
  const workbook = accessor
    .get(IUniverInstanceService)
    .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
  if (!workbook || workbook.getUnitId() !== entry.unitId) return null
  const sheet = workbook.getSheetBySheetId(entry.subUnitId)
  if (!sheet) return null
  const rows = entry.range?.rows
  const cols = entry.range?.cols
  if (!rows?.length || !cols?.length) return null
  const startRow = Math.min(...rows)
  const endRow = Math.max(...rows)
  const startColumn = Math.min(...cols)
  const endColumn = Math.max(...cols)
  return {
    copyId,
    kind: entry.copyType === COPY_TYPE.CUT ? 'cut' : 'copy',
    unitId: entry.unitId,
    subUnitId: entry.subUnitId,
    startRow,
    endRow,
    startColumn,
    endColumn,
    shape: classifyClipboardSourceShape(
      startRow,
      endRow,
      startColumn,
      endColumn,
      sheet.getRowCount(),
      sheet.getColumnCount(),
    ),
  }
}

export interface AxisInsertPlan {
  readonly noop: boolean
  readonly count: number
  readonly insertStart: number
  readonly insertEnd: number
  readonly removeStart: number | null
  readonly removeEnd: number | null
  readonly finalStart: number
  readonly finalEnd: number
}

/**
 * Pure index arithmetic for inserting whole rows or whole columns from a
 * Copy/Cut source at `targetIndex`.
 */
export function planAxisClipboardInsert(
  sourceStart: number,
  sourceEnd: number,
  targetIndex: number,
  sameSheet: boolean,
  isCut: boolean,
): AxisInsertPlan {
  const count = sourceEnd - sourceStart + 1
  if (sameSheet && isCut && targetIndex >= sourceStart && targetIndex <= sourceEnd + 1) {
    return {
      noop: true,
      count,
      insertStart: targetIndex,
      insertEnd: targetIndex + count - 1,
      removeStart: null,
      removeEnd: null,
      finalStart: sourceStart,
      finalEnd: sourceEnd,
    }
  }
  let removeStart: number | null = null
  let removeEnd: number | null = null
  let finalStart = targetIndex
  if (isCut) {
    if (sameSheet && targetIndex <= sourceStart) {
      removeStart = sourceStart + count
      removeEnd = sourceEnd + count
    } else {
      removeStart = sourceStart
      removeEnd = sourceEnd
      if (sameSheet && targetIndex > sourceEnd + 1) {
        finalStart = targetIndex - count
      }
    }
  }
  return {
    noop: false,
    count,
    insertStart: targetIndex,
    insertEnd: targetIndex + count - 1,
    removeStart,
    removeEnd,
    finalStart,
    finalEnd: finalStart + count - 1,
  }
}

export type PartialCutCleanup =
  | { readonly kind: 'none' }
  | { readonly kind: 'delete-up'; readonly range: IRange }
  | { readonly kind: 'delete-left'; readonly range: IRange }
  | { readonly kind: 'clear-cells'; readonly coords: readonly { row: number; col: number }[] }

export interface PartialRangeInsertPlan {
  readonly noop: boolean
  readonly targetRange: IRange
  readonly cleanup: PartialCutCleanup
  readonly finalRange: IRange
}

/**
 * Pure coordinate plan for inserting a partial Copy/Cut range at `(targetRow, targetCol)`
 * with either `'shift-vertical'` (down) or `'shift-horizontal'` (right).
 */
export function planPartialRangeClipboardInsert(
  source: Pick<ActiveClipboardSource, 'startRow' | 'endRow' | 'startColumn' | 'endColumn'>,
  targetRow: number,
  targetCol: number,
  shift: InsertShiftDirection,
  sameSheet: boolean,
  isCut: boolean,
): PartialRangeInsertPlan {
  const height = source.endRow - source.startRow + 1
  const width = source.endColumn - source.startColumn + 1
  const targetRange: IRange = {
    startRow: targetRow,
    endRow: targetRow + height - 1,
    startColumn: targetCol,
    endColumn: targetCol + width - 1,
  }
  if (sameSheet && isCut && targetRow === source.startRow && targetCol === source.startColumn) {
    return { noop: true, targetRange, cleanup: { kind: 'none' }, finalRange: targetRange }
  }
  if (!isCut) {
    return { noop: false, targetRange, cleanup: { kind: 'none' }, finalRange: targetRange }
  }

  if (shift === 'shift-vertical') {
    const exactCols =
      sameSheet &&
      source.startColumn === targetRange.startColumn &&
      source.endColumn === targetRange.endColumn
    if (exactCols) {
      if (targetRow >= source.startRow && targetRow <= source.endRow + 1) {
        return {
          noop: true,
          targetRange,
          cleanup: { kind: 'none' },
          finalRange: {
            startRow: source.startRow,
            endRow: source.endRow,
            startColumn: source.startColumn,
            endColumn: source.endColumn,
          },
        }
      }
      if (targetRow < source.startRow) {
        return {
          noop: false,
          targetRange,
          cleanup: {
            kind: 'delete-up',
            range: {
              startRow: source.startRow + height,
              endRow: source.endRow + height,
              startColumn: source.startColumn,
              endColumn: source.endColumn,
            },
          },
          finalRange: targetRange,
        }
      }
      return {
        noop: false,
        targetRange,
        cleanup: {
          kind: 'delete-up',
          range: {
            startRow: source.startRow,
            endRow: source.endRow,
            startColumn: source.startColumn,
            endColumn: source.endColumn,
          },
        },
        finalRange: {
          startRow: targetRow - height,
          endRow: targetRow - 1,
          startColumn: targetCol,
          endColumn: targetCol + width - 1,
        },
      }
    }
    const coords: { row: number; col: number }[] = []
    for (let r = source.startRow; r <= source.endRow; r += 1) {
      for (let c = source.startColumn; c <= source.endColumn; c += 1) {
        const shifted =
          sameSheet && c >= targetRange.startColumn && c <= targetRange.endColumn && r >= targetRow
        coords.push({ row: shifted ? r + height : r, col: c })
      }
    }
    return {
      noop: false,
      targetRange,
      cleanup: { kind: 'clear-cells', coords },
      finalRange: targetRange,
    }
  }

  // shift-horizontal (shift right)
  const exactRows =
    sameSheet && source.startRow === targetRange.startRow && source.endRow === targetRange.endRow
  if (exactRows) {
    if (targetCol >= source.startColumn && targetCol <= source.endColumn + 1) {
      return {
        noop: true,
        targetRange,
        cleanup: { kind: 'none' },
        finalRange: {
          startRow: source.startRow,
          endRow: source.endRow,
          startColumn: source.startColumn,
          endColumn: source.endColumn,
        },
      }
    }
    if (targetCol < source.startColumn) {
      return {
        noop: false,
        targetRange,
        cleanup: {
          kind: 'delete-left',
          range: {
            startRow: source.startRow,
            endRow: source.endRow,
            startColumn: source.startColumn + width,
            endColumn: source.endColumn + width,
          },
        },
        finalRange: targetRange,
      }
    }
    return {
      noop: false,
      targetRange,
      cleanup: {
        kind: 'delete-left',
        range: {
          startRow: source.startRow,
          endRow: source.endRow,
          startColumn: source.startColumn,
          endColumn: source.endColumn,
        },
      },
      finalRange: {
        startRow: targetRow,
        endRow: targetRow + height - 1,
        startColumn: targetCol - width,
        endColumn: targetCol - 1,
      },
    }
  }
  const coords: { row: number; col: number }[] = []
  for (let r = source.startRow; r <= source.endRow; r += 1) {
    for (let c = source.startColumn; c <= source.endColumn; c += 1) {
      const shifted =
        sameSheet && r >= targetRange.startRow && r <= targetRange.endRow && c >= targetCol
      coords.push({ row: r, col: shifted ? c + width : c })
    }
  }
  return {
    noop: false,
    targetRange,
    cleanup: { kind: 'clear-cells', coords },
    finalRange: targetRange,
  }
}

interface SnapshotCell {
  readonly rowOffset: number
  readonly colOffset: number
  readonly cell: ICellData
}

function snapshotSourceCells(
  runtime: UniverRuntime,
  sheet: Worksheet,
  source: ActiveClipboardSource,
): SnapshotCell[] {
  const resolveShared = sharedFormulaResolverFor(runtime, source.subUnitId)
  const cells: SnapshotCell[] = []
  const matrix = sheet.getCellMatrix()
  matrix.forValue((row, col, raw) => {
    if (
      row < source.startRow ||
      row > source.endRow ||
      col < source.startColumn ||
      col > source.endColumn
    ) {
      return
    }
    if (!raw) return
    const f = raw.f ?? (raw.si ? resolveShared(row, col, raw.si) : null) ?? undefined
    const style = sheet.getComposedCellStyleByCellData(row, col, raw)
    const hasStyle = style && Object.keys(style).length > 0
    const next: ICellData = {
      ...(raw.v !== undefined ? { v: raw.v } : {}),
      ...(raw.t !== undefined ? { t: raw.t } : {}),
      ...(f ? { f, v: null } : {}),
      ...(raw.p ? { p: raw.p } : {}),
      ...(hasStyle ? { s: style } : {}),
    }
    if (Object.keys(next).length > 0) {
      cells.push({
        rowOffset: row - source.startRow,
        colOffset: col - source.startColumn,
        cell: next,
      })
    }
  })
  return cells
}

function buildValueMatrix(
  snapshot: readonly SnapshotCell[],
  targetStartRow: number,
  targetStartCol: number,
  rowDelta: number,
  colDelta: number,
  relocateFormulas: boolean,
  moveFormulaRefOffset: (formula: string, dx: number, dy: number) => string,
): Record<number, Record<number, ICellData>> {
  const value: Record<number, Record<number, ICellData>> = {}
  for (const entry of snapshot) {
    const destRow = targetStartRow + entry.rowOffset
    const destCol = targetStartCol + entry.colOffset
    const cell: ICellData =
      relocateFormulas && typeof entry.cell.f === 'string' && entry.cell.f.length > 0
        ? { ...entry.cell, f: moveFormulaRefOffset(entry.cell.f, colDelta, rowDelta) }
        : { ...entry.cell }
    ;(value[destRow] ??= {})[destCol] = cell
  }
  return value
}

function finishClipboardInsert(accessor: IAccessor, source: ActiveClipboardSource): void {
  clearClipboardMarchingAnts(accessor)
  if (source.kind === 'cut') {
    const cache = getCopyCache(accessor)
    const existing = cache?.get(source.copyId)
    if (existing) {
      cache?.set(source.copyId, { ...existing, matrix: null })
    }
  }
}

/**
 * Executes Insert Cut Cells / Insert Copied Cells for whole rows, whole columns,
 * or a partial range with an explicit shift direction.
 */
export async function applyInsertClipboardCells(
  runtime: UniverRuntime,
  shift?: InsertShiftDirection,
): Promise<boolean> {
  const injector = runtime.univer.__getInjector()
  const accessor: IAccessor = {
    get: injector.get.bind(injector) as IAccessor['get'],
    has: injector.has.bind(injector),
  }
  const source = readActiveClipboardSource(accessor)
  if (!source) return false

  const target = getSheetCommandTarget(injector.get(IUniverInstanceService))
  const selection = injector.get(SheetsSelectionsService).getCurrentLastSelection()
  if (!target || !selection) return false

  const { workbook, worksheet: targetSheet, unitId, subUnitId: targetSheetId } = target
  const sourceSheet = workbook.getSheetBySheetId(source.subUnitId)
  if (!sourceSheet) return false

  const commandService = injector.get(ICommandService)
  const lexer = injector.get(LexerTreeBuilder)
  const moveRef = (formula: string, dx: number, dy: number) =>
    lexer.moveFormulaRefOffset(formula, dx, dy)
  const isCut = source.kind === 'cut'
  const sameSheet = source.subUnitId === targetSheetId
  const targetRow = selection.range.startRow
  const targetCol = selection.range.startColumn

  // Capture source cells before any structural shift alters coordinates.
  const snapshot = snapshotSourceCells(runtime, sourceSheet, source)

  if (source.shape === 'rows') {
    const plan = planAxisClipboardInsert(
      source.startRow,
      source.endRow,
      targetRow,
      sameSheet,
      isCut,
    )
    if (plan.noop) {
      finishClipboardInsert(accessor, source)
      return true
    }
    const colEnd = targetSheet.getColumnCount() - 1
    const inserted = await commandService.executeCommand(InsertRowCommand.id, {
      unitId,
      subUnitId: targetSheetId,
      direction: Direction.UP,
      range: {
        startRow: plan.insertStart,
        endRow: plan.insertEnd,
        startColumn: 0,
        endColumn: colEnd,
      },
    })
    if (!inserted) return false

    const value = buildValueMatrix(
      snapshot,
      plan.insertStart,
      0,
      plan.insertStart - source.startRow,
      0,
      !isCut,
      moveRef,
    )
    if (Object.keys(value).length > 0) {
      await commandService.executeCommand(SetRangeValuesCommand.id, {
        unitId,
        subUnitId: targetSheetId,
        range: {
          startRow: plan.insertStart,
          endRow: plan.insertEnd,
          startColumn: 0,
          endColumn: colEnd,
        },
        value,
      })
    }
    if (isCut && plan.removeStart !== null && plan.removeEnd !== null) {
      await commandService.executeCommand(RemoveRowByRangeCommand.id, {
        unitId,
        subUnitId: source.subUnitId,
        range: {
          startRow: plan.removeStart,
          endRow: plan.removeEnd,
          startColumn: 0,
          endColumn: sourceSheet.getColumnCount() - 1,
        },
      })
    }
    const finalRange: IRange = {
      startRow: plan.finalStart,
      endRow: plan.finalEnd,
      startColumn: 0,
      endColumn: targetSheet.getColumnCount() - 1,
      rangeType: RANGE_TYPE.ROW,
    }
    commandService.syncExecuteCommand(SetSelectionsOperation.id, {
      unitId,
      subUnitId: targetSheetId,
      type: SelectionMoveType.MOVE_END,
      selections: [{ range: finalRange, primary: null }],
    })
    finishClipboardInsert(accessor, source)
    return true
  }

  if (source.shape === 'columns') {
    const plan = planAxisClipboardInsert(
      source.startColumn,
      source.endColumn,
      targetCol,
      sameSheet,
      isCut,
    )
    if (plan.noop) {
      finishClipboardInsert(accessor, source)
      return true
    }
    const rowEnd = targetSheet.getRowCount() - 1
    const inserted = await commandService.executeCommand(InsertColCommand.id, {
      unitId,
      subUnitId: targetSheetId,
      direction: Direction.LEFT,
      range: {
        startRow: 0,
        endRow: rowEnd,
        startColumn: plan.insertStart,
        endColumn: plan.insertEnd,
      },
    })
    if (!inserted) return false

    const value = buildValueMatrix(
      snapshot,
      0,
      plan.insertStart,
      0,
      plan.insertStart - source.startColumn,
      !isCut,
      moveRef,
    )
    if (Object.keys(value).length > 0) {
      await commandService.executeCommand(SetRangeValuesCommand.id, {
        unitId,
        subUnitId: targetSheetId,
        range: {
          startRow: 0,
          endRow: rowEnd,
          startColumn: plan.insertStart,
          endColumn: plan.insertEnd,
        },
        value,
      })
    }
    if (isCut && plan.removeStart !== null && plan.removeEnd !== null) {
      await commandService.executeCommand(RemoveColByRangeCommand.id, {
        unitId,
        subUnitId: source.subUnitId,
        range: {
          startRow: 0,
          endRow: sourceSheet.getRowCount() - 1,
          startColumn: plan.removeStart,
          endColumn: plan.removeEnd,
        },
      })
    }
    const finalRange: IRange = {
      startRow: 0,
      endRow: targetSheet.getRowCount() - 1,
      startColumn: plan.finalStart,
      endColumn: plan.finalEnd,
      rangeType: RANGE_TYPE.COLUMN,
    }
    commandService.syncExecuteCommand(SetSelectionsOperation.id, {
      unitId,
      subUnitId: targetSheetId,
      type: SelectionMoveType.MOVE_END,
      selections: [{ range: finalRange, primary: null }],
    })
    finishClipboardInsert(accessor, source)
    return true
  }

  // Partial range requires a shift direction ('shift-horizontal' or 'shift-vertical').
  if (!shift) return false
  const plan = planPartialRangeClipboardInsert(
    source,
    targetRow,
    targetCol,
    shift,
    sameSheet,
    isCut,
  )
  if (plan.noop) {
    finishClipboardInsert(accessor, source)
    return true
  }

  const insertCmd =
    shift === 'shift-horizontal' ? InsertRangeMoveRightCommand.id : InsertRangeMoveDownCommand.id
  const inserted = await commandService.executeCommand(insertCmd, { range: plan.targetRange })
  if (!inserted) return false

  const value = buildValueMatrix(
    snapshot,
    plan.targetRange.startRow,
    plan.targetRange.startColumn,
    plan.targetRange.startRow - source.startRow,
    plan.targetRange.startColumn - source.startColumn,
    !isCut,
    moveRef,
  )
  if (Object.keys(value).length > 0) {
    await commandService.executeCommand(SetRangeValuesCommand.id, {
      unitId,
      subUnitId: targetSheetId,
      range: plan.targetRange,
      value,
    })
  }

  if (plan.cleanup.kind === 'delete-up') {
    await commandService.executeCommand(DeleteRangeMoveUpCommand.id, { range: plan.cleanup.range })
  } else if (plan.cleanup.kind === 'delete-left') {
    await commandService.executeCommand(DeleteRangeMoveLeftCommand.id, {
      range: plan.cleanup.range,
    })
  } else if (plan.cleanup.kind === 'clear-cells' && plan.cleanup.coords.length > 0) {
    const clearValue: Record<number, Record<number, null>> = {}
    let minRow = Infinity
    let maxRow = -Infinity
    let minCol = Infinity
    let maxCol = -Infinity
    for (const { row, col } of plan.cleanup.coords) {
      ;(clearValue[row] ??= {})[col] = null
      if (row < minRow) minRow = row
      if (row > maxRow) maxRow = row
      if (col < minCol) minCol = col
      if (col > maxCol) maxCol = col
    }
    await commandService.executeCommand(SetRangeValuesCommand.id, {
      unitId,
      subUnitId: source.subUnitId,
      range: { startRow: minRow, endRow: maxRow, startColumn: minCol, endColumn: maxCol },
      value: clearValue,
    })
  }

  commandService.syncExecuteCommand(SetSelectionsOperation.id, {
    unitId,
    subUnitId: targetSheetId,
    type: SelectionMoveType.MOVE_END,
    selections: [{ range: plan.finalRange, primary: null }],
  })
  finishClipboardInsert(accessor, source)
  return true
}

/**
 * Entry point invoked by context menu ("Insert Cut Cells…" / "Insert Copied Cells…"):
 * whole rows/columns act immediately; partial ranges ask the host to open the
 * Shift Right / Shift Down dialog.
 */
export function requestInsertClipboardCells(
  runtime: UniverRuntime,
  openShiftDialog: (kind: ClipboardCopyKind) => void,
): boolean {
  const injector = runtime.univer.__getInjector()
  const accessor: IAccessor = {
    get: injector.get.bind(injector) as IAccessor['get'],
    has: injector.has.bind(injector),
  }
  const source = readActiveClipboardSource(accessor)
  if (!source) return false
  if (source.shape === 'rows' || source.shape === 'columns') {
    void applyInsertClipboardCells(runtime)
    return true
  }
  openShiftDialog(source.kind)
  return true
}
