/**
 * Excel-parity selection border drag operations and header resize HUD:
 * 1. Ctrl+drag selection border: copies the source range to the target instead
 *    of moving (preserves source values/styles/formulas).
 * 2. Shift+drag selection border: insert-and-shift cells at the drop edge,
 *    with a floating horizontal or vertical insertion-line indicator.
 * 3. Double-click selection border edge (top/bottom/left/right): jumps the
 *    active cell to the contiguous data edge in that direction (Ctrl+Arrow).
 * 4. Row/Column header drag live tooltip: floating `Width: X.XX (Y px)` /
 *    `Height: X.XX (Y px)` HUD while dragging column/row boundaries.
 */
import {
  ICommandService,
  type ICellData,
  type IRange,
  IUniverInstanceService,
  type Nullable,
  RANGE_TYPE,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core'
import { IRenderManagerService } from '@univerjs/engine-render'
import {
  MoveRangeCommand,
  ScrollToCellOperation,
  SelectionMoveType,
  SetRangeValuesCommand,
  SetSelectionsOperation,
  SheetsSelectionsService,
} from '@univerjs/sheets'
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui'

import { excelCellHasValue } from './excel-jump-nav'
import type { UniverRuntime } from './univer-state'
import './border-drag-ops.css'

export type BorderEdge = 'top' | 'bottom' | 'left' | 'right'

export interface ScreenRect {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}

export interface ScreenPoint {
  readonly x: number
  readonly y: number
}

export type ShiftInsertAxis = 'vertical' | 'horizontal'

export interface ShiftInsertPlan {
  readonly axis: ShiftInsertAxis
  readonly insertIndex: number
  readonly targetRange: IRange
  readonly affectedRange: IRange
}

/// Detects whether a screen-space pointer coordinate sits on one of the four
/// edges of the selection border rectangle (excluding the bottom-right fill
/// handle zone so it never conflicts with AutoFill double-click).
export function detectSelectionBorderEdge(
  rect: ScreenRect,
  point: ScreenPoint,
  tolerancePx = 6,
  fillHandleSizePx = 8,
): BorderEdge | null {
  const { left, top, right, bottom } = rect
  const { x, y } = point
  if (right <= left || bottom <= top) return null

  // Exclude the bottom-right fill handle corner.
  if (Math.abs(x - right) <= fillHandleSizePx && Math.abs(y - bottom) <= fillHandleSizePx) {
    return null
  }

  const withinX = x >= left - tolerancePx && x <= right + tolerancePx
  const withinY = y >= top - tolerancePx && y <= bottom + tolerancePx
  if (!withinX || !withinY) return null

  const distances: { edge: BorderEdge; dist: number }[] = []
  if (Math.abs(y - top) <= tolerancePx) distances.push({ edge: 'top', dist: Math.abs(y - top) })
  if (Math.abs(y - bottom) <= tolerancePx) {
    distances.push({ edge: 'bottom', dist: Math.abs(y - bottom) })
  }
  if (Math.abs(x - left) <= tolerancePx) distances.push({ edge: 'left', dist: Math.abs(x - left) })
  if (Math.abs(x - right) <= tolerancePx) {
    distances.push({ edge: 'right', dist: Math.abs(x - right) })
  }

  if (distances.length === 0) return null
  distances.sort((a, b) => a.dist - b.dist)
  return distances[0]!.edge
}

/// Computes the Excel Ctrl+Arrow / double-click border jump target from
/// `(startRow, startCol)` along `edge` within `[0..maxRow] x [0..maxCol]`.
export function computeEdgeJumpTarget(
  startRow: number,
  startCol: number,
  edge: BorderEdge,
  maxRow: number,
  maxCol: number,
  hasValue: (row: number, col: number) => boolean,
): { row: number; col: number } {
  const dr = edge === 'top' ? -1 : edge === 'bottom' ? 1 : 0
  const dc = edge === 'left' ? -1 : edge === 'right' ? 1 : 0

  const inBounds = (r: number, c: number): boolean => r >= 0 && r <= maxRow && c >= 0 && c <= maxCol

  const nextRow = startRow + dr
  const nextCol = startCol + dc
  if (!inBounds(nextRow, nextCol)) return { row: startRow, col: startCol }

  const startFilled = hasValue(startRow, startCol)
  const nextFilled = hasValue(nextRow, nextCol)

  // Both current and adjacent cells have data: walk to the last contiguous non-empty cell.
  if (startFilled && nextFilled) {
    let r = nextRow
    let c = nextCol
    while (inBounds(r + dr, c + dc) && hasValue(r + dr, c + dc)) {
      r += dr
      c += dc
    }
    return { row: r, col: c }
  }

  // Otherwise scan across blanks until the first non-empty cell (or sheet boundary).
  let r = nextRow
  let c = nextCol
  while (inBounds(r, c) && !hasValue(r, c)) {
    if (!inBounds(r + dr, c + dc)) return { row: r, col: c }
    r += dr
    c += dc
  }
  return { row: r, col: c }
}

/// Formats Excel's floating column-width or row-height resize tooltip.
/// Column characters follow Excel's standard 11pt Calibri MDW=7px + 5px padding
/// approximation; row height converts CSS 96dpi pixels to typographic points (72/96).
export function formatHeaderResizeTooltip(axis: 'col' | 'row', pixels: number): string {
  const px = Math.max(0, Math.round(pixels))
  if (axis === 'col') {
    const chars = px <= 12 ? px / 12 : (px - 5) / 7
    return `Width: ${chars.toFixed(2)} (${px} px)`
  }
  const points = px * 0.75
  return `Height: ${points.toFixed(2)} (${px} px)`
}

/// Computes the target range for a Ctrl+drag border copy that preserves the
/// source range dimensions.
export function planCtrlDragCopy(
  sourceRange: IRange,
  targetStartRow: number,
  targetStartCol: number,
): IRange {
  const height = sourceRange.endRow - sourceRange.startRow
  const width = sourceRange.endColumn - sourceRange.startColumn
  return {
    startRow: targetStartRow,
    startColumn: targetStartCol,
    endRow: targetStartRow + height,
    endColumn: targetStartCol + width,
    rangeType: RANGE_TYPE.NORMAL,
  }
}

/// Infers whether a Shift+drag drop should insert vertically (horizontal line
/// between rows, shifting rows) or horizontally (vertical line between columns,
/// shifting columns), and computes the insertion bounds.
export function computeShiftInsertPlan(
  sourceRange: IRange,
  dropRow: number,
  dropCol: number,
  preferredAxis?: ShiftInsertAxis,
): ShiftInsertPlan {
  const height = sourceRange.endRow - sourceRange.startRow + 1
  const width = sourceRange.endColumn - sourceRange.startColumn + 1
  const sameCols = dropCol === sourceRange.startColumn
  const sameRows = dropRow === sourceRange.startRow

  let axis: ShiftInsertAxis
  if (preferredAxis) {
    axis = preferredAxis
  } else if (sameCols && !sameRows) {
    axis = 'vertical'
  } else if (sameRows && !sameCols) {
    axis = 'horizontal'
  } else {
    axis =
      Math.abs(dropRow - sourceRange.startRow) >= Math.abs(dropCol - sourceRange.startColumn)
        ? 'vertical'
        : 'horizontal'
  }

  if (axis === 'vertical') {
    const movingDown = dropRow > sourceRange.startRow
    const targetStartRow = movingDown
      ? Math.max(sourceRange.startRow, dropRow - height + 1)
      : dropRow
    const targetRange: IRange = {
      startRow: targetStartRow,
      endRow: targetStartRow + height - 1,
      startColumn: sourceRange.startColumn,
      endColumn: sourceRange.endColumn,
      rangeType: RANGE_TYPE.NORMAL,
    }
    const affectedRange: IRange = {
      startRow: Math.min(sourceRange.startRow, targetRange.startRow),
      endRow: Math.max(sourceRange.endRow, targetRange.endRow),
      startColumn: sourceRange.startColumn,
      endColumn: sourceRange.endColumn,
      rangeType: RANGE_TYPE.NORMAL,
    }
    return {
      axis,
      insertIndex: dropRow,
      targetRange,
      affectedRange,
    }
  }

  const movingRight = dropCol > sourceRange.startColumn
  const targetStartCol = movingRight
    ? Math.max(sourceRange.startColumn, dropCol - width + 1)
    : dropCol
  const targetRange: IRange = {
    startRow: sourceRange.startRow,
    endRow: sourceRange.endRow,
    startColumn: targetStartCol,
    endColumn: targetStartCol + width - 1,
    rangeType: RANGE_TYPE.NORMAL,
  }
  const affectedRange: IRange = {
    startRow: sourceRange.startRow,
    endRow: sourceRange.endRow,
    startColumn: Math.min(sourceRange.startColumn, targetRange.startColumn),
    endColumn: Math.max(sourceRange.endColumn, targetRange.endColumn),
    rangeType: RANGE_TYPE.NORMAL,
  }
  return {
    axis,
    insertIndex: dropCol,
    targetRange,
    affectedRange,
  }
}

/// Applies an Excel Shift+drag insert-and-shift rearrangement on a 2D cell
/// matrix without overwriting intervening cells. Returns a new matrix.
export function applyShiftInsertOnMatrix<T>(
  grid: readonly (readonly T[])[],
  sourceRange: IRange,
  dropRow: number,
  dropCol: number,
  preferredAxis?: ShiftInsertAxis,
): { readonly grid: T[][]; readonly plan: ShiftInsertPlan } {
  const plan = computeShiftInsertPlan(sourceRange, dropRow, dropCol, preferredAxis)
  const next = grid.map((row) => [...row])
  const { startRow, endRow, startColumn, endColumn } = sourceRange

  if (plan.axis === 'vertical') {
    const height = endRow - startRow + 1
    const targetStart = plan.targetRange.startRow
    if (targetStart === startRow) return { grid: next, plan }

    for (let c = startColumn; c <= endColumn; c += 1) {
      const movedSlice: T[] = []
      for (let r = startRow; r <= endRow; r += 1) {
        movedSlice.push(grid[r]![c]!)
      }
      if (targetStart > startRow) {
        // Shift intervening rows UP into the vacated source band.
        const shiftCount = targetStart - startRow
        for (let i = 0; i < shiftCount; i += 1) {
          next[startRow + i]![c] = grid[endRow + 1 + i]![c]!
        }
        for (let i = 0; i < height; i += 1) {
          next[targetStart + i]![c] = movedSlice[i]!
        }
      } else {
        // Shift intervening rows DOWN into the vacated source band.
        const shiftCount = startRow - targetStart
        for (let i = 0; i < shiftCount; i += 1) {
          next[targetStart + height + i]![c] = grid[targetStart + i]![c]!
        }
        for (let i = 0; i < height; i += 1) {
          next[targetStart + i]![c] = movedSlice[i]!
        }
      }
    }
    return { grid: next, plan }
  }

  const width = endColumn - startColumn + 1
  const targetStart = plan.targetRange.startColumn
  if (targetStart === startColumn) return { grid: next, plan }

  for (let r = startRow; r <= endRow; r += 1) {
    const movedSlice: T[] = []
    for (let c = startColumn; c <= endColumn; c += 1) {
      movedSlice.push(grid[r]![c]!)
    }
    if (targetStart > startColumn) {
      // Shift intervening columns LEFT into the vacated source band.
      const shiftCount = targetStart - startColumn
      for (let i = 0; i < shiftCount; i += 1) {
        next[r]![startColumn + i] = grid[r]![endColumn + 1 + i]!
      }
      for (let i = 0; i < width; i += 1) {
        next[r]![targetStart + i] = movedSlice[i]!
      }
    } else {
      // Shift intervening columns RIGHT into the vacated source band.
      const shiftCount = startColumn - targetStart
      for (let i = 0; i < shiftCount; i += 1) {
        next[r]![targetStart + width + i] = grid[r]![targetStart + i]!
      }
      for (let i = 0; i < width; i += 1) {
        next[r]![targetStart + i] = movedSlice[i]!
      }
    }
  }
  return { grid: next, plan }
}

interface MoveRangeCommandParams {
  fromRange?: IRange
  toRange?: IRange
  unitId?: string
  subUnitId?: string
}

function cloneCell(cell: Nullable<ICellData>): ICellData | null {
  if (!cell) return null
  return structuredClone(cell)
}

function buildCellMatrixObject(
  range: IRange,
  matrix: readonly (readonly (ICellData | null)[])[],
): Record<number, Record<number, ICellData | null>> {
  const result: Record<number, Record<number, ICellData | null>> = {}
  for (let r = 0; r < matrix.length; r += 1) {
    const rowObj: Record<number, ICellData | null> = {}
    const row = matrix[r]!
    for (let c = 0; c < row.length; c += 1) {
      rowObj[range.startColumn + c] = row[c] ?? null
    }
    result[range.startRow + r] = rowObj
  }
  return result
}

/// Installs all four Excel-parity selection border drag & header resize HUD
/// behaviors onto a Univer sheets instance. Designed for one-line registration
/// in App.tsx: `installBorderDragOps(runtime.univerAPI, runtime.univer)`.
export function installBorderDragOps(
  _univerAPI: UniverRuntime['univerAPI'],
  univer: UniverRuntime['univer'],
): { dispose(): void } {
  const injector = univer.__getInjector()
  const commandService = injector.get(ICommandService)
  const instanceService = injector.get(IUniverInstanceService)
  const selectionsService = injector.get(SheetsSelectionsService)
  const renderManager = injector.get(IRenderManagerService)

  let ctrlHeldAtUp = false
  let shiftHeldAtUp = false
  let pointerDown = false
  let resizeAxis: 'col' | 'row' | null = null
  let resizeStartCoord = 0
  let resizeStartSize = 0
  let dragShiftActive = false

  // Snapshot captured right before MoveRangeCommand executes when Ctrl or Shift is down.
  let pendingCtrlRestore: {
    unitId: string
    subUnitId: string
    fromRange: IRange
    cells: (ICellData | null)[][]
  } | null = null

  let pendingShiftRearrange: {
    unitId: string
    subUnitId: string
    affectedRange: IRange
    cells: (ICellData | null)[][]
    targetRange: IRange
  } | null = null

  // Floating HUD and Shift+drag insertion-line indicator elements.
  const hud = typeof document !== 'undefined' ? document.createElement('div') : null
  const insertLine = typeof document !== 'undefined' ? document.createElement('div') : null
  if (hud && document.body) {
    hud.className = 'border-drag-hud'
    hud.setAttribute('role', 'status')
    hud.setAttribute('aria-live', 'polite')
    document.body.appendChild(hud)
  }
  if (insertLine && document.body) {
    insertLine.className = 'border-drag-insert-line'
    document.body.appendChild(insertLine)
  }

  const hideOverlays = (): void => {
    hud?.classList.remove('visible')
    insertLine?.classList.remove('visible', 'horizontal', 'vertical')
    resizeAxis = null
    dragShiftActive = false
  }

  const getActiveSheetAndSkeleton = () => {
    const workbook = instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
    const worksheet = workbook?.getActiveSheet()
    if (!workbook || !worksheet) return null
    const render = renderManager.getRenderById(workbook.getUnitId())
    const skeleton = render?.with(SheetSkeletonManagerService)?.getCurrentParam()?.skeleton
    return { workbook, worksheet, render, skeleton }
  }

  const onPointerDown = (event: PointerEvent): void => {
    ctrlHeldAtUp = false
    shiftHeldAtUp = false
    pointerDown = true
    const target = event.target as HTMLElement | null
    const cursor = target ? window.getComputedStyle(target).cursor : ''
    const ctx = getActiveSheetAndSkeleton()

    if (cursor === 'col-resize' || cursor === 'ew-resize') {
      resizeAxis = 'col'
      resizeStartCoord = event.clientX
      const col = selectionsService.getCurrentLastSelection()?.range.startColumn ?? 0
      resizeStartSize = ctx?.worksheet.getColumnWidth(col) ?? 73
    } else if (cursor === 'row-resize' || cursor === 'ns-resize') {
      resizeAxis = 'row'
      resizeStartCoord = event.clientY
      const row = selectionsService.getCurrentLastSelection()?.range.startRow ?? 0
      resizeStartSize = ctx?.worksheet.getRowHeight(row) ?? 20
    } else {
      resizeAxis = null
    }
  }

  const onPointerMove = (event: PointerEvent): void => {
    if (!pointerDown) return

    // Live header resize tooltip HUD
    if (resizeAxis && hud) {
      const delta =
        resizeAxis === 'col' ? event.clientX - resizeStartCoord : event.clientY - resizeStartCoord
      const livePx = Math.max(0, resizeStartSize + delta)
      hud.textContent = formatHeaderResizeTooltip(resizeAxis, livePx)
      hud.style.left = `${event.clientX + 14}px`
      hud.style.top = `${Math.max(8, event.clientY - 28)}px`
      hud.classList.add('visible')
      return
    }

    // Shift+drag insertion-line indicator
    if (event.shiftKey && insertLine && !resizeAxis) {
      const target = event.target as HTMLElement | null
      if (target?.tagName === 'CANVAS') {
        dragShiftActive = true
        const selection = selectionsService.getCurrentLastSelection()?.range
        if (selection) {
          const isVerticalBand =
            selection.endRow - selection.startRow >= selection.endColumn - selection.startColumn
          insertLine.classList.add('visible')
          insertLine.classList.toggle('vertical', isVerticalBand)
          insertLine.classList.toggle('horizontal', !isVerticalBand)
          if (isVerticalBand) {
            insertLine.style.left = `${event.clientX}px`
            insertLine.style.top = `${Math.max(0, event.clientY - 40)}px`
            insertLine.style.height = '80px'
            insertLine.style.width = ''
          } else {
            insertLine.style.left = `${Math.max(0, event.clientX - 60)}px`
            insertLine.style.top = `${event.clientY}px`
            insertLine.style.width = '120px'
            insertLine.style.height = ''
          }
        }
      }
    } else if (dragShiftActive) {
      insertLine?.classList.remove('visible', 'horizontal', 'vertical')
      dragShiftActive = false
    }
  }

  const onPointerUp = (event: PointerEvent): void => {
    ctrlHeldAtUp = event.ctrlKey || event.metaKey
    shiftHeldAtUp = event.shiftKey
    pointerDown = false
    hideOverlays()
  }

  const onDoubleClick = (event: MouseEvent): void => {
    const target = event.target as HTMLElement | null
    if (!target || target.tagName !== 'CANVAS') return
    const ctx = getActiveSheetAndSkeleton()
    if (!ctx?.skeleton) return
    const selection = selectionsService.getCurrentLastSelection()
    if (!selection) return

    const canvasRect = target.getBoundingClientRect()
    const { startRow, endRow, startColumn, endColumn } = selection.range
    const topLeft = ctx.skeleton.getCellWithCoordByIndex(startRow, startColumn)
    const bottomRight = ctx.skeleton.getCellWithCoordByIndex(endRow, endColumn)
    if (!topLeft || !bottomRight) return

    const rect: ScreenRect = {
      left: canvasRect.left + topLeft.startX,
      top: canvasRect.top + topLeft.startY,
      right: canvasRect.left + bottomRight.endX,
      bottom: canvasRect.top + bottomRight.endY,
    }
    const edge = detectSelectionBorderEdge(rect, { x: event.clientX, y: event.clientY })
    if (!edge) return

    const anchorRow = selection.primary?.actualRow ?? startRow
    const anchorCol = selection.primary?.actualColumn ?? startColumn
    const maxRow = Math.max(0, ctx.worksheet.getRowCount() - 1)
    const maxCol = Math.max(0, ctx.worksheet.getColumnCount() - 1)

    const dest = computeEdgeJumpTarget(anchorRow, anchorCol, edge, maxRow, maxCol, (r, c) =>
      excelCellHasValue(ctx.worksheet.getCellRaw(r, c) ?? null),
    )
    if (dest.row === anchorRow && dest.col === anchorCol) return

    event.preventDefault()
    event.stopPropagation()

    const destRange: IRange = {
      startRow: dest.row,
      endRow: dest.row,
      startColumn: dest.col,
      endColumn: dest.col,
      rangeType: RANGE_TYPE.NORMAL,
    }
    void commandService.executeCommand(SetSelectionsOperation.id, {
      unitId: ctx.workbook.getUnitId(),
      subUnitId: ctx.worksheet.getSheetId(),
      type: SelectionMoveType.MOVE_END,
      selections: [
        {
          range: destRange,
          primary: {
            startRow: dest.row,
            endRow: dest.row,
            startColumn: dest.col,
            endColumn: dest.col,
            actualRow: dest.row,
            actualColumn: dest.col,
            isMerged: false,
            isMergedMainCell: false,
          },
          style: null,
        },
      ],
    })
    void commandService.executeCommand(ScrollToCellOperation.id, { range: destRange })
  }

  // Intercept MoveRangeCommand for Ctrl+drag (copy) and Shift+drag (insert & shift).
  const beforeDisposer = commandService.beforeCommandExecuted((command) => {
    if (command.id !== MoveRangeCommand.id) return
    const params = command.params as MoveRangeCommandParams | undefined
    if (!params?.fromRange || !params?.toRange) return
    const workbook = params.unitId
      ? instanceService.getUnit<Workbook>(params.unitId, UniverInstanceType.UNIVER_SHEET)
      : instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
    const worksheet = params.subUnitId
      ? workbook?.getSheetBySheetId(params.subUnitId)
      : workbook?.getActiveSheet()
    if (!workbook || !worksheet) return

    const unitId = workbook.getUnitId()
    const subUnitId = worksheet.getSheetId()
    const { fromRange, toRange } = params

    if (ctrlHeldAtUp) {
      const cells: (ICellData | null)[][] = []
      for (let r = fromRange.startRow; r <= fromRange.endRow; r += 1) {
        const rowCells: (ICellData | null)[] = []
        for (let c = fromRange.startColumn; c <= fromRange.endColumn; c += 1) {
          rowCells.push(cloneCell(worksheet.getCellRaw(r, c)))
        }
        cells.push(rowCells)
      }
      pendingCtrlRestore = { unitId, subUnitId, fromRange, cells }
      pendingShiftRearrange = null
    } else if (shiftHeldAtUp) {
      const plan = computeShiftInsertPlan(fromRange, toRange.startRow, toRange.startColumn)
      const { affectedRange } = plan
      const affectedHeight = affectedRange.endRow - affectedRange.startRow + 1
      const affectedWidth = affectedRange.endColumn - affectedRange.startColumn + 1
      const localGrid: (ICellData | null)[][] = []
      for (let r = 0; r < affectedHeight; r += 1) {
        const rowCells: (ICellData | null)[] = []
        for (let c = 0; c < affectedWidth; c += 1) {
          rowCells.push(
            cloneCell(
              worksheet.getCellRaw(affectedRange.startRow + r, affectedRange.startColumn + c),
            ),
          )
        }
        localGrid.push(rowCells)
      }
      const localSource: IRange = {
        startRow: fromRange.startRow - affectedRange.startRow,
        endRow: fromRange.endRow - affectedRange.startRow,
        startColumn: fromRange.startColumn - affectedRange.startColumn,
        endColumn: fromRange.endColumn - affectedRange.startColumn,
      }
      const { grid: shifted } = applyShiftInsertOnMatrix(
        localGrid,
        localSource,
        toRange.startRow - affectedRange.startRow,
        toRange.startColumn - affectedRange.startColumn,
        plan.axis,
      )
      pendingShiftRearrange = {
        unitId,
        subUnitId,
        affectedRange,
        cells: shifted,
        targetRange: plan.targetRange,
      }
      pendingCtrlRestore = null
    }
  })

  const afterDisposer = commandService.onCommandExecuted((command) => {
    if (command.id !== MoveRangeCommand.id) return
    if (pendingCtrlRestore) {
      const restore = pendingCtrlRestore
      pendingCtrlRestore = null
      ctrlHeldAtUp = false
      void commandService.executeCommand(SetRangeValuesCommand.id, {
        unitId: restore.unitId,
        subUnitId: restore.subUnitId,
        range: restore.fromRange,
        value: buildCellMatrixObject(restore.fromRange, restore.cells),
      })
    } else if (pendingShiftRearrange) {
      const rearrange = pendingShiftRearrange
      pendingShiftRearrange = null
      shiftHeldAtUp = false
      void commandService.executeCommand(SetRangeValuesCommand.id, {
        unitId: rearrange.unitId,
        subUnitId: rearrange.subUnitId,
        range: rearrange.affectedRange,
        value: buildCellMatrixObject(rearrange.affectedRange, rearrange.cells),
      })
    }
  })

  window.addEventListener('pointerdown', onPointerDown, true)
  window.addEventListener('pointermove', onPointerMove, true)
  window.addEventListener('pointerup', onPointerUp, true)
  window.addEventListener('pointercancel', hideOverlays, true)
  window.addEventListener('dblclick', onDoubleClick, true)

  return {
    dispose() {
      beforeDisposer.dispose()
      afterDisposer.dispose()
      window.removeEventListener('pointerdown', onPointerDown, true)
      window.removeEventListener('pointermove', onPointerMove, true)
      window.removeEventListener('pointerup', onPointerUp, true)
      window.removeEventListener('pointercancel', hideOverlays, true)
      window.removeEventListener('dblclick', onDoubleClick, true)
      hud?.remove()
      insertLine?.remove()
    },
  }
}
