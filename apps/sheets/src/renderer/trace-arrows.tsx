/// Formula auditing overlays: Trace Precedents / Dependents (single-level,
/// multi-level recursive, and cross-sheet dashed arrows with worksheet icon
/// + Go To reference picker). References are parsed out of formula text (same
/// tokenizer as the streaming closure) and drawn as arrows in float DOM layers
/// anchored to cell ranges, so they scroll and zoom with the grid.

import { useState } from 'react'

import { columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'
import { qualifierMatches } from '@genoffice/xlsx-gateway/gateway/xlsx-structure'

import type { createUniver } from './create-univer'
import { parseFormulaReferences } from './formula-closure'
import { useModalDialog } from './modal-dialog'

type UniverRuntime = ReturnType<typeof createUniver>
type ActiveWorkbook = NonNullable<ReturnType<UniverRuntime['univerAPI']['getActiveWorkbook']>>
type UniverWorksheet = NonNullable<ReturnType<ActiveWorkbook['getActiveSheet']>>

interface Disposable {
  dispose(): void
}

export interface CellArea {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

export interface CellPoint {
  readonly row: number
  readonly column: number
}

export interface SheetBounds {
  readonly lastRow: number
  readonly lastColumn: number
  readonly maxRows: number
  readonly maxColumns: number
}

export interface CrossSheetTraceRef {
  readonly sheetName: string
  readonly area: CellArea
  readonly displayRef: string
  readonly direction: 'precedent' | 'dependent'
  /// The cell on the active sheet where the dashed black cross-sheet arrow anchors.
  readonly anchor: CellPoint
}

export interface PrecedentResult {
  /// Same-sheet referenced ranges, deduped, in formula order.
  readonly areas: CellArea[]
  /// References that resolve to another sheet — counted, not drawn as blue arrows.
  readonly offSheet: number
  /// Concrete cross-sheet references extracted from the formula.
  readonly crossSheetRefs: CrossSheetTraceRef[]
}

function unquoteQualifier(qualifier: string): string {
  const trimmed = qualifier.trim()
  if (trimmed.startsWith("'") && trimmed.endsWith("'")) {
    return trimmed.slice(1, -1).replace(/''/g, "'")
  }
  return trimmed
}

function formatCrossSheetRef(sheetName: string, area: CellArea): string {
  const quoted = /[^A-Za-z0-9_]/.test(sheetName) ? `'${sheetName.replace(/'/g, "''")}'` : sheetName
  const start = `${columnLabel(area.startColumn)}${area.startRow + 1}`
  if (area.startRow === area.endRow && area.startColumn === area.endColumn) {
    return `${quoted}!${start}`
  }
  const end = `${columnLabel(area.endColumn)}${area.endRow + 1}`
  return `${quoted}!${start}:${end}`
}

export function collectPrecedents(
  formula: string,
  sheetName: string,
  bounds: SheetBounds,
  anchor: CellPoint = { row: 0, column: 0 },
): PrecedentResult {
  const areas: CellArea[] = []
  const seen = new Set<string>()
  const crossSheetRefs: CrossSheetTraceRef[] = []
  const seenCross = new Set<string>()
  let offSheet = 0
  for (const reference of parseFormulaReferences(formula)) {
    const area: CellArea = {
      startRow: Math.max(reference.token.startRow ?? 0, 0),
      endRow: Math.min(reference.token.endRow ?? Math.max(bounds.lastRow, 0), bounds.maxRows - 1),
      startColumn: Math.max(reference.token.startColumn ?? 0, 0),
      endColumn: Math.min(
        reference.token.endColumn ?? Math.max(bounds.lastColumn, 0),
        bounds.maxColumns - 1,
      ),
    }
    if (reference.qualifier !== undefined && !qualifierMatches(reference.qualifier, sheetName)) {
      offSheet += 1
      const targetSheet = unquoteQualifier(reference.qualifier)
      const displayRef = formatCrossSheetRef(targetSheet, area)
      const crossKey = `${anchor.row}:${anchor.column}:${displayRef}`
      if (!seenCross.has(crossKey)) {
        seenCross.add(crossKey)
        crossSheetRefs.push({
          sheetName: targetSheet,
          area,
          displayRef,
          direction: 'precedent',
          anchor,
        })
      }
      continue
    }
    // Whole row/column references clamp to the used range so the overlay
    // stays finite; explicit refs clamp only to the sheet extent.
    if (area.endRow < area.startRow || area.endColumn < area.startColumn) continue
    const key = `${area.startRow}:${area.startColumn}:${area.endRow}:${area.endColumn}`
    if (seen.has(key)) continue
    seen.add(key)
    areas.push(area)
  }
  return { areas, offSheet, crossSheetRefs }
}

type CellDataMatrix = Record<
  number,
  | Record<
      number,
      | {
          readonly f?: unknown
        }
      | null
      | undefined
    >
  | null
  | undefined
>

export interface DependentsSource {
  readonly sheets: Record<
    string,
    | {
        readonly name?: string | undefined
        readonly cellData?: CellDataMatrix | undefined
      }
    | undefined
  >
}

export interface DependentResult {
  /// Formula cells on the active sheet that read the target cell.
  readonly cells: CellPoint[]
  /// Dependent formulas living on other sheets — counted, not drawn as blue arrows.
  readonly offSheet: number
  /// Concrete cross-sheet dependent cells that reference the target cell.
  readonly crossSheetRefs: CrossSheetTraceRef[]
}

export function collectDependents(
  source: DependentsSource,
  activeSheetName: string,
  target: CellPoint,
): DependentResult {
  const cells: CellPoint[] = []
  const crossSheetRefs: CrossSheetTraceRef[] = []
  let offSheet = 0
  for (const sheet of Object.values(source.sheets)) {
    if (!sheet?.cellData) continue
    const onActiveSheet = sheet.name === activeSheetName
    for (const [rowKey, rowCells] of Object.entries(sheet.cellData)) {
      for (const [columnKey, cell] of Object.entries(rowCells ?? {})) {
        const formula = cell?.f
        if (typeof formula !== 'string' || !formula.startsWith('=')) continue
        const row = Number(rowKey)
        const column = Number(columnKey)
        if (onActiveSheet && row === target.row && column === target.column) continue
        if (!formulaReadsCell(formula, onActiveSheet, activeSheetName, target)) continue
        if (onActiveSheet) {
          cells.push({ row, column })
        } else {
          offSheet += 1
          const sheetName = sheet.name ?? 'Sheet'
          const area: CellArea = {
            startRow: row,
            endRow: row,
            startColumn: column,
            endColumn: column,
          }
          crossSheetRefs.push({
            sheetName,
            area,
            displayRef: formatCrossSheetRef(sheetName, area),
            direction: 'dependent',
            anchor: target,
          })
        }
      }
    }
  }
  return { cells, offSheet, crossSheetRefs }
}

function formulaReadsCell(
  formula: string,
  onActiveSheet: boolean,
  activeSheetName: string,
  target: CellPoint,
): boolean {
  for (const reference of parseFormulaReferences(formula)) {
    const targetsActiveSheet =
      reference.qualifier === undefined
        ? onActiveSheet
        : qualifierMatches(reference.qualifier, activeSheetName)
    if (!targetsActiveSheet) continue
    const { token } = reference
    if (
      (token.startRow ?? 0) <= target.row &&
      target.row <= (token.endRow ?? Number.MAX_SAFE_INTEGER) &&
      (token.startColumn ?? 0) <= target.column &&
      target.column <= (token.endColumn ?? Number.MAX_SAFE_INTEGER)
    ) {
      return true
    }
  }
  return false
}

export interface TraceArrow {
  readonly from: CellPoint
  readonly to: CellPoint
}

export interface MultiLevelTraceResult {
  /// Number of hops actually expanded (1..depth).
  readonly levels: number
  /// Deduped same-sheet arrows across all expanded levels.
  readonly arrows: TraceArrow[]
  /// Deduped same-sheet highlighted range boxes (multi-cell precedents).
  readonly highlights: CellArea[]
  /// Cross-sheet references encountered at any expanded level.
  readonly crossSheetRefs: CrossSheetTraceRef[]
  /// Total count of off-sheet references encountered.
  readonly offSheet: number
}

function formulaAt(source: DependentsSource, sheetName: string, point: CellPoint): string | null {
  for (const sheet of Object.values(source.sheets)) {
    if (sheet?.name !== sheetName || !sheet.cellData) continue
    const f = sheet.cellData[point.row]?.[point.column]?.f
    return typeof f === 'string' && f.startsWith('=') ? f : null
  }
  return null
}

/// Multi-level recursive Trace Precedents: clicking Trace Precedents 1st, 2nd,
/// 3rd time expands precedents of precedents up to `depth` hops on the active
/// sheet (with cycle detection) and collects cross-sheet references at every hop.
export function collectPrecedentsMultiLevel(
  source: DependentsSource,
  activeSheetName: string,
  target: CellPoint,
  bounds: SheetBounds,
  depth = 1,
): MultiLevelTraceResult {
  const maxDepth = Math.max(1, Math.min(depth, 16))
  const arrows: TraceArrow[] = []
  const highlights: CellArea[] = []
  const crossSheetRefs: CrossSheetTraceRef[] = []
  const seenArrows = new Set<string>()
  const seenHighlights = new Set<string>()
  const seenCross = new Set<string>()
  const visited = new Set<string>([`${target.row}:${target.column}`])
  let frontier: CellPoint[] = [target]
  let offSheet = 0
  let levels = 0

  for (let hop = 0; hop < maxDepth && frontier.length > 0; hop += 1) {
    const nextFrontier: CellPoint[] = []
    let foundAnyAtHop = false
    for (const current of frontier) {
      const formula = formulaAt(source, activeSheetName, current)
      if (!formula) continue
      const result = collectPrecedents(formula, activeSheetName, bounds, current)
      offSheet += result.offSheet
      for (const ref of result.crossSheetRefs) {
        const key = `${ref.anchor.row}:${ref.anchor.column}:${ref.displayRef}`
        if (!seenCross.has(key)) {
          seenCross.add(key)
          crossSheetRefs.push(ref)
          foundAnyAtHop = true
        }
      }
      for (const area of result.areas) {
        const from: CellPoint = { row: area.startRow, column: area.startColumn }
        const arrowKey = `${from.row}:${from.column}->${current.row}:${current.column}`
        if (!seenArrows.has(arrowKey)) {
          seenArrows.add(arrowKey)
          arrows.push({ from, to: current })
          foundAnyAtHop = true
        }
        const multiCell = area.endRow > area.startRow || area.endColumn > area.startColumn
        if (multiCell) {
          const areaKey = `${area.startRow}:${area.startColumn}:${area.endRow}:${area.endColumn}`
          if (!seenHighlights.has(areaKey)) {
            seenHighlights.add(areaKey)
            highlights.push(area)
          }
        }
        // Expand every cell in the referenced area (capped per area to avoid huge loops).
        const cellCount =
          (area.endRow - area.startRow + 1) * (area.endColumn - area.startColumn + 1)
        const expandLimit = Math.min(cellCount, 500)
        let expanded = 0
        for (let r = area.startRow; r <= area.endRow && expanded < expandLimit; r += 1) {
          for (let c = area.startColumn; c <= area.endColumn && expanded < expandLimit; c += 1) {
            expanded += 1
            const cellKey = `${r}:${c}`
            if (visited.has(cellKey)) continue
            visited.add(cellKey)
            if (formulaAt(source, activeSheetName, { row: r, column: c })) {
              nextFrontier.push({ row: r, column: c })
            }
          }
        }
      }
    }
    if (foundAnyAtHop) levels = hop + 1
    frontier = nextFrontier
  }

  return { levels, arrows, highlights, crossSheetRefs, offSheet }
}

/// Multi-level recursive Trace Dependents: clicking Trace Dependents 1st, 2nd,
/// 3rd time expands dependents of dependents up to `depth` hops on the active
/// sheet (with cycle detection) and collects cross-sheet dependents at every hop.
export function collectDependentsMultiLevel(
  source: DependentsSource,
  activeSheetName: string,
  target: CellPoint,
  depth = 1,
): MultiLevelTraceResult {
  const maxDepth = Math.max(1, Math.min(depth, 16))
  const arrows: TraceArrow[] = []
  const crossSheetRefs: CrossSheetTraceRef[] = []
  const seenArrows = new Set<string>()
  const seenCross = new Set<string>()
  const visited = new Set<string>([`${target.row}:${target.column}`])
  let frontier: CellPoint[] = [target]
  let offSheet = 0
  let levels = 0

  for (let hop = 0; hop < maxDepth && frontier.length > 0; hop += 1) {
    const nextFrontier: CellPoint[] = []
    let foundAnyAtHop = false
    for (const current of frontier) {
      const result = collectDependents(source, activeSheetName, current)
      offSheet += result.offSheet
      for (const ref of result.crossSheetRefs) {
        const key = `${ref.anchor.row}:${ref.anchor.column}:${ref.displayRef}`
        if (!seenCross.has(key)) {
          seenCross.add(key)
          crossSheetRefs.push(ref)
          foundAnyAtHop = true
        }
      }
      for (const cell of result.cells) {
        const arrowKey = `${current.row}:${current.column}->${cell.row}:${cell.column}`
        if (!seenArrows.has(arrowKey)) {
          seenArrows.add(arrowKey)
          arrows.push({ from: current, to: cell })
          foundAnyAtHop = true
        }
        const cellKey = `${cell.row}:${cell.column}`
        if (!visited.has(cellKey)) {
          visited.add(cellKey)
          nextFrontier.push(cell)
        }
      }
    }
    if (foundAnyAtHop) levels = hop + 1
    frontier = nextFrontier
  }

  return { levels, arrows, highlights: [], crossSheetRefs, offSheet }
}

export interface CrossSheetTraceOptions {
  readonly refs: readonly CrossSheetTraceRef[]
  readonly onOpenPicker?: (refs: readonly CrossSheetTraceRef[], anchor: CellPoint) => void
}

const ARROW_COLOR = '#1f5aa8'
const CROSS_SHEET_COLOR = '#222222'

/// Installs one float layer per arrow (spanning the from->to bounding box)
/// plus a border box per highlighted range, and optional Excel-style dashed
/// black cross-sheet arrows with a small worksheet icon (double-click opens
/// the Go To cross-sheet picker).
export function installTraceArrows(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  arrows: readonly TraceArrow[],
  highlights: readonly CellArea[],
  idPrefix: string,
  crossSheet?: CrossSheetTraceOptions,
): Disposable[] {
  const disposables: Disposable[] = []
  highlights.forEach((area, index) => {
    const key = `${idPrefix}-box-${index}`
    disposables.push(
      runtime.univerAPI.registerComponent(key, () => <div className="trace-precedent-box" />),
    )
    const floating = worksheet.addFloatDomToRange(
      worksheet.getRange(
        area.startRow,
        area.startColumn,
        area.endRow - area.startRow + 1,
        area.endColumn - area.startColumn + 1,
      ),
      { componentKey: key, allowTransform: false, eventPassThrough: true },
      {},
      key,
    )
    if (floating) disposables.push(floating)
  })
  arrows.forEach((arrow, index) => {
    if (arrow.from.row === arrow.to.row && arrow.from.column === arrow.to.column) return
    const box = {
      startRow: Math.min(arrow.from.row, arrow.to.row),
      endRow: Math.max(arrow.from.row, arrow.to.row),
      startColumn: Math.min(arrow.from.column, arrow.to.column),
      endColumn: Math.max(arrow.from.column, arrow.to.column),
    }
    const centerX = axisCenters(box.startColumn, box.endColumn, (i) => worksheet.getColumnWidth(i))
    const centerY = axisCenters(box.startRow, box.endRow, (i) => worksheet.getRowHeight(i))
    const geometry = {
      width: centerX.total,
      height: centerY.total,
      x1: centerX.at(arrow.from.column),
      y1: centerY.at(arrow.from.row),
      x2: centerX.at(arrow.to.column),
      y2: centerY.at(arrow.to.row),
    }
    const key = `${idPrefix}-arrow-${index}`
    disposables.push(runtime.univerAPI.registerComponent(key, () => <ArrowGlyph {...geometry} />))
    const floating = worksheet.addFloatDomToRange(
      worksheet.getRange(
        box.startRow,
        box.startColumn,
        box.endRow - box.startRow + 1,
        box.endColumn - box.startColumn + 1,
      ),
      { componentKey: key, allowTransform: false, eventPassThrough: true },
      {},
      key,
    )
    if (floating) disposables.push(floating)
  })

  if (crossSheet && crossSheet.refs.length > 0) {
    // Group cross-sheet refs by anchor cell + direction so each cell gets one dashed arrow + icon.
    const groups = new Map<string, CrossSheetTraceRef[]>()
    for (const ref of crossSheet.refs) {
      const groupKey = `${ref.direction}:${ref.anchor.row}:${ref.anchor.column}`
      const list = groups.get(groupKey)
      if (list) list.push(ref)
      else groups.set(groupKey, [ref])
    }
    let idx = 0
    for (const group of groups.values()) {
      const first = group[0]!
      const anchor = first.anchor
      const isPrecedent = first.direction === 'precedent'
      const iconRow = Math.max(0, anchor.row + (isPrecedent ? -1 : 1))
      const iconCol = Math.max(0, anchor.column + (isPrecedent ? -1 : 1))
      const startRow = Math.min(anchor.row, iconRow)
      const endRow = Math.max(anchor.row, iconRow)
      const startCol = Math.min(anchor.column, iconCol)
      const endCol = Math.max(anchor.column, iconCol)
      const key = `${idPrefix}-cross-${idx}`
      idx += 1
      disposables.push(
        runtime.univerAPI.registerComponent(key, () => (
          <CrossSheetArrowGlyph
            direction={first.direction}
            count={group.length}
            onDoubleClick={() => crossSheet.onOpenPicker?.(group, anchor)}
          />
        )),
      )
      const floating = worksheet.addFloatDomToRange(
        worksheet.getRange(startRow, startCol, endRow - startRow + 1, endCol - startCol + 1),
        { componentKey: key, allowTransform: false, eventPassThrough: false },
        {},
        key,
      )
      if (floating) disposables.push(floating)
    }
  }
  return disposables
}

function axisCenters(
  start: number,
  end: number,
  sizeOf: (index: number) => number,
): { total: number; at: (index: number) => number } {
  const offsets = new Map<number, number>()
  let total = 0
  for (let index = start; index <= end; index += 1) {
    const size = Math.max(sizeOf(index), 1)
    offsets.set(index, total + size / 2)
    total += size
  }
  return { total, at: (index) => offsets.get(index) ?? 0 }
}

function ArrowGlyph({
  width,
  height,
  x1,
  y1,
  x2,
  y2,
}: {
  readonly width: number
  readonly height: number
  readonly x1: number
  readonly y1: number
  readonly x2: number
  readonly y2: number
}): React.JSX.Element {
  const length = Math.hypot(x2 - x1, y2 - y1) || 1
  const ux = (x2 - x1) / length
  const uy = (y2 - y1) / length
  const head = Math.min(9, length / 2)
  const half = head * 0.42
  const baseX = x2 - ux * head
  const baseY = y2 - uy * head
  return (
    <svg
      className="trace-arrow-layer"
      viewBox={`0 0 ${width} ${height}`}
      preserveAspectRatio="none"
      aria-hidden="true"
    >
      <circle cx={x1} cy={y1} r={3} fill={ARROW_COLOR} />
      <line x1={x1} y1={y1} x2={baseX} y2={baseY} stroke={ARROW_COLOR} strokeWidth={1.5} />
      <polygon
        fill={ARROW_COLOR}
        points={
          `${x2},${y2} ` +
          `${baseX - uy * half},${baseY + ux * half} ` +
          `${baseX + uy * half},${baseY - ux * half}`
        }
      />
    </svg>
  )
}

/// Excel's cross-sheet dashed black arrow + small worksheet grid icon.
/// Double-clicking opens the compact Go To cross-sheet reference picker.
function CrossSheetArrowGlyph({
  direction,
  count,
  onDoubleClick,
}: {
  readonly direction: 'precedent' | 'dependent'
  readonly count: number
  readonly onDoubleClick: () => void
}): React.JSX.Element {
  const isPrecedent = direction === 'precedent'
  const x1 = isPrecedent ? 22 : 16
  const y1 = isPrecedent ? 16 : 12
  const x2 = isPrecedent ? 66 : 60
  const y2 = isPrecedent ? 38 : 34
  const iconX = isPrecedent ? 4 : 62
  const iconY = isPrecedent ? 4 : 26
  return (
    <svg
      className="trace-arrow-layer trace-cross-sheet-arrow"
      viewBox="0 0 84 48"
      preserveAspectRatio="none"
      style={{ cursor: 'pointer', pointerEvents: 'auto' }}
      onDoubleClick={(event) => {
        event.stopPropagation()
        onDoubleClick()
      }}
    >
      <title>{`Cross-sheet ${direction} (${count}). Double-click to Go To.`}</title>
      {/* Small worksheet grid icon */}
      <g transform={`translate(${iconX}, ${iconY})`}>
        <rect
          x="0"
          y="0"
          width="16"
          height="14"
          rx="1.5"
          fill="#ffffff"
          stroke={CROSS_SHEET_COLOR}
          strokeWidth="1.2"
        />
        <line x1="0" y1="5" x2="16" y2="5" stroke={CROSS_SHEET_COLOR} strokeWidth="0.9" />
        <line x1="0" y1="9.5" x2="16" y2="9.5" stroke={CROSS_SHEET_COLOR} strokeWidth="0.9" />
        <line x1="5.5" y1="0" x2="5.5" y2="14" stroke={CROSS_SHEET_COLOR} strokeWidth="0.9" />
        <line x1="11" y1="0" x2="11" y2="14" stroke={CROSS_SHEET_COLOR} strokeWidth="0.9" />
      </g>
      {/* Dashed black arrow */}
      <line
        x1={x1}
        y1={y1}
        x2={x2}
        y2={y2}
        stroke={CROSS_SHEET_COLOR}
        strokeWidth="1.5"
        strokeDasharray="4 3"
      />
      <polygon
        fill={CROSS_SHEET_COLOR}
        points={`${x2},${y2} ${x2 - 7},${y2 - 5} ${x2 - 4},${y2 + 2}`}
      />
    </svg>
  )
}

export interface CrossSheetTracePickerProps {
  readonly refs: readonly CrossSheetTraceRef[]
  readonly onGoTo: (ref: CrossSheetTraceRef) => void
  readonly onClose: () => void
}

/// Compact Go To dialog triggered when double-clicking a cross-sheet dashed
/// trace arrow; lets the user jump directly to any referenced sheet and range.
export function CrossSheetTracePicker({
  refs,
  onGoTo,
  onClose,
}: CrossSheetTracePickerProps): React.JSX.Element {
  const [selectedIndex, setSelectedIndex] = useState(0)
  const modal = useModalDialog(onClose)
  const chosen = refs[selectedIndex] ?? refs[0]

  const commit = (): void => {
    if (chosen) onGoTo(chosen)
    onClose()
  }

  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog sheet-tab-dialog"
        role="dialog"
        {...modal}
        aria-label="Go To Cross-Sheet Reference"
        data-testid="cross-sheet-trace-picker"
        onClick={(event) => event.stopPropagation()}
      >
        <header>Go To</header>
        <section className="dialog-body">
          <label className="dialog-span sheet-tab-label">
            Go to:
            <select
              autoFocus
              size={Math.min(8, Math.max(3, refs.length))}
              className="sheet-tab-select"
              value={String(selectedIndex)}
              onChange={(event) => setSelectedIndex(Number(event.target.value))}
              onDoubleClick={commit}
            >
              {refs.map((ref, index) => (
                <option key={`${ref.displayRef}-${index}`} value={String(index)}>
                  {ref.displayRef}
                </option>
              ))}
            </select>
          </label>
        </section>
        <footer className="dialog-actions">
          <button type="button" className="secondary" onClick={onClose}>
            Cancel
          </button>
          <button type="button" className="primary-action" disabled={!chosen} onClick={commit}>
            OK
          </button>
        </footer>
      </div>
    </div>
  )
}
