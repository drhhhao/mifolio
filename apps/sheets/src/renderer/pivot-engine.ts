/// Renderer-side PivotTable analysis engine:
/// - Double-click Drill-Down (`drillDownPivotCell`): extracts exact matching
///   source records and headers for any PivotTable value/subtotal/total cell.
/// - Grid `+/-` Row/Column Group Collapse/Expand (`applyPivotCollapse`,
///   `togglePivotCollapseKey`): collapses multi-level row/column groups while
///   preserving group totals and toggleable `+` / `-` markers.
/// - PivotTable registry & `GETPIVOTDATA` query engine (`registerPivotTable`,
///   `queryGetPivotData`) consumed by `excel-365-functions.ts`.

import { recomputePivotData } from '@genoffice/xlsx-gateway/domain/pivot-engine'
import { groupLabel } from '@genoffice/xlsx-gateway/domain/pivot-grouping'
import type {
  PivotDefinition,
  PivotLayoutLine,
  PivotSharedItem,
} from '@genoffice/xlsx-gateway/gateway/xlsx-pivot'

export type PivotSourceCell = string | number | boolean | null | undefined

export interface PivotDrillDownResult {
  readonly headers: string[]
  readonly rows: PivotSourceCell[][]
  readonly matchCount: number
  readonly suggestedSheetName: string
}

interface AxisPredicate {
  readonly field: number
  readonly key: string
}

/// Case-insensitive pivot bucket key (mirrors `@genoffice/xlsx-gateway/domain/pivot-engine`).
function bucketKey(value: PivotSharedItem | PivotSourceCell): string {
  if (value === null || value === undefined || value === '') return '\u0000blank'
  if (typeof value === 'number') return `n:${value}`
  if (typeof value === 'boolean') return `b:${value}`
  const numeric = Number(value)
  if (String(value).trim() !== '' && Number.isFinite(numeric)) return `n:${numeric}`
  return `s:${String(value).trim().toLowerCase()}`
}

function sourceBucketKey(
  definition: PivotDefinition,
  field: number,
  value: PivotSourceCell,
): string {
  const grouping = definition.fields[field]?.grouping
  return bucketKey(grouping ? groupLabel(grouping, value) : value)
}

function axisLinePredicates(
  definition: PivotDefinition,
  axisFields: readonly number[],
  line: PivotLayoutLine,
): AxisPredicate[] {
  const predicates: AxisPredicate[] = []
  const levels = line.t === 'data' ? axisFields.length : line.depth
  for (let level = 0; level < levels; level += 1) {
    const field = axisFields[level]
    const member = line.members[level]
    if (field === undefined || field === -2 || member === null || member === undefined) continue
    const item = definition.fieldItems[field]?.[member]
    if (!item || item.x === null) continue
    const shared = definition.fields[field]?.sharedItems[item.x]
    if (shared === undefined) continue
    predicates.push({ field, key: bucketKey(shared) })
  }
  return predicates
}

function visibleSourceRows(
  definition: PivotDefinition,
  sourceRows: readonly (readonly PivotSourceCell[])[],
): PivotSourceCell[][] {
  const dataRows = sourceRows.slice(1)
  const axisFieldSet = new Set<number>([
    ...definition.rowFields,
    ...definition.colFields,
    ...definition.pageFields.map((page) => page.field),
  ])
  axisFieldSet.delete(-2)

  const hiddenKeys = new Map<number, Set<string>>()
  for (const field of axisFieldSet) {
    const hidden = new Set<string>()
    for (const item of definition.fieldItems[field] ?? []) {
      if (!item.hidden || item.x === null) continue
      const shared = definition.fields[field]?.sharedItems[item.x]
      if (shared !== undefined) hidden.add(bucketKey(shared))
    }
    if (hidden.size > 0) hiddenKeys.set(field, hidden)
  }

  const pagePredicates: AxisPredicate[] = []
  for (const page of definition.pageFields) {
    if (page.item === null) continue
    const item = definition.fieldItems[page.field]?.[page.item]
    const shared =
      item?.x === null || item === undefined
        ? undefined
        : definition.fields[page.field]?.sharedItems[item.x]
    if (shared !== undefined) {
      pagePredicates.push({ field: page.field, key: bucketKey(shared) })
    }
  }

  return dataRows
    .filter((row) => {
      for (const [field, hidden] of hiddenKeys) {
        if (hidden.has(sourceBucketKey(definition, field, row[field]))) return false
      }
      for (const page of pagePredicates) {
        if (sourceBucketKey(definition, page.field, row[page.field]) !== page.key) return false
      }
      return true
    })
    .map((row) => [...row])
}

/// Extracts the exact source records & header row contributing to the
/// PivotTable data cell at `(rowIdx, colIdx)` (0-based offsets inside the
/// PivotTable's data area). Works for detail cells, subtotals, and grand totals.
export function drillDownPivotCell(
  pivot: PivotDefinition,
  rowIdx: number,
  colIdx: number,
  sourceRows: readonly (readonly PivotSourceCell[])[],
): PivotDrillDownResult {
  const headers = (sourceRows[0] ?? []).map((cell, index) =>
    cell === null || cell === undefined || cell === '' ? `Column${index + 1}` : String(cell),
  )
  const rowLine = pivot.rowLines[rowIdx]
  const colLine = pivot.colLines[colIdx]
  if (!rowLine || !colLine || rowLine.t === 'blank' || colLine.t === 'blank') {
    return { headers, rows: [], matchCount: 0, suggestedSheetName: 'Detail' }
  }

  const predicates = [
    ...axisLinePredicates(pivot, pivot.rowFields, rowLine),
    ...axisLinePredicates(pivot, pivot.colFields, colLine),
  ]
  const visible = visibleSourceRows(pivot, sourceRows)
  const matched = visible.filter((row) =>
    predicates.every(
      (predicate) =>
        sourceBucketKey(pivot, predicate.field, row[predicate.field]) === predicate.key,
    ),
  )

  const labelParts: string[] = []
  for (const predicate of predicates.slice(0, 2)) {
    const fieldName = pivot.fields[predicate.field]?.name
    const raw = predicate.key.startsWith('s:')
      ? predicate.key.slice(2)
      : predicate.key.startsWith('n:')
        ? predicate.key.slice(2)
        : predicate.key
    if (fieldName && raw) labelParts.push(raw)
  }
  const suffix = labelParts.length > 0 ? labelParts.join('_') : 'Detail'
  const sanitized = `Detail_${suffix}`.replace(/[\\/?*[\]:]/g, '_').slice(0, 31)

  return {
    headers,
    rows: matched,
    matchCount: matched.length,
    suggestedSheetName: sanitized,
  }
}

// ─── Grid +/- Row/Column Group Collapse & Expand ───────────────────────────

export interface PivotCollapseMarker {
  /// Axis line index in the visible (post-collapse) output.
  readonly lineIndex: number
  /// Stable collapse key (`row:<level>:<path>` or `col:<level>:<path>`).
  readonly key: string
  /// Grouping level (0 = outermost parent field).
  readonly level: number
  readonly collapsed: boolean
  readonly symbol: '+' | '-'
}

export interface PivotCollapsedView {
  readonly rowLines: readonly PivotLayoutLine[]
  readonly colLines: readonly PivotLayoutLine[]
  readonly data: readonly (readonly (number | null)[])[]
  readonly rowMarkers: readonly PivotCollapseMarker[]
  readonly colMarkers: readonly PivotCollapseMarker[]
}

export function togglePivotCollapseKey(
  collapsedKeys: ReadonlySet<string> | undefined,
  key: string,
): Set<string> {
  const next = new Set(collapsedKeys ?? [])
  if (next.has(key)) next.delete(key)
  else next.add(key)
  return next
}

function linePrefixKey(
  axis: 'row' | 'col',
  definition: PivotDefinition,
  axisFields: readonly number[],
  line: PivotLayoutLine,
  level: number,
): string | null {
  const parts: string[] = []
  for (let i = 0; i <= level; i += 1) {
    const field = axisFields[i]
    const member = line.members[i]
    if (field === undefined || field === -2 || member === null || member === undefined) return null
    const item = definition.fieldItems[field]?.[member]
    const shared =
      item?.x === null || item === undefined
        ? undefined
        : definition.fields[field]?.sharedItems[item.x]
    parts.push(shared === undefined ? String(member) : bucketKey(shared))
  }
  return `${axis}:${level}:${parts.join('|')}`
}

function dimensionDepth(axisFields: readonly number[]): number {
  return axisFields.filter((field) => field >= 0).length
}

interface AxisCollapseResult {
  readonly keptIndices: number[]
  readonly lines: PivotLayoutLine[]
  readonly markers: PivotCollapseMarker[]
  /// For synthetic summary lines (when a collapsed group had no explicit subtotal
  /// line), maps kept position -> original detail indices to aggregate.
  readonly syntheticSummaryOf: Map<number, number[]>
}

function collapseAxis(
  axis: 'row' | 'col',
  definition: PivotDefinition,
  axisFields: readonly number[],
  lines: readonly PivotLayoutLine[],
  collapsedKeys: ReadonlySet<string>,
): AxisCollapseResult {
  const dimCount = dimensionDepth(axisFields)
  if (dimCount <= 1) {
    return {
      keptIndices: lines.map((_, idx) => idx),
      lines: [...lines],
      markers: [],
      syntheticSummaryOf: new Map(),
    }
  }

  // Track which parent groups have an explicit subtotal line in the layout.
  const subtotalIndexByKey = new Map<string, number>()
  lines.forEach((line, idx) => {
    if (line.t === 'subtotal' && line.depth > 0 && line.depth < dimCount) {
      const key = linePrefixKey(axis, definition, axisFields, line, line.depth - 1)
      if (key) subtotalIndexByKey.set(key, idx)
    }
  })

  const keptIndices: number[] = []
  const keptLines: PivotLayoutLine[] = []
  const markers: PivotCollapseMarker[] = []
  const syntheticSummaryOf = new Map<number, number[]>()
  const emittedCollapsedGroup = new Set<string>()
  const emittedExpandedMarker = new Set<string>()

  for (let idx = 0; idx < lines.length; idx += 1) {
    const line = lines[idx]!
    if (line.t === 'grand' || line.t === 'blank') {
      keptIndices.push(idx)
      keptLines.push(line)
      continue
    }

    // Determine whether any ancestor group of this line is collapsed.
    let collapsedAncestor: { level: number; key: string } | null = null
    const maxParentLevel = line.t === 'subtotal' ? Math.max(0, line.depth - 1) : dimCount - 1
    for (let level = 0; level < maxParentLevel; level += 1) {
      const key = linePrefixKey(axis, definition, axisFields, line, level)
      if (key && collapsedKeys.has(key)) {
        collapsedAncestor = { level, key }
        break
      }
    }

    // A subtotal line whose own group is collapsed stays visible with a `+` marker.
    if (!collapsedAncestor && line.t === 'subtotal' && line.depth > 0 && line.depth < dimCount) {
      const ownLevel = line.depth - 1
      const ownKey = linePrefixKey(axis, definition, axisFields, line, ownLevel)
      if (ownKey && collapsedKeys.has(ownKey)) {
        const outIdx = keptLines.length
        keptIndices.push(idx)
        keptLines.push(line)
        markers.push({
          lineIndex: outIdx,
          key: ownKey,
          level: ownLevel,
          collapsed: true,
          symbol: '+',
        })
        emittedCollapsedGroup.add(ownKey)
        continue
      }
    }

    if (collapsedAncestor) {
      // If the collapsed group has an explicit subtotal line elsewhere, skip detail lines.
      if (subtotalIndexByKey.has(collapsedAncestor.key)) continue
      // Otherwise, synthesize one summary line from all detail lines in this group.
      if (!emittedCollapsedGroup.has(collapsedAncestor.key)) {
        emittedCollapsedGroup.add(collapsedAncestor.key)
        const groupDetails: number[] = []
        for (let scan = idx; scan < lines.length; scan += 1) {
          const candidate = lines[scan]!
          if (candidate.t !== 'data') continue
          const candidateKey = linePrefixKey(
            axis,
            definition,
            axisFields,
            candidate,
            collapsedAncestor.level,
          )
          if (candidateKey === collapsedAncestor.key) groupDetails.push(scan)
        }
        const outIdx = keptLines.length
        keptIndices.push(idx)
        keptLines.push({
          t: 'subtotal',
          depth: collapsedAncestor.level + 1,
          members: line.members.map((m, i) => (i <= collapsedAncestor!.level ? m : null)),
          dataField: line.dataField,
        })
        syntheticSummaryOf.set(outIdx, groupDetails)
        markers.push({
          lineIndex: outIdx,
          key: collapsedAncestor.key,
          level: collapsedAncestor.level,
          collapsed: true,
          symbol: '+',
        })
      }
      continue
    }

    // Visible line: attach `-` toggle markers on the first appearance of each expanded parent group.
    const outIdx = keptLines.length
    keptIndices.push(idx)
    keptLines.push(line)
    if (line.t === 'data') {
      for (let level = 0; level < dimCount - 1; level += 1) {
        const key = linePrefixKey(axis, definition, axisFields, line, level)
        if (key && !emittedExpandedMarker.has(key)) {
          emittedExpandedMarker.add(key)
          markers.push({
            lineIndex: outIdx,
            key,
            level,
            collapsed: false,
            symbol: '-',
          })
        }
      }
    }
  }

  return { keptIndices, lines: keptLines, markers, syntheticSummaryOf }
}

/// Computes the PivotTable grid with `+/-` row and column group collapse applied.
export function applyPivotCollapse(
  definition: PivotDefinition,
  sourceRows: readonly (readonly PivotSourceCell[])[],
  collapsedKeys?: ReadonlySet<string>,
): PivotCollapsedView {
  const full = recomputePivotData(definition, sourceRows)
  const keys = collapsedKeys ?? new Set<string>()
  const rowCollapse = collapseAxis(
    'row',
    definition,
    definition.rowFields,
    definition.rowLines,
    keys,
  )
  const colCollapse = collapseAxis(
    'col',
    definition,
    definition.colFields,
    definition.colLines,
    keys,
  )

  const sumCells = (rowIdxs: readonly number[], colIdxs: readonly number[]): number | null => {
    let total = 0
    let any = false
    for (const r of rowIdxs) {
      for (const c of colIdxs) {
        const val = full.data[r]?.[c]
        if (typeof val === 'number' && Number.isFinite(val)) {
          total += val
          any = true
        }
      }
    }
    return any ? total : null
  }

  const data: (number | null)[][] = rowCollapse.keptIndices.map((origRow, outRow) => {
    const rowGroup = rowCollapse.syntheticSummaryOf.get(outRow)
    return colCollapse.keptIndices.map((origCol, outCol) => {
      const colGroup = colCollapse.syntheticSummaryOf.get(outCol)
      if (!rowGroup && !colGroup) return full.data[origRow]?.[origCol] ?? null
      return sumCells(rowGroup ?? [origRow], colGroup ?? [origCol])
    })
  })

  return {
    rowLines: rowCollapse.lines,
    colLines: colCollapse.lines,
    data,
    rowMarkers: rowCollapse.markers,
    colMarkers: colCollapse.markers,
  }
}

// ─── PivotTable Registry & GETPIVOTDATA Query Engine ───────────────────────

export interface PivotOutputBounds {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

export interface RegisteredPivotTable {
  readonly sheetId: string
  readonly sheetName: string
  readonly outputBounds: PivotOutputBounds
  readonly definition: PivotDefinition
  readonly sourceRows: readonly (readonly PivotSourceCell[])[]
}

const registeredPivots: RegisteredPivotTable[] = []

export function registerPivotTable(entry: RegisteredPivotTable): void {
  const index = registeredPivots.findIndex(
    (candidate) =>
      candidate.sheetId === entry.sheetId &&
      candidate.outputBounds.startRow === entry.outputBounds.startRow &&
      candidate.outputBounds.startColumn === entry.outputBounds.startColumn,
  )
  if (index >= 0) registeredPivots[index] = entry
  else registeredPivots.push(entry)
}

export function unregisterPivotTable(
  sheetId: string,
  startRow?: number,
  startColumn?: number,
): void {
  for (let i = registeredPivots.length - 1; i >= 0; i -= 1) {
    const entry = registeredPivots[i]!
    if (entry.sheetId !== sheetId) continue
    if (
      startRow !== undefined &&
      startColumn !== undefined &&
      (entry.outputBounds.startRow !== startRow || entry.outputBounds.startColumn !== startColumn)
    ) {
      continue
    }
    registeredPivots.splice(i, 1)
  }
}

export function clearRegisteredPivotTables(): void {
  registeredPivots.length = 0
}

export function listRegisteredPivotTables(): readonly RegisteredPivotTable[] {
  return registeredPivots
}

function aggregateValues(subtotal: string, values: readonly PivotSourceCell[]): number | null {
  if (subtotal === 'count') {
    return values.filter((v) => v !== null && v !== undefined && v !== '').length
  }
  const nums: number[] = []
  for (const raw of values) {
    if (raw === null || raw === undefined) continue
    if (typeof raw === 'string' && raw.trim() === '') continue
    const n = typeof raw === 'number' ? raw : Number(String(raw).trim())
    if (Number.isFinite(n)) nums.push(n)
  }
  switch (subtotal) {
    case 'countNums':
      return nums.length
    case 'sum':
      return nums.reduce((acc, v) => acc + v, 0)
    case 'average':
      return nums.length === 0 ? null : nums.reduce((a, b) => a + b, 0) / nums.length
    case 'max':
      return nums.length === 0 ? null : Math.max(...nums)
    case 'min':
      return nums.length === 0 ? null : Math.min(...nums)
    case 'product':
      return nums.length === 0 ? null : nums.reduce((a, b) => a * b, 1)
    case 'var':
    case 'stdDev': {
      if (nums.length < 2) return null
      const mean = nums.reduce((a, b) => a + b, 0) / nums.length
      const variance = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / (nums.length - 1)
      return subtotal === 'var' ? variance : Math.sqrt(variance)
    }
    case 'varp':
    case 'stdDevp': {
      if (nums.length === 0) return null
      const mean = nums.reduce((a, b) => a + b, 0) / nums.length
      const variance = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / nums.length
      return subtotal === 'varp' ? variance : Math.sqrt(variance)
    }
    default:
      return null
  }
}

export type GetPivotDataResult =
  | { readonly ok: true; readonly value: number }
  | { readonly ok: false; readonly error: '#REF!' | '#VALUE!' }

/// Queries a registered PivotTable for `GETPIVOTDATA(data_field, pivot_table, [field1, item1], ...)`.
/// `pivotTarget` specifies the sheet name (or id) and 0-based cell coordinate inside the PivotTable.
export function queryGetPivotData(
  dataFieldName: string,
  pivotTarget: {
    readonly sheetName?: string | undefined
    readonly sheetId?: string | undefined
    readonly row: number
    readonly column: number
  },
  criteria: readonly { readonly field: string; readonly item: PivotSourceCell }[],
): GetPivotDataResult {
  const targetSheetLower = pivotTarget.sheetName?.toLowerCase()
  const entry = registeredPivots.find((candidate) => {
    const sheetMatches =
      (pivotTarget.sheetId !== undefined && candidate.sheetId === pivotTarget.sheetId) ||
      (targetSheetLower !== undefined && candidate.sheetName.toLowerCase() === targetSheetLower)
    if (!sheetMatches) return false
    const b = candidate.outputBounds
    return (
      pivotTarget.row >= b.startRow &&
      pivotTarget.row <= b.endRow &&
      pivotTarget.column >= b.startColumn &&
      pivotTarget.column <= b.endColumn
    )
  })
  if (!entry) return { ok: false, error: '#REF!' }

  const { definition, sourceRows } = entry
  const wantedField = dataFieldName.trim().toLowerCase()
  const dataField = definition.dataFields.find((df) => {
    if (df.name.trim().toLowerCase() === wantedField) return true
    const sourceMeta = definition.fields[df.field]
    return sourceMeta?.name.trim().toLowerCase() === wantedField
  })
  if (!dataField) return { ok: false, error: '#REF!' }

  const predicates: AxisPredicate[] = []
  for (const pair of criteria) {
    const fieldNameLower = pair.field.trim().toLowerCase()
    const fieldIdx = definition.fields.findIndex(
      (meta) => meta.name.trim().toLowerCase() === fieldNameLower,
    )
    if (fieldIdx < 0) return { ok: false, error: '#REF!' }
    predicates.push({ field: fieldIdx, key: bucketKey(pair.item) })
  }

  const visible = visibleSourceRows(definition, sourceRows)
  const matching = visible.filter((row) =>
    predicates.every(
      (predicate) =>
        sourceBucketKey(definition, predicate.field, row[predicate.field]) === predicate.key,
    ),
  )
  if (matching.length === 0 && criteria.length > 0) {
    return { ok: false, error: '#REF!' }
  }

  const values = matching.map((row) => row[dataField.field])
  const result = aggregateValues(dataField.subtotal, values)
  if (result === null || !Number.isFinite(result)) {
    return { ok: false, error: '#REF!' }
  }
  return { ok: true, value: result }
}
