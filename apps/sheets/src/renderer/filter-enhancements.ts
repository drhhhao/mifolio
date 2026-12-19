/**
 * Excel-parity AutoFilter enhancements:
 * - Sort by Color (cell fill color / font color, on top or on bottom)
 * - Top 10 filter (top / bottom N items or percent, with Excel tie inclusion)
 * - Above Average / Below Average numeric filters
 * - Dynamic Date Filters (Today, Yesterday, Tomorrow, This Week, This Month,
 *   Last Month, This Quarter, This Year, Year to Date)
 */
import type { IFilterColumn } from '@univerjs/preset-sheets-filter'

import { DATE_1904_OFFSET } from './numfmt-fix'
import { normalizeHexColor } from './selection-format'

export type Top10Direction = 'top' | 'bottom'
export type Top10Unit = 'items' | 'percent'

export interface Top10Criteria {
  readonly direction: Top10Direction
  readonly count: number
  readonly unit: Top10Unit
}

export type AverageFilterMode = 'above' | 'below'

export type DynamicDateFilterKind =
  | 'today'
  | 'yesterday'
  | 'tomorrow'
  | 'thisWeek'
  | 'thisMonth'
  | 'lastMonth'
  | 'thisQuarter'
  | 'thisYear'
  | 'yearToDate'

export const DYNAMIC_DATE_FILTER_OPTIONS: readonly {
  readonly kind: DynamicDateFilterKind
  readonly label: string
}[] = [
  { kind: 'today', label: 'Today' },
  { kind: 'yesterday', label: 'Yesterday' },
  { kind: 'tomorrow', label: 'Tomorrow' },
  { kind: 'thisWeek', label: 'This Week' },
  { kind: 'thisMonth', label: 'This Month' },
  { kind: 'lastMonth', label: 'Last Month' },
  { kind: 'thisQuarter', label: 'This Quarter' },
  { kind: 'thisYear', label: 'This Year' },
  { kind: 'yearToDate', label: 'Year to Date' },
]

export interface FilterRowValue {
  readonly row: number
  readonly value: unknown
  readonly isDate?: boolean
}

export interface ColorSortableCell {
  readonly row: number
  readonly fillColor?: string | null
  readonly fontColor?: string | null
}

export interface SortByColorSpec {
  readonly kind: 'cellColor' | 'fontColor'
  readonly color: string
  readonly position?: 'top' | 'bottom'
}

function toFiniteNumber(value: unknown): number | null {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null
  if (typeof value === 'string') {
    const trimmed = value.trim().replace(/,/g, '')
    if (trimmed === '') return null
    const parsed = Number(trimmed)
    return Number.isFinite(parsed) ? parsed : null
  }
  return null
}

/// Evaluates an Excel Top 10 / Bottom 10 filter (items or percent).
/// Returns the set of matching row numbers. Non-numeric values are excluded,
/// and ties at the boundary cutoff are included (matching Excel semantics).
export function evaluateTop10Filter(
  rows: readonly FilterRowValue[],
  criteria: Top10Criteria,
): Set<number> {
  const numericEntries: { row: number; num: number }[] = []
  for (const entry of rows) {
    const num = toFiniteNumber(entry.value)
    if (num !== null) numericEntries.push({ row: entry.row, num })
  }
  if (numericEntries.length === 0 || !Number.isFinite(criteria.count) || criteria.count <= 0) {
    return new Set()
  }

  const clampedCount =
    criteria.unit === 'percent'
      ? Math.max(1, Math.floor((numericEntries.length * Math.min(100, criteria.count)) / 100))
      : Math.max(1, Math.floor(criteria.count))

  const sorted = [...numericEntries].sort((a, b) =>
    criteria.direction === 'top' ? b.num - a.num : a.num - b.num,
  )

  if (clampedCount >= sorted.length) {
    return new Set(sorted.map((entry) => entry.row))
  }

  const cutoff = sorted[clampedCount - 1]!.num
  const matched = new Set<number>()
  for (const entry of sorted) {
    const passes = criteria.direction === 'top' ? entry.num >= cutoff : entry.num <= cutoff
    if (passes) matched.add(entry.row)
    else break
  }
  return matched
}

/// Evaluates Excel's Above Average or Below Average filter over numeric rows.
/// Returns the computed mean (or null when no numeric rows exist) and the set
/// of strictly above-average or strictly below-average row indices.
export function evaluateAverageFilter(
  rows: readonly FilterRowValue[],
  mode: AverageFilterMode,
): { readonly average: number | null; readonly matchedRows: Set<number> } {
  const numericEntries: { row: number; num: number }[] = []
  let sum = 0
  for (const entry of rows) {
    const num = toFiniteNumber(entry.value)
    if (num !== null) {
      numericEntries.push({ row: entry.row, num })
      sum += num
    }
  }
  if (numericEntries.length === 0) {
    return { average: null, matchedRows: new Set() }
  }
  const average = sum / numericEntries.length
  const matchedRows = new Set<number>()
  for (const entry of numericEntries) {
    if (mode === 'above' ? entry.num > average : entry.num < average) {
      matchedRows.add(entry.row)
    }
  }
  return { average, matchedRows }
}

const DAY_MS = 86_400_000
const SERIAL_EPOCH_1900_MS = Date.UTC(1899, 11, 30)

/// Converts an Excel date serial (1900 or 1904 system) to a UTC calendar Date.
export function excelSerialToUtcDate(serial: number, date1904 = false): Date {
  const epoch = SERIAL_EPOCH_1900_MS + (date1904 ? DATE_1904_OFFSET * DAY_MS : 0)
  return new Date(epoch + Math.floor(serial) * DAY_MS)
}

function coerceToUtcCalendarDate(
  value: unknown,
  isDate: boolean | undefined,
  date1904: boolean,
): Date | null {
  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) return null
    return new Date(Date.UTC(value.getUTCFullYear(), value.getUTCMonth(), value.getUTCDate()))
  }
  if (typeof value === 'number' && Number.isFinite(value)) {
    if (isDate === false) return null
    return excelSerialToUtcDate(value, date1904)
  }
  if (typeof value === 'string') {
    const trimmed = value.trim()
    if (trimmed === '') return null
    const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(trimmed)
    if (iso) {
      return new Date(Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3])))
    }
    const slash = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(trimmed)
    if (slash) {
      return new Date(Date.UTC(Number(slash[3]), Number(slash[1]) - 1, Number(slash[2])))
    }
    if (isDate && Number.isFinite(Number(trimmed))) {
      return excelSerialToUtcDate(Number(trimmed), date1904)
    }
  }
  return null
}

function utcDayNumber(date: Date): number {
  return Math.floor(Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate()) / DAY_MS)
}

/// Checks whether a calendar `date` matches an Excel dynamic date filter relative
/// to `referenceNow` (defaulting to current UTC date).
export function matchesDynamicDate(
  date: Date,
  kind: DynamicDateFilterKind,
  referenceNow: Date = new Date(),
): boolean {
  const refYear = referenceNow.getUTCFullYear()
  const refMonth = referenceNow.getUTCMonth()
  const refDay = referenceNow.getUTCDate()
  const refDayNum = Math.floor(Date.UTC(refYear, refMonth, refDay) / DAY_MS)

  const year = date.getUTCFullYear()
  const month = date.getUTCMonth()
  const dayNum = utcDayNumber(date)

  switch (kind) {
    case 'today':
      return dayNum === refDayNum
    case 'yesterday':
      return dayNum === refDayNum - 1
    case 'tomorrow':
      return dayNum === refDayNum + 1
    case 'thisWeek': {
      // Excel's standard week runs Sunday (0) through Saturday (6).
      const dow = new Date(Date.UTC(refYear, refMonth, refDay)).getUTCDay()
      const weekStart = refDayNum - dow
      const weekEnd = weekStart + 6
      return dayNum >= weekStart && dayNum <= weekEnd
    }
    case 'thisMonth':
      return year === refYear && month === refMonth
    case 'lastMonth': {
      const prevYear = refMonth === 0 ? refYear - 1 : refYear
      const prevMonth = refMonth === 0 ? 11 : refMonth - 1
      return year === prevYear && month === prevMonth
    }
    case 'thisQuarter': {
      const refQuarter = Math.floor(refMonth / 3)
      const quarter = Math.floor(month / 3)
      return year === refYear && quarter === refQuarter
    }
    case 'thisYear':
      return year === refYear
    case 'yearToDate': {
      const jan1 = Math.floor(Date.UTC(refYear, 0, 1) / DAY_MS)
      return dayNum >= jan1 && dayNum <= refDayNum
    }
  }
}

/// Evaluates a dynamic date filter over column rows, supporting Excel serials,
/// `Date` objects, and ISO/slash date strings.
export function evaluateDynamicDateFilter(
  rows: readonly FilterRowValue[],
  kind: DynamicDateFilterKind,
  options?: { readonly now?: Date; readonly date1904?: boolean },
): Set<number> {
  const now = options?.now ?? new Date()
  const date1904 = options?.date1904 ?? false
  const matched = new Set<number>()
  for (const entry of rows) {
    const parsed = coerceToUtcCalendarDate(entry.value, entry.isDate, date1904)
    if (parsed && matchesDynamicDate(parsed, kind, now)) {
      matched.add(entry.row)
    }
  }
  return matched
}

/// Collects deduplicated, normalized hex fill and font colors present in a column.
export function collectColumnColors(cells: readonly ColorSortableCell[]): {
  readonly cellColors: string[]
  readonly fontColors: string[]
} {
  const cellSet = new Set<string>()
  const fontSet = new Set<string>()
  for (const cell of cells) {
    const bg = normalizeHexColor(cell.fillColor)
    if (bg) cellSet.add(bg)
    const fg = normalizeHexColor(cell.fontColor)
    if (fg) fontSet.add(fg)
  }
  return { cellColors: [...cellSet], fontColors: [...fontSet] }
}

/// Computes the stable row permutation for Sort by Color (cell fill or font color).
/// Rows matching `spec.color` move to the top (or bottom when `position === 'bottom'`),
/// preserving relative order within both partitions.
export function computeSortByColorOrder(
  cells: readonly ColorSortableCell[],
  spec: SortByColorSpec,
): number[] {
  const target = normalizeHexColor(spec.color)
  const position = spec.position ?? 'top'
  if (!target) return cells.map((cell) => cell.row)

  const matched: number[] = []
  const others: number[] = []
  for (const cell of cells) {
    const current = normalizeHexColor(spec.kind === 'cellColor' ? cell.fillColor : cell.fontColor)
    if (current === target) matched.push(cell.row)
    else others.push(cell.row)
  }
  return position === 'bottom' ? [...others, ...matched] : [...matched, ...others]
}

/// Converts a set of matched raw display text values into a Univer `IFilterColumn`
/// criteria object ready for `target.apply(criteria)`.
export function buildValuesFilterColumn(
  colId: number,
  matchedValues: ReadonlySet<string>,
): IFilterColumn {
  const nonBlank = [...matchedValues].filter((value) => value !== '')
  return {
    colId,
    filters: {
      filters: nonBlank,
      ...(matchedValues.has('') ? { blank: true } : {}),
    },
  }
}
