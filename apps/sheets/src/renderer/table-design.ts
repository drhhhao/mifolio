import { columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'

import type { WorkbookFile, WorkbookTableAdd, WorkbookTableEdit } from '../shared/desktop-api'
import { tableEditFor } from './edit-journal'
import { expandContiguousRegion, type TableRegion } from './table-actions'
import type { LazyWorkbookState } from './univer-state'

/// Pure Table Design rules shared by the ribbon echo, the actions and tests.

type FileTable = WorkbookFile['sheets'][number]['tables'][number]

export interface LiveFileTable {
  readonly index: number
  readonly table: FileTable
  readonly originalName: string
  readonly edit: WorkbookTableEdit | undefined
}

/// Open-time displayName of every file table, by `${sheetId}:${index}`: the
/// save locates the part by it after an in-session rename.
const originalNames = new WeakMap<LazyWorkbookState, Map<string, string>>()

export function originalFileTableName(
  state: LazyWorkbookState,
  sheetId: string,
  index: number,
  table: FileTable,
): string {
  let names = originalNames.get(state)
  if (!names) {
    names = new Map()
    originalNames.set(state, names)
  }
  const key = `${sheetId}:${index}`
  const known = names.get(key)
  if (known !== undefined) return known
  const name = table.name ?? ''
  names.set(key, name)
  return name
}

export function fileTableArea(table: FileTable): TableRegion {
  return table.range
}

/// File tables on a sheet that are still present after this session's removals.
export function liveFileTables(state: LazyWorkbookState, sheetId: string): LiveFileTable[] {
  const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
  if (!sheet) return []
  const live: LiveFileTable[] = []
  sheet.tables.forEach((table, index) => {
    const originalName = originalFileTableName(state, sheetId, index, table)
    const edit = tableEditFor(state.editJournal, sheetId, originalName)
    if (!edit?.remove) live.push({ index, table, originalName, edit })
  })
  return live
}

export interface TableStyleOptionFlags {
  readonly headerRow: boolean
  readonly totalsRow: boolean
  readonly bandedRows: boolean
  readonly bandedColumns: boolean
  readonly firstColumn: boolean
  readonly lastColumn: boolean
  readonly filterButton: boolean
}

export type TableOptionKey = keyof TableStyleOptionFlags

export const TABLE_OPTION_KEYS: readonly TableOptionKey[] = [
  'headerRow',
  'totalsRow',
  'bandedRows',
  'firstColumn',
  'lastColumn',
  'bandedColumns',
  'filterButton',
]

export function optionsOfTableAdd(add: WorkbookTableAdd): TableStyleOptionFlags {
  return {
    headerRow: add.headerRow ?? true,
    totalsRow: add.totalsRow ?? false,
    bandedRows: add.bandedRows,
    bandedColumns: add.bandedColumns ?? false,
    firstColumn: add.firstColumn ?? false,
    lastColumn: add.lastColumn ?? false,
    filterButton: add.filterButton ?? true,
  }
}

/// The file part only carries the band counts and stripe flags; the
/// column emphasis and filter-button flags start at Excel's defaults and
/// follow the session's pending edit afterwards.
export function optionsOfFileTable(
  table: FileTable,
  edit: WorkbookTableEdit | undefined,
): TableStyleOptionFlags {
  return {
    headerRow: table.headerRowCount > 0,
    totalsRow: (table.totalsRowCount ?? 0) > 0,
    bandedRows: table.showRowStripes,
    bandedColumns: table.showColumnStripes,
    firstColumn: edit?.firstColumn ?? false,
    lastColumn: edit?.lastColumn ?? false,
    filterButton: edit?.filterButton ?? true,
  }
}

/// Excel table names: start with a letter, underscore or backslash; letters,
/// digits, periods and underscores after; never a cell reference; 255 max.
export function isValidTableName(name: string): boolean {
  if (name.length === 0 || name.length > 255) return false
  if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name)) return false
  return !/^(\$?[A-Za-z]{1,3}\$?[0-9]+|[rR]\d*[cC]\d*)$/.test(name)
}

export function areaToA1(area: TableRegion): string {
  return (
    `${columnLabel(area.startColumn)}${area.startRow + 1}` +
    `:${columnLabel(area.endColumn)}${area.endRow + 1}`
  )
}

export function areasIntersect(a: TableRegion, b: TableRegion): boolean {
  return (
    a.startRow <= b.endRow &&
    b.startRow <= a.endRow &&
    a.startColumn <= b.endColumn &&
    b.startColumn <= a.endColumn
  )
}

export function containsCell(area: TableRegion, row: number, column: number): boolean {
  return (
    row >= area.startRow &&
    row <= area.endRow &&
    column >= area.startColumn &&
    column <= area.endColumn
  )
}

/// Ctrl+T on a single cell takes the contiguous data block around it (Excel's
/// CurrentRegion); a multi-cell selection is used as drawn.
export function resolveCreateTableRange(
  selection: TableRegion,
  hasValue: (row: number, column: number) => boolean,
  last: { row: number; column: number },
): TableRegion {
  const single =
    selection.startRow === selection.endRow && selection.startColumn === selection.endColumn
  if (!single) return selection
  return (
    expandContiguousRegion(
      hasValue,
      { row: selection.startRow, column: selection.startColumn },
      last,
    ) ?? selection
  )
}

/// Header texts → unique column names: blanks become ColumnN, repeats take a
/// numeric suffix (case-insensitive, like Excel).
export function uniqueColumnNames(headers: readonly unknown[]): string[] {
  const names: string[] = []
  const used = new Set<string>()
  headers.forEach((raw, index) => {
    const text = String(raw ?? '')
      .trim()
      .slice(0, 255)
    const base = text.length === 0 ? `Column${index + 1}` : text
    let candidate = base
    for (let suffix = 2; used.has(candidate.toLowerCase()); suffix += 1) {
      candidate = `${base}${suffix}`
    }
    used.add(candidate.toLowerCase())
    names.push(candidate)
  })
  return names
}

export type ResizeProblem = 'header-row-moved' | 'no-data-rows' | 'no-overlap'

/// Excel's Resize Table rules: the header row stays put, the new range must
/// overlap the old one and keep at least one data row beside the bands.
export function resizeProblem(
  current: TableRegion,
  next: TableRegion,
  options: Pick<TableStyleOptionFlags, 'headerRow' | 'totalsRow'>,
): ResizeProblem | null {
  if (options.headerRow && next.startRow !== current.startRow) return 'header-row-moved'
  if (!areasIntersect(current, next)) return 'no-overlap'
  const bandRows = (options.headerRow ? 1 : 0) + (options.totalsRow ? 1 : 0)
  if (next.endRow - next.startRow + 1 <= bandRows) return 'no-data-rows'
  return null
}

/// SUBTOTAL function Excel picks for a new totals row: 109 (SUM) over a
/// numeric column, 103 (COUNTA) otherwise.
export function totalsFunctionFor(values: readonly unknown[]): 109 | 103 {
  const filled = values.filter((value) => value !== null && value !== undefined && value !== '')
  if (filled.length === 0) return 103
  return filled.every((value) => typeof value === 'number') ? 109 : 103
}

// ─── Table Auto-Expansion, Calculated Columns & Total Row Dropdown ─────────

export type TableSubtotalCode = 101 | 102 | 103 | 104 | 105 | 107 | 109 | 110

export interface TableTotalFunctionOption {
  readonly key: string
  readonly label: string
  readonly code: TableSubtotalCode | null
}

/// Complete Excel Total Row per-column dropdown options (`SUBTOTAL` 1xx codes).
export const TABLE_TOTAL_FUNCTIONS: readonly TableTotalFunctionOption[] = [
  { key: 'none', label: 'None', code: null },
  { key: 'average', label: 'Average', code: 101 },
  { key: 'count', label: 'Count', code: 103 },
  { key: 'countNums', label: 'Count Numbers', code: 102 },
  { key: 'max', label: 'Max', code: 104 },
  { key: 'min', label: 'Min', code: 105 },
  { key: 'sum', label: 'Sum', code: 109 },
  { key: 'stdDev', label: 'StdDev', code: 107 },
  { key: 'var', label: 'Var', code: 110 },
]

export function isTableSubtotalCode(code: number): code is TableSubtotalCode {
  return (
    code === 101 ||
    code === 102 ||
    code === 103 ||
    code === 104 ||
    code === 105 ||
    code === 107 ||
    code === 109 ||
    code === 110
  )
}

/// Builds the `=SUBTOTAL(<code>,<colDataRange>)` formula for a table's totals
/// row cell, or returns null when `code` is null ("None").
export function buildTotalRowFormula(
  code: TableSubtotalCode | null,
  column: number,
  area: TableRegion,
  hasHeaderRow: boolean,
): string | null {
  if (code === null) return null
  const dataStart = area.startRow + (hasHeaderRow ? 1 : 0)
  const dataEnd = area.endRow - 1
  if (dataEnd < dataStart) return null
  const columnRef = areaToA1({
    startRow: dataStart,
    endRow: dataEnd,
    startColumn: column,
    endColumn: column,
  })
  return `=SUBTOTAL(${code},${columnRef})`
}

export interface AutoExpandTableDescriptor {
  readonly id: string
  readonly name: string
  readonly area: TableRegion
  readonly headerRow?: boolean | undefined
  readonly totalsRow?: boolean | undefined
}

export interface TableAutoExpandMatch {
  readonly table: AutoExpandTableDescriptor
  readonly direction: 'row' | 'column'
  readonly nextArea: TableRegion
}

/// Detects Excel-style table auto-expansion: typing into a cell immediately
/// below the last row (when no totals row blocks it) or immediately right of
/// the last column expands the table range by one row or column, provided the
/// expanded range does not collide with another table on the sheet.
export function detectTableAutoExpand(
  tables: readonly AutoExpandTableDescriptor[],
  editedRow: number,
  editedColumn: number,
): TableAutoExpandMatch | null {
  for (const table of tables) {
    const { area } = table
    let direction: 'row' | 'column' | null = null
    let nextArea: TableRegion | null = null

    if (
      !table.totalsRow &&
      editedRow === area.endRow + 1 &&
      editedColumn >= area.startColumn &&
      editedColumn <= area.endColumn
    ) {
      direction = 'row'
      nextArea = { ...area, endRow: area.endRow + 1 }
    } else if (
      editedColumn === area.endColumn + 1 &&
      editedRow >= area.startRow &&
      editedRow <= area.endRow
    ) {
      direction = 'column'
      nextArea = { ...area, endColumn: area.endColumn + 1 }
    }

    if (!direction || !nextArea) continue
    const overlapsOther = tables.some(
      (other) => other.id !== table.id && areasIntersect(nextArea!, other.area),
    )
    if (overlapsOther) continue
    return { table, direction, nextArea }
  }
  return null
}

/// Shifts relative (non-`$`-anchored) row numbers in an Excel A1 formula by
/// `rowDelta`, leaving string literals, quoted sheet names, and `$row` locks
/// untouched.
export function shiftFormulaRowRefs(formula: string, rowDelta: number): string {
  if (rowDelta === 0) return formula
  let out = ''
  let i = 0
  const n = formula.length
  while (i < n) {
    const ch = formula[i]!
    if (ch === '"') {
      const start = i
      i += 1
      while (i < n) {
        if (formula[i] === '"') {
          i += 1
          if (formula[i] === '"') {
            i += 1
            continue
          }
          break
        }
        i += 1
      }
      out += formula.slice(start, i)
      continue
    }
    if (ch === "'") {
      const start = i
      i += 1
      while (i < n) {
        if (formula[i] === "'") {
          i += 1
          if (formula[i] === "'") {
            i += 1
            continue
          }
          break
        }
        i += 1
      }
      out += formula.slice(start, i)
      continue
    }
    const prev = i > 0 ? formula[i - 1]! : ''
    const canStartRef = i === 0 || !/[A-Za-z0-9_.]/.test(prev)
    if (canStartRef) {
      const match = /^(\$?[A-Za-z]{1,3})(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])/.exec(formula.slice(i))
      if (match) {
        const [, colPart, rowLock, rowDigits] = match
        const nextRow =
          rowLock === '$' ? Number(rowDigits) : Math.max(1, Number(rowDigits) + rowDelta)
        out += `${colPart}${rowLock}${nextRow}`
        i += match[0].length
        continue
      }
    }
    out += ch
    i += 1
  }
  return out
}

export interface CalculatedColumnFillCell {
  readonly row: number
  readonly column: number
  readonly formula: string
}

/// Plans Excel's Calculated Column auto-fill: when a user enters a formula
/// into a data cell of a table column whose other data cells are all empty,
/// generates row-shifted formulas for every other data row in that column.
export function planCalculatedColumnFill(
  area: TableRegion,
  options: Pick<TableStyleOptionFlags, 'headerRow' | 'totalsRow'>,
  editedRow: number,
  editedColumn: number,
  formula: string,
  existingColumnValues: readonly unknown[],
): CalculatedColumnFillCell[] {
  if (!formula.startsWith('=')) return []
  if (editedColumn < area.startColumn || editedColumn > area.endColumn) return []
  const dataStart = area.startRow + (options.headerRow ? 1 : 0)
  const dataEnd = area.endRow - (options.totalsRow ? 1 : 0)
  if (dataEnd <= dataStart) return []
  if (editedRow < dataStart || editedRow > dataEnd) return []

  const dataCount = dataEnd - dataStart + 1
  const editedOffset = editedRow - dataStart
  for (let offset = 0; offset < dataCount; offset += 1) {
    if (offset === editedOffset) continue
    const value = existingColumnValues[offset]
    if (value !== null && value !== undefined && value !== '') return []
  }

  const fills: CalculatedColumnFillCell[] = []
  for (let row = dataStart; row <= dataEnd; row += 1) {
    if (row === editedRow) continue
    fills.push({
      row,
      column: editedColumn,
      formula: shiftFormulaRowRefs(formula, row - editedRow),
    })
  }
  return fills
}
