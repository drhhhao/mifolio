/**
 * Data > Sort as Excel does it: cell order (see collation.ts), growing a
 * single cell to its current region, leaving a header row in place and sorting
 * by the active cell's column.
 */
import {
  CellValueType,
  type ICellData,
  type IRange,
  type Nullable,
  type Worksheet,
} from '@univerjs/core'
import { SheetsSortService } from '@univerjs/sheets-sort'

import { excelCellHasValue } from '../excel-jump-nav'
import { currentRegion } from '../excel-shortcuts'
import type { UniverRuntime } from '../univer-state'
import { compareSortKeys, type SortKey } from './collation'

const ERROR_TEXT =
  /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!)$/

export function sortKeyOfCell(cell: Nullable<ICellData>): SortKey {
  const rich = cell?.p?.body?.dataStream
  if (rich) return { type: 1, value: rich.replace(/(\r\n|\r|\n)+$/, '') }
  const value = cell?.v
  if (value === null || value === undefined || value === '') return { type: 4, value: '' }
  if (cell!.t === CellValueType.BOOLEAN || typeof value === 'boolean') {
    return { type: 2, value: Number(value) }
  }
  if (cell!.t === CellValueType.NUMBER || typeof value === 'number') {
    return { type: 0, value: Number(value) }
  }
  if (ERROR_TEXT.test(value)) return { type: 3, value }
  return { type: 1, value }
}

export function compareSortCells(
  direction: string,
  a: Nullable<ICellData>,
  b: Nullable<ICellData>,
): number {
  return compareSortKeys(sortKeyOfCell(a), sortKeyOfCell(b), direction === 'desc' ? -1 : 1)
}

/** Puts Excel's order in front of the sort plugin's own comparers. */
export function installExcelSortOrder(runtime: UniverRuntime): { dispose(): void } {
  const service = runtime.univer.__getInjector().get(SheetsSortService)
  const original = service.getAllCompareFns
  // Wrapping the getter keeps this comparer first however late the plugin
  // registers its own.
  service.getAllCompareFns = function () {
    return [compareSortCells, ...original.call(this)]
  }
  return {
    dispose() {
      service.getAllCompareFns = original
    },
  }
}

/**
 * Excel's header guess: the first row is all labels, and either some column
 * below it holds another kind of value or the row is styled apart.
 */
export function hasHeaderRow(worksheet: Worksheet, range: IRange): boolean {
  if (range.endRow <= range.startRow) return false
  let differs = false
  for (let column = range.startColumn; column <= range.endColumn; column += 1) {
    const head = sortKeyOfCell(worksheet.getCellRaw(range.startRow, column))
    if (head.type === 4) continue
    if (head.type !== 1) return false
    for (let row = range.startRow + 1; row <= range.endRow; row += 1) {
      const below = sortKeyOfCell(worksheet.getCellRaw(row, column))
      if (below.type !== 4 && below.type !== 1) differs = true
      if (below.type !== 4) break
    }
    const headStyle = worksheet.getComposedCellStyle(range.startRow, column)
    const nextStyle = worksheet.getComposedCellStyle(range.startRow + 1, column)
    if ((headStyle?.bl ?? 0) !== (nextStyle?.bl ?? 0)) differs = true
    if ((headStyle?.bg?.rgb ?? '') !== (nextStyle?.bg?.rgb ?? '')) differs = true
  }
  return differs
}

export interface SortPlan {
  readonly range: IRange
  readonly column: number
  readonly hasTitle: boolean
}

/** What an A→Z / Z→A button sorts; null when there is nothing to order. */
export function planExcelSort(
  worksheet: Worksheet,
  selection: IRange,
  activeColumn: number,
): SortPlan | null {
  let range = selection
  if (selection.startRow === selection.endRow && selection.startColumn === selection.endColumn) {
    const matrix = worksheet.getCellMatrix()
    range = currentRegion(
      selection,
      (row, column) => excelCellHasValue(matrix.getValue(row, column) ?? null),
      worksheet.getRowCount(),
      worksheet.getColumnCount(),
    )
  }
  if (range.endRow <= range.startRow) return null
  const hasTitle = hasHeaderRow(worksheet, range)
  if (hasTitle && range.endRow - range.startRow < 2) return null
  const inside = activeColumn >= range.startColumn && activeColumn <= range.endColumn
  return { range, column: inside ? activeColumn : range.startColumn, hasTitle }
}
