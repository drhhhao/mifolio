/**
 * SORT, SORTBY, UNIQUE, CHOOSE, CHOOSEROWS and CHOOSECOLS with Excel's
 * results. None of them writes into its arguments: a range argument is the
 * engine's shared cache of that range, and the builtin SORT reordered it in
 * place, so every other formula on the sheet read the sorted data.
 */
import { BaseFunction, ErrorType } from '@univerjs/engine-formula'

import { compareSortKeys, type SortKey } from './collation'
import {
  arrayOf,
  at,
  integer,
  isArray,
  isValue,
  rowsOf,
  scalar,
  size,
  transpose,
  valueError,
  err,
  type Value,
} from './values'

export function sortKey(value: Value): SortKey {
  if (value.isNull()) return { type: 4, value: 0 }
  if (value.isError()) return { type: 3, value: 0 }
  if (value.isBoolean()) return { type: 2, value: value.getValue() ? 1 : 0 }
  if (value.isNumber()) return { type: 0, value: Number(value.getValue()) }
  return { type: 1, value: String(value.getValue()) }
}

interface Key {
  readonly values: readonly SortKey[]
  readonly direction: 1 | -1
}

function orderOf(length: number, keys: readonly Key[]): number[] {
  return Array.from({ length }, (_, i) => i).sort((a, b) => {
    for (const key of keys) {
      const order = compareSortKeys(key.values[a]!, key.values[b]!, key.direction)
      if (order !== 0) return order
    }
    return a - b
  })
}

function direction(value: Value | undefined): 1 | -1 | Value {
  const order = integer(value, 1)
  if (isValue(order)) return order
  return order === 1 || order === -1 ? order : valueError()
}

const flat = (value: Value): Value[] => rowsOf(value).flat()

export class ExcelSort extends BaseFunction {
  override minParams = 1
  override maxParams = 4

  override calculate(array: Value, sortIndex?: Value, sortOrder?: Value, byCol?: Value): Value {
    if (array.isError()) return array
    const columnMode = byCol ? integer(byCol, 0) : 0
    if (isValue(columnMode)) return columnMode
    const data = columnMode ? transpose(rowsOf(array)) : rowsOf(array)
    const indexes = sortIndex && isArray(sortIndex) ? flat(sortIndex) : [sortIndex]
    const orders = sortOrder && isArray(sortOrder) ? flat(sortOrder) : [sortOrder]
    const keys: Key[] = []
    for (let i = 0; i < indexes.length; i += 1) {
      const index = integer(indexes[i], 1)
      if (isValue(index)) return index
      if (index < 1 || index > data[0]!.length) return valueError()
      const order = direction(orders[Math.min(i, orders.length - 1)])
      if (isValue(order)) return order
      keys.push({ values: data.map((row) => sortKey(row[index - 1]!)), direction: order })
    }
    const sorted = orderOf(data.length, keys).map((i) => data[i]!)
    return arrayOf(this, columnMode ? transpose(sorted) : sorted)
  }
}

export class ExcelSortBy extends BaseFunction {
  override minParams = 2
  override maxParams = 255

  override calculate(array: Value, ...rest: Value[]): Value {
    if (array.isError()) return array
    const { rows, columns } = size(array)
    const keys: Key[] = []
    let columnMode: boolean | null = null
    for (let i = 0; i < rest.length; i += 2) {
      const by = rest[i]!
      if (by.isError()) return by
      const shape = size(by)
      let byColumns: boolean
      if (shape.columns === 1 && shape.rows === rows) byColumns = false
      else if (shape.rows === 1 && shape.columns === columns) byColumns = true
      else return valueError()
      if (columnMode !== null && columnMode !== byColumns) return valueError()
      columnMode = byColumns
      const order = direction(rest[i + 1])
      if (isValue(order)) return order
      keys.push({ values: flat(by).map(sortKey), direction: order })
    }
    const data = columnMode ? transpose(rowsOf(array)) : rowsOf(array)
    const sorted = orderOf(data.length, keys).map((i) => data[i]!)
    return arrayOf(this, columnMode ? transpose(sorted) : sorted)
  }
}

/// Equal to UNIQUE: same type and same value, text regardless of case.
function identity(value: Value): string {
  if (value.isNull()) return 'z'
  if (value.isError()) return `e${String(value.getValue())}`
  if (value.isBoolean()) return `b${value.getValue() ? 1 : 0}`
  if (value.isNumber()) return `n${Number(value.getValue())}`
  return `s${String(value.getValue()).toUpperCase()}`
}

export class ExcelUnique extends BaseFunction {
  override minParams = 1
  override maxParams = 3

  override calculate(array: Value, byCol?: Value, exactlyOnce?: Value): Value {
    if (array.isError()) return array
    const columnMode = byCol ? integer(byCol, 0) : 0
    if (isValue(columnMode)) return columnMode
    const once = exactlyOnce ? integer(exactlyOnce, 0) : 0
    if (isValue(once)) return once
    const data = columnMode ? transpose(rowsOf(array)) : rowsOf(array)
    const groups = new Map<string, { row: Value[]; count: number }>()
    for (const row of data) {
      const key = JSON.stringify(row.map(identity))
      const group = groups.get(key)
      if (group) group.count += 1
      else groups.set(key, { row, count: 1 })
    }
    const kept = [...groups.values()].filter((g) => !once || g.count === 1).map((g) => g.row)
    if (kept.length === 0) return err(ErrorType.CALC)
    return arrayOf(this, columnMode ? transpose(kept) : kept)
  }
}

/** CHOOSE({1,2}, B2:B9, A2:A9) builds one table column per index. */
export class ExcelChoose extends BaseFunction {
  override minParams = 2
  override maxParams = 255

  override calculate(indexNum: Value, ...choices: Value[]): Value {
    const pick = (index: Value): Value | null => {
      const n = integer(index, 0)
      if (isValue(n)) return n
      return choices[n - 1] ?? valueError()
    }
    if (!isArray(indexNum) || (size(indexNum).rows === 1 && size(indexNum).columns === 1)) {
      const single = scalar(indexNum)
      if (single.isError()) return single
      return pick(single)!
    }
    const shape = [indexNum, ...choices].reduce(
      (acc, value) => ({
        rows: Math.max(acc.rows, size(value).rows),
        columns: Math.max(acc.columns, size(value).columns),
      }),
      { rows: 1, columns: 1 },
    )
    return arrayOf(
      this,
      Array.from({ length: shape.rows }, (_, r) =>
        Array.from({ length: shape.columns }, (_, c) => {
          const index = at(indexNum, r, c)
          if (index.isError()) return index
          const choice = pick(index)!
          return choice.isError() && !isArray(choice) ? choice : at(choice, r, c)
        }),
      ),
    )
  }
}

class ChooseLines extends BaseFunction {
  override minParams = 2
  override maxParams = 255
  protected columns = false

  override calculate(array: Value, ...indexes: Value[]): Value {
    if (array.isError()) return array
    const data = this.columns ? transpose(rowsOf(array)) : rowsOf(array)
    const picked: Value[][] = []
    for (const argument of indexes) {
      for (const cell of flat(argument)) {
        const index = integer(cell, 0)
        if (isValue(index)) return index
        const line = data[index > 0 ? index - 1 : data.length + index]
        if (index === 0 || !line) return valueError()
        picked.push(line)
      }
    }
    return arrayOf(this, this.columns ? transpose(picked) : picked)
  }
}

export class ExcelChooseRows extends ChooseLines {}

export class ExcelChooseCols extends ChooseLines {
  protected override columns = true
}
