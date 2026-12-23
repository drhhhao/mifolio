/**
 * Small helpers over the engine's value objects, and the way an executor of
 * this module wraps the builtin it corrects.
 */
import {
  ArrayValueObject,
  BooleanValueObject,
  ErrorType,
  ErrorValueObject,
  functionArray,
  functionCompatibility,
  functionDatabase,
  functionDate,
  functionEngineering,
  functionFinancial,
  functionInformation,
  functionLogical,
  functionLookup,
  functionMath,
  functionStatistical,
  functionText,
  functionUniver,
  NullValueObject,
  NumberValueObject,
  StringValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

export type Value = BaseValueObject

type FunctionCtor = new (name: string) => BaseFunction

const BUILTIN_GROUPS = (): readonly unknown[][] => [
  functionArray,
  functionCompatibility,
  functionDatabase,
  functionDate,
  functionEngineering,
  functionFinancial,
  functionInformation,
  functionLogical,
  functionLookup,
  functionMath,
  functionStatistical,
  functionText,
  functionUniver,
]

export function builtin(name: string): FunctionCtor | null {
  for (const group of BUILTIN_GROUPS()) {
    const found = (group as [FunctionCtor, string][]).find((entry) => entry[1] === name)
    if (found) return found[0]
  }
  return null
}

export type Hook = (this: BaseFunction, args: Value[], call: (args: Value[]) => Value) => Value

/** The builtin `name` with `hook` around its calculate. */
export function wrapBuiltin(name: string, hook: Hook): BaseFunction | null {
  const Builtin = builtin(name)
  if (!Builtin) return null
  class Wrapped extends Builtin {
    override calculate(...args: Value[]): Value {
      const call = (next: Value[]) =>
        (super.calculate as (...a: Value[]) => Value).apply(this, next)
      return hook.call(this, args, call)
    }
  }
  return new Wrapped(name as never)
}

export const num = (value: number, pattern?: string): Value =>
  NumberValueObject.create(value, pattern)
export const str = (value: string): Value => StringValueObject.create(value)
export const bool = (value: boolean): Value => BooleanValueObject.create(value)
export const blank = (): Value => NullValueObject.create()
export const err = (type: ErrorType): Value => ErrorValueObject.create(type)
export const valueError = (): Value => err(ErrorType.VALUE)
export const numError = (): Value => err(ErrorType.NUM)
export const refError = (): Value => err(ErrorType.REF)
export const naError = (): Value => err(ErrorType.NA)

export const isArray = (value: Value | undefined): value is Value & ArrayValueObject =>
  value?.isArray() === true

export function size(value: Value | undefined): { rows: number; columns: number } {
  if (!isArray(value)) return { rows: 1, columns: 1 }
  const array = value as ArrayValueObject
  return { rows: array.getRowCount(), columns: array.getColumnCount() }
}

/** The cell at (row, column) under Excel's broadcasting of 1-wide arrays. */
export function at(value: Value, row: number, column: number): Value {
  if (!isArray(value)) return value
  const { rows, columns } = size(value)
  const r = rows === 1 ? 0 : row
  const c = columns === 1 ? 0 : column
  if (r >= rows || c >= columns) return naError()
  return (value as ArrayValueObject).get(r, c) ?? blank()
}

export function scalar(value: Value): Value {
  if (!isArray(value)) return value
  return (value as ArrayValueObject).get(0, 0) ?? blank()
}

/** The array's cells as fresh rows; the source array is never touched. */
export function rowsOf(value: Value): Value[][] {
  const { rows, columns } = size(value)
  return Array.from({ length: rows }, (_, r) =>
    Array.from({ length: columns }, (_, c) => at(value, r, c)),
  )
}

export const transpose = <T>(rows: readonly T[][]): T[][] =>
  (rows[0] ?? []).map((_, c) => rows.map((row) => row[c]!))

export function arrayOf(fn: BaseFunction, rows: Value[][]): Value {
  if (rows.length === 1 && rows[0]!.length === 1) return rows[0]![0]!
  return ArrayValueObject.create({
    calculateValueList: rows,
    rowCount: rows.length,
    columnCount: rows[0]?.length ?? 0,
    unitId: fn.unitId ?? '',
    sheetId: fn.subUnitId ?? '',
    row: fn.row,
    column: fn.column,
  })
}

/** Applies `each` element by element when any argument is an array. */
export function lift(fn: BaseFunction, args: Value[], each: (cells: Value[]) => Value): Value {
  if (!args.some((arg) => arg?.isArray())) return each(args)
  const shape = args.reduce(
    (acc, arg) => {
      const { rows, columns } = size(arg)
      return { rows: Math.max(acc.rows, rows), columns: Math.max(acc.columns, columns) }
    },
    { rows: 1, columns: 1 },
  )
  return arrayOf(
    fn,
    Array.from({ length: shape.rows }, (_, r) =>
      Array.from({ length: shape.columns }, (_, c) => each(args.map((arg) => at(arg, r, c)))),
    ),
  )
}

/** Maps every cell of an argument, keeping scalars scalar. */
export function mapCells(fn: BaseFunction, value: Value, each: (cell: Value) => Value): Value {
  if (!isArray(value)) return each(value)
  return arrayOf(
    fn,
    rowsOf(value).map((row) => row.map(each)),
  )
}

/** A whole-number argument, or the error to return. */
export function integer(value: Value | undefined, fallback: number): number | Value {
  if (value === undefined) return fallback
  let cell = scalar(value)
  if (cell.isNull()) return fallback
  if (cell.isString()) cell = cell.convertToNumberObjectValue()
  if (cell.isError()) return cell
  const number = Number(cell.getValue())
  return Number.isFinite(number) ? Math.trunc(number) : valueError()
}

export const isValue = (result: unknown): result is Value =>
  typeof result === 'object' && result !== null
