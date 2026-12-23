/**
 * Logical, coercion, statistical and engineering corrections, plus
 * ANCHORARRAY (the file form of the A1# spill reference).
 */
import { BaseFunction, FormulaDataModel, IFormulaRuntimeService } from '@univerjs/engine-formula'

import { parseDateText } from './excel-date'
import { excelNumberText } from './number-text'
import {
  arrayOf,
  blank,
  bool,
  integer,
  isArray,
  lift,
  mapCells,
  num,
  numError,
  refError,
  str,
  valueError,
  wrapBuiltin,
  type Value,
} from './values'

/** The logical a condition means: text must spell TRUE or FALSE. */
function condition(cell: Value): Value {
  if (!cell.isString()) return cell
  const text = String(cell.getValue()).toUpperCase()
  return text === 'TRUE' || text === 'FALSE' ? bool(text === 'TRUE') : valueError()
}

/** Text a Chinese Excel reads as a number beyond the engine's own forms. */
export function parseExcelNumber(raw: string): number | null | undefined {
  const text = raw.trim()
  const parens = /^\(\s*[¥$]?\s*(\d[\d,]*(?:\.\d+)?)\s*\)$/.exec(text)
  if (parens) return -Number(parens[1]!.replace(/,/g, ''))
  const fraction = /^([+-])?(\d+) (\d+)\/(\d+)$/.exec(text)
  if (fraction && Number(fraction[4]) !== 0) {
    const value = Number(fraction[2]) + Number(fraction[3]) / Number(fraction[4])
    return fraction[1] === '-' ? -value : value
  }
  const parsed = parseDateText(text)
  if (parsed === undefined) return undefined
  return parsed === null ? null : (parsed.date ?? 0) + (parsed.time ?? 0)
}

/// AVERAGEA and friends: inside a range or array, text counts as 0 and logicals
/// as 1/0; a text typed straight into the argument is still converted.
function textAsZero(name: string): BaseFunction | null {
  return wrapBuiltin(name, function (args, call) {
    return call(
      args.map((arg) =>
        isArray(arg)
          ? mapCells(this, arg, (cell) => {
              if (cell.isString()) return num(0)
              return cell.isBoolean() ? num(cell.getValue() ? 1 : 0) : cell
            })
          : arg,
      ),
    )
  })
}

/// MEDIAN reads only the numbers of a range or array.
function numbersOnly(name: string): BaseFunction | null {
  return wrapBuiltin(name, function (args, call) {
    return call(
      args.map((arg) =>
        isArray(arg)
          ? mapCells(this, arg, (cell) => (cell.isString() || cell.isBoolean() ? blank() : cell))
          : arg,
      ),
    )
  })
}

const LANCZOS = [
  0.999999999999809932, 676.5203681218851, -1259.1392167224028, 771.32342877765313,
  -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6,
  1.5056327351493116e-7,
]

export function gammaValue(x: number): number {
  if (x < 0.5) return Math.PI / (Math.sin(Math.PI * x) * gammaValue(1 - x))
  if (Number.isInteger(x) && x <= 171) {
    let result = 1
    for (let i = 2; i < x; i += 1) result *= i
    return result
  }
  const shifted = x - 1
  const t = shifted + 7.5
  let sum = LANCZOS[0]!
  for (let i = 1; i < 9; i += 1) sum += LANCZOS[i]! / (shifted + i)
  return Math.sqrt(2 * Math.PI) * t ** (shifted + 0.5) * Math.exp(-t) * sum
}

function complexText(real: number, imaginary: number, suffix: string): string {
  const part = (value: number) => excelNumberText(Number(value.toPrecision(15)))
  if (imaginary === 0) return part(real)
  const unit = Math.abs(imaginary) === 1 ? (imaginary < 0 ? '-' : '') : part(imaginary)
  if (real === 0) return unit + suffix
  return part(real) + (imaginary > 0 ? '+' : '') + unit + suffix
}

class AnchorArray extends BaseFunction {
  override needsReferenceObject = true
  override minParams = 1
  override maxParams = 1

  constructor(private readonly spill: SpillReader) {
    super('ANCHORARRAY' as never)
  }

  override calculate(anchor: Value): Value {
    return this.spill(this, anchor)
  }
}

interface AnchorReference {
  isReferenceObject(): boolean
  getRangePosition(): { startRow: number; startColumn: number }
  getUnitId(): string
  getSheetId(): string
}

export type SpillReader = (fn: BaseFunction | null, anchor: unknown) => Value

/** Reads the range a dynamic-array formula at `anchor` spills into. */
export function spillReader(
  model: () => FormulaDataModel,
  runtime: () => IFormulaRuntimeService,
): SpillReader {
  return (fn, anchor) => {
    const reference = anchor as AnchorReference & Value
    if (reference.isError()) return reference
    if (!reference.isReferenceObject()) return refError()
    const { startRow, startColumn } = reference.getRangePosition()
    const unitId = reference.getUnitId()
    const sheetId = reference.getSheetId()
    const live = runtime().getUnitArrayFormula()?.[unitId]?.[sheetId]
    const stored = model().getArrayFormulaRange()?.[unitId]?.[sheetId]
    const range = live?.[startRow]?.[startColumn] ?? stored?.[startRow]?.[startColumn]
    if (!range) return refError()
    const liveCells = runtime().getRuntimeArrayFormulaCellData()?.[unitId]?.[sheetId]
    const storedCells = model().getArrayFormulaCellData()?.[unitId]?.[sheetId]
    const source = live?.[startRow]?.[startColumn] ? liveCells : storedCells
    const rows: Value[][] = []
    for (let r = range.startRow; r <= range.endRow; r += 1) {
      const line: Value[] = []
      for (let c = range.startColumn; c <= range.endColumn; c += 1) {
        // The runtime keeps an ObjectMatrix, the data model a plain matrix.
        const matrix = source as unknown as {
          getValue?(row: number, column: number): unknown
          [row: number]: Record<number, unknown> | undefined
        }
        const cell = (matrix?.getValue ? matrix.getValue(r, c) : matrix?.[r]?.[c]) as
          { v?: unknown; t?: number } | null | undefined
        line.push(cellValue(cell))
      }
      rows.push(line)
    }
    return arrayOf(fn ?? ({} as BaseFunction), rows)
  }
}

function cellValue(cell: { v?: unknown; t?: number } | null | undefined): Value {
  const v = cell?.v
  if (v === null || v === undefined) return blank()
  if (cell?.t === 3) return bool(Boolean(v))
  if (typeof v === 'number') return num(v)
  return str(String(v))
}

export function createMiscExecutors(spill: SpillReader): (BaseFunction | null)[] {
  return [
    new AnchorArray(spill),
    wrapBuiltin('IF', function (args, call) {
      const [test, ...rest] = args as [Value, ...Value[]]
      return call([mapCells(this, test, condition), ...rest])
    }),
    wrapBuiltin('NOT', function (args, call) {
      return call([mapCells(this, args[0]!, condition)])
    }),
    // IFS hands back an empty cell as 0 instead of treating it as no match.
    wrapBuiltin('IFS', function (args, call) {
      return call(
        args.map((arg, i) =>
          i % 2 === 1 ? mapCells(this, arg, (cell) => (cell.isNull() ? num(0) : cell)) : arg,
        ),
      )
    }),
    wrapBuiltin('VALUE', function (args, call) {
      return mapCells(this, args[0]!, (cell) => {
        if (!cell.isString()) return call([cell])
        const own = parseExcelNumber(String(cell.getValue()))
        if (own === undefined) return call([cell])
        return own === null ? valueError() : num(own)
      })
    }),
    wrapBuiltin('VALUETOTEXT', function (args, call) {
      return mapCells(this, call(args), (cell) =>
        cell.isNumber() ? str(excelNumberText(Number(cell.getValue()))) : cell,
      )
    }),
    textAsZero('AVERAGEA'),
    textAsZero('STDEVA'),
    textAsZero('STDEVPA'),
    textAsZero('VARA'),
    textAsZero('VARPA'),
    textAsZero('MAXA'),
    textAsZero('MINA'),
    numbersOnly('MEDIAN'),
    wrapBuiltin('GAMMA', function (args, call) {
      return mapCells(this, args[0]!, (cell) => {
        if (!cell.isNumber()) return call([cell])
        const x = Number(cell.getValue())
        if (x <= 0 && Number.isInteger(x)) return numError()
        const result = gammaValue(x)
        return Number.isFinite(result) ? num(result) : numError()
      })
    }),
    wrapBuiltin('FACTDOUBLE', function (args, call) {
      return mapCells(this, args[0]!, (cell) =>
        cell.isNumber() && Math.trunc(Number(cell.getValue())) === -1 ? num(1) : call([cell]),
      )
    }),
    wrapBuiltin('DB', function (args, call) {
      const [cost, salvage, life, period, month] = args.map((arg) =>
        arg.isNumber() ? Number(arg.getValue()) : Number.NaN,
      ) as [number, number, number, number, number?]
      const months = month === undefined ? 12 : Math.trunc(month)
      // The stub period after the last full year when the first one is short.
      if (!(
        period === life + 1 &&
        months >= 1 &&
        months < 12 &&
        cost > 0 &&
        salvage >= 0 &&
        life > 0
      )) {
        return call(args)
      }
      const rate = Math.round((1 - (salvage / cost) ** (1 / life)) * 1000) / 1000
      let total = (cost * rate * months) / 12
      for (let year = 2; year <= life; year += 1) total += (cost - total) * rate
      return num(((cost - total) * rate * (12 - months)) / 12)
    }),
    wrapBuiltin('CONVERT', function (args, call) {
      const [value, from, to] = args as [Value, Value, Value]
      const power = /^([A-Za-z]+)\^?([23])$/
      const source = from.isString() ? power.exec(String(from.getValue())) : null
      const target = to.isString() ? power.exec(String(to.getValue())) : null
      const result = call(args)
      if (!result.isError() || !source || !target || source[2] !== target[2]) return result
      const unit = call([num(1), str(source[1]!), str(target[1]!)])
      if (unit.isError() || !value.isNumber()) return result
      return num(Number(value.getValue()) * Number(unit.getValue()) ** Number(source[2]))
    }),
    // COMPLEX is text even when the imaginary part vanishes.
    wrapBuiltin('COMPLEX', function (args, call) {
      return mapCells(this, call(args), (cell) =>
        cell.isNumber() ? str(excelNumberText(Number(cell.getValue()))) : cell,
      )
    }),
    wrapBuiltin('IMPOWER', function (args, call) {
      const [text, exponent] = args as [Value, Value]
      return lift(this, [text, exponent], ([z, n]) => {
        const match = z!.isString()
          ? /^([+-]?\d*\.?\d+(?:[eE][+-]?\d+)?)?(?:([+-](?:\d*\.?\d+(?:[eE][+-]?\d+)?)?)([ij]))?$/.exec(
              String(z!.getValue()),
            )
          : null
        if (!match || !match[3] || !n!.isNumber()) return call([z!, n!])
        const real = Number(match[1] ?? 0)
        const coefficient = match[2]!
        const imaginary = coefficient === '+' ? 1 : coefficient === '-' ? -1 : Number(coefficient)
        const power = Number(n!.getValue())
        const radius = Math.hypot(real, imaginary) ** power
        const angle = Math.atan2(imaginary, real) * power
        return str(complexText(radius * Math.cos(angle), radius * Math.sin(angle), match[3]))
      })
    }),
    wrapBuiltin('ADDRESS', function (args, call) {
      const [row, column] = args.map((arg) => integer(arg, 1))
      const low = (n: number | Value | undefined) => typeof n === 'number' && n < 1
      return !args[0]!.isArray() && !args[1]!.isArray() && (low(row) || low(column))
        ? valueError()
        : call(args)
    }),
  ]
}
