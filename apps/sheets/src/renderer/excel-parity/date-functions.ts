/**
 * Date functions on Excel's calendar: the 1900 leap day, Chinese date text,
 * EDATE's month-end clamp.
 */
import { BaseFunction } from '@univerjs/engine-formula'

import { addMonths, dateParts, dateSerial, MAX_DATE_SERIAL, parseDateText } from './excel-date'
import {
  integer,
  isValue,
  lift,
  mapCells,
  num,
  numError,
  scalar,
  valueError,
  wrapBuiltin,
  type Value,
} from './values'

/// Excel's short date as a result pattern; the entry hook localises it.
export const ENGINE_DATE_PATTERN = 'yyyy/mm/dd;@'

/** Text in a date argument becomes its serial; other values pass through. */
function dateArgument(value: Value): Value {
  if (!value.isString()) return value
  const parsed = parseDateText(String(value.getValue()))
  if (parsed === undefined) return value
  return parsed === null ? valueError() : num((parsed.date ?? 0) + (parsed.time ?? 0))
}

function withDateText(name: string, positions: readonly number[]): BaseFunction | null {
  return wrapBuiltin(name, function (args, call) {
    return call(
      args.map((arg, i) => (positions.includes(i) ? mapCells(this, arg, dateArgument) : arg)),
    )
  })
}

/// YEAR/MONTH/DAY of one cell; the builtin answers for text it parses itself.
function datePart(name: 'YEAR' | 'MONTH' | 'DAY'): BaseFunction | null {
  const field = name === 'YEAR' ? 'year' : name === 'MONTH' ? 'month' : 'day'
  return wrapBuiltin(name, function (args, call) {
    return mapCells(this, args[0]!, (cell) => {
      const value = dateArgument(cell)
      if (value.isError()) return value
      if (value.isString()) return call([value])
      const serial = value.isNull() ? 0 : Number(value.getValue())
      if (serial < 0 || serial >= MAX_DATE_SERIAL + 1) return numError()
      return num(dateParts(serial)[field])
    })
  })
}

class ExcelDate extends BaseFunction {
  override minParams = 3
  override maxParams = 3

  override calculate(year: Value, month: Value, day: Value): Value {
    return lift(this, [year, month, day], (cells) => {
      const numbers: number[] = []
      for (const cell of cells) {
        let value = cell
        if (value.isString()) value = value.convertToNumberObjectValue()
        if (value.isError()) return value
        numbers.push(Math.floor(Number(value.getValue() ?? 0)))
      }
      const [year, m, d] = numbers as [number, number, number]
      let y = year
      if (y < 0 || y >= 10_000) return numError()
      if (y < 1900) y += 1900
      const serial = dateSerial(y, m, d)
      if (serial < 0 || serial > MAX_DATE_SERIAL) return numError()
      return num(serial, ENGINE_DATE_PATTERN)
    })
  }
}

class ExcelEdate extends BaseFunction {
  override minParams = 2
  override maxParams = 2

  override calculate(startDate: Value, months: Value): Value {
    return lift(this, [startDate, months], ([start, count]) => {
      const date = dateArgument(start!)
      if (date.isError()) return date
      if (count!.isError()) return count!
      if (date.isBoolean() || date.isString() || count!.isBoolean()) return valueError()
      const shift = integer(count, 0)
      if (isValue(shift)) return shift
      const serial = date.isNull() ? 0 : Math.floor(Number(date.getValue()))
      if (serial < 0 || serial > MAX_DATE_SERIAL) return numError()
      const result = addMonths(serial, shift)
      return result === null || result < 0 ? numError() : num(result)
    })
  }
}

/// DATEVALUE / TIMEVALUE for the Chinese forms; English text stays builtin.
function textValueFunction(
  name: 'DATEVALUE' | 'TIMEVALUE',
  pick: (parsed: { date: number | null; time: number | null }) => number,
): BaseFunction | null {
  return wrapBuiltin(name, function (args, call) {
    return mapCells(this, args[0]!, (cell) => {
      if (!cell.isString()) return call([cell])
      const parsed = parseDateText(String(cell.getValue()))
      if (parsed === undefined) return scalar(call([cell]))
      return parsed === null ? valueError() : num(pick(parsed))
    })
  })
}

export function createDateExecutors(): (BaseFunction | null)[] {
  return [
    new ExcelDate('DATE' as never),
    new ExcelEdate('EDATE' as never),
    datePart('YEAR'),
    datePart('MONTH'),
    datePart('DAY'),
    textValueFunction('DATEVALUE', (parsed) => parsed.date ?? 0),
    textValueFunction('TIMEVALUE', (parsed) => parsed.time ?? 0),
    withDateText('WEEKDAY', [0]),
    withDateText('WEEKNUM', [0]),
    withDateText('ISOWEEKNUM', [0]),
    withDateText('HOUR', [0]),
    withDateText('MINUTE', [0]),
    withDateText('SECOND', [0]),
    withDateText('EOMONTH', [0]),
    withDateText('DAYS', [0, 1]),
    withDateText('DAYS360', [0, 1]),
    withDateText('DATEDIF', [0, 1]),
    withDateText('YEARFRAC', [0, 1]),
    withDateText('NETWORKDAYS', [0, 1]),
    withDateText('NETWORKDAYS.INTL', [0, 1]),
    withDateText('WORKDAY', [0]),
    withDateText('WORKDAY.INTL', [0]),
  ]
}
