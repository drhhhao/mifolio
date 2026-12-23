/**
 * Text functions as a Chinese Excel computes them: numbers become text with 15
 * digits, TEXT knows the Chinese format codes, the B functions count DBCS
 * bytes, CHAR and CODE use the GBK code page, SEARCH takes wildcards and
 * DOLLAR writes the region's currency.
 */
import { numfmt } from '@univerjs/core'
import { BaseFunction } from '@univerjs/engine-formula'

import { MAX_DATE_SERIAL, parseDateText } from './excel-date'
import { formatExcelCodes } from './format-codes'
import { excelNumberText } from './number-text'
import {
  integer,
  isValue,
  lift,
  mapCells,
  num,
  str,
  valueError,
  wrapBuiltin,
  type Value,
} from './values'

export interface ParityLocale {
  /** UI language, e.g. 'zh', 'en'. */
  readonly lang: () => string
  readonly currencySymbol: () => string
  readonly longDate: () => string
}

const isDbcs = (locale: ParityLocale) => /^(zh|ja|ko)/.test(locale.lang())
const isChinese = (locale: ParityLocale) => locale.lang().startsWith('zh')

/** A value's text the way Excel concatenates it. */
export function excelText(value: Value): string {
  if (value.isNull()) return ''
  if (value.isBoolean()) return value.getValue() ? 'TRUE' : 'FALSE'
  if (value.isNumber()) return excelNumberText(Number(value.getValue()))
  return String(value.getValue())
}

/// Numbers (and, for PROPER, logicals) in the given argument positions reach the
/// builtin as Excel's text of them.
function textArguments(
  name: string,
  isTextArgument: (index: number) => boolean,
  options: { logicals?: boolean } = {},
): BaseFunction | null {
  return wrapBuiltin(name, function (args, call) {
    return call(
      args.map((arg, index) => {
        if (!isTextArgument(index)) return arg
        return mapCells(this, arg, (cell) => {
          if (cell.isNumber()) return str(excelText(cell))
          if (options.logicals && cell.isBoolean()) {
            return str(cell.getValue() ? 'True' : 'False')
          }
          return cell
        })
      }),
    )
  })
}

const byteWidth = (char: string): number => {
  const code = char.codePointAt(0)!
  return code < 0x80 || (code >= 0xff61 && code <= 0xff9f) ? 1 : 2
}

const byteLength = (text: string): number =>
  Array.from(text).reduce((sum, char) => sum + byteWidth(char), 0)

/// The bytes [start, start + count) of a DBCS string; a character cut in half
/// leaves a space, as Excel does.
export function sliceBytes(text: string, start: number, count: number): string {
  const end = start + count
  let position = 0
  let out = ''
  for (const char of text) {
    const next = position + byteWidth(char)
    if (position >= start && next <= end) out += char
    else if (next > start && position < end) out += ' '
    position = next
  }
  return out
}

function wildcardPattern(find: string): RegExp {
  let source = ''
  for (let i = 0; i < find.length; i += 1) {
    const char = find[i]!
    const next = find[i + 1]
    if (char === '~' && (next === '*' || next === '?' || next === '~')) {
      source += `\\${next}`
      i += 1
    } else if (char === '*') source += '.*?'
    else if (char === '?') source += '.'
    else source += char.replace(/[\\^$.|+(){}[\]]/g, '\\$&')
  }
  return new RegExp(source, 'isu')
}

/** SEARCH: 1-based character position of `find` from `start`, or null. */
export function searchPosition(find: string, within: string, start: number): number | null {
  if (start < 1 || start > within.length) return find === '' && start === 1 ? 1 : null
  const match = wildcardPattern(find).exec(within.slice(start - 1))
  return match ? start + match.index : null
}

class Search extends BaseFunction {
  override minParams = 2
  override maxParams = 3

  constructor(
    name: string,
    private readonly bytes: boolean,
    private readonly locale: ParityLocale,
  ) {
    super(name as never)
  }

  override calculate(findText: Value, withinText: Value, startNum?: Value): Value {
    return lift(this, [findText, withinText, startNum ?? num(1)], ([find, within, start]) => {
      for (const cell of [find!, within!]) if (cell.isError()) return cell
      const from = integer(start, 1)
      if (isValue(from)) return from
      const text = excelText(within!)
      const byBytes = this.bytes && isDbcs(this.locale)
      // SEARCHB counts its start in bytes.
      let at = from
      if (byBytes && from > 1) {
        const head = sliceBytes(text, 0, from - 1)
        at = head.length + 1
        if (from > byteLength(text)) return valueError()
      }
      const position = searchPosition(excelText(find!), text, at)
      if (position === null) return valueError()
      return num(byBytes ? byteLength(text.slice(0, position - 1)) + 1 : position)
    })
  }
}

let gbk: Map<string, number> | null = null

/** The GBK (code page 936) code of a character; '?' when it has none. */
export function gbkCode(char: string): number {
  const code = char.codePointAt(0)!
  if (code < 0x80) return code
  if (char.startsWith('\uf8f5')) return 255
  if (!gbk) {
    gbk = new Map([['€', 128]])
    const decoder = new TextDecoder('gbk')
    const bytes = new Uint8Array(2)
    for (let lead = 0x81; lead <= 0xfe; lead += 1) {
      for (let trail = 0x40; trail <= 0xfe; trail += 1) {
        bytes[0] = lead
        bytes[1] = trail
        const decoded = decoder.decode(bytes)
        if (decoded.length === 1 && decoded !== '\ufffd' && !gbk.has(decoded)) {
          gbk.set(decoded, lead * 256 + trail)
        }
      }
    }
  }
  return gbk.get(String.fromCodePoint(code)) ?? 63
}

/** CHAR(n) on code page 936: a lone lead byte prints as a space. */
export function gbkChar(code: number): string {
  if (code < 128) return String.fromCharCode(code)
  if (code === 128) return '€'
  return code === 255 ? '\uf8f5' : ' '
}

function formatCurrency(value: number, decimals: number, symbol: string, chinese: boolean): string {
  const factor = 10 ** decimals
  const rounded =
    (Math.sign(value) * Math.round(Number((Math.abs(value) * factor).toPrecision(15)))) / factor
  const digits = Math.abs(rounded).toLocaleString('en-US', {
    minimumFractionDigits: Math.max(0, decimals),
    maximumFractionDigits: Math.max(0, decimals),
  })
  if (rounded >= 0) return symbol + digits
  return chinese ? `${symbol}-${digits}` : `(${symbol}${digits})`
}

const COLOR_TAG = /\[(?:黑色|绿色|白色|蓝色|洋红|黄色|蓝绿|红色|颜色\s*\d+)\]/g

/** TEXT(value, format) for one cell pair; null leaves it to the builtin. */
function textFunction(value: Value, format: Value, locale: ParityLocale): Value | null {
  if (value.isError()) return value
  if (format.isError()) return format
  const pattern = format.isNull() ? '' : String(format.getValue())
  if (value.isBoolean()) return str(value.getValue() ? 'TRUE' : 'FALSE')
  let input: number | string = value.isNull() ? 0 : (value.getValue() as number | string)
  if (typeof input === 'string') {
    const parsed = parseDateText(input)
    if (parsed === null) return str(input)
    if (parsed) input = (parsed.date ?? 0) + (parsed.time ?? 0)
    else if (input.trim() !== '' && Number.isFinite(Number(input))) input = Number(input)
    else {
      const date = numfmt.parseDate(input) ?? numfmt.parseTime(input)
      if (date && typeof date.v === 'number') input = date.v
    }
  }
  if (pattern === '') return str('')
  const custom = formatExcelCodes(pattern, input, { longDate: locale.longDate() })
  if (custom !== null) return str(custom)
  if (typeof input === 'number') {
    let type: string
    try {
      type = String(numfmt.getFormatInfo(pattern).type)
    } catch {
      return null
    }
    if (/date|time/.test(type) && (input < 0 || input >= MAX_DATE_SERIAL + 1)) return valueError()
  }
  return null
}

function textExecutor(locale: ParityLocale): BaseFunction | null {
  return wrapBuiltin('TEXT', function (args, call) {
    const [value, format] = args as [Value, Value]
    return lift(this, [value, format], ([cell, code]) => {
      const own = textFunction(cell!, code!, locale)
      if (own) return own
      const plain = code!.isString() ? str(String(code!.getValue()).replace(COLOR_TAG, '')) : code!
      return call([cell!, plain])
    })
  })
}

function dollarExecutor(locale: ParityLocale): BaseFunction | null {
  return wrapBuiltin('DOLLAR', function (args, call) {
    const [value, decimals] = args as [Value, Value?]
    return lift(this, decimals ? [value, decimals] : [value], ([cell, places]) => {
      let number = cell!
      if (number.isString()) number = number.convertToNumberObjectValue()
      if (number.isError()) return number
      const digits = places === undefined ? 2 : integer(places, 0)
      if (isValue(digits)) return digits
      if (digits > 127) return valueError()
      // Excel stops at 15 significant digits; beyond that the builtin's answer.
      if (digits > 15) return call(args)
      return str(
        formatCurrency(
          Number(number.getValue()),
          digits,
          locale.currencySymbol(),
          isChinese(locale),
        ),
      )
    })
  })
}

/// A function counting DBCS bytes; the builtin answers outside DBCS languages.
function byteExecutor(
  name: string,
  locale: ParityLocale,
  apply: (text: string, args: Value[]) => Value,
): BaseFunction | null {
  return wrapBuiltin(name, function (args, call) {
    if (!isDbcs(locale)) return call(args)
    return lift(this, args, ([text, ...rest]) => {
      if (text!.isError()) return text!
      const failed = rest.find((cell) => cell.isError())
      return failed ?? apply(excelText(text!), rest)
    })
  })
}

const count = (value: Value | undefined, fallback: number, minimum: number): number | Value => {
  const n = integer(value, fallback)
  return !isValue(n) && n < minimum ? valueError() : n
}

export function createTextExecutors(locale: ParityLocale): (BaseFunction | null)[] {
  const first = (index: number) => index === 0
  const firstTwo = (index: number) => index < 2
  return [
    textExecutor(locale),
    dollarExecutor(locale),
    new Search('SEARCH', false, locale),
    new Search('SEARCHB', true, locale),
    textArguments('LEN', first),
    textArguments('LEFT', first),
    textArguments('RIGHT', first),
    textArguments('MID', first),
    textArguments('TRIM', first),
    textArguments('LOWER', first),
    textArguments('CLEAN', first),
    textArguments('REPT', first),
    textArguments('FIND', firstTwo),
    textArguments('EXACT', firstTwo),
    textArguments('SUBSTITUTE', (index) => index < 3),
    textArguments('REPLACE', (index) => index === 0 || index === 3),
    textArguments('CONCAT', () => true),
    textArguments('CONCATENATE', () => true),
    textArguments('TEXTJOIN', (index) => index !== 1),
    textArguments('PROPER', first, { logicals: true }),
    // JavaScript upper-cases ß to SS; Excel keeps it.
    wrapBuiltin('UPPER', function (args) {
      return mapCells(this, args[0]!, (cell) =>
        cell.isError() ? cell : str(excelText(cell).replace(/[^ß]+/g, (run) => run.toUpperCase())),
      )
    }),
    byteExecutor('LENB', locale, (text) => num(byteLength(text))),
    byteExecutor('LEFTB', locale, (text, [n]) => {
      const length = count(n, 1, 0)
      return isValue(length) ? length : str(sliceBytes(text, 0, length))
    }),
    byteExecutor('RIGHTB', locale, (text, [n]) => {
      const length = count(n, 1, 0)
      if (isValue(length)) return length
      const total = byteLength(text)
      return str(sliceBytes(text, Math.max(0, total - length), Math.min(length, total)))
    }),
    byteExecutor('MIDB', locale, (text, [start, n]) => {
      const from = count(start, 1, 1)
      if (isValue(from)) return from
      const length = count(n, 0, 0)
      return isValue(length) ? length : str(sliceBytes(text, from - 1, length))
    }),
    byteExecutor('REPLACEB', locale, (text, [start, n, next]) => {
      const from = count(start, 1, 1)
      if (isValue(from)) return from
      const length = count(n, 0, 0)
      if (isValue(length)) return length
      const total = byteLength(text)
      const head = sliceBytes(text, 0, from - 1)
      const tail = sliceBytes(text, from - 1 + length, Math.max(0, total - from + 1 - length))
      return str(head + excelText(next!) + tail)
    }),
    wrapBuiltin('CHAR', function (args, call) {
      if (!isChinese(locale)) return call(args)
      return mapCells(this, args[0]!, (cell) => {
        if (cell.isError()) return cell
        const code = integer(cell, 0)
        if (isValue(code)) return code
        return code >= 1 && code <= 255 ? str(gbkChar(code)) : valueError()
      })
    }),
    wrapBuiltin('CODE', function (args, call) {
      if (!isChinese(locale)) return call(args)
      return mapCells(this, args[0]!, (cell) => {
        if (cell.isError()) return cell
        const text = excelText(cell)
        return text ? num(gbkCode(text)) : valueError()
      })
    }),
    wrapBuiltin('UNICODE', function (args, call) {
      const [value] = args as [Value]
      return !value.isArray() && excelText(value) === '' ? valueError() : call(args)
    }),
  ]
}
