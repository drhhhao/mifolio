/**
 * The number format codes of a Chinese Excel that numfmt does not know:
 * aaa/aaaa weekdays, [DBNum1-3] Chinese numerals, the Chinese General and day-half words, the
 * system long date/time tags, and AM/PM staying Latin under a Chinese locale.
 * TEXT() and cell display both go through here.
 */
import { numfmt } from '@univerjs/core'

import { dateParts, MAX_DATE_SERIAL, weekdayIndex } from './excel-date'
import { excelNumberText } from './number-text'

export interface FormatCodeOptions {
  /** The system long date, used by [$-F800] / [$-x-sysdate]. */
  readonly longDate?: string | undefined
  /** numfmt locale for month and English weekday names. */
  readonly locale?: string | undefined
}

const WEEKDAYS = ['日', '一', '二', '三', '四', '五', '六']
const JAPANESE_WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土']
const DIGITS = ['', '○一二三四五六七八九', '零壹贰叁肆伍陆柒捌玖', '０１２３４５６７８９']
const BIG_UNITS = ['', '万', '亿', '兆']
const JAPANESE_LOCALE = /\[\$-(?:411|ja-JP)\]/i
/** AM/PM stays Latin unless the pattern names a locale such as [$-804]. */
const DAY_HALVES: readonly (readonly [RegExp, string, string])[] = [
  [/\[\$-(?:804|404|C04|1004|zh(?:-[A-Za-z]+)?)\]/i, '上午', '下午'],
  [/\[\$-(?:411|ja-JP)\]/i, '午前', '午後'],
  [/\[\$-(?:412|ko-KR)\]/i, '오전', '오후'],
]

/// The pattern without quoted text and escapes, for token detection.
function bare(pattern: string): string {
  return pattern.replace(/"[^"]*"|\\.|[_*]./g, '')
}

export function needsExcelFormatCodes(pattern: string): boolean {
  const code = bare(pattern)
  return /\[DBNum[123]\]|G\/通用格式|通用格式|aaa|上午\/下午|am\/pm|a\/p|\[\$-(?:F800|F400|x-sysdate|x-systime)\]/i.test(
    code,
  )
}

function sections(pattern: string): string[] {
  const out: string[] = []
  let current = ''
  let quoted = false
  for (let i = 0; i < pattern.length; i += 1) {
    const char = pattern[i]!
    if (char === '"') quoted = !quoted
    if (!quoted && char === '\\') {
      current += char + (pattern[i + 1] ?? '')
      i += 1
      continue
    }
    if (!quoted && char === ';') {
      out.push(current)
      current = ''
    } else current += char
  }
  out.push(current)
  return out
}

const mapDigits = (text: string, kind: number): string =>
  text.replace(/\d/g, (digit) => DIGITS[kind]![Number(digit)]!)

/// Spells a whole number under [DBNum] with units and zero marks, as Excel does.
function chineseInteger(digits: string, kind: number): string {
  if (digits.length > 16) return mapDigits(digits, kind)
  const units = kind === 2 ? ['', '拾', '佰', '仟'] : ['', '十', '百', '千']
  const zero = DIGITS[kind]![0]!
  const groups: string[] = []
  for (let end = digits.length; end > 0; end -= 4) {
    groups.unshift(digits.slice(Math.max(0, end - 4), end))
  }
  let out = ''
  let skippedGroup = false
  groups.forEach((group, index) => {
    const value = Number(group)
    if (value === 0) {
      skippedGroup = true
      return
    }
    if (out && (skippedGroup || value < 1000)) out += zero
    skippedGroup = false
    let zeroPending = false
    let started = false
    const padded = group.padStart(4, '0')
    for (let i = 0; i < 4; i += 1) {
      const digit = Number(padded[i])
      if (digit === 0) {
        zeroPending = started
        continue
      }
      if (zeroPending) out += zero
      zeroPending = false
      started = true
      out += DIGITS[kind]![digit]! + units[3 - i]!
    }
    out += BIG_UNITS[groups.length - 1 - index]!
  })
  return out || zero
}

function chineseGeneral(text: string, kind: number): string {
  const match = /^(\d+)(?:\.(\d+))?$/.exec(text)
  if (!match) return mapDigits(text, kind)
  const fraction = match[2] ? `.${mapDigits(match[2], kind)}` : ''
  return chineseInteger(match[1]!, kind) + fraction
}

/// The literal text of a format fragment that has no number tokens.
function literal(fragment: string): string {
  return fragment.replace(
    /"([^"]*)"|\\(.)|_.|\*./g,
    (token, quoted: string | undefined, escaped: string | undefined) => {
      if (quoted !== undefined) return quoted
      if (escaped !== undefined) return escaped
      return token.startsWith('_') ? ' ' : ''
    },
  )
}

const GENERAL_TOKEN = /G\/通用格式|通用格式|G\/General|General/i

function generalText(value: number): string {
  return String(numfmt.format('General', value))
}

interface DateToken {
  readonly kind: 'literal' | 'y' | 'm' | 'd' | 'h' | 's' | 'ampm' | 'weekday' | 'elapsed'
  readonly text: string
}

const DATE_TOKEN =
  /^(?:("[^"]*")|(\\.)|(_.)|(\*.)|(上午\/下午|am\/pm|a\/p)|(\[(?:h+|m+|s+)\])|(a{3,})|(y+|e+)|(g+)|(m+)|(d+)|(h+)|(s+(?:\.0+)?)|(.))/i

function dateTokens(section: string): DateToken[] | null {
  const tokens: DateToken[] = []
  let rest = section
  let dated = false
  while (rest) {
    const match = DATE_TOKEN.exec(rest)!
    const text = match[0]
    rest = rest.slice(text.length)
    let kind: DateToken['kind'] = 'literal'
    if (match[1] !== undefined) tokens.push({ kind, text: text.slice(1, -1) })
    else if (match[2] !== undefined) tokens.push({ kind, text: text[1]! })
    else if (match[3] !== undefined) tokens.push({ kind, text: ' ' })
    else if (match[4] !== undefined || match[9] !== undefined) continue
    else {
      if (match[5] !== undefined) kind = 'ampm'
      else if (match[6] !== undefined) kind = 'elapsed'
      else if (match[7] !== undefined) kind = 'weekday'
      else if (match[8] !== undefined) kind = 'y'
      else if (match[10] !== undefined) kind = 'm'
      else if (match[11] !== undefined) kind = 'd'
      else if (match[12] !== undefined) kind = 'h'
      else if (match[13] !== undefined) kind = 's'
      else if (/[0#?]/.test(text)) return null
      if (kind !== 'literal') dated = true
      tokens.push({ kind, text })
    }
  }
  return dated ? tokens : null
}

/// A numeric date field under [DBNum]; DBNum1 drops the leading one of 10-19.
function chineseField(value: number, width: number, kind: number): string {
  const spelled = chineseInteger(String(value), kind)
  const short = kind !== 2 && value >= 10 && value < 20 ? spelled.slice(1) : spelled
  return width > 1 && value < 10 ? DIGITS[kind]![0]! + short : short
}

function formatDate(
  tokens: DateToken[],
  value: number,
  dbnum: number,
  japanese: boolean,
  halves: readonly [string, string] | null,
  options: FormatCodeOptions,
): string | null {
  if (value < 0 || value >= MAX_DATE_SERIAL + 1) return null
  const secondsToken = tokens.find((t) => t.kind === 's')
  const fractionDigits = secondsToken?.text.split('.')[1]?.length ?? 0
  const scale = 10 ** fractionDigits
  const ticks = Math.round(value * 86_400 * scale)
  const serial = Math.floor(ticks / (86_400 * scale))
  const inDay = ticks - serial * 86_400 * scale
  const seconds = Math.floor(inDay / scale)
  const hour = Math.floor(seconds / 3600)
  const minute = Math.floor((seconds % 3600) / 60)
  const second = seconds % 60
  const { year, month, day } = dateParts(serial)
  const twelve = tokens.some((t) => t.kind === 'ampm')

  const number = (n: number, width: number): string =>
    dbnum ? chineseField(n, width, dbnum) : String(n).padStart(width, '0')
  const named = (token: string): string =>
    String(numfmt.format(token, serial, { locale: options.locale ?? 'en' }))
  const neighbour = (from: number, step: 1 | -1): DateToken | undefined => {
    for (let i = from + step; i >= 0 && i < tokens.length; i += step) {
      if (tokens[i]!.kind !== 'literal') return tokens[i]
    }
    return undefined
  }

  return tokens
    .map((token, index) => {
      const { kind, text } = token
      const width = Math.min(2, text.length)
      switch (kind) {
        case 'literal':
          return text
        case 'y': {
          const full = String(year).padStart(4, '0')
          if (text.length <= 2 && text[0]!.toLowerCase() === 'y') {
            return dbnum ? chineseField(year % 100, 2, dbnum) : full.slice(-2)
          }
          return dbnum ? mapDigits(full, dbnum) : full
        }
        case 'm': {
          const before = neighbour(index, -1)
          const isMinute =
            text.length <= 2 &&
            (before?.kind === 'h' ||
              before?.kind === 'elapsed' ||
              neighbour(index, 1)?.kind === 's')
          if (isMinute) return number(minute, width)
          return text.length > 2 ? named(text.toLowerCase()) : number(month, width)
        }
        case 'd':
          return text.length > 2 ? named(text.toLowerCase()) : number(day, width)
        case 'weekday': {
          const day = (japanese ? JAPANESE_WEEKDAYS : WEEKDAYS)[weekdayIndex(serial)]!
          if (text.length === 3) return day
          return japanese ? `${day}曜日` : `星期${day}`
        }
        case 'h':
          return number(twelve ? hour % 12 || 12 : hour, width)
        case 's': {
          const fraction = fractionDigits
            ? `.${String(inDay % scale).padStart(fractionDigits, '0')}`
            : ''
          return number(second, Math.min(2, text.split('.')[0]!.length)) + fraction
        }
        case 'ampm': {
          const after = hour >= 12
          if (text === '上午/下午') return after ? '下午' : '上午'
          const [am, pm] =
            halves && text.toLowerCase() === 'am/pm'
              ? halves
              : (text.split('/') as [string, string])
          return after ? pm : am
        }
        case 'elapsed': {
          const unit = text[1]!.toLowerCase()
          const total = Math.floor(ticks / scale)
          const whole =
            unit === 'h' ? Math.floor(total / 3600) : unit === 'm' ? Math.floor(total / 60) : total
          return number(whole, text.length - 2)
        }
      }
    })
    .join('')
}

/**
 * Formats with the codes above; null when the pattern needs none of them (or
 * cannot be applied to the value), so the caller's formatter takes over.
 */
export function formatExcelCodes(
  pattern: string,
  value: number | string,
  options: FormatCodeOptions = {},
): string | null {
  if (!needsExcelFormatCodes(pattern)) return null
  const all = sections(pattern)
  if (typeof value === 'string') {
    if (all.length >= 4) return all[3]!.split('@').map(literal).join(value)
    return value
  }
  let index = 0
  if (value < 0 && all.length >= 2) index = 1
  else if (value === 0 && all.length >= 3) index = 2
  const sign = value < 0 && index === 0 ? '-' : ''
  const magnitude = Math.abs(value)
  let section = all[index]!
  const dbnum = Number(/\[DBNum([123])\]/i.exec(section)?.[1] ?? 0)
  if (/\[\$-(?:F800|x-sysdate)\]/i.test(section)) {
    section = options.longDate ?? 'yyyy"年"m"月"d"日"'
  } else if (/\[\$-(?:F400|x-systime)\]/i.test(section)) {
    section = 'h:mm:ss'
  }
  const japanese = JAPANESE_LOCALE.test(section)
  const half = DAY_HALVES.find(([tag]) => tag.test(section))
  const halves = half ? ([half[1], half[2]] as const) : null
  // Colour, locale and numeral tags print nothing; [$¥-804] prints its symbol.
  section = section.replace(
    /\[(?!(?:h+|m+|s+)\])(?:\$([^\]-]*)(?:-[^\]]*)?|[^\]]*)\]/gi,
    (_tag, symbol: string | undefined) => (symbol ? `"${symbol}"` : ''),
  )

  // Under [DBNum] a large number is spelled out, not written in E notation.
  const spelledSource =
    dbnum && magnitude >= 1e11 && magnitude < 1e16
      ? excelNumberText(magnitude)
      : generalText(magnitude)
  const general = GENERAL_TOKEN.exec(bare(section))
  if (general) {
    const at = section.indexOf(general[0])
    const text = spelledSource
    return (
      sign +
      literal(section.slice(0, at)) +
      (dbnum ? chineseGeneral(text, dbnum) : text) +
      literal(section.slice(at + general[0].length))
    )
  }
  if (section.trim() === '') {
    return dbnum ? sign + chineseGeneral(spelledSource, dbnum) : ''
  }
  if (bare(section).includes('@')) return excelNumberText(value)
  const tokens = dateTokens(section)
  if (tokens) return formatDate(tokens, value, dbnum, japanese, halves, options)
  const formatted = String(numfmt.format(section, magnitude, { throws: false }))
  return sign + (dbnum ? mapDigits(formatted, dbnum) : formatted)
}

/** Handled by the regular display path outside a Chinese Excel. */
const REGIONAL_TOKENS = /am\/pm|a\/p|\[\$-(?:F800|F400|x-sysdate|x-systime)\]/gi

/**
 * The text a cell shows for patterns numfmt renders unlike Excel; null when
 * the regular formatter applies. A Chinese Excel spells ddd, mmm and AM/PM in
 * English unless the pattern names a locale (`englishNames`).
 */
export function formatExcelDisplay(
  pattern: string,
  value: number | string,
  options: FormatCodeOptions & { readonly englishNames: boolean },
): string | null {
  const { englishNames } = options
  if (!englishNames && !needsExcelFormatCodes(pattern.replace(REGIONAL_TOKENS, ''))) return null
  const text = formatExcelCodes(pattern, value, options)
  if (text !== null) return text
  if (!englishNames || typeof value !== 'number' || !/ddd|mmm/i.test(bare(pattern))) return null
  const formatted = String(numfmt.format(pattern, value, { locale: 'en', throws: false }))
  return formatted || null
}
