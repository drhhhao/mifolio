/**
 * Excel parity for typed cell input and commit:
 * - Typed booleans (`TRUE`/`FALSE`) commit with explicit `CellValueType.BOOLEAN`
 * - Typed error literals (`#N/A`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#NULL!`)
 *   normalize to uppercase and carry the error-literal marker so save emits `t="e"`
 * - Numbers with >15 significant digits truncate toward zero to 15 significant digits
 *   (except apostrophe `FORCE_STRING` and `@` text-formatted cells)
 * - Alt+Enter multiline text enables `WrapStrategy.WRAP` so Excel displays multiple lines
 * - CJK dates (YYYY-Y/M/D, M/D, YYYY-Y/M with CJK suffixes, Korean Y/M/D), mixed fractions
 *   (`1 1/2`, `0 1/2`), durations >= 24h (`24:00`, `25:00`), locale-aware date order
 *   (`zh-CN` YMD vs `en-US` MDY vs `d/m/y` DMY), and Excel time/currency formats
 * - Formula commit: auto-balance missing closing `)` (`=2*(3+4` -> `=2*(3+4)`),
 *   reject array constants in reference-only arguments (`RANK.AVG(2.5,{1,2,3})`),
 *   translate relative references across selections on Ctrl+Enter, and return plain
 *   text from `HYPERLINK(...)` (no `\r\n` rich-text suffix).
 */
import {
  CellValueType,
  ICommandService,
  IUndoRedoService,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
  WrapStrategy,
  generateRandomId,
  isTextFormat,
  numfmt,
  type ICellData,
  type IRange,
  type IStyleData,
  type Nullable,
  type Workbook,
} from '@univerjs/core'
import {
  IHyperlinkEngineFormulaService,
  LexerTreeBuilder,
} from '@univerjs/engine-formula'
import { IRenderManagerService } from '@univerjs/engine-render'
import {
  AFTER_CELL_EDIT,
  BEFORE_CELL_EDIT,
  INumfmtService,
  SetRangeValuesCommand,
  SheetInterceptorService,
} from '@univerjs/sheets'
import { EditingRenderController } from '@univerjs/sheets-ui'
import { offsetFormulaRefs } from '@mifolio/xlsx-gateway/domain/formula-shift'
import {
  balanceFormulaParentheses,
  findRefArgArrayConstantViolation,
  missingClosingParenthesesCount,
  type RefArgArrayConstantViolation,
} from '@mifolio/xlsx-gateway/gateway/formula-safety'
import { getSystemShortDate } from '@mifolio/xlsx-gateway/shared/short-date'

import { getLang } from './i18n/locale'
import type { UniverRuntime } from './univer-state'

type Cell = Nullable<ICellData>

/// Exact set of typed error literals Excel turns into error cells (`t="e"`),
/// empirically verified against Excel 2024 ProPlus (note: `#SPILL!` and
/// `#CALC!` stay strings when typed directly).
export const TYPED_ERROR_LITERALS: ReadonlySet<string> = new Set([
  '#N/A',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#NULL!',
])

/// Custom property key carried on Univer `ICellData.custom` so edit-journal
/// distinguishes a typed error cell (`#N/A` in General) from an explicit text
/// cell (`'#N/A` or `#N/A` inside an `@` text-formatted cell).
export const ERROR_LITERAL_CUSTOM_KEY = '__mifolioErrorLiteral'

const ENGLISH_MONTHS: Readonly<Record<string, number>> = {
  jan: 1,
  january: 1,
  feb: 2,
  february: 2,
  mar: 3,
  march: 3,
  apr: 4,
  april: 4,
  may: 5,
  jun: 6,
  june: 6,
  jul: 7,
  july: 7,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  nov: 11,
  november: 11,
  dec: 12,
  december: 12,
}

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0
}

function daysInMonth(year: number, month: number): number {
  if (month === 2) return isLeapYear(year) ? 29 : 28
  if (month === 4 || month === 6 || month === 9 || month === 11) return 30
  return 31
}

/// Converts a validated Gregorian date into an Excel 1900-system serial
/// (including Excel's phantom 1900-02-29 at serial 60). Returns null if the
/// date is outside Excel's 1900..9999 range or is not a real calendar date.
export function excelSerialFromYmd(year: number, month: number, day: number): number | null {
  if (year < 1900 || year > 9999 || month < 1 || month > 12) return null
  if (year === 1900 && month === 2 && day === 29) return 60
  if (day < 1 || day > daysInMonth(year, month)) return null
  const days = (Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / 86_400_000
  return days < 61 ? days - 1 : days
}

function expandTwoDigitYear(year: number): number {
  return year <= 29 ? 2000 + year : 1900 + year
}

function normalizeFullwidthAscii(text: string): string {
  return text
    .replace(/[\uFF10-\uFF19]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xff10 + 48))
    .replace(/\uFF0B/g, '+')
    .replace(/\uFF0D/g, '-')
    .replace(/\uFF0E/g, '.')
}

/// Truncates a plain numeric string with >15 significant digits toward zero
/// (matching Excel's IEEE-754 15-significant-digit entry rule).
/// Returns:
/// - `number`: truncated finite number (caller stores as NUMBER)
/// - `'overflow'`: numeric syntax whose value overflows IEEE-754 (e.g. `1E+400`) -> stays STRING
/// - `null`: not a >15-sig-digit plain number (caller leaves to normal parsing)
export function truncateExcel15Digits(raw: string): number | 'overflow' | null {
  const normalized = normalizeFullwidthAscii(raw.trim())
  const match = /^([+-]?)(?:(\d+)(?:\.(\d*))?|\.(\d+))(?:[eE]([+-]?\d+))?$/.exec(normalized)
  if (!match) return null
  const [, sign = '', wholeA = '', fracA = '', fracB = '', exp = ''] = match
  const whole = wholeA
  const frac = fracA || fracB

  // Count significant digits (starting from the first non-zero digit).
  let sigCount = 0
  let started = false
  for (const ch of whole) {
    if (!started && ch === '0') continue
    started = true
    sigCount += 1
  }
  for (const ch of frac) {
    if (!started && ch === '0') continue
    started = true
    sigCount += 1
  }

  // Also check overflow even for <=15 significant digits (e.g. `1E+400`).
  if (sigCount <= 15) {
    const num = Number(normalized)
    if (!Number.isFinite(num)) return 'overflow'
    return null
  }

  let seen = 0
  const keep15 = (digits: string): string =>
    Array.from(digits, (digit) => {
      if (seen === 0 && digit === '0') return digit
      seen += 1
      return seen > 15 ? '0' : digit
    }).join('')

  const truncatedWhole = keep15(whole) || '0'
  const truncatedFrac = keep15(frac)
  const expr = `${sign}${truncatedWhole}${truncatedFrac ? `.${truncatedFrac}` : ''}${exp ? `e${exp}` : ''}`
  const value = Number(expr)
  return Number.isFinite(value) ? value : 'overflow'
}

export interface ParsedTypedValue {
  readonly v: number
  readonly z: string
}

/// Parses CJK dates (full Y/M/D, M/D, Y/M with CJK suffixes, and Korean
/// `2024년 3월 5일`, `3월 5일`) into Excel serials and native format codes.
export function parseCjkDate(text: string, now: Date = new Date()): ParsedTypedValue | null {
  const trimmed = text.trim()
  if (trimmed.length === 0 || trimmed.length > 32) return null

  const zhYmd = /^(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日$/.exec(trimmed)
  if (zhYmd) {
    const v = excelSerialFromYmd(Number(zhYmd[1]), Number(zhYmd[2]), Number(zhYmd[3]))
    return v === null ? null : { v, z: 'yyyy"年"m"月"d"日"' }
  }

  const zhMd = /^(\d{1,2})\s*月\s*(\d{1,2})\s*日$/.exec(trimmed)
  if (zhMd) {
    const v = excelSerialFromYmd(now.getFullYear(), Number(zhMd[1]), Number(zhMd[2]))
    return v === null ? null : { v, z: 'm"月"d"日"' }
  }

  const zhYm = /^(\d{4})\s*年\s*(\d{1,2})\s*月$/.exec(trimmed)
  if (zhYm) {
    const v = excelSerialFromYmd(Number(zhYm[1]), Number(zhYm[2]), 1)
    return v === null ? null : { v, z: 'yyyy"年"m"月"' }
  }

  const koYmd = /^(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일$/.exec(trimmed)
  if (koYmd) {
    const v = excelSerialFromYmd(Number(koYmd[1]), Number(koYmd[2]), Number(koYmd[3]))
    return v === null ? null : { v, z: 'yyyy"년" m"월" d"일"' }
  }

  const koMd = /^(\d{1,2})\s*월\s*(\d{1,2})\s*일$/.exec(trimmed)
  if (koMd) {
    const v = excelSerialFromYmd(now.getFullYear(), Number(koMd[1]), Number(koMd[2]))
    return v === null ? null : { v, z: 'm"월" d"일"' }
  }

  return null
}

/// Parses mixed fractions (`1 1/2`, `0 1/2`, `-1 1/2`, `1 3/16`) matching Excel.
export function parseMixedFraction(text: string): ParsedTypedValue | null {
  const match = /^([+-]?)\s*(\d+)\s+(\d+)\/(\d+)$/.exec(text.trim())
  if (!match) return null
  const [, signText = '', wholeText = '', numText = '', denText = ''] = match
  const whole = Number(wholeText)
  const num = Number(numText)
  const den = Number(denText)
  if (den === 0 || !Number.isFinite(whole) || !Number.isFinite(num) || !Number.isFinite(den)) {
    return null
  }
  const sign = signText === '-' ? -1 : 1
  const value = sign * (whole + num / den)
  if (!Number.isFinite(value)) return null
  return { v: value, z: den >= 10 ? '# ??/??' : '# ?/?' }
}

/// Parses durations >= 24h (`24:00`, `25:00`, `25:30:15`, `100:05`) and clean
/// Excel time formats (`12:30` -> `h:mm`, `12:30:45` -> `h:mm:ss`, `3:` -> `h:mm`).
export function parseDurationOrTime(text: string): ParsedTypedValue | 'force-text' | null {
  const trimmed = text.trim()
  if (trimmed.length === 0 || trimmed.length > 32) return null

  const bareHour = /^(\d{1,5}):$/.exec(trimmed)
  if (bareHour) {
    const hour = Number(bareHour[1])
    if (hour > 9999) return 'force-text'
    return { v: hour / 24, z: hour >= 24 ? '[h]:mm:ss' : 'h:mm' }
  }

  const hms = /^(\d{1,5}):(\d{1,2})(?::(\d{1,2})(?:\.(\d{1,3}))?)?$/.exec(trimmed)
  if (!hms) return null
  const hour = Number(hms[1])
  const minute = Number(hms[2])
  const hasSecond = hms[3] !== undefined
  const second = hasSecond ? Number(hms[3]) : 0
  const fracSecond = hms[4] !== undefined ? Number(`0.${hms[4]}`) : 0

  if (minute >= 60 || second >= 60 || hour > 9999) return 'force-text'
  const serial = (hour * 3600 + minute * 60 + second + fracSecond) / 86_400
  if (hour >= 24) return { v: serial, z: '[h]:mm:ss' }
  return { v: serial, z: hasSecond ? 'h:mm:ss' : 'h:mm' }
}

/// Parses locale-order-sensitive dates so YMD regions (`zh-CN`, `ja-JP`, `ko-KR`)
/// match Excel while MDY (`en-US`) and DMY (`en-GB`, `de-DE`) regions stay intact.
export function parseLocaleDate(
  text: string,
  shortDatePattern: string,
  lang: string,
  now: Date = new Date(),
): ParsedTypedValue | 'force-text' | null {
  const trimmed = text.trim()
  if (trimmed.length === 0 || trimmed.length > 32) return null

  // `Mar-24` (month name + 1..31): Excel treats a 1..31 number as day of the
  // current year (`24-Mar`, format `d-mmm`), only numbers > 31 or 4-digit years
  // (`Mar-35`, `Mar-2024`) become month-year (`mmm-yy`).
  const monthDayMatch = /^([A-Za-z]{3,9})[-/](\d{1,2})$/.exec(trimmed)
  if (monthDayMatch) {
    const month = ENGLISH_MONTHS[monthDayMatch[1]!.toLowerCase()]
    const num = Number(monthDayMatch[2])
    if (month !== undefined && num >= 1 && num <= daysInMonth(now.getFullYear(), month)) {
      const v = excelSerialFromYmd(now.getFullYear(), month, num)
      if (v !== null) return { v, z: 'd-mmm' }
    }
  }

  const isYmd = shortDatePattern.startsWith('y')
  const isMdy = shortDatePattern.startsWith('m')
  const langLower = lang.toLowerCase()

  if (isYmd) {
    const threePart = /^(\d{1,4})([/-])(\d{1,2})\2(\d{1,4})$/.exec(trimmed)
    if (threePart) {
      const [, p1 = '', , p2 = '', p3 = ''] = threePart
      // In a YMD region, `3/5/2024` (M/D/YYYY) is plain text, NOT a date.
      if (p1.length <= 2 && p3.length === 4) return 'force-text'
      if (p1.length === 4 && p3.length <= 2) {
        const v = excelSerialFromYmd(Number(p1), Number(p2), Number(p3))
        return v === null ? 'force-text' : { v, z: shortDatePattern }
      }
      if (p1.length <= 2 && p3.length <= 2) {
        const year = expandTwoDigitYear(Number(p1))
        const v = excelSerialFromYmd(year, Number(p2), Number(p3))
        return v === null ? 'force-text' : { v, z: shortDatePattern }
      }
      return 'force-text'
    }

    const twoPart = /^(\d{1,2})([/-])(\d{1,2})$/.exec(trimmed)
    if (twoPart) {
      const month = Number(twoPart[1])
      const day = Number(twoPart[3])
      const v = excelSerialFromYmd(now.getFullYear(), month, day)
      if (v === null) return null
      if (langLower.startsWith('zh') || langLower.startsWith('ja')) {
        return { v, z: 'm"月"d"日"' }
      }
      if (langLower.startsWith('ko')) {
        return { v, z: 'm"월" d"일"' }
      }
    }
  } else if (isMdy) {
    // `1/2/3` in en-US is Jan 2, 2003 (Univer leaves 1-digit year as text).
    const shortMdy = /^(\d{1,2})([/-])(\d{1,2})\2(\d{1,2})$/.exec(trimmed)
    if (shortMdy) {
      const month = Number(shortMdy[1])
      const day = Number(shortMdy[3])
      const year = expandTwoDigitYear(Number(shortMdy[4]))
      const v = excelSerialFromYmd(year, month, day)
      if (v !== null) return { v, z: shortDatePattern }
    }
  }

  return null
}

/// Upgrades single-section currency patterns produced by Univer's numfmt parser
/// to Excel's standard two-section currency patterns with red negatives.
export function upgradeCurrencyPattern(pattern: string): string {
  if (pattern === '$#,##0.00') return '$#,##0.00_);[Red]($#,##0.00)'
  if (pattern === '$#,##0') return '$#,##0_);[Red]($#,##0)'
  if (pattern === '¥#,##0.00') return '¥#,##0.00;[Red]¥-#,##0.00'
  if (pattern === '¥#,##0') return '¥#,##0;[Red]¥-#,##0'
  return pattern
}

function hasMultilineText(cell: ICellData): boolean {
  if (typeof cell.v === 'string' && /[\r\n]/.test(cell.v)) return true
  const body = cell.p?.body
  if (!body) return false
  if ((body.paragraphs?.length ?? 0) >= 2) return true
  if (typeof body.dataStream === 'string') {
    const stripped = body.dataStream.replace(/\r?\n$/, '').replace(/\r$/, '')
    if (/[\r\n]/.test(stripped)) return true
  }
  return false
}

function withStylePatch(cell: ICellData, patch: Partial<IStyleData>): ICellData {
  const existing = typeof cell.s === 'object' && cell.s !== null ? cell.s : {}
  return { ...cell, s: { ...existing, ...patch } }
}

function clearErrorMarker(cell: ICellData): ICellData {
  const custom = cell.custom as Record<string, unknown> | undefined
  if (!custom || !(ERROR_LITERAL_CUSTOM_KEY in custom)) return cell
  const nextCustom = { ...custom }
  delete nextCustom[ERROR_LITERAL_CUSTOM_KEY]
  return { ...cell, custom: Object.keys(nextCustom).length > 0 ? nextCustom : undefined }
}

function applyPatternIfAppropriate(
  cell: ICellData,
  pattern: string,
  currentPattern: string | undefined,
): ICellData {
  const targetType: string = numfmt.getFormatInfo(pattern).type || 'unknown'
  const currentType: string = currentPattern
    ? numfmt.getFormatInfo(currentPattern).type || 'unknown'
    : ''
  // Keep an existing compatible format (e.g. a date-formatted cell keeps its date pattern).
  if (currentPattern && currentType === targetType && targetType !== 'unknown') {
    return cell
  }
  return withStylePatch(cell, { n: { pattern } })
}

/// Formats an Excel date/time serial for the formula bar and edit start using
/// locale short date (`yyyy/m/d`) and long time (`H:mm:ss` / `[h]:mm:ss`),
/// matching Excel (I-M7) instead of echoing custom cell display strings like
/// `1/2` or localized month-day text.
export function formatDateTimeForFormulaBar(
  serial: number,
  pattern: string,
  shortDatePattern: string = getSystemShortDate(),
  date1904 = false,
): string | null {
  if (!Number.isFinite(serial) || serial < 0) return null
  const info = numfmt.getFormatInfo(pattern)
  if (!info.isDate) return null

  const cleanPattern = pattern
    .replace(/"[^"]*"/g, '')
    .replace(/\\./g, '')
    .replace(/\[[^\]]*\]/g, (bracket) => (/^\[[hms]+\]$/i.test(bracket) ? bracket : ''))
  const isElapsedDuration = /\[h+\]/i.test(cleanPattern)
  const hasDatePart = /[yd]/i.test(cleanPattern) || /(?:^|[^h:])m+(?!\s*:)/i.test(cleanPattern)
  const hasTimePart = /[hs]/i.test(cleanPattern) || isElapsedDuration

  const pad2 = (n: number): string => String(n).padStart(2, '0')
  const totalSeconds = Math.round(serial * 86_400)
  const wholeDays = Math.floor(totalSeconds / 86_400)
  const secOfDay = totalSeconds - wholeDays * 86_400
  const hours = Math.floor(secOfDay / 3600)
  const minutes = Math.floor((secOfDay % 3600) / 60)
  const seconds = secOfDay % 60
  const timeText = `${hours}:${pad2(minutes)}:${pad2(seconds)}`

  // Elapsed durations >= 24h (e.g. `[h]:mm:ss` with serial >= 1).
  if (isElapsedDuration) {
    const totalHours = Math.floor(totalSeconds / 3600)
    return `${totalHours}:${pad2(minutes)}:${pad2(seconds)}`
  }

  // Pure time value (`0 <= v < 1` with time format or no date component).
  if (wholeDays === 0 && (hasTimePart || info.type === 'time')) {
    return timeText
  }

  // Convert Excel serial day to Gregorian Y/M/D.
  let year: number
  let month: number
  let day: number
  if (!date1904 && wholeDays === 60) {
    year = 1900
    month = 2
    day = 29
  } else {
    const baseUtc = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)
    const adjustedDays = !date1904 && wholeDays < 61 ? wholeDays + 1 : wholeDays
    const dt = new Date(baseUtc + adjustedDays * 86_400_000)
    year = dt.getUTCFullYear()
    month = dt.getUTCMonth() + 1
    day = dt.getUTCDate()
  }

  const sep = shortDatePattern.includes('-')
    ? '-'
    : shortDatePattern.includes('.')
      ? '.'
      : '/'
  let dateText: string
  if (shortDatePattern.startsWith('d')) {
    dateText = `${day}${sep}${month}${sep}${year}`
  } else if (shortDatePattern.startsWith('m')) {
    dateText = `${month}${sep}${day}${sep}${year}`
  } else {
    dateText = `${year}${sep}${month}${sep}${day}`
  }

  if (secOfDay > 0 || (hasTimePart && !hasDatePart)) {
    return `${dateText} ${timeText}`
  }
  return dateText
}

export interface NormalizeInputOptions {
  readonly shortDatePattern?: string | undefined
  readonly lang?: string | undefined
  readonly now?: Date | undefined
}

export interface NormalizedInputResult {
  readonly cell: Cell
  /** true when this module fully determined the final value/type and Univer's
   *  default numfmt parser must NOT re-parse or downgrade it to FORCE_STRING. */
  readonly bypassNumfmtParser: boolean
}

/// Pure cell-input normalizer invoked before Univer's `sheets-numfmt-ui`
/// `AFTER_CELL_EDIT` interceptor.
export function normalizeTypedCellInput(
  cell: Cell,
  currentPattern: string | undefined,
  options: NormalizeInputOptions = {},
): NormalizedInputResult {
  if (!cell) return { cell, bypassNumfmtParser: false }

  // 1. Formula commit: auto-balance missing closing parentheses (D-M13).
  if (typeof cell.f === 'string' && cell.f.length > 0) {
    const balanced = balanceFormulaParentheses(cell.f)
    const cleaned = clearErrorMarker(balanced === cell.f ? cell : { ...cell, f: balanced })
    return { cell: cleaned, bypassNumfmtParser: false }
  }

  // 2. Alt+Enter multiline text: enable WrapStrategy.WRAP (I-M6).
  let working: ICellData = cell
  if (hasMultilineText(working)) {
    working = withStylePatch(working, { tb: WrapStrategy.WRAP })
  }

  // Text-formatted cells (`@`), apostrophe-forced strings (`FORCE_STRING`),
  // explicit STRING cells, or rich-text cells keep their raw text untouched.
  if (
    working.t === CellValueType.FORCE_STRING ||
    working.t === CellValueType.STRING ||
    working.p != null ||
    (currentPattern !== undefined && isTextFormat(currentPattern))
  ) {
    return { cell: clearErrorMarker(working), bypassNumfmtParser: false }
  }

  if (typeof working.v !== 'string') {
    return { cell: clearErrorMarker(working), bypassNumfmtParser: false }
  }

  const raw = working.v
  const trimmed = raw.trim()
  if (trimmed === '') {
    return { cell: clearErrorMarker(working), bypassNumfmtParser: false }
  }

  // 3. Typed booleans: exact `TRUE`/`FALSE` (case-insensitive, no surrounding
  //    spaces — Excel treats `"TRUE "` as text).
  if (/^(?:TRUE|FALSE)$/i.test(raw)) {
    const isTrue = raw.toUpperCase() === 'TRUE'
    return {
      cell: clearErrorMarker({
        ...working,
        v: isTrue ? 1 : 0,
        t: CellValueType.BOOLEAN,
        p: null,
      }),
      bypassNumfmtParser: true,
    }
  }

  // 4. Typed error literals (`#N/A`, `#DIV/0!`, etc.) -> normalized uppercase
  //    with marker so save writes `<c t="e"><v>#N/A</v></c>` (I-M15).
  const upperTrimmed = trimmed.toUpperCase()
  if (raw === trimmed && TYPED_ERROR_LITERALS.has(upperTrimmed)) {
    const prevCustom =
      typeof working.custom === 'object' && working.custom !== null ? working.custom : {}
    return {
      cell: {
        ...working,
        v: upperTrimmed,
        t: CellValueType.STRING,
        p: null,
        custom: { ...prevCustom, [ERROR_LITERAL_CUSTOM_KEY]: true },
      },
      bypassNumfmtParser: true,
    }
  }

  working = clearErrorMarker(working)

  // 5. Numbers with >15 significant digits (or overflow like `1E+400`) (I-H3).
  const truncated = truncateExcel15Digits(raw)
  if (truncated === 'overflow') {
    return {
      cell: { ...working, v: raw, t: CellValueType.STRING, p: null },
      bypassNumfmtParser: true,
    }
  }
  if (typeof truncated === 'number') {
    return {
      cell: { ...working, v: truncated, t: CellValueType.NUMBER, p: null },
      bypassNumfmtParser: true,
    }
  }

  // 6. CJK dates (CJK and Korean Y/M/D suffixes) (I-H2).
  const now = options.now ?? new Date()
  const cjkDate = parseCjkDate(raw, now)
  if (cjkDate !== null) {
    return {
      cell: applyPatternIfAppropriate(
        { ...working, v: cjkDate.v, t: CellValueType.NUMBER, p: null },
        cjkDate.z,
        currentPattern,
      ),
      bypassNumfmtParser: true,
    }
  }

  // 7. Mixed fractions (`1 1/2`, `0 1/2`, `-1 1/2`, `1 3/16`) (I-M8).
  const fraction = parseMixedFraction(raw)
  if (fraction !== null) {
    return {
      cell: applyPatternIfAppropriate(
        { ...working, v: fraction.v, t: CellValueType.NUMBER, p: null },
        fraction.z,
        currentPattern,
      ),
      bypassNumfmtParser: true,
    }
  }

  // 8. Durations >= 24h (`24:00`, `25:00`) & clean Excel time formats (I-M16, L2).
  const timeResult = parseDurationOrTime(raw)
  if (timeResult === 'force-text') {
    return {
      cell: { ...working, v: raw, t: CellValueType.STRING, p: null },
      bypassNumfmtParser: true,
    }
  }
  if (timeResult !== null) {
    return {
      cell: applyPatternIfAppropriate(
        { ...working, v: timeResult.v, t: CellValueType.NUMBER, p: null },
        timeResult.z,
        currentPattern,
      ),
      bypassNumfmtParser: true,
    }
  }

  // 9. Locale-aware date order (`zh-CN` YMD vs `en-US` MDY, `Mar-24`) (I-M9, L2).
  const shortDatePattern = options.shortDatePattern ?? getSystemShortDate()
  const lang = options.lang ?? getLang()
  const localeDate = parseLocaleDate(raw, shortDatePattern, lang, now)
  if (localeDate === 'force-text') {
    return {
      cell: { ...working, v: raw, t: CellValueType.STRING, p: null },
      bypassNumfmtParser: true,
    }
  }
  if (localeDate !== null) {
    return {
      cell: applyPatternIfAppropriate(
        { ...working, v: localeDate.v, t: CellValueType.NUMBER, p: null },
        localeDate.z,
        currentPattern,
      ),
      bypassNumfmtParser: true,
    }
  }

  // 10. Currency inputs (`$1,234.5`, `$-5`, `-$5`, `¥100`): let Univer parse
  //     the value/decimals, then upgrade single-section currency patterns in L1.
  const currencyMatch = /^(-?\s*[$¥]\s*-?|\s*[$¥]\s*\()/.test(trimmed)
  if (currencyMatch) {
    const parsed = numfmt.parseNumber(trimmed)
    if (parsed && typeof parsed.v === 'number' && parsed.z) {
      const upgraded = upgradeCurrencyPattern(parsed.z)
      if (upgraded !== parsed.z) {
        return {
          cell: applyPatternIfAppropriate(
            { ...working, v: parsed.v, t: CellValueType.NUMBER, p: null },
            upgraded,
            currentPattern,
          ),
          bypassNumfmtParser: true,
        }
      }
    }
  }

  return { cell: working, bypassNumfmtParser: false }
}

/// Builds the per-cell translated formula matrix for Ctrl+Enter across one or
/// more selected ranges, offsetting relative references from the active edit
/// cell `(anchorRow, anchorCol)` (D-H3).
export function buildCtrlEnterFormulaMatrix(
  formula: string,
  anchorRow: number,
  anchorCol: number,
  ranges: readonly IRange[],
  baseCell: ICellData,
): Record<number, Record<number, ICellData>> {
  const matrix: Record<number, Record<number, ICellData>> = {}
  for (const range of ranges) {
    for (let r = range.startRow; r <= range.endRow; r += 1) {
      let rowMap = matrix[r]
      if (!rowMap) {
        rowMap = {}
        matrix[r] = rowMap
      }
      for (let c = range.startColumn; c <= range.endColumn; c += 1) {
        const shifted =
          r === anchorRow && c === anchorCol
            ? formula
            : offsetFormulaRefs(formula, r - anchorRow, c - anchorCol)
        rowMap[c] = { ...baseCell, f: shifted }
      }
    }
  }
  return matrix
}

interface EditingControllerInternals {
  _submitEdit: (snapshot: unknown, wholeSelection?: boolean) => Promise<boolean>
  _editorBridgeService: {
    getEditCellState: () => {
      unitId: string
      sheetId: string
      row: number
      column: number
    } | null
  }
  _univerInstanceService: IUniverInstanceService
  _workbookSelections: {
    getCurrentSelections: () => Array<{ range: IRange; primary?: IRange | null }>
    getCurrentLastSelection: () => { range: IRange; primary?: IRange | null } | null
  }
  _sheetInterceptorService: SheetInterceptorService
  _commandService: ICommandService
  _undoRedoService: IUndoRedoService
}

export interface ExcelInputParityOptions {
  readonly onFormulaRejected?: ((violation: RefArgArrayConstantViolation) => void) | undefined
}

const patchedSubmitControllers = new WeakSet<object>()

function patchEditingSubmit(
  controller: EditingControllerInternals,
  options: ExcelInputParityOptions,
): void {
  if (patchedSubmitControllers.has(controller)) return
  patchedSubmitControllers.add(controller)
  const originalSubmit = controller._submitEdit.bind(controller)

  controller._submitEdit = async function (snapshot: unknown, wholeSelection = false) {
    const editCellState = controller._editorBridgeService.getEditCellState()
    if (!editCellState) return originalSubmit(snapshot, wholeSelection)
    const { unitId, sheetId, row, column } = editCellState
    const workbook = controller._univerInstanceService.getUnit<Workbook>(
      unitId,
      UniverInstanceType.UNIVER_SHEET,
    )
    const worksheet = workbook?.getSheetBySheetId(sheetId)
    if (!workbook || !worksheet) return originalSubmit(snapshot, wholeSelection)

    // Extract raw text from the editor snapshot to check formula safety before
    // Univer commits it (D-M14) and to know whether Ctrl+Enter needs relative
    // formula translation (D-H3).
    const body = (snapshot as { body?: { dataStream?: string } } | null)?.body
    const rawStream = typeof body?.dataStream === 'string' ? body.dataStream : ''
    const trimmedFormula = rawStream.replace(/\r\n$/, '').trim()
    const currentStyle = worksheet.getCellStyle(row, column)
    const isTextCell = isTextFormat(currentStyle?.n?.pattern)

    if (!isTextCell && trimmedFormula.startsWith('=')) {
      const balanced = balanceFormulaParentheses(trimmedFormula)
      const violation = findRefArgArrayConstantViolation(balanced)
      if (violation) {
        options.onFormulaRejected?.(violation)
        return false
      }

      if (wholeSelection) {
        const selections = controller._workbookSelections.getCurrentSelections()
        const ranges = selections.map((s) => s.range)
        const multiCell =
          ranges.length > 1 ||
          ranges.some((r) => r.endRow > r.startRow || r.endColumn > r.startColumn)
        if (multiCell && ranges.length > 0) {
          // Run the anchor cell through Univer's normal write-cell interceptor
          // chain once (to normalize case, separators, and balanced parens),
          // then write per-cell translated formulas in one atomic undoable command.
          const cellData: ICellData = {
            ...(worksheet.getCellRaw(row, column) ?? {}),
            f: balanced,
            v: null,
            p: null,
            si: null,
            t: undefined,
          }
          const finalCell = controller._sheetInterceptorService.onWriteCell(
            workbook,
            worksheet,
            row,
            column,
            cellData,
          )
          if (!finalCell || typeof finalCell.f !== 'string') {
            return originalSubmit(snapshot, wholeSelection)
          }
          const finalBalanced = balanceFormulaParentheses(finalCell.f)
          const postViolation = findRefArgArrayConstantViolation(finalBalanced)
          if (postViolation) {
            options.onFormulaRejected?.(postViolation)
            return false
          }
          const cellValue = buildCtrlEnterFormulaMatrix(
            finalBalanced,
            row,
            column,
            ranges,
            finalCell,
          )
          const redoUndoId = generateRandomId(6)
          if (
            controller._commandService.syncExecuteCommand(SetRangeValuesCommand.id, {
              subUnitId: sheetId,
              unitId,
              value: cellValue,
              redoUndoId,
            })
          ) {
            const valid = await controller._sheetInterceptorService.onValidateCell(
              workbook,
              worksheet,
              row,
              column,
            )
            if (valid === false) {
              controller._undoRedoService.rollback(redoUndoId, unitId)
              return false
            }
          }
          return true
        }
      }
    }

    return originalSubmit(snapshot, wholeSelection)
  }
}

export function installExcelInputParity(
  runtime: UniverRuntime,
  options: ExcelInputParityOptions = {},
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const interceptorService = injector.get(SheetInterceptorService)
  const numfmtService = injector.get(INumfmtService)
  const disposables: Array<() => void> = []

  // 1a. BEFORE_CELL_EDIT interceptor (priority 10, before sheets-numfmt-ui 0):
  //     display date/time serials in the formula bar and cell editor using
  //     locale short date + long time instead of abbreviated display text (I-M7).
  const beforeEdit = interceptorService.writeCellInterceptor.intercept(BEFORE_CELL_EDIT, {
    priority: 10,
    handler: (value, context, next) => {
      const raw = context.worksheet.getCellRaw(context.row, context.col)
      if (!raw || raw.f || raw.si || typeof raw.v !== 'number') {
        return next(value)
      }
      const pattern = numfmtService.getValue(
        context.unitId,
        context.subUnitId,
        context.row,
        context.col,
      )?.pattern
      if (!pattern) return next(value)
      const formatted = formatDateTimeForFormulaBar(raw.v, pattern)
      if (formatted === null) return next(value)
      return {
        ...raw,
        v: formatted,
        t: CellValueType.STRING,
        p: null,
      }
    },
  })
  disposables.push(beforeEdit)

  // 1b. AFTER_CELL_EDIT interceptor (priority 95: after number-separators 100,
  //     before date-entry 90 and sheets-numfmt-ui 0). Univer's composeInterceptors
  //     is a linear loop (not nested middleware): returning without calling next()
  //     short-circuits the remaining interceptors so sheets-numfmt-ui cannot
  //     re-parse booleans, >15-digit numbers, >=24h durations, or YMD dates.
  const afterEdit = interceptorService.writeCellInterceptor.intercept(AFTER_CELL_EDIT, {
    priority: 95,
    handler: (value, context, next) => {
      const currentPattern = numfmtService.getValue(
        context.unitId,
        context.subUnitId,
        context.row,
        context.col,
      )?.pattern
      const { cell, bypassNumfmtParser } = normalizeTypedCellInput(value, currentPattern)
      if (!bypassNumfmtParser || !cell) {
        return next(cell)
      }
      return cell
    },
  })
  disposables.push(afterEdit)

  // 2. Auto-balance arithmetic/grouping closing parens in LexerTreeBuilder (D-M13).
  try {
    const lexer = injector.get(LexerTreeBuilder)
    if (lexer && typeof lexer.checkIfAddBracket === 'function') {
      const originalCheck = lexer.checkIfAddBracket.bind(lexer)
      lexer.checkIfAddBracket = (formulaString: string) => {
        const count = originalCheck(formulaString)
        return count > 0 ? count : missingClosingParenthesesCount(formulaString)
      }
      disposables.push(() => {
        lexer.checkIfAddBracket = originalCheck
      })
    }
  } catch {
    // LexerTreeBuilder may be absent in minimal test harnesses.
  }

  // 3. Plain-text HYPERLINK() formula result without rich-text `\r\n` (D-L14).
  try {
    const hyperlinkService = injector.get(IHyperlinkEngineFormulaService) as unknown as {
      generateCellValue?: (url: string, label: string) => ICellData
    }
    if (hyperlinkService && typeof hyperlinkService.generateCellValue === 'function') {
      const originalGenerate = hyperlinkService.generateCellValue.bind(hyperlinkService)
      hyperlinkService.generateCellValue = (_url: string, label: string) => ({
        v: label,
        t: CellValueType.STRING,
      })
      disposables.push(() => {
        hyperlinkService.generateCellValue = originalGenerate
      })
    }
  } catch {
    // HyperlinkEngineFormulaService may be absent in minimal test harnesses.
  }

  // 4. Patch EditingRenderController._submitEdit on current & future workbooks
  //    for Ctrl+Enter relative formula translation (D-H3) and ref-arg array
  //    constant rejection (D-M14).
  const tryPatchRenderUnit = (unitId: string | undefined) => {
    if (!unitId) return
    try {
      const renderManager = injector.get(IRenderManagerService)
      const controller = renderManager
        ?.getRenderById(unitId)
        ?.with(EditingRenderController) as unknown as EditingControllerInternals | undefined
      if (controller && typeof controller._submitEdit === 'function') {
        patchEditingSubmit(controller, options)
      }
    } catch {
      // Render unit may not be mounted yet.
    }
  }

  try {
    const renderManager = injector.get(IRenderManagerService)
    for (const [id] of renderManager.getRenderAll()) {
      tryPatchRenderUnit(id)
    }
    const createdSub = renderManager.created$.subscribe((render) => {
      if (render.type === UniverInstanceType.UNIVER_SHEET) {
        tryPatchRenderUnit(render.unitId)
      }
    })
    disposables.push(() => createdSub.unsubscribe())
  } catch {
    // RenderManager may be absent in minimal test harnesses.
  }

  // Fallback for unit-test harnesses binding EditingRenderController directly.
  try {
    const direct = injector.get(
      EditingRenderController,
    ) as unknown as EditingControllerInternals | null
    if (direct && typeof direct._submitEdit === 'function') {
      patchEditingSubmit(direct, options)
    }
  } catch {
    // Expected when controller is per-render-unit only.
  }

  return {
    dispose() {
      disposables.reverse().forEach((fn) => fn())
    },
  }
}

export { Tools }
