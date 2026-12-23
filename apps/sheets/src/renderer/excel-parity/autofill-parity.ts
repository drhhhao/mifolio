/**
 * Excel AutoFill parity (D-M6, D-M7, D-M18):
 * - D-M6: Pure time values (`0 <= v < 1` with time format) increment by +1 hour
 *   instead of +1 day.
 * - D-M7:
 *   - Two or more dates on the same day-of-month or both month-ends step by
 *     calendar months (e.g., `1/31, 2/29` -> `3/31, 4/30, 5/31`).
 *   - Multi-value numeric selections default to Excel's linear least-squares
 *     trend (e.g., `1, 2, 4` -> `5.3333..., 6.8333...`) instead of geometric.
 *   - AutoFill Options menu exposes Fill Days / Fill Weekdays / Fill Months /
 *     Fill Years when the source contains dates.
 * - D-M18: Built-in Excel series for Quarters (`Q1..Q4`, `Quarter 1..4`,
 *   `Qtr 1..4`, CJK quarter formats) and English Ordinals (`1st, 2nd, 3rd...`).
 */
import {
  CellValueType,
  Direction,
  IUniverInstanceService,
  LocaleService,
  Tools,
  UniverInstanceType,
  numfmt,
  type ICellData,
  type ILocales,
  type Nullable,
  type Workbook,
} from '@univerjs/core'
import {
  AUTO_FILL_APPLY_TYPE,
  AUTO_FILL_HOOK_TYPE,
  IAutoFillService,
  SetRangeValuesMutation,
  SetRangeValuesUndoMutationFactory,
  type IAutoFillLocation,
  type IAutoFillRule,
  type ISheetAutoFillHook,
} from '@univerjs/sheets'
import type { Lang } from '@mifolio/i18n'

import { applyAutoFillDateOption, type AutoFillDateOption } from '../ctrl-drag-fill'
import { stepDate } from '../fill-series'
import { getLang } from '../i18n/locale'
import type { UniverRuntime } from '../univer-state'

export const FILL_DAYS_TYPE = 'MIFOLIO_FILL_DAYS' as AUTO_FILL_APPLY_TYPE
export const FILL_WEEKDAYS_TYPE = 'MIFOLIO_FILL_WEEKDAYS' as AUTO_FILL_APPLY_TYPE
export const FILL_MONTHS_TYPE = 'MIFOLIO_FILL_MONTHS' as AUTO_FILL_APPLY_TYPE
export const FILL_YEARS_TYPE = 'MIFOLIO_FILL_YEARS' as AUTO_FILL_APPLY_TYPE

const DATE_OPTION_BY_APPLY_TYPE: Readonly<Record<string, AutoFillDateOption>> = {
  [FILL_DAYS_TYPE]: 'days',
  [FILL_WEEKDAYS_TYPE]: 'weekdays',
  [FILL_MONTHS_TYPE]: 'months',
  [FILL_YEARS_TYPE]: 'years',
}

const DATE_MENU_SPECS = [
  { value: FILL_DAYS_TYPE, label: 'mifolioAutoFill.fillDays' },
  { value: FILL_WEEKDAYS_TYPE, label: 'mifolioAutoFill.fillWeekdays' },
  { value: FILL_MONTHS_TYPE, label: 'mifolioAutoFill.fillMonths' },
  { value: FILL_YEARS_TYPE, label: 'mifolioAutoFill.fillYears' },
] as const

const AUTOFILL_MENU_STRINGS: Record<
  string,
  { fillDays: string; fillWeekdays: string; fillMonths: string; fillYears: string }
> = {
  zh: {
    fillDays: '以天数填充',
    fillWeekdays: '以工作日填充',
    fillMonths: '以月填充',
    fillYears: '以年填充',
  },
  'zh-TW': {
    fillDays: '以天數填滿',
    fillWeekdays: '以工作日填滿',
    fillMonths: '以月填滿',
    fillYears: '以年填滿',
  },
  ja: {
    fillDays: '日単位',
    fillWeekdays: '週日単位',
    fillMonths: '月単位',
    fillYears: '年単位',
  },
  ko: {
    fillDays: '일 단위 채우기',
    fillWeekdays: '평일 단위 채우기',
    fillMonths: '월 단위 채우기',
    fillYears: '년 단위 채우기',
  },
  en: {
    fillDays: 'Fill Days',
    fillWeekdays: 'Fill Weekdays',
    fillMonths: 'Fill Months',
    fillYears: 'Fill Years',
  },
}

function loadAutoFillMenuLocale(localeService: LocaleService, lang: Lang): void {
  const strings = AUTOFILL_MENU_STRINGS[lang] ?? AUTOFILL_MENU_STRINGS.en!
  localeService.load({
    [localeService.getCurrentLocale()]: { mifolioAutoFill: strings },
  } as unknown as ILocales)
}

/** True when a number format pattern represents a pure time (no date tokens). */
export function isPureTimePattern(pattern: string | undefined | null): boolean {
  if (!pattern) return false
  const info = numfmt.getFormatInfo(pattern)
  if (!info.isDate) return false
  const clean = pattern
    .replace(/"[^"]*"/g, '')
    .replace(/\\./g, '')
    .replace(/\[[^\]]*\]/g, (b) => (/^\[[hms]+\]$/i.test(b) ? b : ''))
  const hasTime = /[hs]/i.test(clean)
  const hasDate = /[yd]/i.test(clean)
  return hasTime && !hasDate
}

function cellPatternOf(
  cellData: Nullable<ICellData>,
  workbook: Nullable<Workbook>,
): string | undefined {
  if (!cellData?.s) return undefined
  if (typeof cellData.s === 'string') {
    return workbook?.getStyles().get(cellData.s)?.n?.pattern
  }
  return cellData.s.n?.pattern
}

/** True when a cell holds a pure time serial (`0 <= v < 1` with time format). */
export function isPureTimeCell(
  cellData: Nullable<ICellData>,
  pattern: string | undefined,
): boolean {
  if (!cellData || cellData.f || cellData.si) return false
  if (typeof cellData.v !== 'number' || !Number.isFinite(cellData.v)) return false
  if (cellData.v < 0 || cellData.v >= 1) return false
  return isPureTimePattern(pattern)
}

/**
 * Generates `len` values continuing a pure-time sequence (D-M6):
 * - Single seed: +1 hour per step (or -1 hour when filling UP/LEFT).
 * - Multiple seeds: ordinary least-squares linear trend.
 */
export function fillTimeValues(
  seeds: readonly number[],
  len: number,
  isReverse = false,
): number[] {
  if (seeds.length === 0 || len <= 0) return []
  if (seeds.length === 1) {
    const base = seeds[0]!
    const step = (isReverse ? -1 : 1) / 24
    return Array.from({ length: len }, (_, i) => {
      const next = base + step * (i + 1)
      return next < 0 ? ((next % 1) + 1) % 1 : next
    })
  }
  return linearTrendValues(seeds, len)
}

/**
 * Ordinary least-squares linear trend continuation for numeric sequences (D-M7):
 * matches Excel's default multi-cell drag (e.g. `[1, 2, 4]` -> `5.3333..., 6.8333...`).
 */
export function linearTrendValues(seeds: readonly number[], len: number): number[] {
  const n = seeds.length
  if (n === 0 || len <= 0) return []
  if (n === 1) {
    return Array.from({ length: len }, (_, i) => seeds[0]! + (i + 1))
  }
  const xMean = (n + 1) / 2
  let ySum = 0
  for (const y of seeds) ySum += y
  const yMean = ySum / n
  let sxx = 0
  let sxy = 0
  for (let i = 0; i < n; i += 1) {
    const dx = i + 1 - xMean
    const dy = seeds[i]! - yMean
    sxx += dx * dx
    sxy += dx * dy
  }
  const slope = sxx === 0 ? 0 : sxy / sxx
  const intercept = yMean - slope * xMean
  const out: number[] = []
  for (let i = 1; i <= len; i += 1) {
    const raw = intercept + slope * (n + i)
    // Snap IEEE-754 near-integers/decimals cleanly.
    out.push(Number(raw.toPrecision(15)))
  }
  return out
}

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0
}

function daysInMonth(year: number, month: number): number {
  if (month === 2) return isLeapYear(year) ? 29 : 28
  if (month === 4 || month === 6 || month === 9 || month === 11) return 30
  return 31
}

function excelSerialToYmd(
  serialDay: number,
  date1904 = false,
): { year: number; month: number; day: number } {
  if (!date1904 && serialDay === 60) return { year: 1900, month: 2, day: 29 }
  const baseUtc = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)
  const adjusted = !date1904 && serialDay < 61 ? serialDay + 1 : serialDay
  const dt = new Date(baseUtc + adjusted * 86_400_000)
  return { year: dt.getUTCFullYear(), month: dt.getUTCMonth() + 1, day: dt.getUTCDate() }
}

function isMonthEndYmd(y: number, m: number, d: number): boolean {
  return d === daysInMonth(y, m)
}

/**
 * Generates `len` date serials continuing `seeds` (D-M7):
 * - Single seed: +1 day (or -1 day in reverse).
 * - Two+ seeds that are all month-ends with constant month step (e.g. Jan 31,
 *   Feb 29) OR share the same day-of-month with constant month step (e.g.
 *   Jan 15, Feb 15): step by calendar months, preserving month-end clamping.
 * - Otherwise: linear trend.
 */
export function fillDateSeriesValues(
  seeds: readonly number[],
  len: number,
  isReverse = false,
  date1904 = false,
): number[] {
  if (seeds.length === 0 || len <= 0) return []
  if (seeds.length === 1) {
    const step = isReverse ? -1 : 1
    return Array.from({ length: len }, (_, i) => seeds[0]! + step * (i + 1))
  }

  const ymds = seeds.map((s) => excelSerialToYmd(Math.floor(s), date1904))
  const totalMonths = ymds.map((d) => d.year * 12 + (d.month - 1))
  const monthStep = totalMonths[1]! - totalMonths[0]!
  const constantMonthStep =
    monthStep !== 0 &&
    totalMonths.every((m, idx) => idx === 0 || m - totalMonths[idx - 1]! === monthStep)

  if (constantMonthStep) {
    const allMonthEnds = ymds.every((d) => isMonthEndYmd(d.year, d.month, d.day))
    const sameDayOfMonth = ymds.every((d) => d.day === ymds[0]!.day)
    if (allMonthEnds || sameDayOfMonth) {
      const lastSeed = seeds[seeds.length - 1]!
      const frac = lastSeed - Math.floor(lastSeed)
      const anchor = allMonthEnds
        ? // Anchor on a 31-day month when every seed is month-end so Apr/Feb clamp cleanly.
          stepDate(seeds[0]!, 'month', 0, date1904)
        : seeds[0]!
      const anchorYmd = excelSerialToYmd(Math.floor(anchor), date1904)
      const out: number[] = []
      for (let i = 1; i <= len; i += 1) {
        const offsetMonths = monthStep * (seeds.length - 1 + i)
        if (allMonthEnds) {
          const targetTotal = anchorYmd.year * 12 + (anchorYmd.month - 1) + offsetMonths
          const targetYear = Math.floor(targetTotal / 12)
          const targetMonth = ((targetTotal % 12) + 12) % 12 + 1
          const lastDay = daysInMonth(targetYear, targetMonth)
          const baseUtc = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)
          const rawDays = (Date.UTC(targetYear, targetMonth - 1, lastDay) - baseUtc) / 86_400_000
          const serial = !date1904 && rawDays < 61 ? rawDays - 1 : rawDays
          out.push(serial + frac)
        } else {
          out.push(stepDate(anchor, 'month', offsetMonths, date1904))
        }
      }
      return out
    }
  }

  return linearTrendValues(seeds, len)
}

// ---------------------------------------------------------------------------
// D-M18: Built-in Quarter and English Ordinal series
// ---------------------------------------------------------------------------

const CJK_QUARTER_DIGITS = ['一', '二', '三', '四'] as const

export interface ParsedQuarter {
  readonly family: string
  readonly quarter: number // 1..4
  readonly format: (q: number) => string
}

/** Parses Excel quarter labels (`Q1..Q4`, `Quarter 1..4`, `Qtr 1..4`, CJK quarters). */
export function parseQuarterText(raw: string): ParsedQuarter | null {
  const text = raw.trim()
  if (!text) return null

  // English Q1..Q4 / Qtr 1..4 / Quarter 1..4 (with optional trailing year/text omitted -> exact match)
  const en = /^(q(?:tr|uarter)?)(\s*)([1-4])$/i.exec(text)
  if (en) {
    const [, prefix = 'Q', space = '', digit = '1'] = en
    return {
      family: `en:${prefix.toLowerCase()}:${space}`,
      quarter: Number(digit),
      format: (q) => `${prefix}${space}${q}`,
    }
  }

  // CJK Arabic-digit quarters (e.g. Q1..Q4 localized with digits 1-4)
  const cjkNum = /^第([1-4])(季度?)$/.exec(text)
  if (cjkNum) {
    const [, digit = '1', suffix = '季'] = cjkNum
    return {
      family: `cjkNum:${suffix}`,
      quarter: Number(digit),
      format: (q) => `第${q}${suffix}`,
    }
  }

  // CJK Chinese-numeral quarters (quarters 1-4 written with CJK numerals)
  const cjkWord = /^第([一二三四])(季度?)$/.exec(text)
  if (cjkWord) {
    const [, ch = '一', suffix = '季'] = cjkWord
    const idx = CJK_QUARTER_DIGITS.indexOf(ch as (typeof CJK_QUARTER_DIGITS)[number])
    if (idx < 0) return null
    return {
      family: `cjkWord:${suffix}`,
      quarter: idx + 1,
      format: (q) => `第${CJK_QUARTER_DIGITS[q - 1]!}${suffix}`,
    }
  }

  return null
}

/** Generates `len` cycling quarter labels (`1..4`) continuing `seeds`. */
export function fillQuarterTexts(
  seeds: readonly ParsedQuarter[],
  len: number,
  isReverse = false,
): string[] {
  if (seeds.length === 0 || len <= 0) return []
  const last = seeds[seeds.length - 1]!
  let step: number
  if (seeds.length === 1) {
    step = isReverse ? -1 : 1
  } else {
    step = seeds[1]!.quarter - seeds[0]!.quarter
  }
  const out: string[] = []
  let current = last.quarter
  for (let i = 0; i < len; i += 1) {
    current = ((((current - 1 + step) % 4) + 4) % 4) + 1
    out.push(last.format(current))
  }
  return out
}

export interface ParsedOrdinal {
  readonly prefix: string
  readonly suffix: string
  readonly value: number
  readonly upper: boolean
}

export function ordinalSuffixFor(n: number): 'st' | 'nd' | 'rd' | 'th' {
  const abs = Math.abs(Math.trunc(n))
  const mod100 = abs % 100
  if (mod100 >= 11 && mod100 <= 13) return 'th'
  switch (abs % 10) {
    case 1:
      return 'st'
    case 2:
      return 'nd'
    case 3:
      return 'rd'
    default:
      return 'th'
  }
}

/** Parses English ordinal text like `1st`, `2nd`, `3rd`, `4th`, `21st`, `1ST`. */
export function parseOrdinalText(raw: string): ParsedOrdinal | null {
  const match = /^(.*?)(\d+)(st|nd|rd|th)(.*)$/i.exec(raw)
  if (!match) return null
  const [, prefix = '', digits = '', rawSuffix = '', suffix = ''] = match
  const value = Number(digits)
  if (!Number.isSafeInteger(value) || value < 0) return null
  if (rawSuffix.toLowerCase() !== ordinalSuffixFor(value)) return null
  const upper = rawSuffix === rawSuffix.toUpperCase()
  return { prefix, suffix, value, upper }
}

/** Formats an ordinal integer preserving the seed's prefix, suffix, and casing. */
export function formatOrdinal(parsed: ParsedOrdinal, value: number): string {
  const clamped = Math.max(0, Math.round(value))
  const ord = ordinalSuffixFor(clamped)
  return `${parsed.prefix}${clamped}${parsed.upper ? ord.toUpperCase() : ord}${parsed.suffix}`
}

/** Generates `len` ordinal strings continuing `seeds`. */
export function fillOrdinalTexts(
  seeds: readonly ParsedOrdinal[],
  len: number,
  isReverse = false,
): string[] {
  if (seeds.length === 0 || len <= 0) return []
  const template = seeds[seeds.length - 1]!
  if (seeds.length === 1) {
    const step = isReverse ? -1 : 1
    return Array.from({ length: len }, (_, i) => formatOrdinal(template, template.value + step * (i + 1)))
  }
  const values = linearTrendValues(
    seeds.map((s) => s.value),
    len,
  )
  return values.map((v) => formatOrdinal(template, v))
}

function cloneCellWithValue(template: Nullable<ICellData>, value: string | number): ICellData {
  const cloned = template ? Tools.deepClone(template) : {}
  delete cloned.custom
  return {
    ...cloned,
    v: value,
    t: typeof value === 'number' ? CellValueType.NUMBER : CellValueType.STRING,
    p: null,
    f: null,
    si: null,
  }
}

function isReverseDirection(direction: Direction): boolean {
  return direction === Direction.UP || direction === Direction.LEFT
}

function sourceContainsDate(
  location: IAutoFillLocation,
  workbook: Nullable<Workbook>,
): boolean {
  if (!workbook) return false
  const sheet = workbook.getSheetBySheetId(location.subUnitId)
  if (!sheet) return false
  for (const r of location.source.rows) {
    for (const c of location.source.cols) {
      const cell = sheet.getCellRaw(r, c)
      if (!cell || cell.f || cell.si || typeof cell.v !== 'number') continue
      const pattern = cellPatternOf(cell, workbook)
      if (!pattern || isPureTimePattern(pattern)) continue
      if (numfmt.getFormatInfo(pattern).isDate) return true
    }
  }
  return false
}

interface AutoFillServiceInternals {
  _menu$?: {
    getValue(): Array<{ label: string; value: AUTO_FILL_APPLY_TYPE; disable: boolean }>
    next(items: Array<{ label: string; value: AUTO_FILL_APPLY_TYPE; disable: boolean }>): void
  }
}

/**
 * Installs Excel AutoFill parity rules, menu items, and date-option hook on
 * Univer's IAutoFillService.
 */
export function installExcelAutofillParity(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const autoFillService = injector.get(IAutoFillService)
  const instanceService = injector.get(IUniverInstanceService)
  const localeService = injector.get(LocaleService)
  const disposables: Array<() => void> = []

  // 1. Localized labels for Fill Days / Weekdays / Months / Years in popup menu.
  loadAutoFillMenuLocale(localeService, getLang())
  const localeSub = localeService.currentLocale$.subscribe(() =>
    loadAutoFillMenuLocale(localeService, getLang()),
  )
  disposables.push(() => localeSub.unsubscribe())
  if (typeof window !== 'undefined' && window.desktopApi?.onLanguageChanged) {
    disposables.push(
      window.desktopApi.onLanguageChanged((lang) => loadAutoFillMenuLocale(localeService, lang)),
    )
  }

  // Append date-option items to AutoFillService's menu stream (disabled until a date fill runs).
  const svcInternals = autoFillService as unknown as AutoFillServiceInternals
  if (svcInternals._menu$) {
    const current = svcInternals._menu$.getValue()
    const existingValues = new Set(current.map((m) => m.value))
    const additions = DATE_MENU_SPECS.filter((spec) => !existingValues.has(spec.value)).map(
      (spec) => ({ label: spec.label, value: spec.value, disable: true }),
    )
    if (additions.length > 0) {
      svcInternals._menu$.next([...current, ...additions])
    }
  }

  // 2. Patch built-in dateRule (month-stepping) and numberRule (linear trend).
  const rules = autoFillService.getRules()
  const dateRule = rules.find((r) => r.type === 'date')
  if (dateRule) {
    const origDateSeries = dateRule.applyFunctions?.[AUTO_FILL_APPLY_TYPE.SERIES]
    dateRule.applyFunctions = {
      ...dateRule.applyFunctions,
      [AUTO_FILL_APPLY_TYPE.SERIES]: (dataWithIndex, len, direction) => {
        const isRev = isReverseDirection(direction)
        const raw = isRev ? [...dataWithIndex.data].reverse() : [...dataWithIndex.data]
        const nums = raw.map((d) => Number(d?.v ?? 0))
        const values = fillDateSeriesValues(nums, len, isRev)
        const cells = values.map((v, i) => cloneCellWithValue(raw[i % raw.length], v))
        return isRev ? cells.reverse() : cells
      },
    }
    disposables.push(() => {
      if (origDateSeries && dateRule.applyFunctions) {
        dateRule.applyFunctions[AUTO_FILL_APPLY_TYPE.SERIES] = origDateSeries
      }
    })
  }

  const numberRule = rules.find((r) => r.type === 'number')
  if (numberRule) {
    const origNumberSeries = numberRule.applyFunctions?.[AUTO_FILL_APPLY_TYPE.SERIES]
    numberRule.applyFunctions = {
      ...numberRule.applyFunctions,
      [AUTO_FILL_APPLY_TYPE.SERIES]: (dataWithIndex, len, direction) => {
        const isRev = isReverseDirection(direction)
        const raw = isRev ? [...dataWithIndex.data].reverse() : [...dataWithIndex.data]
        const nums = raw.map((d) => Number(d?.v ?? 0))
        const values =
          nums.length === 1
            ? Array.from({ length: len }, (_, i) => nums[0]! + (isRev ? -(i + 1) : i + 1))
            : linearTrendValues(nums, len)
        const cells = values.map((v, i) => cloneCellWithValue(raw[i % raw.length], v))
        return isRev ? cells.reverse() : cells
      },
    }
    disposables.push(() => {
      if (origNumberSeries && numberRule.applyFunctions) {
        numberRule.applyFunctions[AUTO_FILL_APPLY_TYPE.SERIES] = origNumberSeries
      }
    })
  }

  // 3. Register pure-time rule (priority 1200 > dateRule 1100, D-M6).
  const timeRule: IAutoFillRule = {
    type: 'mifolio.time',
    priority: 1200,
    match: (cellData, accessor) => {
      const wb = accessor
        .get(IUniverInstanceService)
        .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
      return isPureTimeCell(cellData, cellPatternOf(cellData, wb))
    },
    isContinue: (prev) => prev.type === 'mifolio.time',
    applyFunctions: {
      [AUTO_FILL_APPLY_TYPE.SERIES]: (dataWithIndex, len, direction) => {
        const isRev = isReverseDirection(direction)
        const raw = isRev ? [...dataWithIndex.data].reverse() : [...dataWithIndex.data]
        const nums = raw.map((d) => Number(d?.v ?? 0))
        const values = fillTimeValues(nums, len, isRev)
        const cells = values.map((v, i) => cloneCellWithValue(raw[i % raw.length], v))
        return isRev ? cells.reverse() : cells
      },
    },
  }

  // 4. Register Quarter rule (priority 950 > extendNumberRule 900, D-M18).
  const quarterRule: IAutoFillRule = {
    type: 'mifolio.quarter',
    priority: 950,
    match: (cellData) =>
      !cellData?.f &&
      !cellData?.si &&
      typeof cellData?.v === 'string' &&
      parseQuarterText(cellData.v) !== null,
    isContinue: (prev, cur) => {
      if (prev.type !== 'mifolio.quarter') return false
      if (typeof prev.cellData?.v !== 'string' || typeof cur?.v !== 'string') return false
      const a = parseQuarterText(prev.cellData.v)
      const b = parseQuarterText(cur.v)
      return a !== null && b !== null && a.family === b.family
    },
    applyFunctions: {
      [AUTO_FILL_APPLY_TYPE.SERIES]: (dataWithIndex, len, direction) => {
        const isRev = isReverseDirection(direction)
        const raw = isRev ? [...dataWithIndex.data].reverse() : [...dataWithIndex.data]
        const parsed = raw
          .map((d) => (typeof d?.v === 'string' ? parseQuarterText(d.v) : null))
          .filter((p): p is ParsedQuarter => p !== null)
        const texts = fillQuarterTexts(parsed, len, isRev)
        const cells = texts.map((text, i) => cloneCellWithValue(raw[i % raw.length], text))
        return isRev ? cells.reverse() : cells
      },
    },
  }

  // 5. Register English Ordinal rule (priority 940 > extendNumberRule 900, D-M18).
  const ordinalRule: IAutoFillRule = {
    type: 'mifolio.ordinal',
    priority: 940,
    match: (cellData) =>
      !cellData?.f &&
      !cellData?.si &&
      typeof cellData?.v === 'string' &&
      parseOrdinalText(cellData.v) !== null,
    isContinue: (prev, cur) => {
      if (prev.type !== 'mifolio.ordinal') return false
      if (typeof prev.cellData?.v !== 'string' || typeof cur?.v !== 'string') return false
      const a = parseOrdinalText(prev.cellData.v)
      const b = parseOrdinalText(cur.v)
      return a !== null && b !== null && a.prefix === b.prefix && a.suffix === b.suffix
    },
    applyFunctions: {
      [AUTO_FILL_APPLY_TYPE.SERIES]: (dataWithIndex, len, direction) => {
        const isRev = isReverseDirection(direction)
        const raw = isRev ? [...dataWithIndex.data].reverse() : [...dataWithIndex.data]
        const parsed = raw
          .map((d) => (typeof d?.v === 'string' ? parseOrdinalText(d.v) : null))
          .filter((p): p is ParsedOrdinal => p !== null)
        const texts = fillOrdinalTexts(parsed, len, isRev)
        const cells = texts.map((text, i) => cloneCellWithValue(raw[i % raw.length], text))
        return isRev ? cells.reverse() : cells
      },
    },
  }

  for (const rule of [timeRule, quarterRule, ordinalRule]) {
    if (!rules.some((r) => r.type === rule.type)) {
      autoFillService.registerRule(rule)
    }
  }

  // 6. Toggle Fill Days / Weekdays / Months / Years availability based on source cells.
  const menuToggleHook: ISheetAutoFillHook = {
    id: 'mifolio.date-menu-toggle',
    type: AUTO_FILL_HOOK_TYPE.APPEND,
    onBeforeFillData: (location) => {
      const wb = instanceService.getUnit<Workbook>(
        location.unitId,
        UniverInstanceType.UNIVER_SHEET,
      )
      const hasDate = sourceContainsDate(location, wb)
      for (const spec of DATE_MENU_SPECS) {
        autoFillService.setDisableApplyType(spec.value, !hasDate)
      }
      return undefined
    },
  }
  const menuHookDisp = autoFillService.addHook(menuToggleHook)
  disposables.push(() => menuHookDisp.dispose())

  // 7. ONLY hook handling Fill Days / Weekdays / Months / Years refills from popup menu.
  const dateOptionHook: ISheetAutoFillHook = {
    id: 'mifolio.date-option-fill',
    type: AUTO_FILL_HOOK_TYPE.ONLY,
    priority: 100,
    disable: (_location, _direction, applyType) => !(applyType in DATE_OPTION_BY_APPLY_TYPE),
    onFillData: (location, direction, applyType) => {
      const option = DATE_OPTION_BY_APPLY_TYPE[applyType]
      if (!option) return { undos: [], redos: [] }
      const wb = instanceService.getUnit<Workbook>(
        location.unitId,
        UniverInstanceType.UNIVER_SHEET,
      )
      const sheet = wb?.getSheetBySheetId(location.subUnitId)
      if (!wb || !sheet) return { undos: [], redos: [] }

      const isVertical = direction === Direction.DOWN || direction === Direction.UP
      const isRev = isReverseDirection(direction)
      const step = isRev ? -1 : 1
      const cellValue: Record<number, Record<number, ICellData>> = {}

      if (isVertical) {
        const srcRows = location.source.rows
        const tgtRows = isRev ? [...location.target.rows].reverse() : location.target.rows
        for (const col of location.source.cols) {
          const anchorRow = isRev ? srcRows[0]! : srcRows[srcRows.length - 1]!
          const anchorCell = sheet.getCellRaw(anchorRow, col)
          if (!anchorCell || typeof anchorCell.v !== 'number') continue
          const series = applyAutoFillDateOption(anchorCell.v, tgtRows.length + 1, option, step)
          for (let i = 0; i < tgtRows.length; i += 1) {
            const r = tgtRows[i]!
            ;(cellValue[r] ??= {})[col] = cloneCellWithValue(anchorCell, series[i + 1]!)
          }
        }
      } else {
        const srcCols = location.source.cols
        const tgtCols = isRev ? [...location.target.cols].reverse() : location.target.cols
        for (const row of location.source.rows) {
          const anchorCol = isRev ? srcCols[0]! : srcCols[srcCols.length - 1]!
          const anchorCell = sheet.getCellRaw(row, anchorCol)
          if (!anchorCell || typeof anchorCell.v !== 'number') continue
          const series = applyAutoFillDateOption(anchorCell.v, tgtCols.length + 1, option, step)
          for (let i = 0; i < tgtCols.length; i += 1) {
            const c = tgtCols[i]!
            ;(cellValue[row] ??= {})[c] = cloneCellWithValue(anchorCell, series[i + 1]!)
          }
        }
      }

      const redoParams = {
        unitId: location.unitId,
        subUnitId: location.subUnitId,
        cellValue,
      }
      const undoParams = SetRangeValuesUndoMutationFactory(injector, redoParams)
      return {
        redos: [{ id: SetRangeValuesMutation.id, params: redoParams }],
        undos: [{ id: SetRangeValuesMutation.id, params: undoParams }],
      }
    },
  }
  const dateOptionDisp = autoFillService.addHook(dateOptionHook)
  disposables.push(() => dateOptionDisp.dispose())

  return {
    dispose() {
      disposables.reverse().forEach((fn) => fn())
    },
  }
}
