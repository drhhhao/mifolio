/**
 * Excel's 1900 date system, including the non-existent 1900-02-29 (serial 60),
 * and the date/time text a Chinese Excel accepts.
 */
const DAY_MS = 86_400_000
export const MAX_DATE_SERIAL = 2_958_465

export interface DateParts {
  readonly year: number
  readonly month: number
  readonly day: number
}

/** DATE(year, month, day) with month and day overflow. */
export function dateSerial(year: number, month: number, day: number): number {
  const first = new Date(Date.UTC(2000, month - 1, 1))
  first.setUTCFullYear(year + Math.floor((month - 1) / 12))
  const days = Math.round((first.getTime() - Date.UTC(1899, 11, 31)) / DAY_MS)
  const start = first.getTime() >= Date.UTC(1900, 2, 1) ? days + 1 : days
  return start + day - 1
}

export function dateParts(serial: number): DateParts {
  const whole = Math.floor(serial)
  if (whole === 0) return { year: 1900, month: 1, day: 0 }
  if (whole === 60) return { year: 1900, month: 2, day: 29 }
  const date = new Date(Date.UTC(1899, 11, whole < 60 ? 31 : 30) + whole * DAY_MS)
  return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() }
}

/** 0 = Sunday, as Excel counts (serial 1 is a Sunday). */
export function weekdayIndex(serial: number): number {
  return (((Math.floor(serial) + 6) % 7) + 7) % 7
}

export function daysInMonth(year: number, month: number): number {
  if (year === 1900 && month === 2) return 29
  return new Date(Date.UTC(year, month, 0)).getUTCDate()
}

/** EDATE: same day of month, clamped to the target month's last day. */
export function addMonths(serial: number, months: number): number | null {
  const { year, month, day } = dateParts(serial)
  const target = year * 12 + (month - 1) + months
  const targetYear = Math.floor(target / 12)
  const targetMonth = target - targetYear * 12 + 1
  if (targetYear < 1900 || targetYear > 9999) return null
  const last = new Date(Date.UTC(targetYear, targetMonth, 0)).getUTCDate()
  return dateSerial(targetYear, targetMonth, Math.min(day, last))
}

export interface ParsedDateText {
  readonly date: number | null
  readonly time: number | null
}

function calendarSerial(year: number, month: number, day: number): number | null {
  if (month < 1 || month > 12 || day < 1) return null
  if (year < 1900 || year > 9999 || day > daysInMonth(year, month)) return null
  return dateSerial(year, month, day)
}

const fullYear = (text: string): number => {
  const year = Number(text)
  return text.length > 2 ? year : year < 30 ? 2000 + year : 1900 + year
}

function parseDatePart(text: string, currentYear: number): number | null | undefined {
  let match = /^(\d{2}|\d{4})年(\d{1,2})月(?:(\d{1,2})[日号])?$/.exec(text)
  if (match) return calendarSerial(fullYear(match[1]!), Number(match[2]), Number(match[3] ?? 1))
  match = /^(\d{1,2})月(\d{1,2})[日号]$/.exec(text)
  if (match) return calendarSerial(currentYear, Number(match[1]), Number(match[2]))
  match = /^(\d{4})([-/])(\d{1,2})\2(\d{1,2})$/.exec(text)
  if (match) return calendarSerial(Number(match[1]), Number(match[3]), Number(match[4]))
  return undefined
}

function parseTimePart(text: string): number | null | undefined {
  // A Chinese day half before h:mm is not a time to Excel, unlike 3:00 PM.
  if (/^(上午|下午)\s*\d{1,2}:/.test(text)) return null
  const match =
    /^(上午|下午)?\s*(\d{1,2})时(?:(\d{1,2})分(?:(\d{1,2})秒)?)?$/.exec(text) ??
    /^()(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*([AaPp][Mm]?)?$/.exec(text)
  if (!match) return undefined
  let hour = Number(match[2])
  const minute = Number(match[3] ?? 0)
  const second = Number(match[4] ?? 0)
  const half = match[1] || match[5]
  if (minute > 59 || second >= 60) return null
  if (half) {
    if (hour > 12) return null
    hour = (hour % 12) + (half === '下午' || /^p/i.test(half) ? 12 : 0)
  }
  return (hour * 3600 + minute * 60 + second) / 86_400
}

/**
 * Date/time text in the forms this module owns: undefined when the text is in
 * some other form (left to the engine), null when a Chinese Excel rejects it.
 */
export function parseDateText(
  raw: string,
  currentYear = new Date().getFullYear(),
): ParsedDateText | null | undefined {
  const text = raw.trim()
  if (/^\d{4}\.\d{1,2}\.\d{1,2}$/.test(text) || /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(text)) return null
  const date = parseDatePart(text, currentYear)
  if (date !== undefined) return date === null ? null : { date, time: null }
  const time = parseTimePart(text)
  if (time !== undefined) return time === null ? null : { date: null, time }
  const split = /^(\S+?(?:日|号|-\d{1,2}|\/\d{1,2}))\s*((?:上午|下午)?\s*\d.*)$/.exec(text)
  if (!split) return undefined
  const head = parseDatePart(split[1]!, currentYear)
  const tail = parseTimePart(split[2]!)
  if (head === undefined || tail === undefined) return undefined
  return head === null || tail === null ? null : { date: head, time: tail }
}
