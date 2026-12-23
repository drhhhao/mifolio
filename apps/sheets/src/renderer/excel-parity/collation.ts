/**
 * Excel's sort order. Text follows the Windows linguistic "word sort": hyphens
 * and apostrophes are ignored unless everything else ties; punctuation comes
 * before digits, then letters, then kana, then Han characters in pinyin order,
 * then Hangul; case and width are ignored. Across types the ascending order is
 * numbers, text, FALSE, TRUE, errors, and blanks always sort last.
 */
import { EXCEL_PINYIN_ORDER } from './pinyin-order'

const IGNORABLE = /['\-\u2010-\u2015\uFF0D\uFF07]/g

/// Punctuation and symbols as Excel orders them.
const SYMBOL_ORDER =
  ' \u3000!"#$%&()*,\u3001.\u3002/:;?@[\\]^_`{|}~\u2018\u2019\u201C\u201D\u3008\u3009\u300A\uFFE0\uFFE1\u300B\u00A5' +
  '\u300C\u300D\u300E\u300F\u3010\u3011\u3014\u20AC\u3015\u3016\u3017+<=\u2260>\u00B1\u00D7\u00F7\u2234\u2264\u2265' +
  '\u25A0\u25A1\u25B2\u25B3\u25C6\u25C7\u25CB\u25CE\u25CF\u2191\u2192\u2193\u2190\u00A7\u00B0\u00B7\u2026\u3012\u3013' +
  '\u2606\u2605\u2640\u2642\u2030\u203B\u2460\u2474\u2461\u2160\u2161\u221E\u2103'

const LETTERS = new Intl.Collator('en', { sensitivity: 'base' })
const ACCENTS = new Intl.Collator('en', { sensitivity: 'accent' })
const HAN_FALLBACK = new Intl.Collator('zh-CN')

let pinyinRanks: Map<string, number> | null = null
const insertedRanks = new Map<string, number>()

function pinyinRank(char: string): number {
  if (!pinyinRanks) {
    pinyinRanks = new Map()
    for (let i = 0; i < EXCEL_PINYIN_ORDER.length; i += 1) {
      pinyinRanks.set(EXCEL_PINYIN_ORDER[i]!, i)
    }
  }
  const known = pinyinRanks.get(char) ?? insertedRanks.get(char)
  if (known !== undefined) return known
  // A character outside the captured table is slotted in by ICU pinyin order.
  let low = 0
  let high = EXCEL_PINYIN_ORDER.length
  while (low < high) {
    const mid = (low + high) >> 1
    if (HAN_FALLBACK.compare(EXCEL_PINYIN_ORDER[mid]!, char) < 0) low = mid + 1
    else high = mid
  }
  insertedRanks.set(char, low - 0.5)
  return low - 0.5
}

const HAN = /\p{Script=Han}/u
const HANGUL = /\p{Script=Hangul}/u
const DIGIT = /\p{Nd}/u
const LETTER = /\p{L}/u

function charClass(char: string): number {
  if (HAN.test(char)) return 4
  if (HANGUL.test(char)) return 5
  if (DIGIT.test(char)) return 2
  if (LETTER.test(char) || char === '\u3007') return 3
  return SYMBOL_ORDER.includes(char) ? 0 : 1
}

/// Fullwidth forms weigh the same as their ASCII twins.
function fold(text: string): string {
  return text
    .replace(/[\uFF01-\uFF5E]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/\uFFE5/g, '\u00A5')
}

function compareChars(a: string, b: string): number {
  if (a === b) return 0
  const classA = charClass(a)
  const classB = charClass(b)
  if (classA !== classB) return classA - classB
  if (classA === 0) return SYMBOL_ORDER.indexOf(a) - SYMBOL_ORDER.indexOf(b)
  if (classA === 4) return pinyinRank(a) - pinyinRank(b)
  return LETTERS.compare(a, b)
}

/** Case-insensitive text order, 0 for strings Excel treats as equal. */
export function excelTextCompare(a: string, b: string): number {
  if (a === b) return 0
  const left = fold(a)
  const right = fold(b)
  const x = Array.from(left.replace(IGNORABLE, ''))
  const y = Array.from(right.replace(IGNORABLE, ''))
  const length = Math.min(x.length, y.length)
  for (let i = 0; i < length; i += 1) {
    const order = compareChars(x[i]!, y[i]!)
    if (order !== 0) return Math.sign(order)
  }
  if (x.length !== y.length) return Math.sign(x.length - y.length)
  const accent = ACCENTS.compare(x.join(''), y.join(''))
  if (accent !== 0) return Math.sign(accent)
  const ignorables = left.length - x.join('').length - (right.length - y.join('').length)
  return Math.sign(ignorables)
}

export type SortScalar = number | string | boolean | null | undefined

export interface SortKey {
  /** 0 number, 1 text, 2 logical, 3 error, 4 blank */
  readonly type: 0 | 1 | 2 | 3 | 4
  readonly value: number | string
}

/// The order of two cells in an ascending (1) or descending (-1) sort; blanks
/// stay last either way and equal keys keep their original order.
export function compareSortKeys(a: SortKey, b: SortKey, direction: 1 | -1): number {
  if (a.type === 4 || b.type === 4) {
    if (a.type === b.type) return 0
    return a.type === 4 ? 1 : -1
  }
  if (a.type !== b.type) return (a.type - b.type) * direction
  if (a.type === 1) return excelTextCompare(a.value as string, b.value as string) * direction
  if (a.type === 3) return 0
  return Math.sign((a.value as number) - (b.value as number)) * direction
}
