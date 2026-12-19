/// Excel Flash Fill engine: infers a deterministic string-transformation
/// program from one or more (source columns -> output) examples.
/// Supports whole-field joins, delimiter splitting, substring slices, initials,
/// case transforms (UPPER/LOWER/PROPER), date reformatting, digit/phone
/// reformatting, numeric reformatting, both left and right source columns,
/// and live ghost-text previews.

export type FlashFillCase = 'none' | 'upper' | 'lower' | 'proper'

export type FlashFillDatePartKind = 'yyyy' | 'yy' | 'mm' | 'm' | 'dd' | 'd' | 'mmm' | 'mmmm'

export type FlashFillToken =
  | { readonly kind: 'literal'; readonly text: string }
  | { readonly kind: 'field'; readonly index: number; readonly transform?: FlashFillCase }
  | {
      readonly kind: 'split'
      readonly index: number
      readonly delimiter: string
      /// Non-negative index from the start (0 = first) or negative from the end (-1 = last).
      readonly part: number
      readonly charStart?: number
      readonly charLength?: number
      readonly transform?: FlashFillCase
    }
  | {
      readonly kind: 'slice'
      readonly index: number
      /// Non-negative offset from start, or negative offset from end.
      readonly start: number
      readonly length?: number
      readonly transform?: FlashFillCase
    }
  | {
      readonly kind: 'initials'
      readonly index: number
      readonly delimiter: string
      readonly separator: string
      readonly trailingSeparator?: boolean
      readonly transform?: FlashFillCase
    }
  | {
      readonly kind: 'digits'
      readonly index: number
      readonly start: number
      readonly length?: number
    }
  | {
      readonly kind: 'datePart'
      readonly index: number
      readonly part: FlashFillDatePartKind
    }
  | {
      readonly kind: 'numberFormat'
      readonly index: number
      readonly decimals: number
      readonly thousands: boolean
      readonly prefix: string
      readonly suffix: string
    }

export type FlashFillTemplate = FlashFillToken[]

export interface FlashFillExample {
  readonly source: readonly string[]
  readonly output: string
}

export interface FlashFillPreviewInput {
  readonly rows: readonly (readonly string[])[]
  readonly targets: readonly (string | null | undefined)[]
  readonly minExamples?: number
}

export interface FlashFillSuggestion {
  readonly rowIndex: number
  readonly value: string
}

export interface FlashFillPreviewResult {
  readonly template: FlashFillTemplate
  readonly suggestions: readonly FlashFillSuggestion[]
}

const SPLIT_DELIMITERS = [' ', '@', '-', '_', '/', '.', ',', ':', ';', '|', '\t'] as const
const CASE_TRANSFORMS: readonly FlashFillCase[] = ['none', 'upper', 'lower', 'proper']

const SHORT_MONTHS = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const

const LONG_MONTHS = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
] as const

function toProperCase(value: string): string {
  return value.replace(/([a-zA-Z])([a-zA-Z]*)/g, (_, head: string, tail: string) => {
    return head.toUpperCase() + tail.toLowerCase()
  })
}

function applyCase(value: string, transform?: FlashFillCase): string {
  switch (transform) {
    case 'upper':
      return value.toUpperCase()
    case 'lower':
      return value.toLowerCase()
    case 'proper':
      return toProperCase(value)
    case 'none':
    case undefined:
      return value
  }
}

interface ParsedDate {
  readonly year: number
  readonly month: number
  readonly day: number
}

function isValidDateParts(year: number, month: number, day: number): boolean {
  if (year < 1000 || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) return false
  const check = new Date(Date.UTC(year, month - 1, day))
  return (
    check.getUTCFullYear() === year &&
    check.getUTCMonth() === month - 1 &&
    check.getUTCDate() === day
  )
}

function parseDateString(raw: string): ParsedDate | null {
  const text = raw.trim()
  if (text.length < 6 || text.length > 32) return null

  // YYYY-MM-DD or YYYY/M/D or YYYY.M.D (with optional trailing time)
  let match = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$/.exec(text)
  if (match) {
    const year = Number(match[1])
    const month = Number(match[2])
    const day = Number(match[3])
    return isValidDateParts(year, month, day) ? { year, month, day } : null
  }

  // M/D/YYYY, MM-DD-YYYY, or DD.MM.YYYY (when first > 12 treat as D/M/YYYY)
  match = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(text)
  if (match) {
    const a = Number(match[1])
    const b = Number(match[2])
    const year = Number(match[3])
    if (a > 12 && b <= 12 && isValidDateParts(year, b, a)) return { year, month: b, day: a }
    if (isValidDateParts(year, a, b)) return { year, month: a, day: b }
    if (isValidDateParts(year, b, a)) return { year, month: b, day: a }
    return null
  }

  // Compact YYYYMMDD (only realistic 1900-2099 calendar dates)
  match = /^(19\d{2}|20\d{2})(\d{2})(\d{2})$/.exec(text)
  if (match) {
    const year = Number(match[1])
    const month = Number(match[2])
    const day = Number(match[3])
    return isValidDateParts(year, month, day) ? { year, month, day } : null
  }

  return null
}

function formatDatePart(date: ParsedDate, part: FlashFillDatePartKind): string {
  switch (part) {
    case 'yyyy':
      return String(date.year).padStart(4, '0')
    case 'yy':
      return String(date.year % 100).padStart(2, '0')
    case 'mm':
      return String(date.month).padStart(2, '0')
    case 'm':
      return String(date.month)
    case 'dd':
      return String(date.day).padStart(2, '0')
    case 'd':
      return String(date.day)
    case 'mmm':
      return SHORT_MONTHS[date.month - 1] ?? ''
    case 'mmmm':
      return LONG_MONTHS[date.month - 1] ?? ''
  }
}

function parseNumericValue(raw: string): number | null {
  const trimmed = raw.trim()
  if (trimmed === '') return null
  // Strip leading currency symbols and thousands commas for numeric parsing.
  const cleaned = trimmed.replace(/^[$€£¥₩]\s*/, '').replace(/,/g, '')
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(cleaned)) return null
  const num = Number(cleaned)
  return Number.isFinite(num) ? num : null
}

function formatNumberToken(
  raw: string,
  decimals: number,
  thousands: boolean,
  prefix: string,
  suffix: string,
): string {
  const num = parseNumericValue(raw)
  if (num === null) return raw.trim()
  const negative = num < 0
  const fixed = Math.abs(num).toFixed(decimals)
  const [intPart = '0', fracPart] = fixed.split('.')
  const grouped = thousands ? intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',') : intPart
  const body = fracPart !== undefined ? `${grouped}.${fracPart}` : grouped
  return `${negative ? '-' : ''}${prefix}${body}${suffix}`
}

function extractSplitPart(field: string, delimiter: string, part: number): string {
  const pieces =
    delimiter === ' ' ? field.split(/\s+/).filter((p) => p.length > 0) : field.split(delimiter)
  if (pieces.length === 0) return ''
  const resolved = part < 0 ? pieces.length + part : part
  return pieces[resolved] ?? ''
}

function applyToken(token: FlashFillToken, source: readonly string[]): string {
  switch (token.kind) {
    case 'literal':
      return token.text
    case 'field':
      return applyCase((source[token.index] ?? '').trim(), token.transform)
    case 'split': {
      const field = (source[token.index] ?? '').trim()
      let piece = extractSplitPart(field, token.delimiter, token.part)
      if (token.charStart !== undefined) {
        const start =
          token.charStart < 0 ? Math.max(0, piece.length + token.charStart) : token.charStart
        piece =
          token.charLength !== undefined
            ? piece.slice(start, start + token.charLength)
            : piece.slice(start)
      }
      return applyCase(piece, token.transform)
    }
    case 'slice': {
      const field = (source[token.index] ?? '').trim()
      const start = token.start < 0 ? Math.max(0, field.length + token.start) : token.start
      const piece =
        token.length !== undefined ? field.slice(start, start + token.length) : field.slice(start)
      return applyCase(piece, token.transform)
    }
    case 'initials': {
      const field = (source[token.index] ?? '').trim()
      const pieces =
        token.delimiter === ' '
          ? field.split(/\s+/).filter((p) => p.length > 0)
          : field.split(token.delimiter).filter((p) => p.length > 0)
      const chars = pieces.map((p) => p[0] ?? '').filter((c) => c.length > 0)
      const joined =
        chars.join(token.separator) +
        (token.trailingSeparator && chars.length > 0 ? token.separator : '')
      return applyCase(joined, token.transform)
    }
    case 'digits': {
      const digits = (source[token.index] ?? '').replace(/\D/g, '')
      const start = token.start < 0 ? Math.max(0, digits.length + token.start) : token.start
      return token.length !== undefined
        ? digits.slice(start, start + token.length)
        : digits.slice(start)
    }
    case 'datePart': {
      const parsed = parseDateString(source[token.index] ?? '')
      return parsed ? formatDatePart(parsed, token.part) : ''
    }
    case 'numberFormat':
      return formatNumberToken(
        source[token.index] ?? '',
        token.decimals,
        token.thousands,
        token.prefix,
        token.suffix,
      )
  }
}

export function applyFlashFillTemplate(
  template: FlashFillTemplate,
  source: readonly string[],
): string {
  return template.map((token) => applyToken(token, source)).join('')
}

function matchesAllExamples(
  template: FlashFillTemplate,
  examples: readonly FlashFillExample[],
): boolean {
  if (!template.some((token) => token.kind !== 'literal')) return false
  for (const example of examples) {
    if (applyFlashFillTemplate(template, example.source) !== example.output) return false
  }
  return true
}

function coalesceLiterals(tokens: readonly FlashFillToken[]): FlashFillTemplate {
  const merged: FlashFillTemplate = []
  for (const token of tokens) {
    const prev = merged[merged.length - 1]
    if (token.kind === 'literal' && prev?.kind === 'literal') {
      merged[merged.length - 1] = { kind: 'literal', text: prev.text + token.text }
    } else {
      merged.push(token)
    }
  }
  return merged
}

/// Fast path 1: greedy whole-field concatenation (with optional case transforms).
/// Preserves exact longest-field priority for overlapping source values.
function tryWholeFieldTemplate(
  examples: readonly FlashFillExample[],
  allowCase: boolean,
): FlashFillTemplate | null {
  const first = examples[0]!
  const transforms: readonly FlashFillCase[] = allowCase ? CASE_TRANSFORMS : ['none']
  const tokens: FlashFillToken[] = []
  let cursor = 0
  while (cursor < first.output.length) {
    let best: { token: FlashFillToken; length: number; priority: number } | null = null
    for (const [index, raw] of first.source.entries()) {
      const field = raw.trim()
      // Single characters match too easily and would shred the literals.
      if (field.length < 2) continue
      for (const [tIdx, transform] of transforms.entries()) {
        const rendered = applyCase(field, transform)
        if (!first.output.startsWith(rendered, cursor)) continue
        // Prefer longest match; tie-break by exact ('none') before case transforms.
        const priority = rendered.length * 10 - tIdx
        if (!best || priority > best.priority) {
          best = {
            token:
              transform === 'none' ? { kind: 'field', index } : { kind: 'field', index, transform },
            length: rendered.length,
            priority,
          }
        }
      }
    }
    if (best) {
      tokens.push(best.token)
      cursor += best.length
    } else {
      tokens.push({ kind: 'literal', text: first.output[cursor]! })
      cursor += 1
    }
  }
  const template = coalesceLiterals(tokens)
  return matchesAllExamples(template, examples) ? template : null
}

/// Fast path 2: single-field numeric reformatting (e.g. `1234.5` -> `$1,234.50`).
function tryNumberFormatTemplate(examples: readonly FlashFillExample[]): FlashFillTemplate | null {
  const first = examples[0]!
  const match = /^([^0-9+-]*)(-?)(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?(.*)$/.exec(first.output)
  if (!match) return null
  const prefix = match[1] ?? ''
  const intStr = match[3] ?? ''
  const fracStr = match[4]
  const suffix = match[5] ?? ''
  const decimals = fracStr !== undefined ? fracStr.length : 0
  const thousands = intStr.includes(',')
  // Require an actual formatting change (prefix, suffix, comma grouping, or decimal padding)
  // so phone numbers like 1234567890 -> (123) 456-7890 do not misfire here.
  if (!thousands && prefix === '' && suffix === '' && fracStr === undefined) return null

  for (const [index, raw] of first.source.entries()) {
    const num = parseNumericValue(raw)
    if (num === null) continue
    // Avoid hijacking pure 10-digit phone numbers unless output looks numeric.
    if (/^\d{7,}$/.test(raw.trim()) && !thousands && decimals === 0) continue
    const token: FlashFillToken = {
      kind: 'numberFormat',
      index,
      decimals,
      thousands,
      prefix,
      suffix,
    }
    const template: FlashFillTemplate = [token]
    if (matchesAllExamples(template, examples)) return template
  }
  return null
}

interface CandidateStep {
  readonly token: FlashFillToken
  readonly length: number
  readonly score: number
}

const DATE_PARTS_ORDERED: readonly FlashFillDatePartKind[] = [
  'yyyy',
  'mmm',
  'mmmm',
  'mm',
  'dd',
  'yy',
  'm',
  'd',
]

function tokenConsistentWithRest(
  token: FlashFillToken,
  examples: readonly FlashFillExample[],
): boolean {
  if (examples.length <= 1) return true
  for (let i = 1; i < examples.length; i += 1) {
    const example = examples[i]!
    const produced = applyToken(token, example.source)
    if (produced.length === 0) return false
    if (!example.output.includes(produced)) return false
  }
  return true
}

function generateCandidatesAt(
  examples: readonly FlashFillExample[],
  cursor: number,
  parsedDates: readonly (ParsedDate | null)[],
  sourceDigits: readonly string[],
): CandidateStep[] {
  const first = examples[0]!
  const output = first.output
  const remaining = output.length - cursor
  const candidates: CandidateStep[] = []
  const seenKeys = new Set<string>()

  const push = (token: FlashFillToken, length: number, score: number): void => {
    if (length <= 0 || length > remaining) return
    if (!tokenConsistentWithRest(token, examples)) return
    const key = JSON.stringify(token)
    if (seenKeys.has(key)) return
    seenKeys.add(key)
    candidates.push({ token, length, score })
  }

  for (const [index, raw] of first.source.entries()) {
    const field = raw.trim()
    if (field.length === 0) continue

    // 1. Whole field (exact or case transformed)
    if (field.length >= 2) {
      for (const [tIdx, transform] of CASE_TRANSFORMS.entries()) {
        const rendered = applyCase(field, transform)
        if (output.startsWith(rendered, cursor)) {
          push(
            transform === 'none' ? { kind: 'field', index } : { kind: 'field', index, transform },
            rendered.length,
            rendered.length * 100 - 10 - tIdx,
          )
        }
      }
    }

    // 2. Date parts when source parses as a date
    const parsedDate = parsedDates[index]
    if (parsedDate) {
      for (const [pIdx, part] of DATE_PARTS_ORDERED.entries()) {
        const rendered = formatDatePart(parsedDate, part)
        if (rendered.length > 0 && output.startsWith(rendered, cursor)) {
          // Ensure month/day boundaries do not consume half of a longer digit run
          const nextChar = output[cursor + rendered.length] ?? ''
          if (/^\d+$/.test(rendered) && /^\d$/.test(nextChar)) continue
          push({ kind: 'datePart', index, part }, rendered.length, rendered.length * 95 - 10 - pIdx)
        }
      }
    }

    // 3. Initials of multi-word field (e.g. "John Smith" -> "JS" or "J.S.")
    for (const delimiter of [' ', '-', '_'] as const) {
      const pieces =
        delimiter === ' '
          ? field.split(/\s+/).filter((p) => p.length > 0)
          : field.split(delimiter).filter((p) => p.length > 0)
      if (pieces.length < 2) continue
      const rawChars = pieces.map((p) => p[0] ?? '')
      for (const separator of ['', '.', '. '] as const) {
        for (const trailingSeparator of separator === '' ? [false] : [false, true]) {
          const base = rawChars.join(separator) + (trailingSeparator ? separator : '')
          for (const [tIdx, transform] of CASE_TRANSFORMS.entries()) {
            const rendered = applyCase(base, transform)
            const nextChar = output[cursor + rendered.length] ?? ''
            if (
              rendered.length >= 2 &&
              output.startsWith(rendered, cursor) &&
              !/[A-Za-z0-9]/.test(nextChar)
            ) {
              push(
                {
                  kind: 'initials',
                  index,
                  delimiter,
                  separator,
                  ...(trailingSeparator ? { trailingSeparator: true } : {}),
                  ...(transform === 'none' ? {} : { transform }),
                },
                rendered.length,
                rendered.length * 90 - 10 - tIdx,
              )
            }
          }
        }
      }
    }

    // 4. Delimiter split parts (positive and negative indices, plus single-char initial of a part)
    for (const [dIdx, delimiter] of SPLIT_DELIMITERS.entries()) {
      if (delimiter === ' ') {
        if (!/\s/.test(field)) continue
      } else if (!field.includes(delimiter)) {
        continue
      }
      const pieces =
        delimiter === ' ' ? field.split(/\s+/).filter((p) => p.length > 0) : field.split(delimiter)
      if (pieces.length < 2) continue

      for (let partIdx = 0; partIdx < pieces.length; partIdx += 1) {
        const piece = pieces[partIdx] ?? ''
        if (piece.length === 0) continue

        // Prefer negative index for the last segment so "John Smith" -> "Smith" generalizes
        // to "Mary Jane Watson" -> "Watson"; also offer positive index for tie-breaking.
        const partChoices =
          partIdx === pieces.length - 1
            ? [-1, partIdx]
            : partIdx === 0
              ? [0]
              : [partIdx, partIdx - pieces.length]

        if (piece.length >= 2 || examples.length >= 2) {
          for (const [tIdx, transform] of CASE_TRANSFORMS.entries()) {
            const rendered = applyCase(piece, transform)
            if (!output.startsWith(rendered, cursor)) continue
            for (const [cIdx, part] of partChoices.entries()) {
              push(
                {
                  kind: 'split',
                  index,
                  delimiter,
                  part,
                  ...(transform === 'none' ? {} : { transform }),
                },
                rendered.length,
                rendered.length * 85 - 10 - dIdx * 0.1 - tIdx - cIdx,
              )
            }
          }
        }

        // Single-character initial of a split part (e.g. "John Smith" -> "J. Smith")
        const firstChar = piece[0]!
        if (/[A-Za-z]/.test(firstChar)) {
          const nextOut = output[cursor + 1] ?? ''
          const atBoundary = cursor + 1 === output.length || /[^A-Za-z0-9]/.test(nextOut)
          if (atBoundary || examples.length >= 2) {
            for (const [tIdx, transform] of CASE_TRANSFORMS.entries()) {
              const rendered = applyCase(firstChar, transform)
              if (!output.startsWith(rendered, cursor)) continue
              for (const [cIdx, part] of partChoices.entries()) {
                push(
                  {
                    kind: 'split',
                    index,
                    delimiter,
                    part,
                    charStart: 0,
                    charLength: 1,
                    ...(transform === 'none' ? {} : { transform }),
                  },
                  1,
                  55 - dIdx * 0.1 - tIdx - cIdx,
                )
              }
            }
          }
        }
      }
    }

    // 5. Digit group extraction / reformatting (e.g. "1234567890" -> "(123) 456-7890")
    const digits = sourceDigits[index] ?? ''
    if (digits.length >= 2 && /^\d/.test(output[cursor] ?? '')) {
      const digitRunMatch = /^\d+/.exec(output.slice(cursor))
      const run = digitRunMatch?.[0] ?? ''
      if (run.length >= 2) {
        let searchFrom = 0
        while (searchFrom <= digits.length - run.length) {
          const found = digits.indexOf(run, searchFrom)
          if (found === -1) break
          const isExactAll = found === 0 && run.length === digits.length
          push(
            isExactAll
              ? { kind: 'digits', index, start: 0 }
              : { kind: 'digits', index, start: found, length: run.length },
            run.length,
            run.length * 80 - 10 - found * 0.1,
          )
          // Also offer tail-anchored digits when at the end
          if (!isExactAll && found + run.length === digits.length) {
            push(
              { kind: 'digits', index, start: -run.length, length: run.length },
              run.length,
              run.length * 80 - 12,
            )
          }
          searchFrom = found + 1
        }
      }
    }

    // 6. Fixed substring slice (length >= 2 to prevent literal shredding)
    if (field.length >= 3) {
      const maxLen = Math.min(remaining, field.length - 1)
      for (let len = maxLen; len >= 2; len -= 1) {
        const sub = output.slice(cursor, cursor + len)
        for (const [tIdx, transform] of CASE_TRANSFORMS.entries()) {
          const transformedField = applyCase(field, transform)
          const pos = transformedField.indexOf(sub)
          if (pos === -1) continue
          const isEnd = pos + len === field.length
          // Prefer anchored slices (prefix or suffix) over arbitrary mid-string offsets
          const anchorBonus = pos === 0 || isEnd ? 15 : 0
          push(
            {
              kind: 'slice',
              index,
              start: pos,
              length: len,
              ...(transform === 'none' ? {} : { transform }),
            },
            len,
            len * 35 - 50 + anchorBonus - tIdx,
          )
          if (isEnd) {
            push(
              {
                kind: 'slice',
                index,
                start: -len,
                length: len,
                ...(transform === 'none' ? {} : { transform }),
              },
              len,
              len * 35 - 48 + anchorBonus - tIdx,
            )
          }
          break
        }
      }
    }
  }

  candidates.sort((a, b) => b.score - a.score)
  // Keep top candidates per position so backtracking stays fast.
  return candidates.slice(0, 12)
}

/// Bounded backtracking search over candidate tokens at each output position.
function searchComposableTemplate(examples: readonly FlashFillExample[]): FlashFillTemplate | null {
  const first = examples[0]!
  const output = first.output
  const parsedDates = first.source.map((raw) => parseDateString(raw))
  const sourceDigits = first.source.map((raw) => raw.replace(/\D/g, ''))

  const candidatesByPos = new Map<number, CandidateStep[]>()
  const getCandidates = (pos: number): CandidateStep[] => {
    let list = candidatesByPos.get(pos)
    if (!list) {
      list = generateCandidatesAt(examples, pos, parsedDates, sourceDigits)
      candidatesByPos.set(pos, list)
    }
    return list
  }

  let budget = 600
  let bestTemplate: FlashFillTemplate | null = null
  let bestScore = -Infinity

  const path: FlashFillToken[] = []

  const dfs = (pos: number, hasNonLiteral: boolean, score: number, literalCount: number): void => {
    if (budget <= 0) return
    budget -= 1

    if (pos === output.length) {
      if (!hasNonLiteral) return
      const candidate = coalesceLiterals(path)
      if (!matchesAllExamples(candidate, examples)) return
      // Reward higher per-character token specificity and fewer literals/tokens.
      const finalScore = score - literalCount * 40 - candidate.length * 15
      if (finalScore > bestScore) {
        bestScore = finalScore
        bestTemplate = candidate
      }
      return
    }

    // If we already found a strong exact match, stop expanding clearly worse branches.
    if (bestTemplate !== null && budget < 350) return

    const steps = getCandidates(pos)
    for (const step of steps) {
      path.push(step.token)
      dfs(pos + step.length, true, score + step.score, literalCount)
      path.pop()
      if (budget <= 0) return
    }

    // Fallback: consume one literal character (e.g. punctuation, glue, parentheses).
    path.push({ kind: 'literal', text: output[pos]! })
    dfs(pos + 1, hasNonLiteral, score, literalCount + 1)
    path.pop()
  }

  dfs(0, false, 0, 0)
  return bestTemplate
}

/// Infers a Flash Fill template that reproduces every example output.
/// Returns null if the examples are empty, contradictory, or contain no
/// recognizable derivation from the source columns.
export function inferFlashFillTemplate(
  examples: readonly FlashFillExample[],
): FlashFillTemplate | null {
  const first = examples[0]
  if (!first || first.output.length === 0) return null

  // 1. Exact whole-field concatenation (fastest and preserves longest-field precedence).
  const exactWhole = tryWholeFieldTemplate(examples, false)
  if (exactWhole) return exactWhole

  // 2. Whole-field concatenation with case transforms (UPPER/LOWER/PROPER).
  const caseWhole = tryWholeFieldTemplate(examples, true)
  if (caseWhole) return caseWhole

  // 3. Numeric formatting (currency, thousands separators, fixed decimals).
  const numFormatted = tryNumberFormatTemplate(examples)
  if (numFormatted) return numFormatted

  // 4. General composable token search (splits, initials, dates, digits/phones, slices).
  return searchComposableTemplate(examples)
}

/// Fast live preview helper for typing examples in a column: infers a template
/// from the already-filled rows and returns ghost-text suggestions for every
/// blank row that has non-empty source data.
export function previewFlashFill(input: FlashFillPreviewInput): FlashFillPreviewResult | null {
  const minExamples = input.minExamples ?? 1
  const examples: FlashFillExample[] = []
  const rowCount = Math.min(input.rows.length, input.targets.length)
  for (let i = 0; i < rowCount; i += 1) {
    const target = input.targets[i]
    if (target !== null && target !== undefined && target !== '') {
      examples.push({ source: input.rows[i] ?? [], output: target })
    }
  }
  if (examples.length < minExamples) return null
  const template = inferFlashFillTemplate(examples)
  if (!template) return null

  const suggestions: FlashFillSuggestion[] = []
  for (let i = 0; i < rowCount; i += 1) {
    const target = input.targets[i]
    if (target !== null && target !== undefined && target !== '') continue
    const source = input.rows[i] ?? []
    if (source.every((value) => value.trim() === '')) continue
    const value = applyFlashFillTemplate(template, source)
    if (value !== '') suggestions.push({ rowIndex: i, value })
  }
  if (suggestions.length === 0) return null
  return { template, suggestions }
}

const NEAREST_SOURCES = 6
/// Each walked column is a read of the selected rows, so a whole-column selection over a very wide
/// list stays bounded.
const FARTHEST_SOURCE = 64

/// The leftmost source column for a fill into `targetColumn`: always the six nearest columns, gaps
/// included (a blank Middle name between First and Last), and further left while the list goes on.
/// A column left out of the sources turned into literal text.
export function flashFillFirstSource(
  targetColumn: number,
  hasValues: (column: number) => boolean,
): number {
  const limit = Math.max(0, targetColumn - FARTHEST_SOURCE)
  let walked = targetColumn - 1
  while (walked > limit && hasValues(walked - 1)) walked -= 1
  return Math.min(Math.max(0, targetColumn - NEAREST_SOURCES), walked)
}

/// The rightmost source column for a fill into `targetColumn`: walks right
/// from `targetColumn + 1` across contiguous populated columns (bounded by
/// `FARTHEST_SOURCE` and `maxColumns - 1`), bridging gaps within the six
/// nearest right-hand columns when a populated column lies beyond.
export function flashFillLastSource(
  targetColumn: number,
  maxColumns: number,
  hasValues: (column: number) => boolean,
): number {
  const upper = Math.min(maxColumns - 1, targetColumn + FARTHEST_SOURCE)
  if (targetColumn >= upper) return targetColumn
  let right = targetColumn
  const nearLimit = Math.min(upper, targetColumn + NEAREST_SOURCES)
  for (let col = targetColumn + 1; col <= nearLimit; col += 1) {
    if (hasValues(col)) right = col
  }
  if (right === targetColumn) return targetColumn
  while (right < upper && hasValues(right + 1)) right += 1
  return right
}

/// All candidate source column indices around `targetColumn` — both to the
/// LEFT and to the RIGHT — excluding `targetColumn` itself, sorted ascending.
export function flashFillSourceColumns(
  targetColumn: number,
  maxColumns: number,
  hasValues: (column: number) => boolean,
): number[] {
  const columns: number[] = []
  if (targetColumn > 0) {
    const leftStart = flashFillFirstSource(targetColumn, hasValues)
    for (let col = leftStart; col < targetColumn; col += 1) {
      if (hasValues(col)) columns.push(col)
    }
  }
  const rightEnd = flashFillLastSource(targetColumn, maxColumns, hasValues)
  for (let col = targetColumn + 1; col <= rightEnd; col += 1) {
    if (hasValues(col)) columns.push(col)
  }
  return columns
}
