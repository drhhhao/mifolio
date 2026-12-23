/**
 * Find & Replace engine: query compilation (literal / Word wildcards / regex),
 * format predicates (font, bold, italic, underline, color, highlight, paragraph style),
 * cross-story search (headers, footers, footnotes, endnotes, textboxes),
 * width and case folding, document scanning and replacement expansion.
 */
import type { Mark as PmMark, Node as PmNode, Schema } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'

export type FindMode = 'literal' | 'wildcard' | 'regex'

export interface FormatFilter {
  fontFamily?: string | null
  bold?: boolean | null
  italic?: boolean | null
  underline?: boolean | null
  /** Hex color with or without '#', case-insensitive */
  color?: string | null
  /** Highlight color name or hex */
  highlight?: string | null
  /** Paragraph styleId (e.g. 'Heading1', 'Normal') or 'heading:1'..'heading:6' */
  paragraphStyle?: string | null
}

export interface SpecialToken {
  code: string
  label: string
}

export const SPECIAL_TOKENS: readonly SpecialToken[] = [
  { code: '^p', label: 'Paragraph Mark (^p)' },
  { code: '^t', label: 'Tab Character (^t)' },
  { code: '^l', label: 'Manual Line Break (^l)' },
  { code: '^s', label: 'Nonbreaking Space (^s)' },
  { code: '^#', label: 'Any Digit (^#)' },
  { code: '^$', label: 'Any Letter (^$)' },
  { code: '^w', label: 'White Space (^w)' },
]

export interface FindOptions {
  matchCase: boolean
  wholeWord: boolean
  mode?: FindMode
  /** Word's "match byte": half- and full-width forms are distinct only when on */
  matchWidth?: boolean
  /** Optional character/paragraph formatting predicate */
  format?: FormatFilter | null
}

export interface FindMatch {
  from: number
  to: number
  /** matched text as it appears in the document */
  text: string
  /** capture groups (regex / wildcard modes) */
  groups: string[] | null
  /** flattened text of the owning block, for result previews */
  blockText: string
  /** match offset inside blockText */
  offset: number
}

export interface CompiledQuery {
  mode: FindMode
  /** null only for the plain literal fast path or format-only queries */
  re: RegExp | null
  needle: string
  /** true when the pattern must sit at the start / end of a paragraph (^p anchors) */
  anchorStart: boolean
  anchorEnd: boolean
  /** true when text query is empty and matches are driven purely by FormatFilter */
  formatOnly?: boolean
}

export type CompileResult = { ok: true; query: CompiledQuery } | { ok: false; error: string }

/** Normalize a color string to uppercase 6-char hex without '#' when hex, else lowercased token. */
function normalizeColorToken(raw: string | null | undefined): string {
  if (!raw) return ''
  const s = raw.trim()
  const hex6 = /^#?([0-9a-fA-F]{6})$/.exec(s)
  if (hex6) return hex6[1].toUpperCase()
  const hex3 = /^#?([0-9a-fA-F]{3})$/.exec(s)
  if (hex3) {
    const [r, g, b] = hex3[1]
    return `${r}${r}${g}${g}${b}${b}`.toUpperCase()
  }
  return s.toLowerCase()
}

export function hasRunFormatFilter(f: FormatFilter | null | undefined): boolean {
  if (!f) return false
  return Boolean(
    (f.fontFamily && f.fontFamily.trim()) ||
    (f.bold !== null && f.bold !== undefined) ||
    (f.italic !== null && f.italic !== undefined) ||
    (f.underline !== null && f.underline !== undefined) ||
    (f.color && f.color.trim()) ||
    (f.highlight && f.highlight.trim()),
  )
}

export function hasFormatFilter(f: FormatFilter | null | undefined): boolean {
  if (!f) return false
  return hasRunFormatFilter(f) || Boolean(f.paragraphStyle && f.paragraphStyle.trim())
}

/** Check whether a ProseMirror textblock matches a requested paragraph style filter. */
export function matchesParagraphStyle(node: PmNode, style: string | null | undefined): boolean {
  if (!style || !style.trim()) return true
  const want = style.trim().toLowerCase()
  const styleId = String(node.attrs?.styleId ?? '')
    .trim()
    .toLowerCase()
  if (styleId && styleId === want) return true

  const headingMatch = /^heading[:\s]?([1-6])$/.exec(want)
  if (headingMatch) {
    const level = Number(headingMatch[1])
    if (node.type.name === 'docHeading' && Number(node.attrs?.level) === level) return true
    if (styleId === `heading${level}` || styleId === `heading ${level}`) return true
    return false
  }
  if (want === 'normal') {
    return node.type.name === 'docParagraph' && (!styleId || styleId === 'normal')
  }
  return false
}

/** Check whether a ProseMirror run's marks satisfy a character-level FormatFilter. */
export function matchesRunFormat(
  marks: readonly PmMark[],
  filter: FormatFilter | null | undefined,
): boolean {
  if (!filter || !hasRunFormatFilter(filter)) return true
  const textStyle = marks.find((m) => m.type.name === 'docTextStyle')
  const hasBold = marks.some((m) => m.type.name === 'bold') && !textStyle?.attrs?.boldOff
  const hasItalic = marks.some((m) => m.type.name === 'italic') && !textStyle?.attrs?.italicOff
  const hasUnderline = marks.some((m) => m.type.name === 'underline')

  if (filter.bold !== null && filter.bold !== undefined && hasBold !== filter.bold) return false
  if (filter.italic !== null && filter.italic !== undefined && hasItalic !== filter.italic)
    return false
  if (
    filter.underline !== null &&
    filter.underline !== undefined &&
    hasUnderline !== filter.underline
  )
    return false

  if (filter.fontFamily && filter.fontFamily.trim()) {
    const wantFont = filter.fontFamily.trim().toLowerCase()
    const f1 = String(textStyle?.attrs?.font ?? '')
      .trim()
      .toLowerCase()
    const f2 = String(textStyle?.attrs?.fontAscii ?? '')
      .trim()
      .toLowerCase()
    if (f1 !== wantFont && f2 !== wantFont) return false
  }
  if (filter.color && filter.color.trim()) {
    const wantColor = normalizeColorToken(filter.color)
    const runColor = normalizeColorToken(textStyle?.attrs?.color as string | null)
    if (!runColor || runColor !== wantColor) return false
  }
  if (filter.highlight && filter.highlight.trim()) {
    const wantHl = normalizeColorToken(filter.highlight)
    const runHl = normalizeColorToken(
      (textStyle?.attrs?.highlight as string | null) ??
        (textStyle?.attrs?.shading as string | null),
    )
    if (!runHl || runHl !== wantHl) return false
  }
  return true
}

/**
 * Apply formatting attributes from a Replace FormatFilter across `[from, to]` in `tr`.
 */
export function applyReplaceFormat(
  tr: Transaction,
  schema: Schema,
  from: number,
  to: number,
  filter: FormatFilter | null | undefined,
): void {
  if (!filter || !hasFormatFilter(filter)) return
  if (to > from) {
    if (filter.bold === true && schema.marks.bold) {
      tr.addMark(from, to, schema.marks.bold.create())
    } else if (filter.bold === false && schema.marks.bold) {
      tr.removeMark(from, to, schema.marks.bold)
    }
    if (filter.italic === true && schema.marks.italic) {
      tr.addMark(from, to, schema.marks.italic.create())
    } else if (filter.italic === false && schema.marks.italic) {
      tr.removeMark(from, to, schema.marks.italic)
    }
    if (filter.underline === true && schema.marks.underline) {
      tr.addMark(from, to, schema.marks.underline.create())
    } else if (filter.underline === false && schema.marks.underline) {
      tr.removeMark(from, to, schema.marks.underline)
    }

    const stylePatch: Record<string, unknown> = {}
    if (filter.fontFamily && filter.fontFamily.trim()) {
      stylePatch.font = filter.fontFamily.trim()
      stylePatch.fontAscii = filter.fontFamily.trim()
    }
    if (filter.color && filter.color.trim()) {
      stylePatch.color = normalizeColorToken(filter.color)
    }
    if (filter.highlight && filter.highlight.trim()) {
      stylePatch.highlight = filter.highlight.trim()
    }
    if (Object.keys(stylePatch).length > 0 && schema.marks.docTextStyle) {
      // Preserve existing docTextStyle attributes on each leaf slice while merging the patch
      tr.doc.nodesBetween(from, to, (node, pos) => {
        if (!node.isText) return
        const segFrom = Math.max(from, pos)
        const segTo = Math.min(to, pos + node.nodeSize)
        if (segTo <= segFrom) return
        const existing = node.marks.find((m) => m.type.name === 'docTextStyle')
        tr.addMark(
          segFrom,
          segTo,
          schema.marks.docTextStyle.create({ ...(existing?.attrs ?? {}), ...stylePatch }),
        )
      })
    }
  }

  if (filter.paragraphStyle && filter.paragraphStyle.trim()) {
    const raw = filter.paragraphStyle.trim()
    const headingMatch = /^heading[:\s]?([1-6])$/i.exec(raw)
    tr.doc.nodesBetween(from, Math.max(from, to), (node, pos) => {
      if (!node.isTextblock) return true
      if (headingMatch && schema.nodes.docHeading) {
        const level = Number(headingMatch[1])
        tr.setNodeMarkup(pos, schema.nodes.docHeading, {
          ...node.attrs,
          level,
          styleId: `Heading${level}`,
        })
      } else if (raw.toLowerCase() === 'normal' && schema.nodes.docParagraph) {
        tr.setNodeMarkup(pos, schema.nodes.docParagraph, {
          ...node.attrs,
          styleId: null,
        })
      } else {
        tr.setNodeMarkup(pos, undefined, { ...node.attrs, styleId: raw })
      }
      return false
    })
  }
}

/** how many matches the results list renders before it says "showing first N" */
export const RESULTS_LIST_CAP = 500
/** above this many hits only the active one is decorated (decorating thousands of ranges stalls typing) */
export const HIGHLIGHT_CAP = 2000

const WORD_CHAR = '[\\p{L}\\p{N}_]'
/** flattened stand-in for a non-text leaf (image, field, note mark): never part of a match */
export const LEAF_CHAR = '\u0000'
/** flattened stand-in for a hard break; `^l` finds it, `?` / `*` do not */
export const BREAK_CHAR = '\n'
/** wildcard `?`: any character that is not a leaf or a break */
const ANY_CHAR = '[^\\u0000\\n]'
const isWordChar = (ch: string | undefined) => !!ch && /[\p{L}\p{N}_]/u.test(ch)

/** length-preserving lowercase: chars whose lowercase grows ('İ' → 'i̇') stay as-is so match offsets never shift */
export function foldCase(s: string): string {
  let out = ''
  for (const ch of s) {
    const lower = ch.toLowerCase()
    out += lower.length === ch.length ? lower : ch
  }
  return out
}

// half-width katakana U+FF66–FF9D → full-width code points, in order
const HALF_KANA = String.fromCharCode(
  0x30f2,
  0x30a1,
  0x30a3,
  0x30a5,
  0x30a7,
  0x30a9,
  0x30e3,
  0x30e5,
  0x30e7,
  0x30c3,
  0x30fc,
  0x30a2,
  0x30a4,
  0x30a6,
  0x30a8,
  0x30aa,
  0x30ab,
  0x30ad,
  0x30af,
  0x30b1,
  0x30b3,
  0x30b5,
  0x30b7,
  0x30b9,
  0x30bb,
  0x30bd,
  0x30bf,
  0x30c1,
  0x30c4,
  0x30c6,
  0x30c8,
  0x30ca,
  0x30cb,
  0x30cc,
  0x30cd,
  0x30ce,
  0x30cf,
  0x30d2,
  0x30d5,
  0x30d8,
  0x30db,
  0x30de,
  0x30df,
  0x30e0,
  0x30e1,
  0x30e2,
  0x30e4,
  0x30e6,
  0x30e8,
  0x30e9,
  0x30ea,
  0x30eb,
  0x30ec,
  0x30ed,
  0x30ef,
  0x30f3,
)

/**
 * Length-preserving width folding (Word's "match byte" off): full-width ASCII
 * and the ideographic space become their half-width forms, half-width katakana
 * their full-width base letters. Voiced-sound marks stay separate characters so
 * offsets never shift (a half-width GA folds to KA + mark, not to one GA).
 */
export function foldWidth(s: string): string {
  let out = ''
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    if (c >= 0xff01 && c <= 0xff5e) out += String.fromCharCode(c - 0xfee0)
    else if (c === 0x3000) out += ' '
    else if (c >= 0xff66 && c <= 0xff9d) out += HALF_KANA[c - 0xff66]
    else if (c === 0xff9e) out += String.fromCharCode(0x309b)
    else if (c === 0xff9f) out += String.fromCharCode(0x309c)
    else out += s[i]
  }
  return out
}

const escapeRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')

/**
 * Word special codes shared by all modes (`^t` tab, `^#` digit, …). `^p` is
 * returned as the marker 'P' so the caller can turn it into a paragraph anchor.
 */
function caretCode(code: string): string | 'P' | null {
  switch (code) {
    case 'p':
    case '13':
      return 'P'
    case 't':
    case '9':
      return '\\t'
    case 'l':
    case '11':
      return '\\n'
    case 's':
      return '\\u00a0'
    case '~':
      return '\\u2011'
    case '-':
      return '\\u00ad'
    case '^':
      return '\\^'
    case '#':
      return '\\d'
    case '$':
      return '\\p{L}'
    case 'w':
      return '[ \\t\\u00a0]+'
    case '?':
      return ANY_CHAR
    default: {
      if (/^\d{1,4}$/.test(code)) return `\\u{${Number(code).toString(16)}}`
      return null
    }
  }
}

/** reads a `^` code at index i (after the caret); returns [translation, consumed] */
function readCaret(src: string, i: number): [string | 'P' | null, number] {
  const digits = /^\d{1,4}/.exec(src.slice(i))
  if (digits) {
    const t = caretCode(digits[0])
    if (t) return [t, digits[0].length]
  }
  const one = src[i]
  if (one === undefined) return [null, 0]
  return [caretCode(one), 1]
}

interface Translated {
  source: string
  anchorStart: boolean
  anchorEnd: boolean
}

/**
 * Word wildcard syntax → JS regex source. `?` any character, `*` any run
 * (shortest, like Word), `[a-z]` sets, `[!x]` negation, `<` `>` word start /
 * end, `@` one or more, `{n,m}` repeats, `(…)` groups, `\x` literal.
 */
export function wildcardToRegExp(
  pattern: string,
  fold: (ch: string) => string = (ch) => ch,
): Translated | { error: string } {
  let out = ''
  let anchorStart = false
  let anchorEnd = false
  let depth = 0
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]
    switch (ch) {
      case '\\': {
        const next = pattern[i + 1]
        if (next === undefined) return { error: 'trailing-backslash' }
        out += escapeRe(next)
        i++
        break
      }
      case '?':
        out += ANY_CHAR
        break
      case '*':
        out += `${ANY_CHAR}*?`
        break
      case '@':
        if (!out) return { error: 'nothing-to-repeat' }
        out += '+'
        break
      case '<':
        out += `(?<!${WORD_CHAR})(?=${WORD_CHAR})`
        break
      case '>':
        out += `(?<=${WORD_CHAR})(?!${WORD_CHAR})`
        break
      case '(':
        depth++
        out += '('
        break
      case ')':
        if (depth === 0) return { error: 'unbalanced-paren' }
        depth--
        out += ')'
        break
      case '[': {
        const close = pattern.indexOf(']', i + 2)
        if (close === -1) return { error: 'unbalanced-bracket' }
        let body = pattern.slice(i + 1, close)
        let negate = false
        if (body.startsWith('!')) {
          negate = true
          body = body.slice(1)
        }
        if (!body) return { error: 'empty-set' }
        const set = fold(body).replace(/[\\\]^]/g, '\\$&')
        out += negate ? `[^${set}\\u0000\\n]` : `[${set}]`
        i = close
        break
      }
      case '{': {
        const m = /^\{(\d+)(,(\d*))?\}/.exec(pattern.slice(i))
        if (!m || !out) return { error: 'bad-repeat' }
        out += m[0]
        i += m[0].length - 1
        break
      }
      case '^': {
        const [t, used] = readCaret(pattern, i + 1)
        if (t === null) return { error: 'bad-caret-code' }
        if (t === 'P') {
          if (i === 0) anchorStart = true
          else if (i + 1 + used === pattern.length) anchorEnd = true
          else return { error: 'paragraph-mark-position' }
        } else out += t
        i += used
        break
      }
      default:
        out += escapeRe(fold(ch))
    }
  }
  if (depth !== 0) return { error: 'unbalanced-paren' }
  return { source: out, anchorStart, anchorEnd }
}

/** literal text with Word's `^` codes (`^t`, `^p`, `^?`, …) → regex source */
function literalToRegExp(
  text: string,
  fold: (ch: string) => string,
): Translated | { error: string } {
  let out = ''
  let anchorStart = false
  let anchorEnd = false
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (ch !== '^') {
      out += escapeRe(fold(ch))
      continue
    }
    const [t, used] = readCaret(text, i + 1)
    if (t === null) return { error: 'bad-caret-code' }
    if (t === 'P') {
      if (i === 0) anchorStart = true
      else if (i + 1 + used === text.length) anchorEnd = true
      else return { error: 'paragraph-mark-position' }
    } else out += t
    i += used
  }
  return { source: out, anchorStart, anchorEnd }
}

export function compileFind(query: string, opts: FindOptions): CompileResult {
  const mode: FindMode = opts.mode ?? 'literal'
  if (!query) {
    if (hasFormatFilter(opts.format)) {
      return {
        ok: true,
        query: {
          mode,
          re: null,
          needle: '',
          anchorStart: false,
          anchorEnd: false,
          formatOnly: true,
        },
      }
    }
    return { ok: false, error: 'empty' }
  }
  // Word's wildcard search is always case-sensitive regardless of the matchCase toggle.
  // `d` exposes group indices so captures can be read from the unfolded text.
  const caseSensitive = opts.matchCase || mode === 'wildcard'
  const flags = `dgu${caseSensitive ? '' : 'i'}`
  const fold = opts.matchWidth ? (ch: string) => ch : foldWidth
  const finish = (t: Translated): CompileResult => {
    const source = `${t.anchorStart ? '^' : ''}${t.source}${t.anchorEnd ? '$' : ''}`
    try {
      return {
        ok: true,
        query: {
          mode,
          re: new RegExp(source, flags),
          needle: query,
          anchorStart: t.anchorStart,
          anchorEnd: t.anchorEnd,
        },
      }
    } catch {
      return { ok: false, error: 'invalid-pattern' }
    }
  }
  if (mode === 'regex') {
    return finish({ source: foldPatternWidth(query, fold), anchorStart: false, anchorEnd: false })
  }
  if (mode === 'wildcard') {
    const t = wildcardToRegExp(query, fold)
    return 'error' in t ? { ok: false, error: t.error } : finish(t)
  }
  if (!query.includes('^')) {
    return {
      ok: true,
      query: { mode, re: null, needle: query, anchorStart: false, anchorEnd: false },
    }
  }
  const t = literalToRegExp(query, fold)
  return 'error' in t ? { ok: false, error: t.error } : finish(t)
}

/**
 * Width-fold a regex source without changing its meaning: a full-width char
 * whose half-width twin is a regex metacharacter stays as typed.
 */
export function foldPatternWidth(source: string, fold: (ch: string) => string): string {
  let out = ''
  for (const ch of source) {
    const f = fold(ch)
    out += f !== ch && /[.*+?^${}()|[\]\\/]/.test(f) ? ch : f
  }
  return out
}

interface FlatBlock {
  text: string
  /** document position of each character of `text` */
  posAt: number[]
  /** ProseMirror marks active at each character of `text` */
  marksAt: (readonly PmMark[])[]
  /** owning textblock node (for paragraphStyle matching) */
  node: PmNode
}

/** flatten a textblock's inline content so matches spanning marks are found */
function flattenBlock(node: PmNode, pos: number): FlatBlock {
  let text = ''
  const posAt: number[] = []
  const marksAt: (readonly PmMark[])[] = []
  node.forEach((child, offset) => {
    if (child.isText && child.text) {
      for (let k = 0; k < child.text.length; k++) {
        posAt.push(pos + 1 + offset + k)
        marksAt.push(child.marks)
      }
      text += child.text
    } else {
      posAt.push(pos + 1 + offset)
      marksAt.push([])
      text += child.type.name === 'hardBreak' ? BREAK_CHAR : LEAF_CHAR
    }
  })
  return { text, posAt, marksAt, node }
}

function foldHaystack(text: string, opts: FindOptions, forRegex: boolean): string {
  let h = text
  if (!opts.matchWidth) h = foldWidth(h)
  // regexes carry the `i` flag; the literal path folds both sides itself
  if (!forRegex && !opts.matchCase) h = foldCase(h)
  return h
}

function spanMatchesFormat(
  marksAt: readonly (readonly PmMark[])[],
  start: number,
  len: number,
  filter: FormatFilter | null | undefined,
): boolean {
  if (!filter || !hasRunFormatFilter(filter)) return true
  for (let i = start; i < start + len; i++) {
    if (!matchesRunFormat(marksAt[i] ?? [], filter)) return false
  }
  return true
}

function scanBlock(flat: FlatBlock, q: CompiledQuery, opts: FindOptions, out: FindMatch[]): void {
  const { text, posAt, marksAt, node } = flat
  const format = opts.format ?? null
  if (format?.paragraphStyle && !matchesParagraphStyle(node, format.paragraphStyle)) return

  if (q.formatOnly) {
    if (!hasFormatFilter(format)) return
    let runStart = -1
    for (let i = 0; i <= text.length; i++) {
      const validChar =
        i < text.length &&
        text[i] !== LEAF_CHAR &&
        text[i] !== BREAK_CHAR &&
        matchesRunFormat(marksAt[i] ?? [], format)
      if (validChar && runStart === -1) {
        runStart = i
      } else if (!validChar && runStart !== -1) {
        const len = i - runStart
        if (len > 0) {
          out.push({
            from: posAt[runStart],
            to: posAt[i - 1] + 1,
            text: text.slice(runStart, i),
            groups: null,
            blockText: text,
            offset: runStart,
          })
        }
        runStart = -1
      }
    }
    return
  }

  /** records the hit; false when it is rejected so the caller can retry from the next char */
  const push = (start: number, len: number, groups: string[] | null): boolean => {
    if (len <= 0) return false
    // a regex `.` or `[^x]` can swallow an image / field stand-in; those are not characters
    if (text.slice(start, start + len).includes(LEAF_CHAR)) return false
    if (opts.wholeWord && (isWordChar(text[start - 1]) || isWordChar(text[start + len])))
      return false
    if (!spanMatchesFormat(marksAt, start, len, format)) return false
    out.push({
      from: posAt[start],
      to: posAt[start + len - 1] + 1,
      text: text.slice(start, start + len),
      groups,
      blockText: text,
      offset: start,
    })
    return true
  }
  if (!q.re) {
    const haystack = foldHaystack(text, opts, false)
    const needle = foldHaystack(q.needle, opts, false)
    let i = 0
    while ((i = haystack.indexOf(needle, i)) !== -1) {
      i += push(i, needle.length, null) ? needle.length : 1
    }
    return
  }
  const haystack = foldHaystack(text, opts, true)
  q.re.lastIndex = 0
  let m: RegExpExecArray | null
  while ((m = q.re.exec(haystack)) !== null) {
    if (m[0].length === 0) {
      q.re.lastIndex++
      continue
    }
    // folding is one-to-one per char, so folded indices address the original text
    const spans = m.indices ?? []
    const groups =
      m.length > 1 ? spans.slice(1).map((sp) => (sp ? text.slice(sp[0], sp[1]) : '')) : null
    // a rejected span may hide a shorter valid hit inside it: rescan from its second char
    if (!push(m.index, m[0].length, groups)) q.re.lastIndex = m.index + 1
  }
}

/** protected regions are read-only: Word skips them, so do we */
const isSearchable = (node: PmNode) => node.type.name !== 'docProtected'

/** collect matches in every textblock of `doc` (synchronous) */
export function findInDoc(doc: PmNode, q: CompiledQuery, opts: FindOptions): FindMatch[] {
  const out: FindMatch[] = []
  doc.descendants((node, pos) => {
    if (!isSearchable(node)) return false
    if (!node.isTextblock) return true
    scanBlock(flattenBlock(node, pos), q, opts, out)
    return false
  })
  return out
}

/** documents above this node size scan in time-sliced chunks so typing stays responsive (tests lower it) */
export const SCAN_THRESHOLD = { nodeSize: 400_000 }
const SLICE_BUDGET_MS = 12

/**
 * Time-sliced scan over the top-level blocks; resolves with all matches, or
 * null when `signal` is aborted (a newer query superseded this one).
 */
export function findInDocAsync(
  doc: PmNode,
  q: CompiledQuery,
  opts: FindOptions,
  signal: { aborted: boolean },
): Promise<FindMatch[] | null> {
  return new Promise((resolve) => {
    const out: FindMatch[] = []
    let index = 0
    let offset = 0
    const step = () => {
      if (signal.aborted) return resolve(null)
      const t0 = performance.now()
      while (index < doc.childCount) {
        const child = doc.child(index)
        if (isSearchable(child)) {
          if (child.isTextblock) scanBlock(flattenBlock(child, offset), q, opts, out)
          else
            child.descendants((node, pos) => {
              if (!isSearchable(node)) return false
              if (!node.isTextblock) return true
              scanBlock(flattenBlock(node, offset + 1 + pos), q, opts, out)
              return false
            })
        }
        offset += child.nodeSize
        index++
        if (performance.now() - t0 > SLICE_BUDGET_MS) return void setTimeout(step, 0)
      }
      resolve(out)
    }
    step()
  })
}

/**
 * Match Word's case-preservation rule for case-insensitive Replace / Replace All:
 * when the replacement text is all lowercase (and contains letters), mirror the
 * matched text's casing if the match is ALL CAPS or Title Case.
 */
function matchReplacementCase(matched: string, replacement: string): string {
  if (!matched || !replacement) return replacement
  const repLetters = replacement.replace(/\P{L}/gu, '')
  if (!repLetters || repLetters !== repLetters.toLowerCase()) return replacement
  const hitLetters = matched.replace(/\P{L}/gu, '')
  if (!hitLetters) return replacement
  // ALL CAPS (2+ letters all uppercase, or single uppercase letter when replacement is 1 letter)
  if (hitLetters === hitLetters.toUpperCase() && hitLetters !== hitLetters.toLowerCase()) {
    if (hitLetters.length > 1 || repLetters.length === 1) return replacement.toUpperCase()
    return replacement.replace(/\p{L}/u, (ch) => ch.toUpperCase())
  }
  // Title Case: first letter uppercase, rest lowercase
  const firstHitLetter = /\p{L}/u.exec(matched)?.[0]
  if (
    firstHitLetter &&
    firstHitLetter === firstHitLetter.toUpperCase() &&
    firstHitLetter !== firstHitLetter.toLowerCase() &&
    hitLetters.slice(firstHitLetter.length) === hitLetters.slice(firstHitLetter.length).toLowerCase()
  ) {
    return replacement.replace(/\p{L}/u, (ch) => ch.toUpperCase())
  }
  return replacement
}

/**
 * Replacement text for one match. Segments are separated where the template
 * asks for a paragraph mark (`^p`): the caller splits the block there.
 * Regex mode: `$1`…`$9`, `$&`, `$$`, `\1`…`\9`. Wildcard / literal: `\1`…`\9`,
 * `^&` (the found text), `^t`, `^p`, `\\`.
 */
export function expandReplacement(
  template: string,
  m: FindMatch,
  mode: FindMode,
  opts?: { matchCase?: boolean },
): string[] {
  const segs: string[] = ['']
  const add = (s: string) => {
    segs[segs.length - 1] += s
  }
  const group = (n: number) => (n === 0 ? m.text : (m.groups?.[n - 1] ?? ''))
  for (let i = 0; i < template.length; i++) {
    const ch = template[i]
    const next = template[i + 1]
    if (ch === '\\' && next !== undefined) {
      if (/[1-9]/.test(next)) add(group(Number(next)))
      else add(next)
      i++
      continue
    }
    if (mode === 'regex' && ch === '$' && next !== undefined) {
      if (/[1-9]/.test(next)) add(group(Number(next)))
      else if (next === '&') add(m.text)
      else if (next === '$') add('$')
      else {
        add(ch)
        continue
      }
      i++
      continue
    }
    if (ch === '^' && next !== undefined) {
      if (next === '&') add(m.text)
      else if (next === 'p') segs.push('')
      else if (next === 't') add('\t')
      else if (next === 'l') add('\n')
      else if (next === 's') add(' ')
      else if (next === '~') add('‑')
      else if (next === '^') add('^')
      else {
        add(ch)
        continue
      }
      i++
      continue
    }
    add(ch)
  }
  if (mode === 'literal' && opts?.matchCase === false && segs.length === 1) {
    segs[0] = matchReplacementCase(m.text, segs[0]!)
  }
  return segs
}

/** `radius` characters of block text on either side of a match, with ellipses */
export function matchContext(
  m: Pick<FindMatch, 'blockText' | 'offset' | 'text'>,
  radius = 30,
): { before: string; hit: string; after: string } {
  const start = Math.max(0, m.offset - radius)
  const end = Math.min(m.blockText.length, m.offset + m.text.length + radius)
  const clean = (s: string) => s.replaceAll(LEAF_CHAR, ' ').replaceAll(BREAK_CHAR, ' ')
  return {
    before: (start > 0 ? '…' : '') + clean(m.blockText.slice(start, m.offset)),
    hit: clean(m.text),
    after:
      clean(m.blockText.slice(m.offset + m.text.length, end)) +
      (end < m.blockText.length ? '…' : ''),
  }
}

// ---- Cross-story search (headers, footers, footnotes, endnotes, textboxes) ----

export type StoryKind = 'header' | 'footer' | 'footnote' | 'endnote' | 'textbox'

export interface ExtraStoryRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  color?: string
  highlight?: string
  font?: string
  fontAscii?: string
}

export interface ExtraStoryParagraph {
  text: string
  styleId?: string | null
  runs?: readonly ExtraStoryRun[]
}

export interface ExtraStoryItem {
  story: StoryKind
  /** Stable identifier (e.g. 'default', note id, textbox pos) */
  storyId: string
  /** Human-readable display badge (e.g. 'Header', 'Footnote 1', 'Text Box 1') */
  label: string
  /** Optional ProseMirror document position (for textbox blocks) */
  docPos?: number
  paragraphs: readonly ExtraStoryParagraph[]
}

export interface CrossStoryMatch {
  story: StoryKind
  storyId: string
  label: string
  docPos?: number
  paragraphIndex: number
  offset: number
  length: number
  text: string
  groups: string[] | null
  blockText: string
}

function storyRunMatchesFormat(
  run: ExtraStoryRun | null | undefined,
  filter: FormatFilter | null | undefined,
): boolean {
  if (!filter || !hasRunFormatFilter(filter)) return true
  const bold = !!run?.bold
  const italic = !!run?.italic
  const underline = !!run?.underline
  if (filter.bold !== null && filter.bold !== undefined && bold !== filter.bold) return false
  if (filter.italic !== null && filter.italic !== undefined && italic !== filter.italic)
    return false
  if (filter.underline !== null && filter.underline !== undefined && underline !== filter.underline)
    return false
  if (filter.fontFamily && filter.fontFamily.trim()) {
    const want = filter.fontFamily.trim().toLowerCase()
    const f1 = (run?.font ?? '').trim().toLowerCase()
    const f2 = (run?.fontAscii ?? '').trim().toLowerCase()
    if (f1 !== want && f2 !== want) return false
  }
  if (filter.color && filter.color.trim()) {
    const want = normalizeColorToken(filter.color)
    const actual = normalizeColorToken(run?.color)
    if (!actual || actual !== want) return false
  }
  if (filter.highlight && filter.highlight.trim()) {
    const want = normalizeColorToken(filter.highlight)
    const actual = normalizeColorToken(run?.highlight)
    if (!actual || actual !== want) return false
  }
  return true
}

function storyParagraphStyleMatches(
  styleId: string | null | undefined,
  filter: FormatFilter | null | undefined,
): boolean {
  if (!filter?.paragraphStyle || !filter.paragraphStyle.trim()) return true
  const want = filter.paragraphStyle.trim().toLowerCase()
  const actual = (styleId ?? '').trim().toLowerCase()
  if (actual && actual === want) return true
  if (want === 'normal' && (!actual || actual === 'normal')) return true
  return false
}

/**
 * Scan non-body stories (headers, footers, footnotes, endnotes, textboxes) with
 * the same compiled query and options (case, whole-word, wildcards, regex, format).
 */
export function searchExtraStories(
  stories: readonly ExtraStoryItem[],
  q: CompiledQuery,
  opts: FindOptions,
): CrossStoryMatch[] {
  const out: CrossStoryMatch[] = []
  const format = opts.format ?? null

  for (const item of stories) {
    item.paragraphs.forEach((para, paragraphIndex) => {
      if (!storyParagraphStyleMatches(para.styleId, format)) return

      const runs = para.runs && para.runs.length > 0 ? para.runs : null
      const text = runs ? runs.map((r) => r.text).join('') : para.text
      if (!text) return

      const runAt: (ExtraStoryRun | null)[] = []
      if (runs) {
        for (const r of runs) {
          for (let k = 0; k < r.text.length; k++) runAt.push(r)
        }
      } else {
        for (let k = 0; k < text.length; k++) runAt.push(null)
      }

      const spanOk = (start: number, len: number): boolean => {
        if (!hasRunFormatFilter(format)) return true
        for (let i = start; i < start + len; i++) {
          if (!storyRunMatchesFormat(runAt[i], format)) return false
        }
        return true
      }

      if (q.formatOnly) {
        if (!hasFormatFilter(format)) return
        let runStart = -1
        for (let i = 0; i <= text.length; i++) {
          const ok =
            i < text.length &&
            text[i] !== LEAF_CHAR &&
            text[i] !== BREAK_CHAR &&
            storyRunMatchesFormat(runAt[i], format)
          if (ok && runStart === -1) runStart = i
          else if (!ok && runStart !== -1) {
            out.push({
              story: item.story,
              storyId: item.storyId,
              label: item.label,
              docPos: item.docPos,
              paragraphIndex,
              offset: runStart,
              length: i - runStart,
              text: text.slice(runStart, i),
              groups: null,
              blockText: text,
            })
            runStart = -1
          }
        }
        return
      }

      const push = (start: number, len: number, groups: string[] | null): boolean => {
        if (len <= 0) return false
        if (text.slice(start, start + len).includes(LEAF_CHAR)) return false
        if (opts.wholeWord && (isWordChar(text[start - 1]) || isWordChar(text[start + len])))
          return false
        if (!spanOk(start, len)) return false
        out.push({
          story: item.story,
          storyId: item.storyId,
          label: item.label,
          docPos: item.docPos,
          paragraphIndex,
          offset: start,
          length: len,
          text: text.slice(start, start + len),
          groups,
          blockText: text,
        })
        return true
      }

      if (!q.re) {
        const haystack = foldHaystack(text, opts, false)
        const needle = foldHaystack(q.needle, opts, false)
        let i = 0
        while ((i = haystack.indexOf(needle, i)) !== -1) {
          i += push(i, needle.length, null) ? needle.length : 1
        }
        return
      }

      const haystack = foldHaystack(text, opts, true)
      q.re.lastIndex = 0
      let m: RegExpExecArray | null
      while ((m = q.re.exec(haystack)) !== null) {
        if (m[0].length === 0) {
          q.re.lastIndex++
          continue
        }
        const spans = m.indices ?? []
        const groups =
          m.length > 1 ? spans.slice(1).map((sp) => (sp ? text.slice(sp[0], sp[1]) : '')) : null
        if (!push(m.index, m[0].length, groups)) q.re.lastIndex = m.index + 1
      }
    })
  }

  return out
}

/**
 * Extract textbox stories embedded inside `docProtected` nodes of a ProseMirror doc
 * so cross-story search automatically scans shapes and text boxes alongside body text.
 */
export function extractTextboxStories(doc: PmNode): ExtraStoryItem[] {
  const out: ExtraStoryItem[] = []
  let idx = 0
  doc.descendants((node, pos) => {
    if (node.type.name !== 'docProtected') return true
    const boxes = node.attrs?.textboxes as Array<{
      paras?: Array<{
        text?: string
        styleId?: string | null
        runs?: ExtraStoryRun[]
      }>
    }> | null
    if (!Array.isArray(boxes) || boxes.length === 0) return false
    for (const box of boxes) {
      if (!Array.isArray(box.paras) || box.paras.length === 0) continue
      idx++
      out.push({
        story: 'textbox',
        storyId: `tb-${pos}-${idx}`,
        label: `Text Box ${idx}`,
        docPos: pos,
        paragraphs: box.paras.map((p) => ({
          text:
            p.runs && p.runs.length > 0 ? p.runs.map((r) => r.text).join('') : String(p.text ?? ''),
          styleId: p.styleId ?? null,
          runs: p.runs,
        })),
      })
    }
    return false
  })
  return out
}
