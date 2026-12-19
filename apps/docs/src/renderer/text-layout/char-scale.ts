/**
 * True horizontal character scaling (OOXML w:rPr/w:w, e.g. 50% condensed or 150% expanded).
 *
 * Word scales glyphs horizontally while keeping the vertical line box untouched.
 * CSS `letter-spacing` only changes inter-glyph gaps, distorting narrow or wide
 * runs visually. Using `display:inline-block; transform:scaleX(s)` scales the
 * actual glyph outlines, while a matching `margin-right` advance delta hands back
 * (condensed) or reserves (expanded) the exact width difference so surrounding
 * inline layout and line breaks match the scaled width.
 *
 * Because an `inline-block` cannot break across lines, multi-word runs are split
 * into per-word (and bounded CJK-chunk) segments; explicit multi-line spans or
 * unbreakable overlong tokens safely fall back to `letter-spacing`.
 */
import { textHasCjk } from '../line-metrics'

export type CharScaleMode = 'scaleX' | 'letterSpacing'

export interface CharScaleSpec {
  /** Authored w:w percentage (e.g. 50, 150) */
  scalePct: number
  /** Horizontal scale factor (scalePct / 100) */
  scale: number
  /** 'scaleX' for true horizontal glyph scaling, 'letterSpacing' for safe multi-line fallback */
  mode: CharScaleMode
  /** Total inline advance width delta in em (negative for condensed, positive for expanded) */
  advanceDeltaEm: number
  /** Per-character advance delta in em (used by letter-spacing fallback) */
  perCharEm: number
  /** CSS declarations to apply to the span */
  cssDecls: string[]
}

export interface CharScaleOptions {
  /** Measured or font-specific average character advance in em (overrides wide/narrow heuristic) */
  avgCharEm?: number
  /** Force safe multi-line fallback (never emit display:inline-block) */
  multiLine?: boolean
  /** Maximum code points in a single scaleX inline-block token (default 40) */
  maxTokenChars?: number
  /** Maximum East Asian code points in a single unbreakable scaleX chunk (default 8) */
  maxCjkChars?: number
}

export interface CharScaleSegment {
  from: number
  to: number
  spec: CharScaleSpec
}

const DEFAULT_MAX_TOKEN_CHARS = 40
const DEFAULT_MAX_CJK_CHARS = 8

const round3 = (v: number): number => Math.round(v * 1000) / 1000

/** Wide (double-byte / East Asian / fullwidth) code points advance ~1em; narrow glyphs ~0.52em */
function isWideCodePoint(cp: number): boolean {
  return (
    (cp >= 0x1100 && cp <= 0x115f) ||
    (cp >= 0x2e80 && cp <= 0xa4cf) ||
    (cp >= 0xac00 && cp <= 0xd7a3) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0xfe10 && cp <= 0xfe6f) ||
    (cp >= 0xff00 && cp <= 0xff60) ||
    (cp >= 0xffe0 && cp <= 0xffe6)
  )
}

/** Estimate the unscaled horizontal advance of `text` in em units. */
export function estimateNaturalWidthEm(text: string, avgCharEm?: number): number {
  let count = 0
  let sum = 0
  for (const ch of text) {
    count++
    if (avgCharEm === undefined) {
      sum += isWideCodePoint(ch.codePointAt(0)!) ? 1.0 : 0.52
    }
  }
  if (count === 0) return 0
  return avgCharEm !== undefined ? count * avgCharEm : sum
}

/**
 * Compute the inline advance width delta (em) for scaling `text` to `scalePct`%.
 * Condensed (< 100%) returns a negative delta; expanded (> 100%) returns positive.
 */
export function scaledAdvanceDeltaEm(text: string, scalePct: number, avgCharEm?: number): number {
  if (!text || !(scalePct > 0) || scalePct === 100) return 0
  const natural = estimateNaturalWidthEm(text, avgCharEm)
  return round3((scalePct / 100 - 1) * natural)
}

/** Whether `text` can safely render as a single `display:inline-block; transform:scaleX(...)` box. */
export function canUseScaleXBox(text: string, opts: CharScaleOptions = {}): boolean {
  if (!text || opts.multiLine) return false
  if (/[\s\r\n\t]/.test(text)) return false
  const chars = [...text]
  const maxToken = opts.maxTokenChars ?? DEFAULT_MAX_TOKEN_CHARS
  if (chars.length > maxToken) return false
  const maxCjk = opts.maxCjkChars ?? DEFAULT_MAX_CJK_CHARS
  if (chars.length > maxCjk && textHasCjk(text)) return false
  return true
}

/**
 * Compute CSS declarations and advance metrics for a horizontal character scale (`w:w`).
 * Returns null when `scalePct` is invalid or 100 (no scaling).
 */
export function charScaleSpec(
  text: string,
  scalePct: number,
  opts: CharScaleOptions = {},
): CharScaleSpec | null {
  if (!text || !Number.isFinite(scalePct) || scalePct <= 0 || scalePct === 100) return null
  const scale = round3(scalePct / 100)
  const chars = [...text].length
  const naturalEm = estimateNaturalWidthEm(text, opts.avgCharEm)
  const advanceDeltaEm = round3((scale - 1) * naturalEm)
  const perCharEm = chars > 0 ? round3(advanceDeltaEm / chars) : 0

  if (canUseScaleXBox(text, opts)) {
    return {
      scalePct,
      scale,
      mode: 'scaleX',
      advanceDeltaEm,
      perCharEm,
      cssDecls: [
        'display:inline-block',
        `transform:scaleX(${scale})`,
        'transform-origin:0 50%',
        `margin-right:${advanceDeltaEm}em`,
        'text-indent:0',
      ],
    }
  }

  return {
    scalePct,
    scale,
    mode: 'letterSpacing',
    advanceDeltaEm,
    perCharEm,
    cssDecls: [`letter-spacing:${perCharEm}em`],
  }
}

/**
 * Split a run carrying `w:w` into inline-layout segments:
 * - Multi-word runs split at whitespace boundaries so each word uses true
 *   `display:inline-block; transform:scaleX(...)` without breaking line wrapping.
 * - Long CJK runs chunk into `maxCjkChars` segments so lines still wrap naturally.
 * - Explicit multi-line spans (`opts.multiLine` or containing line breaks) or
 *   oversized unbroken tokens fall back safely to `letter-spacing`.
 */
export function charScaleTokenSegments(
  text: string,
  scalePct: number,
  opts: CharScaleOptions = {},
): CharScaleSegment[] {
  if (!text || !Number.isFinite(scalePct) || scalePct <= 0 || scalePct === 100) return []
  if (opts.multiLine || /[\r\n]/.test(text)) {
    const spec = charScaleSpec(text, scalePct, { ...opts, multiLine: true })
    return spec ? [{ from: 0, to: text.length, spec }] : []
  }

  const out: CharScaleSegment[] = []
  const maxCjk = opts.maxCjkChars ?? DEFAULT_MAX_CJK_CHARS
  const tokenRe = /[^\s]+/g

  for (const match of text.matchAll(tokenRe)) {
    const token = match[0]
    const start = match.index
    if (canUseScaleXBox(token, opts)) {
      const spec = charScaleSpec(token, scalePct, opts)
      if (spec) out.push({ from: start, to: start + token.length, spec })
      continue
    }

    // Long CJK token: chunk by code points so each chunk scales cleanly and can wrap between chunks
    if (textHasCjk(token)) {
      let idx = 0
      while (idx < token.length) {
        let count = 0
        let end = idx
        while (end < token.length && count < maxCjk) {
          const cp = token.codePointAt(end)!
          end += cp > 0xffff ? 2 : 1
          count++
        }
        const slice = token.slice(idx, end)
        const spec = charScaleSpec(slice, scalePct, opts)
        if (spec) out.push({ from: start + idx, to: start + end, spec })
        idx = end
      }
      continue
    }

    // Overlong non-CJK unbroken token: fall back safely to letter-spacing so it can wrap/overflow cleanly
    const spec = charScaleSpec(token, scalePct, { ...opts, multiLine: true })
    if (spec) out.push({ from: start, to: start + token.length, spec })
  }

  return out
}
