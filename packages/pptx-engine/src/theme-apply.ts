/**
 * Theme application (Design tab theme gallery) — rewrites <a:clrScheme> and
 * <a:fontScheme> of every ppt/theme/theme*.xml in the package, in place.
 *
 * Semantics match PowerPoint: content referencing schemeClr / +mj-lt / +mn-lt
 * follows the new theme; content with explicit srgbClr / explicit fonts stays
 * as-is. After rewriting, the caller (main process) must save→reopen to reparse
 * the inheritance chain so elements' resolved colors/fonts refresh.
 *
 * Exception: theme parts are the sole exemption from the "never write back
 * layout/master/theme" rule — the whole point of the theme gallery is to replace
 * the theme; layout/master themselves are still untouched.
 */
import type { OpenedPptx } from './index'
import { escapeXmlAttr } from './xml-utils'

export const THEME_COLOR_SLOTS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const

export type ThemeColorSlot = (typeof THEME_COLOR_SLOTS)[number]

/** One theme definition: 12 scheme colors + optional heading/body fonts. */
export interface ThemeSpec {
  name: string
  /** dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink → #RRGGBB (upper or lower case) */
  colors: Record<string, string>
  /** Heading (title) Latin font; original theme kept if unset */
  majorFont?: string
  /** Body Latin font; original theme kept if unset */
  minorFont?: string
  /** Heading East Asian font; original theme kept if unset */
  majorEaFont?: string
  /** Body East Asian font; original theme kept if unset */
  minorEaFont?: string
  /** Heading Complex Script font; original theme kept if unset */
  majorCsFont?: string
  /** Body Complex Script font; original theme kept if unset */
  minorCsFont?: string
}

export interface ThemeFontSpec {
  majorLatin: string
  minorLatin: string
  majorEa?: string
  minorEa?: string
  majorCs?: string
  minorCs?: string
}

const SCHEME_KEYS = THEME_COLOR_SLOTS

const hex6 = (c: string) => c.replace(/^#/, '').slice(0, 6).toUpperCase()

function patchFontSlot(
  xml: string,
  group: 'majorFont' | 'minorFont',
  slot: 'latin' | 'ea' | 'cs',
  face: string,
): string {
  const escaped = escapeXmlAttr(face)
  const groupRe = new RegExp(`(<a:${group}\\b[^>]*>)([\\s\\S]*?)(</a:${group}>)`)
  return xml.replace(groupRe, (_m, open: string, body: string, close: string) => {
    const slotRe = new RegExp(`(<a:${slot}\\b[^>]*\\btypeface=")[^"]*(")`)
    if (slotRe.test(body)) {
      return `${open}${body.replace(slotRe, `$1${escaped}$2`)}${close}`
    }
    const bareSlotRe = new RegExp(`<a:${slot}\\b([^>]*)/>`)
    if (bareSlotRe.test(body)) {
      return `${open}${body.replace(bareSlotRe, `<a:${slot}$1 typeface="${escaped}"/>`)}${close}`
    }
    const tag = `<a:${slot} typeface="${escaped}"/>`
    if (slot === 'ea') {
      const afterLatin = /<a:latin\b[^>]*\/>/.exec(body)
      if (afterLatin) {
        const at = afterLatin.index + afterLatin[0].length
        return `${open}${body.slice(0, at)}${tag}${body.slice(at)}${close}`
      }
    }
    if (slot === 'cs') {
      const afterEa = /<a:ea\b[^>]*\/>/.exec(body) ?? /<a:latin\b[^>]*\/>/.exec(body)
      if (afterEa) {
        const at = afterEa.index + afterEa[0].length
        return `${open}${body.slice(0, at)}${tag}${body.slice(at)}${close}`
      }
    }
    return `${open}${tag}${body}${close}`
  })
}

/** Rewrite a theme XML's clrScheme/fontScheme; returned as-is if the scheme structure is missing. */
export function patchThemeXml(xml: string, spec: ThemeSpec): string {
  let out = xml
  // Colors: replace the whole <a:dk1>…</a:dk1> section per key (sysClr/srgbClr both become srgbClr)
  for (const key of SCHEME_KEYS) {
    const color = spec.colors[key]
    if (!color) continue
    out = out.replace(
      new RegExp(`<a:${key}>[\\s\\S]*?</a:${key}>`),
      `<a:${key}><a:srgbClr val="${hex6(color)}"/></a:${key}>`,
    )
  }
  out = out.replace(/(<a:clrScheme\b[^>]*\bname=")[^"]*(")/, `$1${escapeXmlAttr(spec.name)}$2`)
  if (spec.majorFont !== undefined) out = patchFontSlot(out, 'majorFont', 'latin', spec.majorFont)
  if (spec.minorFont !== undefined) out = patchFontSlot(out, 'minorFont', 'latin', spec.minorFont)
  if (spec.majorEaFont !== undefined) out = patchFontSlot(out, 'majorFont', 'ea', spec.majorEaFont)
  if (spec.minorEaFont !== undefined) out = patchFontSlot(out, 'minorFont', 'ea', spec.minorEaFont)
  if (spec.majorCsFont !== undefined) out = patchFontSlot(out, 'majorFont', 'cs', spec.majorCsFont)
  if (spec.minorCsFont !== undefined) out = patchFontSlot(out, 'minorFont', 'cs', spec.minorCsFont)
  return out
}

/** Rewrite a theme XML's <a:fontScheme> name and Latin / East Asian / Complex Script font slots. */
export function patchThemeFontsXml(xml: string, schemeName: string, fonts: ThemeFontSpec): string {
  let out = xml.replace(
    /(<a:fontScheme\b[^>]*\bname=")[^"]*(")/,
    `$1${escapeXmlAttr(schemeName)}$2`,
  )
  out = patchFontSlot(out, 'majorFont', 'latin', fonts.majorLatin)
  out = patchFontSlot(out, 'minorFont', 'latin', fonts.minorLatin)
  if (fonts.majorEa !== undefined) out = patchFontSlot(out, 'majorFont', 'ea', fonts.majorEa)
  if (fonts.minorEa !== undefined) out = patchFontSlot(out, 'minorFont', 'ea', fonts.minorEa)
  if (fonts.majorCs !== undefined) out = patchFontSlot(out, 'majorFont', 'cs', fonts.majorCs)
  if (fonts.minorCs !== undefined) out = patchFontSlot(out, 'minorFont', 'cs', fonts.minorCs)
  return out
}

const THEME_PART_RE = /^ppt\/theme\/theme\d+\.xml$/

/** Apply the theme to all theme parts in the package; returns the number rewritten. */
export function applyThemeToArchive(opened: OpenedPptx, spec: ThemeSpec): number {
  const { archive } = opened
  let patched = 0
  for (const path of [...archive.entries.keys()]) {
    if (!THEME_PART_RE.test(path)) continue
    const xml = archive.readText(path)
    if (!xml) continue
    const next = patchThemeXml(xml, spec)
    if (next !== xml) {
      archive.entries.set(path, Buffer.from(next, 'utf8'))
      patched++
    }
  }
  return patched
}

/**
 * Apply custom 12-slot theme colors (`dk1`, `lt1`, `dk2`, `lt2`, `accent1..6`, `hlink`, `folHlink`)
 * to every theme part in the package without modifying fontScheme.
 */
export function applyCustomThemeColors(
  opened: OpenedPptx,
  schemeName: string,
  colors: Record<ThemeColorSlot, string>,
): number {
  return applyThemeToArchive(opened, { name: schemeName, colors })
}

/**
 * Update Latin, East Asian (`<a:ea>`), and Complex Script (`<a:cs>`) theme font slots
 * across all theme parts in the package without modifying clrScheme.
 */
export function applyThemeFonts(
  opened: OpenedPptx,
  schemeName: string,
  fonts: ThemeFontSpec,
): number {
  const { archive } = opened
  let patched = 0
  for (const path of [...archive.entries.keys()]) {
    if (!THEME_PART_RE.test(path)) continue
    const xml = archive.readText(path)
    if (!xml) continue
    const next = patchThemeFontsXml(xml, schemeName, fonts)
    if (next !== xml) {
      archive.entries.set(path, Buffer.from(next, 'utf8'))
      patched++
    }
  }
  return patched
}

function unescapeAttr(v: string): string {
  return v
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
}

/** Read the font scheme of the deck's first theme part (Latin, East Asian, Complex Script). */
export function readThemeFonts(opened: OpenedPptx): ({ name: string } & ThemeFontSpec) | null {
  const { archive } = opened
  const path = [...archive.entries.keys()]
    .filter((p) => THEME_PART_RE.test(p))
    .sort((a, b) => Number(/(\d+)\.xml$/.exec(a)![1]) - Number(/(\d+)\.xml$/.exec(b)![1]))[0]
  const xml = path ? archive.readText(path) : null
  const scheme = xml ? /<a:fontScheme\b[^>]*>[\s\S]*?<\/a:fontScheme>/.exec(xml)?.[0] : undefined
  if (!scheme) return null
  const readSlot = (group: 'majorFont' | 'minorFont', slot: 'latin' | 'ea' | 'cs'): string => {
    const grp = new RegExp(`<a:${group}\\b[^>]*>([\\s\\S]*?)</a:${group}>`).exec(scheme)?.[1] ?? ''
    const face = new RegExp(`<a:${slot}\\b[^>]*\\btypeface="([^"]*)"`).exec(grp)?.[1] ?? ''
    return unescapeAttr(face)
  }
  const name = unescapeAttr(/<a:fontScheme\b[^>]*\bname="([^"]*)"/.exec(scheme)?.[1] ?? '')
  return {
    name,
    majorLatin: readSlot('majorFont', 'latin'),
    minorLatin: readSlot('minorFont', 'latin'),
    majorEa: readSlot('majorFont', 'ea'),
    minorEa: readSlot('minorFont', 'ea'),
    majorCs: readSlot('majorFont', 'cs'),
    minorCs: readSlot('minorFont', 'cs'),
  }
}

/** The colour scheme of the deck's first theme part: its name and the twelve slots as RRGGBB */
export function readThemeScheme(
  opened: OpenedPptx,
): { name: string; colors: Record<string, string> } | null {
  const { archive } = opened
  const path = [...archive.entries.keys()]
    .filter((p) => THEME_PART_RE.test(p))
    .sort((a, b) => Number(/(\d+)\.xml$/.exec(a)![1]) - Number(/(\d+)\.xml$/.exec(b)![1]))[0]
  const xml = path ? archive.readText(path) : null
  const scheme = xml ? /<a:clrScheme\b[^>]*>[\s\S]*?<\/a:clrScheme>/.exec(xml)?.[0] : undefined
  if (!scheme) return null
  const colors: Record<string, string> = {}
  for (const key of SCHEME_KEYS) {
    const slot = new RegExp(`<a:${key}>([\\s\\S]*?)</a:${key}>`).exec(scheme)?.[1]
    const hex =
      (slot && /<a:srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/.exec(slot)?.[1]) ||
      (slot && /<a:sysClr\b[^>]*\blastClr="([0-9A-Fa-f]{6})"/.exec(slot)?.[1])
    if (!hex) return null
    colors[key] = hex.toUpperCase()
  }
  const name = /<a:clrScheme\b[^>]*\bname="([^"]*)"/.exec(scheme)?.[1] ?? ''
  return {
    name: name
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&amp;/g, '&'),
    colors,
  }
}
