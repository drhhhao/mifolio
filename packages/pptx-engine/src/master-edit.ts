/**
 * Slide master / layout edit view support (6.16).
 *
 * Exception to the fidelity rule: only layout/master parts the user actively edited
 * in master view are written back, reusing the slide byte-surgery path (scanSlide
 * anchors + patchSlideXml); untouched elements pass through with original bytes.
 * This module only enumerates and parses; the caller writes back via patchSlideXml
 * and then writes the archive entry.
 */
import type { PackageArchive } from './zip'
import { relsPathFor, resolveTarget } from './zip'
import { parseClrMap, parseTheme, type Theme } from './theme'
import { parseSlide, parseDecorations, type ParseContext } from './parse'
import { parsePlaceholderMap, parseMasterTextStyles } from './placeholder'
import { addContentTypeOverride, appendRelationship } from './part-registry'
import { escapeXmlAttr } from './xml-utils'
import type { EmuRect, Slide } from './types'
import type { OpenedPptx } from './index'

export interface MasterPartInfo {
  /** Path inside the zip, e.g. ppt/slideMasters/slideMaster1.xml */
  partPath: string
  kind: 'master' | 'layout'
  /** <p:cSld name="…">, falling back to the file name */
  name: string
}

export type LayoutPlaceholderKind = 'body' | 'pic' | 'chart' | 'tbl' | 'title'
export type MasterTextStyleRole = 'titleStyle' | 'bodyStyle' | 'otherStyle'

export interface MasterTextStylePatch {
  fontFamily?: string
  fontSizePt?: number
  bold?: boolean
  italic?: boolean
  color?: string
}

const XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const MASTER_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster'
const LAYOUT_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'
const LAYOUT_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml'
const EMPTY_SPTREE =
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree>'

const partNum = (p: string) => parseInt(/(\d+)\.xml$/.exec(p)?.[1] ?? '0', 10)

function cSldName(xml: string | null | undefined, fallback: string): string {
  const m = xml ? /<p:cSld\s[^>]*name="([^"]*)"/.exec(xml) : null
  const raw = m?.[1]
  if (!raw) return fallback
  return raw
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
}

/** Enumerate parts for the master edit view: each master first, followed by its layouts. */
export function listMasterParts(archive: PackageArchive): MasterPartInfo[] {
  const masters = [...archive.entries.keys()]
    .filter((p) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(p))
    .sort((a, b) => partNum(a) - partNum(b))
  const out: MasterPartInfo[] = []
  for (const m of masters) {
    out.push({ partPath: m, kind: 'master', name: cSldName(archive.readText(m), baseName(m)) })
    const layouts = [...archive.readRels(m).values()]
      .filter((r) => r.type.endsWith('/slideLayout'))
      .map((r) => resolveTarget(m, r.target))
      .sort((a, b) => partNum(a) - partNum(b))
    for (const l of layouts) {
      out.push({ partPath: l, kind: 'layout', name: cSldName(archive.readText(l), baseName(l)) })
    }
  }
  return out
}

function baseName(p: string): string {
  return p.slice(p.lastIndexOf('/') + 1, -4)
}

/** A part's own image rels (same logic as index.ts partMediaRels, duplicated to avoid a circular dependency). */
function partMedia(archive: PackageArchive, partPath: string): Map<string, string> {
  const media = new Map<string, string>()
  for (const rel of archive.readRels(partPath).values()) {
    if (rel.type.endsWith('/image')) media.set(rel.id, resolveTarget(partPath, rel.target))
  }
  return media
}

/** A layout/master part's theme with its colour map in place, and the master it hangs off. */
function partThemeChain(archive: PackageArchive, partPath: string, xml: string) {
  // a notes or handout master stands alone like a slide master: its own theme, no layer above it
  const isMaster = /\/(?:slide|notes|handout)Masters\//.test(partPath)

  let masterPath: string | undefined = isMaster ? partPath : undefined
  if (!isMaster) {
    for (const rel of archive.readRels(partPath).values()) {
      if (rel.type.endsWith('/slideMaster')) {
        masterPath = resolveTarget(partPath, rel.target)
        break
      }
    }
  }

  let theme: Theme | undefined
  if (masterPath) {
    for (const rel of archive.readRels(masterPath).values()) {
      if (rel.type.endsWith('/theme')) {
        const themeXml = archive.readText(resolveTarget(masterPath, rel.target))
        if (themeXml) theme = parseTheme(themeXml)
        break
      }
    }
  }
  const masterXml = !isMaster && masterPath ? archive.readText(masterPath) : undefined
  if (theme) theme.clrMap = isMaster ? parseClrMap(xml) : parseClrMap(masterXml ?? undefined, xml)
  return { isMaster, masterPath, masterXml, theme }
}

export function isMasterPartPath(path: string): boolean {
  return /\/(?:slideLayouts|slideMasters|notesMasters|handoutMasters)\//.test(path)
}

export function partTheme(archive: PackageArchive, partPath: string): Theme | undefined {
  const xml = archive.readText(partPath)
  return xml ? partThemeChain(archive, partPath, xml).theme : undefined
}

/**
 * Parse a layout/master part into an editable Slide (its spTree structure is isomorphic
 * to a slide's, so scanSlide applies directly).
 * - master: text styles come from its own <p:txStyles>; placeholders always have an
 *   explicit xfrm, so no geometry inheritance is needed.
 * - layout: placeholder geometry/text styles/background inherit from its master; the
 *   master decoration layer is rendered underneath.
 */
export function parseMasterPart(archive: PackageArchive, partPath: string): Slide | null {
  const xml = archive.readText(partPath)
  if (!xml) return null
  const { isMaster, masterPath, masterXml, theme } = partThemeChain(archive, partPath, xml)
  const ctx: ParseContext = {}
  if (theme) ctx.theme = theme
  ctx.mediaRels = partMedia(archive, partPath)
  ctx.tableStyles = archive.readText('ppt/tableStyles.xml') ?? undefined

  if (isMaster) {
    ctx.masterTextStyles = parseMasterTextStyles(xml, ctx.theme, ctx.mediaRels)
  } else if (masterXml) {
    if (masterPath) ctx.masterMediaRels = partMedia(archive, masterPath)
    ctx.masterPlaceholders = parsePlaceholderMap(masterXml, ctx.theme, ctx.masterMediaRels)
    ctx.masterTextStyles = parseMasterTextStyles(masterXml, ctx.theme, ctx.masterMediaRels)
    ctx.masterBg = masterXml
  }

  const slide = parseSlide({ path: partPath, slideXml: xml, masterPath, ctx })

  // Layout view renders master concrete shapes underneath (master decorations stay visible when editing a layout)
  if (!isMaster && masterXml && masterPath) {
    if (!/<p:sldLayout\b[^>]*showMasterSp=(?:"(?:0|false)"|'(?:0|false)')/.test(xml)) {
      const dctx: ParseContext = { theme: ctx.theme, mediaRels: partMedia(archive, masterPath) }
      const dec = parseDecorations(masterXml, dctx, {})
      if (dec.length) slide.decorations = dec
    }
  }
  return slide
}

// ── Structural slide master & layout management ────────────────────────

function nextLayoutPath(archive: PackageArchive): string {
  let max = 0
  for (const p of archive.entries.keys()) {
    const m = /^ppt\/slideLayouts\/slideLayout(\d+)\.xml$/.exec(p)
    if (m) max = Math.max(max, parseInt(m[1]!, 10))
  }
  return `ppt/slideLayouts/slideLayout${max + 1}.xml`
}

function nextLayoutId(masterXml: string): number {
  let maxId = 2147483648
  for (const m of masterXml.matchAll(/<p:sldLayoutId\s[^>]*\bid="(\d+)"/g)) {
    maxId = Math.max(maxId, Number(m[1]))
  }
  return maxId + 1
}

function registerLayoutOnMaster(
  archive: PackageArchive,
  masterPartPath: string,
  layoutPath: string,
): boolean {
  const masterXml = archive.readText(masterPartPath)
  if (!masterXml) return false
  const layoutFile = layoutPath.slice('ppt/slideLayouts/'.length)
  const rid = appendRelationship(
    archive,
    masterPartPath,
    LAYOUT_REL_TYPE,
    `../slideLayouts/${layoutFile}`,
  )
  const idTag = `<p:sldLayoutId id="${nextLayoutId(masterXml)}" r:id="${rid}"/>`
  let nextMaster: string
  if (masterXml.includes('</p:sldLayoutIdLst>')) {
    nextMaster = masterXml.replace('</p:sldLayoutIdLst>', () => `${idTag}</p:sldLayoutIdLst>`)
  } else if (/<p:sldLayoutIdLst\s*\/>/.test(masterXml)) {
    nextMaster = masterXml.replace(
      /<p:sldLayoutIdLst\s*\/>/,
      `<p:sldLayoutIdLst>${idTag}</p:sldLayoutIdLst>`,
    )
  } else if (/<p:clrMap\b[^>]*\/>/.test(masterXml)) {
    nextMaster = masterXml.replace(
      /(<p:clrMap\b[^>]*\/>)/,
      `$1<p:sldLayoutIdLst>${idTag}</p:sldLayoutIdLst>`,
    )
  } else {
    nextMaster = masterXml.replace(
      '</p:sldMaster>',
      `<p:sldLayoutIdLst>${idTag}</p:sldLayoutIdLst></p:sldMaster>`,
    )
  }
  archive.entries.set(masterPartPath, Buffer.from(nextMaster, 'utf8'))
  return true
}

function patchCSldName(xml: string, newName: string): string {
  const escaped = escapeXmlAttr(newName)
  if (/<p:cSld\b[^>]*\bname="[^"]*"/.test(xml)) {
    return xml.replace(/(<p:cSld\b[^>]*\bname=")[^"]*(")/, `$1${escaped}$2`)
  }
  return xml.replace(/<p:cSld\b/, `<p:cSld name="${escaped}"`)
}

/**
 * Create a new slide layout part attached to `masterPartPath`:
 * writes ppt/slideLayouts/slideLayoutN.xml + rels + [Content_Types].xml override +
 * slideMaster rels and <p:sldLayoutIdLst> entry.
 */
export function insertSlideLayout(
  opened: OpenedPptx,
  masterPartPath: string,
  name?: string,
): MasterPartInfo | null {
  const { archive } = opened
  if (!/^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(masterPartPath)) return null
  if (!archive.readText(masterPartPath)) return null

  const layoutPath = nextLayoutPath(archive)
  const layoutName = name?.trim() || 'Custom Layout'
  const layoutXml =
    XMLDECL +
    `<p:sldLayout xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}" type="custom">` +
    `<p:cSld name="${escapeXmlAttr(layoutName)}">${EMPTY_SPTREE}</p:cSld>` +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'

  archive.entries.set(layoutPath, Buffer.from(layoutXml, 'utf8'))

  const masterFile = masterPartPath.slice('ppt/slideMasters/'.length)
  const layoutRels =
    XMLDECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${MASTER_REL_TYPE}" Target="../slideMasters/${escapeXmlAttr(masterFile)}"/>` +
    '</Relationships>'
  archive.entries.set(relsPathFor(layoutPath), Buffer.from(layoutRels, 'utf8'))

  addContentTypeOverride(archive, layoutPath, LAYOUT_CONTENT_TYPE)
  if (!registerLayoutOnMaster(archive, masterPartPath, layoutPath)) return null

  return { partPath: layoutPath, kind: 'layout', name: layoutName }
}

/** Clone an existing slide layout part + its rels and attach the clone to the same master. */
export function duplicateSlideLayout(
  opened: OpenedPptx,
  layoutPartPath: string,
): MasterPartInfo | null {
  const { archive } = opened
  const srcXml = archive.readText(layoutPartPath)
  if (!srcXml) return null

  let masterPartPath: string | null = null
  for (const rel of archive.readRels(layoutPartPath).values()) {
    if (rel.type.endsWith('/slideMaster')) {
      masterPartPath = resolveTarget(layoutPartPath, rel.target)
      break
    }
  }
  if (!masterPartPath || !archive.readText(masterPartPath)) return null

  const newPath = nextLayoutPath(archive)
  const origName = cSldName(srcXml, baseName(layoutPartPath))
  const copyName = `${origName} (Copy)`
  const clonedXml = patchCSldName(srcXml, copyName)

  archive.entries.set(newPath, Buffer.from(clonedXml, 'utf8'))
  const srcRels = archive.readText(relsPathFor(layoutPartPath))
  if (srcRels) {
    archive.entries.set(relsPathFor(newPath), Buffer.from(srcRels, 'utf8'))
  } else {
    const masterFile = masterPartPath.slice('ppt/slideMasters/'.length)
    const fallbackRels =
      XMLDECL +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${MASTER_REL_TYPE}" Target="../slideMasters/${escapeXmlAttr(masterFile)}"/>` +
      '</Relationships>'
    archive.entries.set(relsPathFor(newPath), Buffer.from(fallbackRels, 'utf8'))
  }

  addContentTypeOverride(archive, newPath, LAYOUT_CONTENT_TYPE)
  if (!registerLayoutOnMaster(archive, masterPartPath, newPath)) return null

  return { partPath: newPath, kind: 'layout', name: copyName }
}

/** Rename a slide layout by patching `<p:cSld name="...">`. */
export function renameSlideLayout(
  opened: OpenedPptx,
  layoutPartPath: string,
  newName: string,
): boolean {
  const { archive } = opened
  const trimmed = newName.trim()
  if (!trimmed) return false
  const xml = archive.readText(layoutPartPath)
  if (!xml) return false
  const next = patchCSldName(xml, trimmed)
  archive.entries.set(layoutPartPath, Buffer.from(next, 'utf8'))
  return true
}

export interface DeleteSlideLayoutResult {
  deleted: boolean
  reason?: 'in-use' | 'not-found'
}

/**
 * Delete a slide layout cleanly if no slide references it.
 * Refuses safely with `{ deleted: false, reason: 'in-use' }` when any slide uses this layout.
 */
export function deleteSlideLayout(
  opened: OpenedPptx,
  layoutPartPath: string,
): DeleteSlideLayoutResult {
  const { archive, deck } = opened
  if (!archive.entries.has(layoutPartPath)) return { deleted: false, reason: 'not-found' }

  // Check parsed deck slides first
  if (deck.slides.some((s) => s.layoutPath === layoutPartPath)) {
    return { deleted: false, reason: 'in-use' }
  }
  // Also scan every slide part's rels in the archive directly for safety
  for (const p of archive.entries.keys()) {
    if (!/^ppt\/slides\/slide\d+\.xml$/.test(p)) continue
    for (const rel of archive.readRels(p).values()) {
      if (rel.type.endsWith('/slideLayout') && resolveTarget(p, rel.target) === layoutPartPath) {
        return { deleted: false, reason: 'in-use' }
      }
    }
  }

  // Remove from owning master(s): rels + <p:sldLayoutId>
  for (const masterPath of [...archive.entries.keys()]) {
    if (!/^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(masterPath)) continue
    const relsPath = relsPathFor(masterPath)
    const relsXml = archive.readText(relsPath)
    if (!relsXml) continue
    const removedRids: string[] = []
    for (const rel of archive.readRels(masterPath).values()) {
      if (
        rel.type.endsWith('/slideLayout') &&
        resolveTarget(masterPath, rel.target) === layoutPartPath
      ) {
        removedRids.push(rel.id)
      }
    }
    if (removedRids.length === 0) continue
    let nextRels = relsXml
    let masterXml = archive.readText(masterPath) ?? ''
    for (const rid of removedRids) {
      nextRels = nextRels.replace(new RegExp(`<Relationship\\b[^>]*\\bId="${rid}"[^>]*/>`), '')
      masterXml = masterXml.replace(new RegExp(`<p:sldLayoutId\\b[^>]*\\br:id="${rid}"[^>]*/>`), '')
    }
    archive.entries.set(relsPath, Buffer.from(nextRels, 'utf8'))
    if (masterXml) archive.entries.set(masterPath, Buffer.from(masterXml, 'utf8'))
  }

  // Remove layout part & its rels
  archive.entries.delete(layoutPartPath)
  archive.entries.delete(relsPathFor(layoutPartPath))

  // Remove [Content_Types].xml override
  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct) {
    const escapedPart = layoutPartPath.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    const nextCt = ct.replace(
      new RegExp(`<Override\\b[^>]*\\bPartName="/?${escapedPart}"[^>]*/>`, 'i'),
      '',
    )
    archive.entries.set(ctPath, Buffer.from(nextCt, 'utf8'))
  }

  return { deleted: true }
}

const PH_LABEL: Record<LayoutPlaceholderKind, { name: string; hint: string }> = {
  title: { name: 'Title Placeholder', hint: 'Click to edit Master title style' },
  body: { name: 'Content Placeholder', hint: 'Click to edit Master text styles' },
  pic: { name: 'Picture Placeholder', hint: 'Click icon to add picture' },
  chart: { name: 'Chart Placeholder', hint: 'Click icon to add chart' },
  tbl: { name: 'Table Placeholder', hint: 'Click icon to add table' },
}

/**
 * Append a real `<p:sp>` placeholder with `<p:ph type="..." idx="..."/>` to a layout's `<p:spTree>`.
 */
export function insertLayoutPlaceholder(
  opened: OpenedPptx,
  layoutPartPath: string,
  kind: LayoutPlaceholderKind,
  box: EmuRect,
): { spid: number; idx: string } | null {
  const { archive } = opened
  const xml = archive.readText(layoutPartPath)
  if (!xml || !xml.includes('</p:spTree>')) return null

  let maxSpid = 1
  for (const m of xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)) {
    maxSpid = Math.max(maxSpid, parseInt(m[1]!, 10))
  }
  const spid = maxSpid + 1
  let maxIdx = 0
  for (const m of xml.matchAll(/<p:ph\b[^>]*\bidx="(\d+)"/g)) {
    maxIdx = Math.max(maxIdx, parseInt(m[1]!, 10))
  }
  const idx = String(maxIdx + 1)
  const meta = PH_LABEL[kind]
  const spXml =
    '<p:sp>' +
    '<p:nvSpPr>' +
    `<p:cNvPr id="${spid}" name="${escapeXmlAttr(`${meta.name} ${idx}`)}"/>` +
    '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' +
    `<p:nvPr><p:ph type="${kind}" idx="${idx}"/></p:nvPr>` +
    '</p:nvSpPr>' +
    `<p:spPr><a:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/>` +
    `<a:ext cx="${Math.round(box.cx)}" cy="${Math.round(box.cy)}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/>' +
    `<a:p><a:r><a:rPr lang="en-US"/><a:t>${meta.hint}</a:t></a:r></a:p>` +
    '</p:txBody>' +
    '</p:sp>'

  const next = xml.replace('</p:spTree>', () => `${spXml}</p:spTree>`)
  archive.entries.set(layoutPartPath, Buffer.from(next, 'utf8'))
  return { spid, idx }
}

const hex6 = (c: string) => c.replace(/^#/, '').slice(0, 6).toUpperCase()

function upsertAttr(openTag: string, attr: string, value: string): string {
  const re = new RegExp(`(\\b${attr}=")[^"]*(")`)
  if (re.test(openTag)) return openTag.replace(re, `$1${value}$2`)
  return openTag.replace(/(\s*\/?>)$/, ` ${attr}="${value}"$1`)
}

function patchDefRPr(defRPrXml: string, patch: MasterTextStylePatch): string {
  const selfClosing = /\/>$/.test(defRPrXml)
  let openTag: string
  let inner: string
  if (selfClosing) {
    openTag = defRPrXml.slice(0, -2) + '>'
    inner = ''
  } else {
    const gt = defRPrXml.indexOf('>')
    openTag = defRPrXml.slice(0, gt + 1)
    inner = defRPrXml.slice(gt + 1, defRPrXml.lastIndexOf('</a:defRPr>'))
  }

  if (patch.fontSizePt != null && Number.isFinite(patch.fontSizePt) && patch.fontSizePt > 0) {
    openTag = upsertAttr(openTag, 'sz', String(Math.round(patch.fontSizePt * 100)))
  }
  if (patch.bold !== undefined) {
    openTag = upsertAttr(openTag, 'b', patch.bold ? '1' : '0')
  }
  if (patch.italic !== undefined) {
    openTag = upsertAttr(openTag, 'i', patch.italic ? '1' : '0')
  }

  if (patch.color) {
    inner = inner
      .replace(/<a:solidFill\b[^>]*>[\s\S]*?<\/a:solidFill>/g, '')
      .replace(/<a:noFill\s*\/>/g, '')
      .replace(/<a:gradFill\b[^>]*>[\s\S]*?<\/a:gradFill>/g, '')
    const fillXml = `<a:solidFill><a:srgbClr val="${hex6(patch.color)}"/></a:solidFill>`
    const lnMatch = /<a:ln\b[^>]*\/>|<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/.exec(inner)
    if (lnMatch) {
      const pos = lnMatch.index + lnMatch[0].length
      inner = inner.slice(0, pos) + fillXml + inner.slice(pos)
    } else {
      inner = fillXml + inner
    }
  }

  if (patch.fontFamily) {
    const latinXml = `<a:latin typeface="${escapeXmlAttr(patch.fontFamily)}"/>`
    if (/<a:latin\b[^>]*\/>|<a:latin\b[^>]*>[\s\S]*?<\/a:latin>/.test(inner)) {
      inner = inner.replace(/<a:latin\b[^>]*\/>|<a:latin\b[^>]*>[\s\S]*?<\/a:latin>/, latinXml)
    } else {
      const anchor = inner.search(/<a:(?:ea|cs|sym|hlinkClick|hlinkMouseOver|rtl|extLst)\b/)
      inner =
        anchor >= 0 ? inner.slice(0, anchor) + latinXml + inner.slice(anchor) : inner + latinXml
    }
  }

  return inner ? `${openTag}${inner}</a:defRPr>` : openTag.replace(/>$/, '/>')
}

/**
 * Patch a slide master's `<p:txStyles>` level `<a:lvlNpPr><a:defRPr>` for the given
 * role (`titleStyle` | `bodyStyle` | `otherStyle`) and 1-based level (1..9).
 */
export function editMasterTextStyle(
  opened: OpenedPptx,
  masterPartPath: string,
  role: MasterTextStyleRole,
  level: number,
  patch: MasterTextStylePatch,
): boolean {
  if (!Number.isInteger(level) || level < 1 || level > 9) return false
  const { archive } = opened
  let xml = archive.readText(masterPartPath)
  if (!xml || !xml.includes('</p:sldMaster>')) return false

  // Ensure <p:txStyles> container exists
  if (/<p:txStyles\s*\/>/.test(xml)) {
    xml = xml.replace(
      /<p:txStyles\s*\/>/,
      '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>',
    )
  } else if (!xml.includes('<p:txStyles')) {
    xml = xml.replace(
      '</p:sldMaster>',
      '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>',
    )
  }

  // Ensure <p:${role}>...</p:${role}> exists inside <p:txStyles>
  const selfRoleRe = new RegExp(`<p:${role}\\s*/>`)
  const openRoleRe = new RegExp(`<p:${role}\\b[^>]*>([\\s\\S]*?)</p:${role}>`)
  if (selfRoleRe.test(xml)) {
    xml = xml.replace(selfRoleRe, `<p:${role}></p:${role}>`)
  } else if (!openRoleRe.test(xml)) {
    xml = xml.replace('</p:txStyles>', `<p:${role}></p:${role}></p:txStyles>`)
  }

  const roleMatch = openRoleRe.exec(xml)
  if (!roleMatch) return false
  let roleBody = roleMatch[1]!
  const lvlTag = `a:lvl${level}pPr`
  const lvlRe = new RegExp(`<${lvlTag}\\b[^>]*/>|<${lvlTag}\\b[^>]*>[\\s\\S]*?</${lvlTag}>`)
  const lvlMatch = lvlRe.exec(roleBody)

  let nextLvlXml: string
  if (lvlMatch) {
    const orig = lvlMatch[0]
    let openLvl: string
    let innerLvl: string
    if (/\/>$/.test(orig)) {
      openLvl = orig.slice(0, -2) + '>'
      innerLvl = ''
    } else {
      const gt = orig.indexOf('>')
      openLvl = orig.slice(0, gt + 1)
      innerLvl = orig.slice(gt + 1, orig.lastIndexOf(`</${lvlTag}>`))
    }
    const defRe = /<a:defRPr\b[^>]*\/>|<a:defRPr\b[^>]*>[\s\S]*?<\/a:defRPr>/
    const defMatch = defRe.exec(innerLvl)
    if (defMatch) {
      innerLvl =
        innerLvl.slice(0, defMatch.index) +
        patchDefRPr(defMatch[0], patch) +
        innerLvl.slice(defMatch.index + defMatch[0].length)
    } else {
      innerLvl = innerLvl + patchDefRPr('<a:defRPr/>', patch)
    }
    nextLvlXml = `${openLvl}${innerLvl}</${lvlTag}>`
    roleBody =
      roleBody.slice(0, lvlMatch.index) + nextLvlXml + roleBody.slice(lvlMatch.index + orig.length)
  } else {
    nextLvlXml = `<${lvlTag}>${patchDefRPr('<a:defRPr/>', patch)}</${lvlTag}>`
    // Insert in level order if higher levels already exist
    let inserted = false
    for (let k = level + 1; k <= 9; k++) {
      const pos = roleBody.indexOf(`<a:lvl${k}pPr`)
      if (pos >= 0) {
        roleBody = roleBody.slice(0, pos) + nextLvlXml + roleBody.slice(pos)
        inserted = true
        break
      }
    }
    if (!inserted) roleBody = roleBody + nextLvlXml
  }

  const nextXml = xml.replace(openRoleRe, `<p:${role}>${roleBody}</p:${role}>`)
  archive.entries.set(masterPartPath, Buffer.from(nextXml, 'utf8'))
  return true
}
