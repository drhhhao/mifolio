/**
 * Header/footer — "Apply to All" writes dt / ftr / sldNum placeholder
 * entities into each slide, one slide at a time.
 *
 * Looks up the slide's Layout and Slide Master `dt` / `ftr` / `sldNum`
 * placeholder definitions (`xfrm`, `txBody`/`lstStyle`/`defRPr`) so the
 * generated placeholders inherit their real template position, size, and
 * text styling, falling back to PowerPoint standard defaults only when
 * neither the layout nor the master defines the placeholder.
 */
import { XMLParser } from 'fast-xml-parser'
import type { Paragraph, Slide, TextAlign, TextElement, TextRun } from './types'
import { generateParagraphXml } from './generate'
import { cNvPrIdsInXml, pruneTimingForSpids } from './animation'
import { materializeSlide, type OpenedPptx } from './index'
import { nextCNvPrId } from './insert'
import {
  mergeTextStyleChain,
  parseDefRPrStyle,
  parsePlaceholderMap,
  resolvePlaceholderTransform,
  type LevelTextStyle,
  type PlaceholderGeom,
  type PlaceholderMap,
} from './placeholder'
import { parseClrMap, parseTheme, type Theme } from './theme'
import { asXmlNode, xmlArray, type XmlNode } from './xml-utils'

export interface HeaderFooterOptions {
  /** Footer text; null/undefined/'' = no footer */
  footer?: string | null
  /** Whether to show the slide number */
  slideNum?: boolean
  /** Date text (fixed text); null/'' = hidden. When auto=true, writes a dynamic datetime field */
  date?: string | null
  /** Use a dynamic date field (auto-updates when opened in PowerPoint) */
  dateAuto?: boolean
  /** Omit date/footer/slide-number placeholders on title slides (layout type="title") */
  hideOnTitle?: boolean
}

type HfType = 'dt' | 'ftr' | 'sldNum'

const HF_TYPES = new Set<string>(['ftr', 'sldNum', 'dt'])

const DEFAULT_HF_IDX: Record<HfType, string> = {
  dt: '10',
  ftr: '11',
  sldNum: '12',
}

const DEFAULT_HF_SZ: Record<HfType, string> = {
  dt: 'half',
  ftr: 'quarter',
  sldNum: 'quarter',
}

const DEFAULT_HF_ALIGN: Record<HfType, TextAlign> = {
  dt: 'left',
  ftr: 'center',
  sldNum: 'right',
}

const ALIGN_MAP: Record<string, TextAlign> = {
  l: 'left',
  ctr: 'center',
  r: 'right',
  just: 'justify',
}

const hfXmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  isArray: (name) => ['p:sp', 'a:p', 'a:r', 'a:fld'].includes(name),
})

interface SamplePlaceholderInfo {
  sz?: string
  align?: TextAlign
  runStyle?: LevelTextStyle
}

interface ResolvedHfPlaceholder {
  idx: string
  sz: string
  hasTemplatePh: boolean
  hasInheritedTransform: boolean
  ownLstStyle?: LevelTextStyle
  sampleAlign?: TextAlign
  sampleRunStyle?: LevelTextStyle
}

/** Extract sz and sample paragraph/run formatting from a layout/master placeholder `<p:sp>`. */
function findPlaceholderSampleInfo(
  xml: string | undefined,
  type: HfType,
  theme?: Theme,
): SamplePlaceholderInfo | undefined {
  if (!xml) return undefined
  let doc: XmlNode
  try {
    doc = asXmlNode(hfXmlParser.parse(xml))
  } catch {
    return undefined
  }
  const root = asXmlNode(doc['p:sldLayout'] ?? doc['p:sldMaster'])
  const spTree = asXmlNode(asXmlNode(root['p:cSld'])['p:spTree'])
  for (const spRaw of xmlArray(spTree['p:sp'])) {
    const sp = asXmlNode(spRaw)
    const phRaw = asXmlNode(asXmlNode(sp['p:nvSpPr'])['p:nvPr'])['p:ph']
    if (!phRaw) continue
    const ph = asXmlNode(phRaw)
    if (String(ph['@_type'] ?? '') !== type) continue
    const sz = ph['@_sz'] != null ? String(ph['@_sz']) : undefined
    const txBody = asXmlNode(sp['p:txBody'])
    const firstP = xmlArray(txBody['a:p'])[0]
    let align: TextAlign | undefined
    let runStyle: LevelTextStyle | undefined
    if (firstP) {
      const pNode = asXmlNode(firstP)
      const pPr = asXmlNode(pNode['a:pPr'])
      const algn = String(pPr['@_algn'] ?? '')
      if (algn && ALIGN_MAP[algn]) align = ALIGN_MAP[algn]
      const firstRun = xmlArray(pNode['a:r'])[0]
      const firstFld = xmlArray(pNode['a:fld'])[0]
      const rPrCandidate =
        asXmlNode(firstFld)['a:rPr'] ??
        asXmlNode(firstRun)['a:rPr'] ??
        pPr['a:defRPr'] ??
        pNode['a:endParaRPr']
      runStyle = parseDefRPrStyle(rPrCandidate, theme)
    }
    return {
      ...(sz ? { sz } : {}),
      ...(align ? { align } : {}),
      ...(runStyle ? { runStyle } : {}),
    }
  }
  return undefined
}

function findEntryByType(
  map: PlaceholderMap | undefined,
  type: HfType,
): PlaceholderGeom | undefined {
  return map?.entries.find((e) => e.type === type)
}

interface SlideHfContext {
  layoutMap?: PlaceholderMap
  masterMap?: PlaceholderMap
  layoutXml?: string
  masterXml?: string
  theme?: Theme
}

function loadSlideHfContext(opened: OpenedPptx, slide: Slide): SlideHfContext {
  const chain = opened.archive.resolveSlideChain(slide.path)
  const slideXml = opened.archive.readText(slide.path) ?? ''
  const layoutXml = chain.layoutPath
    ? (opened.archive.readText(chain.layoutPath) ?? undefined)
    : undefined
  const masterXml = chain.masterPath
    ? (opened.archive.readText(chain.masterPath) ?? undefined)
    : undefined
  const themeXml = chain.themePath
    ? (opened.archive.readText(chain.themePath) ?? undefined)
    : undefined
  const theme = themeXml ? parseTheme(themeXml) : undefined
  if (theme) {
    theme.clrMap = parseClrMap(masterXml, layoutXml, slideXml)
  }
  const layoutMap = layoutXml ? parsePlaceholderMap(layoutXml, theme) : undefined
  const masterMap = masterXml ? parsePlaceholderMap(masterXml, theme) : undefined
  return { layoutMap, masterMap, layoutXml, masterXml, theme }
}

function resolveHfPlaceholder(ctx: SlideHfContext, type: HfType): ResolvedHfPlaceholder {
  const layoutEntry = findEntryByType(ctx.layoutMap, type)
  const masterEntry = findEntryByType(ctx.masterMap, type)
  const layoutSample = findPlaceholderSampleInfo(ctx.layoutXml, type, ctx.theme)
  const masterSample = findPlaceholderSampleInfo(ctx.masterXml, type, ctx.theme)

  const hasTemplatePh = !!(layoutEntry || masterEntry || layoutSample || masterSample)
  const idx = (layoutEntry?.idx || masterEntry?.idx || DEFAULT_HF_IDX[type]).trim()
  const sz = layoutSample?.sz ?? masterSample?.sz ?? DEFAULT_HF_SZ[type]

  const inheritedTransform = resolvePlaceholderTransform(ctx.layoutMap, ctx.masterMap, type, idx)
  const hasInheritedTransform = !!(
    inheritedTransform &&
    inheritedTransform.offset.cx > 0 &&
    inheritedTransform.offset.cy > 0
  )

  const ownLstStyle = mergeTextStyleChain([layoutEntry?.textStyle, masterEntry?.textStyle], 0)
  const sampleAlign = layoutSample?.align ?? masterSample?.align
  const sampleRunStyle =
    layoutSample?.runStyle || masterSample?.runStyle
      ? { ...masterSample?.runStyle, ...layoutSample?.runStyle }
      : undefined

  return {
    idx,
    sz,
    hasTemplatePh,
    hasInheritedTransform,
    ...(ownLstStyle ? { ownLstStyle } : {}),
    ...(sampleAlign ? { sampleAlign } : {}),
    ...(sampleRunStyle ? { sampleRunStyle } : {}),
  }
}

function fallbackHfBox(
  type: HfType,
  cx: number,
  cy: number,
): { x: number; y: number; cx: number; cy: number } {
  const barH = Math.round(cy * 0.045)
  const barY = Math.round(cy * 0.93)
  switch (type) {
    case 'dt':
      return { x: Math.round(cx * 0.05), y: barY, cx: Math.round(cx * 0.22), cy: barH }
    case 'ftr':
      return { x: Math.round(cx * 0.3), y: barY, cx: Math.round(cx * 0.4), cy: barH }
    case 'sldNum':
      return { x: Math.round(cx * 0.86), y: barY, cx: Math.round(cx * 0.09), cy: barH }
  }
}

function buildHfParagraph(
  type: HfType,
  resolved: ResolvedHfPlaceholder,
  text: string,
  field?: string,
): Paragraph {
  const own = resolved.ownLstStyle
  const sample = resolved.sampleRunStyle
  const run: TextRun = { text, ...(field ? { field } : {}) }

  // Inherit from layout/master lstStyle natively (omit explicit override); otherwise
  // copy sample placeholder rPr formatting, falling back to 12pt / #898989 only when
  // neither layout nor master specifies the property.
  if (own?.fontSize == null) {
    run.fontSize = sample?.fontSize ?? 12
  }
  if (own?.color == null) {
    run.color = sample?.color ?? '898989'
  }
  if (own?.bold == null && sample?.bold != null) {
    run.bold = sample.bold
  }
  if (own?.italic == null && sample?.italic != null) {
    run.italic = sample.italic
  }
  if (own?.latinFont == null && sample?.latinFont != null) {
    run.fontFamily = sample.latinFont
  }

  let align: TextAlign | undefined
  if (own?.align == null) {
    align = resolved.sampleAlign ?? (resolved.hasTemplatePh ? undefined : DEFAULT_HF_ALIGN[type])
  }

  return {
    ...(align ? { align } : {}),
    runs: [run],
  }
}

function hfSpXml(
  slide: Slide,
  type: HfType,
  resolved: ResolvedHfPlaceholder,
  fallbackBox: { x: number; y: number; cx: number; cy: number },
  para: Paragraph,
): string {
  const id = nextCNvPrId(slide)
  const nameMap: Record<HfType, string> = {
    dt: 'Date Placeholder',
    ftr: 'Footer Placeholder',
    sldNum: 'Slide Number Placeholder',
  }
  const idxAttr = resolved.idx ? ` idx="${resolved.idx}"` : ''
  const spPrXml = resolved.hasInheritedTransform
    ? '<p:spPr/>'
    : `<p:spPr><a:xfrm><a:off x="${fallbackBox.x}" y="${fallbackBox.y}"/><a:ext cx="${fallbackBox.cx}" cy="${fallbackBox.cy}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
  const bodyPrXml = resolved.hasTemplatePh
    ? '<a:bodyPr/>'
    : '<a:bodyPr vert="horz" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr"/>'

  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${nameMap[type]} ${id}"/>` +
    '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' +
    `<p:nvPr><p:ph type="${type}" sz="${resolved.sz}"${idxAttr}/></p:nvPr></p:nvSpPr>` +
    spPrXml +
    `<p:txBody>${bodyPrXml}<a:lstStyle/>` +
    generateParagraphXml(para) +
    '</p:txBody></p:sp>'
  )
}

/** Whether a slide uses a Title Slide layout (OOXML sldLayout type="title" or ctrTitle placeholder). */
export function isTitleSlide(opened: OpenedPptx, slide: Slide): boolean {
  const chain = opened.archive.resolveSlideChain(slide.path)
  if (chain.layoutPath) {
    const layoutXml = opened.archive.readText(chain.layoutPath)
    if (layoutXml) {
      const m = /<p:sldLayout\b[^>]*\btype="([^"]+)"/.exec(layoutXml)
      if (m) return m[1] === 'title'
    }
  }
  return slide.elements.some((el) => el.placeholder === 'ctrTitle')
}

/**
 * Apply header/footer to the given slides (all slides by default).
 * Removes existing dt/ftr/sldNum placeholder elements first, then appends new
 * ones per the toggles (skipping title slides when opts.hideOnTitle is true).
 * Returns whether any slide was modified.
 */
export function applyHeaderFooter(
  opened: OpenedPptx,
  opts: HeaderFooterOptions,
  slideIndexes?: number[],
): boolean {
  const { deck } = opened
  const targets = slideIndexes ?? deck.slides.map((_, i) => i)
  const { cx, cy } = deck.size
  let changed = false

  for (const i of targets) {
    const slide = deck.slides[i]
    if (!slide) continue

    // 1) Remove existing footer-family placeholders (and their animations —
    // slide-number placeholders animated by templates would leave dangling
    // <p:spTgt spid> refs behind)
    const before = slide.elements.length
    const removed = slide.elements.filter((el) => el.placeholder && HF_TYPES.has(el.placeholder))
    slide.elements = slide.elements.filter(
      (el) => !(el.placeholder && HF_TYPES.has(el.placeholder)),
    )
    const removedIds = new Set<number>()
    for (const el of removed) {
      for (const id of cNvPrIdsInXml(el.anchor.originalXml)) removedIds.add(id)
    }
    pruneTimingForSpids(slide, removedIds)
    let dirty = slide.elements.length !== before

    const suppressOnThisSlide = !!opts.hideOnTitle && isTitleSlide(opened, slide)
    const hfCtx =
      !suppressOnThisSlide && (opts.date || opts.footer || opts.slideNum)
        ? loadSlideHfContext(opened, slide)
        : null

    // 2) Append enabled placeholders (order: dt left → ftr center → sldNum right)
    const pushSp = (xml: string) => {
      const el: TextElement = {
        // materialize reparses the whole slide, so these temporary model fields suffice
        id: `hfnew_${slide.elements.length}_${Date.now().toString(36)}`,
        type: 'text',
        anchor: { spIndex: slide.elements.length, originalXml: xml, range: [0, 0] },
        transform: { offset: { x: 0, y: 0, cx: 0, cy: 0 }, rot: 0, flipH: false, flipV: false },
      }
      slide.elements.push(el)
      dirty = true
    }

    if (opts.date && hfCtx) {
      const resolved = resolveHfPlaceholder(hfCtx, 'dt')
      pushSp(
        hfSpXml(
          slide,
          'dt',
          resolved,
          fallbackHfBox('dt', cx, cy),
          buildHfParagraph('dt', resolved, opts.date, opts.dateAuto ? 'datetime1' : undefined),
        ),
      )
    }
    if (opts.footer && hfCtx) {
      const resolved = resolveHfPlaceholder(hfCtx, 'ftr')
      pushSp(
        hfSpXml(
          slide,
          'ftr',
          resolved,
          fallbackHfBox('ftr', cx, cy),
          buildHfParagraph('ftr', resolved, opts.footer),
        ),
      )
    }
    if (opts.slideNum && hfCtx) {
      const resolved = resolveHfPlaceholder(hfCtx, 'sldNum')
      // cache the real deck position: targets may be a subset, and the
      // cached field text is what readers show before recomputation
      pushSp(
        hfSpXml(
          slide,
          'sldNum',
          resolved,
          fallbackHfBox('sldNum', cx, cy),
          buildHfParagraph('sldNum', resolved, String(deck.slides.indexOf(slide) + 1), 'slidenum'),
        ),
      )
    }

    if (dirty) {
      slide.structureDirty = true
      materializeSlide(opened, i)
      changed = true
    }
  }
  return changed
}

/** Read a slide's current footer state (for dialog echo-back). */
export function readHeaderFooter(slide: Slide): {
  footer: string | null
  slideNum: boolean
  date: string | null
} {
  let footer: string | null = null
  let date: string | null = null
  let slideNum = false
  for (const el of slide.elements) {
    if (el.type !== 'text' && el.type !== 'shape') continue
    const text = (el as TextElement).text?.paragraphs
      .map((p) => p.runs.map((r) => r.text).join(''))
      .join('\n')
      .trim()
    if (el.placeholder === 'ftr') footer = text || null
    else if (el.placeholder === 'dt') date = text || null
    else if (el.placeholder === 'sldNum') slideNum = true
  }
  return { footer, slideNum, date }
}
