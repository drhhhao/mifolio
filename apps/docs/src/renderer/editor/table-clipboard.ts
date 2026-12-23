import type { DOMOutputSpec, Node as PmNode } from '@tiptap/pm/model'

type AttrKind = 'string' | 'number' | 'boolean' | 'record' | 'numbers'
type AttrKinds = Record<string, AttrKind>

/**
 * Table formatting that rides the clipboard HTML (the drawn CSS is never
 * parsed back). Identity and revision attrs stay out, as for paragraphs: a
 * pasted table is new content. So does continuationCells, keyed by positions
 * a partial copy no longer has.
 */
const TABLE_KINDS: AttrKinds = {
  colWidthsPct: 'numbers',
  widthPx: 'number',
  widthPct: 'number',
  cellMar: 'record',
  cellSpacingTwips: 'number',
  tblFill: 'string',
  cellMarEdited: 'boolean',
  borders: 'record',
  tblAlign: 'string',
  tblFloat: 'string',
  tblFloatSource: 'string',
  tblFloatSuppressed: 'boolean',
  tblFloatXTwips: 'number',
  tblFloatYTwips: 'number',
  tblFloatHorzAnchor: 'string',
  tblFloatVertAnchor: 'string',
  tblFloatXSpec: 'string',
  tblFloatYSpec: 'string',
  tblFloatDistance: 'record',
  tblFloatWidthPx: 'number',
  tblFloatEdited: 'boolean',
  tblAutoFit: 'string',
  tblAutoFitEdited: 'boolean',
  tblFixedLayout: 'boolean',
  tblDrawFixed: 'boolean',
  tblDxaWidth: 'boolean',
  tblOverWide: 'boolean',
  indentTwips: 'number',
  tblIndentEdited: 'boolean',
  tblStyleId: 'string',
  tblLook: 'record',
  tblLookEdited: 'boolean',
  bordersFromStyle: 'boolean',
  tblRowBandSize: 'number',
  bidiVisual: 'boolean',
  tblCaption: 'string',
  tblDescription: 'string',
  tblAltEdited: 'boolean',
}

const ROW_KINDS: AttrKinds = {
  heightTwips: 'number',
  heightRule: 'string',
  repeatHeader: 'boolean',
  repeatHeaderEdited: 'boolean',
  cantSplit: 'boolean',
  cantSplitEdited: 'boolean',
  rawTrPr: 'string',
  rawTblPrEx: 'string',
}

const CELL_KINDS: AttrKinds = {
  vAlign: 'string',
  borders: 'record',
  rawTcPr: 'string',
  cellMar: 'record',
  collapsedBw: 'record',
  textDirection: 'string',
  noWrap: 'boolean',
  fitText: 'boolean',
  tcPrEdited: 'boolean',
  hideMark: 'boolean',
  widthPct: 'boolean',
  clipHeightTwips: 'number',
  gridGap: 'boolean',
  mergeGap: 'boolean',
  colwidth: 'numbers',
  fill: 'string',
  styleFill: 'string',
  styleBorders: 'record',
  color: 'string',
  bold: 'boolean',
  align: 'string',
}

const KINDS: Record<string, AttrKinds> = {
  docTable: TABLE_KINDS,
  docTableRow: ROW_KINDS,
  docTableCell: CELL_KINDS,
  docTableHeader: CELL_KINDS,
}

export const TABLE_CLIP_ATTR = 'data-tbl-clip'

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v)

function matches(v: unknown, kind: AttrKind): boolean {
  if (kind === 'record') return isRecord(v)
  if (kind === 'numbers') return Array.isArray(v) && v.every((n) => Number.isFinite(n))
  if (kind === 'number') return Number.isFinite(v)
  return typeof v === kind
}

const RAW_KEYS = new Set(['rawTcPr', 'rawTrPr', 'rawTblPrEx'])
const REVISION_MARKUP =
  /<w:(cellIns|cellDel|cellMerge|ins|del|tcPrChange|trPrChange|tblPrExChange)\b(?:[^>]*\/>|[\s\S]*?<\/w:\1>)/g

function clipPayload(node: PmNode): string | null {
  const kinds = KINDS[node.type.name]
  if (!kinds) return null
  const clip: Record<string, unknown> = {}
  for (const key of Object.keys(kinds)) {
    const v = node.attrs[key]
    if (v == null || v === node.type.spec.attrs?.[key]?.default) continue
    // the raw property bytes still hold the revisions the attrs leave behind
    clip[key] = RAW_KEYS.has(key) ? String(v).replace(REVISION_MARKUP, '') : v
  }
  return Object.keys(clip).length > 0 ? JSON.stringify(clip) : null
}

export const NAMED_COLORS: Record<string, string> = {
  black: '000000',
  white: 'FFFFFF',
  red: 'FF0000',
  yellow: 'FFFF00',
  lime: '00FF00',
  green: '008000',
  blue: '0000FF',
  aqua: '00FFFF',
  cyan: '00FFFF',
  fuchsia: 'FF00FF',
  magenta: 'FF00FF',
  silver: 'C0C0C0',
  gray: '808080',
  grey: '808080',
  maroon: '800000',
  olive: '808000',
  purple: '800080',
  teal: '008080',
  navy: '000080',
  orange: 'FFA500',
}

/** a CSS / bgcolor color as the hex a cell's shading stores; null for none, system colors and white */
function shadingHex(color: string): string | null {
  const value = color.trim().toLowerCase()
  const rgb = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)(?:[\s,/]+([\d.]+%?))?\s*\)$/.exec(value)
  let hex: string | null = NAMED_COLORS[value] ?? null
  if (rgb) {
    if (rgb[4] !== undefined && parseFloat(rgb[4]) === 0) return null
    hex = rgb
      .slice(1, 4)
      .map((n) => Math.min(Number(n), 255).toString(16).padStart(2, '0'))
      .join('')
  } else if (/^#[0-9a-f]{6}$/.test(value)) hex = value.slice(1)
  else if (/^#[0-9a-f]{3}$/.test(value)) hex = [...value.slice(1)].map((c) => c + c).join('')
  hex = hex?.toUpperCase() ?? null
  return hex === 'FFFFFF' ? null : hex
}

/** the shading a cell of another application's table carries (spreadsheet, Word, web) */
function foreignCellFill(el: HTMLElement): Record<string, unknown> | null {
  // our own copies say what a cell's shading is in their payload
  if (el.closest(`[${TABLE_CLIP_ATTR}], [data-pm-slice]`)) return null
  for (const at of [el, el.closest('tr')]) {
    if (!at) continue
    const fill = shadingHex(at.style.backgroundColor || (at.getAttribute('bgcolor') ?? ''))
    if (fill) return { fill }
  }
  return null
}

/** parseHTML getAttrs of a table, row or cell: the copied formatting, typed; null for foreign HTML */
export function clipboardTableAttrs(
  el: HTMLElement,
  nodeName: keyof typeof KINDS,
): Record<string, unknown> | null {
  const raw = el.getAttribute?.(TABLE_CLIP_ATTR)
  if (!raw)
    return nodeName === 'docTableCell' || nodeName === 'docTableHeader' ? foreignCellFill(el) : null
  let parsed: unknown
  try {
    parsed = JSON.parse(raw)
  } catch {
    return null
  }
  if (!isRecord(parsed)) return null
  const attrs: Record<string, unknown> = {}
  for (const [key, kind] of Object.entries(KINDS[nodeName])) {
    if (matches(parsed[key], kind)) attrs[key] = parsed[key]
  }
  return Object.keys(attrs).length > 0 ? attrs : null
}

type NodeSpecs = Record<string, (node: PmNode) => DOMOutputSpec>

/** clipboard serializers of the table nodes: the page's own elements plus the formatting payload */
export function tableClipboardNodes(nodes: NodeSpecs): NodeSpecs {
  const out: NodeSpecs = {}
  for (const name of Object.keys(KINDS)) {
    const shown = nodes[name]
    if (!shown) continue
    out[name] = (node) => {
      const spec = shown(node)
      const payload = clipPayload(node)
      if (!payload || !Array.isArray(spec) || !isRecord(spec[1])) return spec
      const [tag, attrs, ...rest] = spec as [string, Record<string, unknown>, ...unknown[]]
      return [tag, { ...attrs, [TABLE_CLIP_ATTR]: payload }, ...rest] as unknown as DOMOutputSpec
    }
  }
  return out
}
