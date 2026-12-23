/// Declarative conditional-formatting save: the renderer snapshots the full
/// Univer rule set of a dirty sheet and this module rewrites every
/// `<conditionalFormatting>` section from it (mirroring the filter recipe).
/// Highlight styles intern as new dxf entries in the stylesheet, while
/// untouched rules reuse their original `dxfId` (and style-edited rules carry
/// forward unmodeled dxf sections such as `<numFmt>`, `<border>`,
/// `<alignment>`, `<protection>`, and `<extLst>`).

import { withFutureFunctionMarkers } from './future-functions'
import { childElements } from './xlsx-style-entries'

export class CfEditError extends Error {}

export interface CfCellArea {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

/// One rule in the Univer conditional-formatting model shape (validated
/// structurally here — unknown shapes fail the save rather than guess).
export interface CfWireRule {
  readonly ranges: readonly CfCellArea[]
  readonly stopIfTrue: boolean
  readonly rule: Record<string, unknown>
}

export interface DxfSink {
  internDxf(dxfXml: string): number
  readDxf?(dxfId: number): string | undefined
}

/// OOXML-representable icon sets; Univer's extras (3Triangles, 3Stars,
/// 5Boxes, …) are x14-only and fail closed.
export const OOXML_ICON_SETS = new Set([
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3TrafficLights1',
  '3TrafficLights2',
  '3Signs',
  '3Symbols',
  '3Symbols2',
  '4Arrows',
  '4ArrowsGray',
  '4RedToBlack',
  '4Rating',
  '4TrafficLights',
  '5Arrows',
  '5ArrowsGray',
  '5Quarters',
  '5Rating',
])

/// Univer's iconMap lists most sets best-icon-first, but the rating sets run
/// worst-first, so their iconId sequence flips relative to the file order.
export const WORST_FIRST_ICON_SETS = new Set(['4Rating', '5Rating'])

/// Whether a Univer icon-set config round-trips to base OOXML: one
/// whitelisted set with icons in natural or fully reversed order.
export function iconSetSaveable(config: unknown): boolean {
  if (!Array.isArray(config) || config.length < 2) return false
  const entries = config as { iconType?: unknown; iconId?: unknown }[]
  const iconTypes = new Set(entries.map((entry) => String(entry?.iconType)))
  if (iconTypes.size !== 1 || !OOXML_ICON_SETS.has([...iconTypes][0] ?? '')) return false
  const ids = entries.map((entry) => String(entry?.iconId))
  return (
    ids.every((id, index) => id === String(index)) ||
    ids.every((id, index) => id === String(entries.length - 1 - index))
  )
}

/// Dry-runs the rule serializer so the UI can reject a rule the save would
/// fail closed on (same code path — zero drift). Returns the save-side error
/// message, or null when the rule is saveable.
export function cfRuleUnsaveableReason(rule: Record<string, unknown>): string | null {
  try {
    serializeCfRule(rule, 1, false, 'A1', { internDxf: () => 0 })
    return null
  } catch (error) {
    return error instanceof Error ? error.message : String(error)
  }
}

interface PreservedBlock {
  readonly sqref: string
  readonly text: string
  matched: boolean
}

export interface CfApplyOptions {
  /** keep every existing section and add the rules after them (headless callers without the full rule set) */
  readonly append?: boolean | undefined
}

export function applyCfRules(
  worksheetXml: string,
  rules: readonly CfWireRule[],
  dxfs: DxfSink,
  options: CfApplyOptions = {},
): string {
  if (options.append) return appendCfRules(worksheetXml, rules, dxfs)
  // Blocks whose cfRule carries an extLst are the base half of an x14
  // extension (linked via x14:id) — kept verbatim and guarded below. The
  // x14 part in the worksheet extLst is left alone except when a whole
  // block is deleted (see removeX14CfTwins).
  // Non-x14 highlight rules are indexed before removal so untouched rules
  // reuse their original dxfId (and style-edited rules carry forward
  // unmodeled dxf sections such as border/numFmt/alignment/protection).
  const preserved: PreservedBlock[] = []
  const existingHighlights: ExistingHighlightRule[] = []
  let xml = worksheetXml.replace(
    /<conditionalFormatting\b[^>]*>[\s\S]*?<\/conditionalFormatting>|<conditionalFormatting\b[^>]*\/>/g,
    (block) => {
      if (!/<extLst\b/.test(block)) {
        collectExistingHighlights(block, existingHighlights)
        return ''
      }
      const sqref = /\bsqref="([^"]*)"/.exec(block)?.[1]
      if (sqref === undefined) throw new CfEditError(linkedMessage(block))
      preserved.push({ sqref, text: block, matched: false })
      return block
    },
  )

  // x14 rules and preserved blocks keep their priorities; new rules take
  // max+1 values.
  let priority = 0
  for (const match of xml.matchAll(/<(?:\w+:)?cfRule\b[^>]*?\spriority="(\d+)"/g)) {
    const seen = Number(match[1])
    if (seen > priority) priority = seen
  }
  const nextPriority = (): number => {
    priority += 1
    return priority
  }

  const pendingRules: CfWireRule[] = []
  for (const rule of rules) {
    const sqref = rule.ranges.map(toRef).join(' ')
    const linked = preserved.find(
      (block) => !block.matched && normalizeSqref(block.sqref) === normalizeSqref(sqref),
    )
    if (linked) {
      // Only a byte-identical round trip proves the rule is unchanged; any
      // difference means the extension's base half was edited.
      const original = /<cfRule\b[^>]*?\spriority="(\d+)"/.exec(linked.text)
      const bare = linked.text.replace(/<extLst\b[\s\S]*?<\/extLst>/, '')
      let probe: string | null
      try {
        probe = original === null ? null : serializeRule(rule, Number(original[1]), dxfs)
      } catch {
        probe = null
      }
      const normBare = bare.replace(/\bsqref="([^"]*)"/, (_, s) => `sqref="${normalizeSqref(s)}"`)
      const normProbe = probe?.replace(
        /\bsqref="([^"]*)"/,
        (_, s) => `sqref="${normalizeSqref(s)}"`,
      )
      if (normProbe !== normBare) throw new CfEditError(linkedMessage(linked.text))
      linked.matched = true
      continue
    }
    pendingRules.push(rule)
  }

  const dxfOverrides = matchExistingHighlightDxfs(pendingRules, existingHighlights, dxfs)
  const sections = pendingRules.map((rule, index) =>
    serializeRule(rule, nextPriority(), dxfs, dxfOverrides.get(index)),
  )
  // A preserved block the snapshot no longer carries was deleted in the UI
  // (or the sheet's CF was cleared): drop both halves — the base block here
  // and its twin in the worksheet extLst — instead of failing the whole
  // save, which blocked unrelated table/filter/theme edits on files that
  // carry an x14 bar (issue #2510). Edits to a surviving block still fail
  // closed above so the extension's refinements are never silently lost.
  const deleted = preserved.filter((block) => !block.matched)
  if (deleted.length > 0) {
    for (const block of deleted) {
      const at = xml.indexOf(block.text)
      if (at !== -1) xml = xml.slice(0, at) + xml.slice(at + block.text.length)
    }
    xml = removeX14CfTwins(xml, deleted)
  }

  if (sections.length === 0) return xml
  const body = sections.join('')
  const remaining = preserved.filter((block) => block.matched)
  const last = remaining[remaining.length - 1]
  if (last) {
    const end = xml.lastIndexOf(last.text) + last.text.length
    return xml.slice(0, end) + body + xml.slice(end)
  }
  return insertBeforeTail(xml, body)
}

const CF_BLOCK_RE =
  /<conditionalFormatting\b[^>]*?\/>|<conditionalFormatting\b[^>]*>[\s\S]*?<\/conditionalFormatting>/g

function appendCfRules(xml: string, rules: readonly CfWireRule[], dxfs: DxfSink): string {
  if (rules.length === 0) return xml
  let priority = 0
  for (const match of xml.matchAll(/<(?:\w+:)?cfRule\b[^>]*?\spriority="(\d+)"/g)) {
    const seen = Number(match[1])
    if (seen > priority) priority = seen
  }
  const nextPriority = (): number => {
    priority += 1
    return priority
  }
  const body = rules.map((rule) => serializeRule(rule, nextPriority(), dxfs)).join('')
  let end = -1
  for (const block of xml.matchAll(CF_BLOCK_RE)) end = block.index + block[0].length
  if (end !== -1) return xml.slice(0, end) + body + xml.slice(end)
  return insertBeforeTail(xml, body)
}

function insertBeforeTail(xml: string, body: string): string {
  const anchor =
    /<dataValidations\b|<hyperlinks\b|<printOptions\b|<pageMargins\b|<pageSetup\b|<headerFooter\b|<rowBreaks\b|<colBreaks\b|<drawing\b|<legacyDrawing\b|<picture\b|<oleObjects\b|<tableParts\b|<extLst\b/.exec(
      xml,
    )
  if (anchor) return xml.slice(0, anchor.index) + body + xml.slice(anchor.index)
  const end = xml.lastIndexOf('</worksheet>')
  if (end === -1) throw new CfEditError('Worksheet has no closing element.')
  return xml.slice(0, end) + body + xml.slice(end)
}

function linkedMessage(block: string): string {
  return block.includes('type="dataBar"')
    ? 'This range has a data-bar extension format (x14) that cannot be modified yet'
    : 'This range has extended conditional formatting (x14) that cannot be modified yet'
}

/// The worksheet extLst extension carrying x14 conditional formatting.
/// The base halves live in <conditionalFormatting> blocks; the twins live
/// here linked by x14:id (mirroring how x14 data validation parks in its
/// own extension in xlsx-dv.ts).
const X14_CF_EXT_URI = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}'
const X14_CF_EXT_OPEN_RE = new RegExp(
  `<ext\\b[^>]*\\buri="${X14_CF_EXT_URI.replace(/[{}]/g, '\\$&')}"[^>]*>`,
  'i',
)

/// Drops the x14 twins of deleted base blocks: the <x14:cfRule> entries in
/// the {78C0D931…} extension whose id matches a deleted block's <x14:id>,
/// or — when a deleted block carries no id — the whole
/// <x14:conditionalFormatting> entries whose <xm:sqref> matches it.
/// Entries, the wrapper, the extension and the extLst around it are
/// removed when a step empties them, so a deleted rule leaves no husk
/// Excel flags for repair.
function removeX14CfTwins(xml: string, deleted: readonly PreservedBlock[]): string {
  if (deleted.length === 0) return xml
  const extOpen = X14_CF_EXT_OPEN_RE.exec(xml)
  if (!extOpen) return xml
  if (extOpen[0].endsWith('/>')) return xml
  const close = xml.indexOf('</ext>', extOpen.index)
  if (close === -1) return xml
  const start = extOpen.index + extOpen[0].length
  const cleaned = cleanX14CfContent(xml.slice(start, close), deleted)
  if (cleaned === xml.slice(start, close)) return xml
  const next = xml.slice(0, start) + cleaned + xml.slice(close)
  if (cleaned.includes('<')) return next
  // `close` is an index into the original xml; in `next` the closing tag
  // sits past the cleaned content instead.
  return dropEmptyCfExt(next, extOpen.index, start + cleaned.length)
}

function cleanX14CfContent(content: string, deleted: readonly PreservedBlock[]): string {
  const ids = new Set<string>()
  const sqrefOnly = new Set<string>()
  for (const block of deleted) {
    const blockIds = [...block.text.matchAll(/<x14:id>(.*?)<\/x14:id>/g)].map((m) =>
      (m[1] ?? '').trim(),
    )
    if (blockIds.length === 0) sqrefOnly.add(normalizeSqref(block.sqref))
    else for (const id of blockIds) ids.add(id)
  }
  let out = content
  if (ids.size > 0) {
    out = out.replace(/<x14:cfRule\b[^>]*?id="([^"]*)"[^>]*?\/>/g, (m, id) =>
      ids.has(String(id).trim()) ? '' : m,
    )
    out = out.replace(/<x14:cfRule\b[^>]*?id="([^"]*)"[^>]*?>[\s\S]*?<\/x14:cfRule>/g, (m, id) =>
      ids.has(String(id).trim()) ? '' : m,
    )
    out = out.replace(
      /<x14:conditionalFormatting\b[^>]*>[\s\S]*?<\/x14:conditionalFormatting>/g,
      (m) => (m.includes('<x14:cfRule') ? m : ''),
    )
    out = out.replace(/<x14:conditionalFormatting\b[^>]*?\/>/g, '')
  }
  if (sqrefOnly.size > 0) {
    out = out.replace(
      /<x14:conditionalFormatting\b[^>]*>[\s\S]*?<\/x14:conditionalFormatting>/g,
      (m) => {
        const sq = /<xm:sqref>([^<]*)<\/xm:sqref>/.exec(m)?.[1] ?? ''
        return sqrefOnly.has(normalizeSqref(sq)) ? '' : m
      },
    )
  }
  if (ids.size > 0 || sqrefOnly.size > 0) {
    out = out.replace(
      /<x14:conditionalFormattings\b[^>]*>[\s\S]*?<\/x14:conditionalFormattings>/g,
      (m) => (/<x14:conditionalFormatting[\s/>]/.test(m) ? m : ''),
    )
    out = out.replace(/<x14:conditionalFormattings\b[^>]*?\/>/g, '')
  }
  return out
}

/// Removes the (now empty) {78C0D931…} <ext> and the <extLst> around it
/// when that was its only extension — an empty extLst is what Excel flags
/// for repair. `close` is the index of the ext's </ext> in `xml`.
function dropEmptyCfExt(xml: string, extStart: number, close: number): string {
  const end = close + '</ext>'.length
  const stripped = xml.slice(0, extStart) + xml.slice(end)
  const lstOpenAt = xml.lastIndexOf('<extLst', extStart)
  if (lstOpenAt === -1) return stripped
  const lstOpen = /<extLst\b[^>]*>/.exec(xml.slice(lstOpenAt, extStart))?.[0]
  if (lstOpen === undefined) return stripped
  const lstInnerStart = lstOpenAt + lstOpen.length
  const lstClose = xml.indexOf('</extLst>', lstInnerStart)
  if (lstClose === -1 || lstClose < extStart) return stripped
  const inner = xml.slice(lstInnerStart, extStart) + xml.slice(end, lstClose)
  if (inner.includes('<')) return stripped
  return xml.slice(0, lstOpenAt) + xml.slice(lstClose + '</extLst>'.length)
}

type DxfResolution = { readonly reuseDxfId: number } | { readonly baseDxfXml: string }

function serializeRule(
  wireRule: CfWireRule,
  priority: number,
  dxfs: DxfSink,
  dxfResolution?: DxfResolution,
): string {
  if (wireRule.ranges.length === 0) {
    throw new CfEditError('A conditional-formatting rule has no ranges.')
  }
  const sqref = wireRule.ranges.map(toRef).join(' ')
  const anchor = `${columnToLetters(wireRule.ranges[0]?.startColumn ?? 0)}${(wireRule.ranges[0]?.startRow ?? 0) + 1}`
  const cfRule = serializeCfRule(
    wireRule.rule,
    priority,
    wireRule.stopIfTrue,
    anchor,
    dxfs,
    dxfResolution,
  )
  return `<conditionalFormatting sqref="${sqref}">${cfRule}</conditionalFormatting>`
}

function serializeCfRule(
  rule: Record<string, unknown>,
  priority: number,
  stopIfTrue: boolean,
  anchor: string,
  dxfs: DxfSink,
  dxfResolution?: DxfResolution,
): string {
  const type = rule.type
  if (type === 'colorScale') return colorScaleRule(rule, priority, stopIfTrue)
  if (type === 'dataBar') return dataBarRule(rule, priority, stopIfTrue)
  if (type === 'iconSet') return iconSetRule(rule, priority, stopIfTrue)
  if (type === 'highlightCell') {
    return highlightRule(rule, priority, stopIfTrue, anchor, dxfs, dxfResolution)
  }
  throw new CfEditError(`Unsupported conditional-formatting rule type "${String(type)}".`)
}

function attributes(base: string, priority: number, stopIfTrue: boolean, dxfId?: number): string {
  return (
    `type="${base}"${dxfId === undefined ? '' : ` dxfId="${dxfId}"`} priority="${priority}"` +
    (stopIfTrue ? ' stopIfTrue="1"' : '')
  )
}

function highlightRule(
  rule: Record<string, unknown>,
  priority: number,
  stopIfTrue: boolean,
  anchor: string,
  dxfs: DxfSink,
  dxfResolution?: DxfResolution,
): string {
  const dxfId =
    dxfResolution !== undefined && 'reuseDxfId' in dxfResolution
      ? dxfResolution.reuseDxfId
      : dxfs.internDxf(
          buildDxfXml(
            rule.style,
            dxfResolution !== undefined && 'baseDxfXml' in dxfResolution
              ? dxfResolution.baseDxfXml
              : undefined,
          ),
        )
  const subType = rule.subType
  const value = rule.value
  const operator = typeof rule.operator === 'string' ? rule.operator : undefined
  const element = (attrs: string, formulas: readonly string[] = []): string => {
    const body = formulas
      .map((formula) => `<formula>${escapeXmlText(withFutureFunctionMarkers(formula))}</formula>`)
      .join('')
    return body === '' ? `<cfRule ${attrs}/>` : `<cfRule ${attrs}>${body}</cfRule>`
  }
  switch (subType) {
    case 'number': {
      if (operator === undefined) throw new CfEditError('A number rule needs an operator.')
      const values = Array.isArray(value) ? value : [value]
      const formulas = values.map((entry) => {
        if (typeof entry !== 'number' || !Number.isFinite(entry)) {
          throw new CfEditError('A number rule needs finite values.')
        }
        return String(entry)
      })
      return element(
        `${attributes('cellIs', priority, stopIfTrue, dxfId)} operator="${operator}"`,
        formulas,
      )
    }
    case 'text': {
      const text = typeof value === 'string' ? value : ''
      const quoted = `"${text.replaceAll('"', '""')}"`
      switch (operator) {
        case 'containsText':
          return element(
            `${attributes('containsText', priority, stopIfTrue, dxfId)} operator="containsText" text="${escapeXmlAttribute(text)}"`,
            [`NOT(ISERROR(SEARCH(${quoted},${anchor})))`],
          )
        case 'notContainsText':
          return element(
            `${attributes('notContainsText', priority, stopIfTrue, dxfId)} operator="notContains" text="${escapeXmlAttribute(text)}"`,
            [`ISERROR(SEARCH(${quoted},${anchor}))`],
          )
        case 'beginsWith':
          return element(
            `${attributes('beginsWith', priority, stopIfTrue, dxfId)} operator="beginsWith" text="${escapeXmlAttribute(text)}"`,
            [`LEFT(${anchor},LEN(${quoted}))=${quoted}`],
          )
        case 'endsWith':
          return element(
            `${attributes('endsWith', priority, stopIfTrue, dxfId)} operator="endsWith" text="${escapeXmlAttribute(text)}"`,
            [`RIGHT(${anchor},LEN(${quoted}))=${quoted}`],
          )
        case 'equal':
          return element(`${attributes('cellIs', priority, stopIfTrue, dxfId)} operator="equal"`, [
            quoted,
          ])
        case 'notEqual':
          return element(
            `${attributes('cellIs', priority, stopIfTrue, dxfId)} operator="notEqual"`,
            [quoted],
          )
        case 'containsBlanks':
          return element(attributes('containsBlanks', priority, stopIfTrue, dxfId), [
            `LEN(TRIM(${anchor}))=0`,
          ])
        case 'notContainsBlanks':
          return element(attributes('notContainsBlanks', priority, stopIfTrue, dxfId), [
            `LEN(TRIM(${anchor}))>0`,
          ])
        case 'containsErrors':
          return element(attributes('containsErrors', priority, stopIfTrue, dxfId), [
            `ISERROR(${anchor})`,
          ])
        case 'notContainsErrors':
          return element(attributes('notContainsErrors', priority, stopIfTrue, dxfId), [
            `NOT(ISERROR(${anchor}))`,
          ])
        default:
          throw new CfEditError(`Unsupported text operator "${String(operator)}".`)
      }
    }
    case 'duplicateValues':
      return element(attributes('duplicateValues', priority, stopIfTrue, dxfId))
    case 'uniqueValues':
      return element(attributes('uniqueValues', priority, stopIfTrue, dxfId))
    case 'rank': {
      const rank = typeof value === 'number' && Number.isFinite(value) ? value : undefined
      if (rank === undefined) throw new CfEditError('A top/bottom rule needs a rank value.')
      return element(
        `${attributes('top10', priority, stopIfTrue, dxfId)}` +
          `${rule.isPercent === true ? ' percent="1"' : ''}` +
          `${rule.isBottom === true ? ' bottom="1"' : ''} rank="${rank}"`,
      )
    }
    case 'average': {
      // OOXML models above/below (with optional equality); exact equal /
      // notEqual to the average has no representation.
      const map: Record<string, string> = {
        greaterThan: '',
        greaterThanOrEqual: ' equalAverage="1"',
        lessThan: ' aboveAverage="0"',
        lessThanOrEqual: ' aboveAverage="0" equalAverage="1"',
      }
      const extra = operator === undefined ? undefined : map[operator]
      if (extra === undefined) {
        throw new CfEditError(`Average rule operator "${String(operator)}" cannot be saved.`)
      }
      return element(`${attributes('aboveAverage', priority, stopIfTrue, dxfId)}${extra}`)
    }
    case 'formula': {
      if (typeof value !== 'string' || value.length === 0) {
        throw new CfEditError('A formula rule needs a formula.')
      }
      return element(attributes('expression', priority, stopIfTrue, dxfId), [
        value.startsWith('=') ? value.slice(1) : value,
      ])
    }
    case 'timePeriod':
      throw new CfEditError('Date-occurring rules cannot be saved yet.')
    default:
      throw new CfEditError(`Unsupported highlight rule "${String(subType)}".`)
  }
}

function colorScaleRule(
  rule: Record<string, unknown>,
  priority: number,
  stopIfTrue: boolean,
): string {
  const config = rule.config
  if (!Array.isArray(config) || config.length < 2) {
    throw new CfEditError('A color scale needs at least two stops.')
  }
  const stops = [...config].sort(
    (left, right) => Number(left?.index ?? 0) - Number(right?.index ?? 0),
  )
  const cfvos = stops.map((stop) => serializeCfvo(stop?.value)).join('')
  const colors = stops
    .map(
      (stop) => `<color rgb="${toArgb(requireColor(stop?.color ?? '#FFFFFF', 'color scale'))}"/>`,
    )
    .join('')
  return (
    `<cfRule ${attributes('colorScale', priority, stopIfTrue)}>` +
    `<colorScale>${cfvos}${colors}</colorScale></cfRule>`
  )
}

function dataBarRule(rule: Record<string, unknown>, priority: number, stopIfTrue: boolean): string {
  const config = rule.config as Record<string, unknown> | undefined
  if (typeof config !== 'object' || config === null) {
    throw new CfEditError('A data bar rule has no configuration.')
  }
  const showValue = rule.isShowValue === false ? ' showValue="0"' : ''
  // The base schema stores one bar color; the negative color is x14-only and
  // is dropped.
  return (
    `<cfRule ${attributes('dataBar', priority, stopIfTrue)}>` +
    `<dataBar${showValue}>${serializeCfvo(config.min)}${serializeCfvo(config.max)}` +
    `<color rgb="${toArgb(requireColor(config.positiveColor ?? '#638EC6', 'data bar'))}"/></dataBar></cfRule>`
  )
}

function iconSetRule(rule: Record<string, unknown>, priority: number, stopIfTrue: boolean): string {
  const config = rule.config
  if (!Array.isArray(config) || config.length < 2) {
    throw new CfEditError('An icon set needs at least two thresholds.')
  }
  const iconTypes = new Set(config.map((entry) => String(entry?.iconType)))
  if (iconTypes.size !== 1) {
    throw new CfEditError('Mixed icon sets are extended-format-only and cannot be saved.')
  }
  const iconSet = [...iconTypes][0] ?? ''
  if (!OOXML_ICON_SETS.has(iconSet)) {
    throw new CfEditError(`The "${iconSet}" icon set cannot be saved to xlsx.`)
  }
  // Univer's config runs best-icon-first with descending thresholds (the
  // inverse of the file's ascending cfvo order — see the read-side install).
  const ascending = [...config].reverse()
  const iconIds = ascending.map((entry) => String(entry?.iconId))
  const upIds = ascending.map((_, index) => String(index))
  const downIds = ascending.map((_, index) => String(ascending.length - 1 - index))
  const [naturalIds, reversedIds] = WORST_FIRST_ICON_SETS.has(iconSet)
    ? [upIds, downIds]
    : [downIds, upIds]
  let reverse = ''
  if (iconIds.every((id, index) => id === reversedIds[index])) reverse = ' reverse="1"'
  else if (!iconIds.every((id, index) => id === naturalIds[index])) {
    throw new CfEditError('Custom icon orderings are extended-format-only and cannot be saved.')
  }
  const cfvos = ascending
    .map((entry, index) => {
      const gte = entry?.operator === 'greaterThan' ? ' gte="0"' : ''
      // The first threshold is the catch-all minimum.
      if (index === 0) return '<cfvo type="percent" val="0"/>'
      return serializeCfvo(entry?.value, gte)
    })
    .join('')
  const showValue = rule.isShowValue === false ? ' showValue="0"' : ''
  return (
    `<cfRule ${attributes('iconSet', priority, stopIfTrue)}>` +
    `<iconSet iconSet="${escapeXmlAttribute(iconSet)}"${showValue}${reverse}>${cfvos}</iconSet></cfRule>`
  )
}

function serializeCfvo(value: unknown, extra = ''): string {
  const config = value as { type?: unknown; value?: unknown } | undefined
  const type = String(config?.type ?? '')
  if (type === 'min' || type === 'max') return `<cfvo type="${type}"${extra}/>`
  if (!['num', 'percent', 'percentile', 'formula'].includes(type)) {
    throw new CfEditError(`Unsupported threshold type "${type}".`)
  }
  const raw = config?.value
  if (type === 'formula') {
    return `<cfvo type="formula" val="${escapeXmlAttribute(String(raw ?? '0'))}"${extra}/>`
  }
  // CT_Cfvo/@val is xsd:string, so val="NaN" passes schema but the rule never applies.
  const numeric = Number(raw ?? 0)
  if (!Number.isFinite(numeric)) {
    throw new CfEditError(`A ${type} threshold needs a finite value.`)
  }
  return `<cfvo type="${type}" val="${escapeXmlAttribute(String(numeric))}"${extra}/>`
}

/// Univer IStyleBase highlight style -> dxf XML (font + solid fill).
/// When `baseDxfXml` is provided, unmodeled dxf sections (`numFmt`,
/// `alignment`, `border`, `protection`, `extLst`) are carried forward
/// verbatim in ECMA-376 CT_Dxf schema order:
///   font, numFmt, fill, alignment, border, protection, extLst.
export function buildDxfXml(style: unknown, baseDxfXml?: string): string {
  const s = (typeof style === 'object' && style !== null ? style : {}) as Record<string, unknown>
  const fontParts: string[] = []
  if (s.bl === 1) fontParts.push('<b/>')
  if (s.it === 1) fontParts.push('<i/>')
  if (isLine(s.st)) fontParts.push('<strike/>')
  if (isLine(s.ul)) fontParts.push('<u/>')
  const fontColor = rgbOf(s.cl)
  if (fontColor) fontParts.push(`<color rgb="${toArgb(fontColor)}"/>`)
  const fillColor = rgbOf(s.bg)
  const font = fontParts.length === 0 ? '' : `<font>${fontParts.join('')}</font>`
  const fill =
    fillColor === undefined
      ? ''
      : `<fill><patternFill><bgColor rgb="${toArgb(fillColor)}"/></patternFill></fill>`
  if (baseDxfXml === undefined) return `<dxf>${font}${fill}</dxf>`
  const extra = extractDxfPreservedSections(baseDxfXml)
  return (
    `<dxf>${font}${extra.numFmt}${fill}` +
    `${extra.alignment}${extra.border}${extra.protection}${extra.extLst}</dxf>`
  )
}

interface CfRuleSignature {
  readonly type: string
  readonly operator: string
  readonly stopIfTrue: boolean
  readonly conditionKey: string
}

interface ExistingHighlightRule {
  readonly normSqref: string
  readonly dxfId: number
  readonly sig: CfRuleSignature
  matched: boolean
}

interface IncomingHighlightCandidate {
  readonly index: number
  readonly normSqref: string
  readonly sig: CfRuleSignature
  readonly style: unknown
}

function collectExistingHighlights(block: string, out: ExistingHighlightRule[]): void {
  const sqref = /\bsqref="([^"]*)"/.exec(block)?.[1]
  if (sqref === undefined) return
  const normSqref = normalizeSqref(sqref)
  const ruleRe = /<cfRule\b[^>]*>[\s\S]*?<\/cfRule>|<cfRule\b[^>]*\/>/g
  for (const match of block.matchAll(ruleRe)) {
    const raw = match[0]
    const openTag = /^<cfRule\b[^>]*>/.exec(raw)?.[0] ?? ''
    const dxfIdRaw = /\bdxfId="(\d+)"/.exec(openTag)?.[1]
    if (dxfIdRaw === undefined) continue
    out.push({
      normSqref,
      dxfId: Number(dxfIdRaw),
      sig: parseCfRuleSignature(raw),
      matched: false,
    })
  }
}

function parseCfRuleSignature(cfRuleXml: string): CfRuleSignature {
  const openTag = /^<cfRule\b[^>]*>/.exec(cfRuleXml)?.[0] ?? ''
  const type = /\btype="([^"]*)"/.exec(openTag)?.[1] ?? ''
  const operator = /\boperator="([^"]*)"/.exec(openTag)?.[1] ?? ''
  const text = unescapeXml(/\btext="([^"]*)"/.exec(openTag)?.[1] ?? '')
  const stopIfTrue = parseXmlBoolAttr(openTag, 'stopIfTrue', false)
  const rank = /\brank="([^"]*)"/.exec(openTag)?.[1] ?? ''
  const percent = parseXmlBoolAttr(openTag, 'percent', false)
  const bottom = parseXmlBoolAttr(openTag, 'bottom', false)
  const aboveAverage = parseXmlBoolAttr(openTag, 'aboveAverage', true)
  const equalAverage = parseXmlBoolAttr(openTag, 'equalAverage', false)
  const formulas = [...cfRuleXml.matchAll(/<formula>([\s\S]*?)<\/formula>/g)].map((m) =>
    normalizeFormulaForMatch(type, unescapeXml(m[1] ?? '')),
  )

  let conditionKey: string
  if (
    type === 'containsText' ||
    type === 'notContainsText' ||
    type === 'beginsWith' ||
    type === 'endsWith'
  ) {
    conditionKey = `${type}|${operator}|${text}`
  } else if (
    type === 'containsBlanks' ||
    type === 'notContainsBlanks' ||
    type === 'containsErrors' ||
    type === 'notContainsErrors' ||
    type === 'duplicateValues' ||
    type === 'uniqueValues'
  ) {
    conditionKey = type
  } else if (type === 'top10') {
    conditionKey = `${type}|${rank}|${percent ? '1' : '0'}|${bottom ? '1' : '0'}`
  } else if (type === 'aboveAverage') {
    conditionKey = `${type}|${aboveAverage ? '1' : '0'}|${equalAverage ? '1' : '0'}`
  } else if (type === 'cellIs') {
    conditionKey = `${type}|${operator}|${formulas.join('\u0000')}`
  } else if (type === 'expression') {
    conditionKey = `${type}|${formulas.join('\u0000')}`
  } else {
    conditionKey = `${type}|${operator}|${text}|${formulas.join('\u0000')}`
  }

  return { type, operator, stopIfTrue, conditionKey }
}

function normalizeFormulaForMatch(type: string, raw: string): string {
  const trimmed = raw.trim()
  if (type === 'expression') {
    return trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed
  }
  if (type === 'cellIs' && trimmed !== '' && !trimmed.startsWith('"')) {
    const numeric = Number(trimmed)
    if (Number.isFinite(numeric)) return String(numeric)
  }
  return trimmed
}

function parseXmlBoolAttr(openTag: string, name: string, fallback: boolean): boolean {
  const match = new RegExp(`\\b${name}="([^"]*)"`).exec(openTag)
  if (!match) return fallback
  const value = (match[1] ?? '').trim().toLowerCase()
  return value === '1' || value === 'true'
}

/// Matches incoming highlight rules back to existing worksheet highlight rules
/// in priority passes so untouched rules reuse their original `dxfId` verbatim
/// and style-edited rules retain unmodeled dxf elements (border/numFmt/etc.).
function matchExistingHighlightDxfs(
  rules: readonly CfWireRule[],
  existing: readonly ExistingHighlightRule[],
  dxfs: DxfSink,
): Map<number, DxfResolution> {
  const resolutions = new Map<number, DxfResolution>()
  if (existing.length === 0 || dxfs.readDxf === undefined) return resolutions

  const dxfCache = new Map<number, string | undefined>()
  const getDxf = (dxfId: number): string | undefined => {
    if (!dxfCache.has(dxfId)) dxfCache.set(dxfId, dxfs.readDxf?.(dxfId))
    return dxfCache.get(dxfId)
  }

  const candidates: IncomingHighlightCandidate[] = []
  for (let index = 0; index < rules.length; index += 1) {
    const wire = rules[index]!
    if (wire.rule.type !== 'highlightCell' || wire.ranges.length === 0) continue
    const sqref = wire.ranges.map(toRef).join(' ')
    const anchor = `${columnToLetters(wire.ranges[0]?.startColumn ?? 0)}${(wire.ranges[0]?.startRow ?? 0) + 1}`
    let probe: string
    try {
      probe = highlightRule(wire.rule, 0, wire.stopIfTrue, anchor, { internDxf: () => 0 })
    } catch {
      continue
    }
    candidates.push({
      index,
      normSqref: normalizeSqref(sqref),
      sig: parseCfRuleSignature(probe),
      style: wire.rule.style,
    })
  }

  const runPass = (
    predicate: (
      candidate: IncomingHighlightCandidate,
      prev: ExistingHighlightRule,
      origDxfXml: string,
    ) => boolean,
    mode: 'reuse' | 'merge',
  ): void => {
    for (const candidate of candidates) {
      if (resolutions.has(candidate.index)) continue
      for (const prev of existing) {
        if (prev.matched) continue
        const origDxfXml = getDxf(prev.dxfId)
        if (origDxfXml === undefined) continue
        if (!predicate(candidate, prev, origDxfXml)) continue
        prev.matched = true
        resolutions.set(
          candidate.index,
          mode === 'reuse' ? { reuseDxfId: prev.dxfId } : { baseDxfXml: origDxfXml },
        )
        break
      }
    }
  }

  // Pass 1: completely untouched rule (same range, condition, stopIfTrue, and
  // font/fill) -> reuse the original dxfId verbatim.
  runPass(
    (c, p, dxfXml) =>
      c.normSqref === p.normSqref &&
      c.sig.conditionKey === p.sig.conditionKey &&
      c.sig.stopIfTrue === p.sig.stopIfTrue &&
      dxfFontFillMatches(dxfXml, c.style),
    'reuse',
  )

  // Pass 2: same range, condition, and stopIfTrue with edited font/fill ->
  // carry forward unmodeled dxf sections (numFmt, alignment, border,
  // protection, extLst) into the new dxf.
  runPass(
    (c, p) =>
      c.normSqref === p.normSqref &&
      c.sig.conditionKey === p.sig.conditionKey &&
      c.sig.stopIfTrue === p.sig.stopIfTrue,
    'merge',
  )

  // Pass 3: same range and condition with toggled stopIfTrue.
  runPass(
    (c, p, dxfXml) =>
      c.normSqref === p.normSqref &&
      c.sig.conditionKey === p.sig.conditionKey &&
      dxfFontFillMatches(dxfXml, c.style),
    'reuse',
  )
  runPass(
    (c, p) => c.normSqref === p.normSqref && c.sig.conditionKey === p.sig.conditionKey,
    'merge',
  )

  // Pass 4: same condition with resized/moved range and unchanged font/fill.
  runPass(
    (c, p, dxfXml) =>
      c.sig.conditionKey === p.sig.conditionKey && dxfFontFillMatches(dxfXml, c.style),
    'reuse',
  )

  // Pass 5: same range, type, and operator with edited threshold/formula and
  // unchanged font/fill.
  runPass(
    (c, p, dxfXml) =>
      c.normSqref === p.normSqref &&
      c.sig.type === p.sig.type &&
      c.sig.operator === p.sig.operator &&
      dxfFontFillMatches(dxfXml, c.style),
    'reuse',
  )

  return resolutions
}

interface DxfPreservedSections {
  readonly numFmt: string
  readonly alignment: string
  readonly border: string
  readonly protection: string
  readonly extLst: string
}

function extractDxfPreservedSections(dxfXml: string): DxfPreservedSections {
  const inner = /<dxf\b[^>]*>([\s\S]*?)<\/dxf>/.exec(dxfXml)?.[1] ?? ''
  let numFmt = ''
  let alignment = ''
  let border = ''
  let protection = ''
  let extLst = ''
  for (const child of childElements(inner)) {
    const local = child.name.slice(child.name.indexOf(':') + 1)
    if (local === 'numFmt' && numFmt === '') numFmt = child.xml
    else if (local === 'alignment' && alignment === '') alignment = child.xml
    else if (local === 'border' && border === '') border = child.xml
    else if (local === 'protection' && protection === '') protection = child.xml
    else if (local === 'extLst' && extLst === '') extLst = child.xml
  }
  return { numFmt, alignment, border, protection, extLst }
}

/// Checks whether the Univer-modeled font/fill properties in `style` match the
/// `<font>` and `<fill>` of an existing `<dxf>` element.
function dxfFontFillMatches(dxfXml: string, style: unknown): boolean {
  const inner = /<dxf\b[^>]*>([\s\S]*?)<\/dxf>/.exec(dxfXml)?.[1] ?? ''
  const children = childElements(inner)
  const fontChild = children.find((c) => c.name.slice(c.name.indexOf(':') + 1) === 'font')
  const fillChild = children.find((c) => c.name.slice(c.name.indexOf(':') + 1) === 'fill')

  const fontInner = fontChild?.inner ?? ''
  const existingBold = hasXmlFlagElement(fontInner, 'b')
  const existingItalic = hasXmlFlagElement(fontInner, 'i')
  const existingStrike = hasXmlFlagElement(fontInner, 'strike')
  const existingUnderline = hasXmlUnderlineElement(fontInner)
  const existingFontColor = extractColorRgb(fontInner, 'color')

  const existingFillColor = extractDxfFillColor(fillChild?.inner ?? '')

  const s = (typeof style === 'object' && style !== null ? style : {}) as Record<string, unknown>
  const incomingBold = s.bl === 1
  const incomingItalic = s.it === 1
  const incomingStrike = isLine(s.st)
  const incomingUnderline = isLine(s.ul)
  const incomingFontColor = rgbOf(s.cl)
  const incomingFillColor = rgbOf(s.bg)

  return (
    existingBold === incomingBold &&
    existingItalic === incomingItalic &&
    existingStrike === incomingStrike &&
    existingUnderline === incomingUnderline &&
    existingFontColor !== 'unmodeled' &&
    existingFontColor === incomingFontColor &&
    existingFillColor !== 'unmodeled' &&
    existingFillColor === incomingFillColor
  )
}

function hasXmlFlagElement(inner: string, tag: string): boolean {
  const match = new RegExp(`<${tag}\\b([^>]*)\\/?>`).exec(inner)
  if (!match) return false
  const val = /\bval="([^"]*)"/.exec(match[1] ?? '')?.[1]
  return val === undefined || val === '1' || val.toLowerCase() === 'true'
}

function hasXmlUnderlineElement(inner: string): boolean {
  const match = /<u\b([^>]*)\/?>/.exec(inner)
  if (!match) return false
  const val = /\bval="([^"]*)"/.exec(match[1] ?? '')?.[1]
  return val === undefined || val.toLowerCase() !== 'none'
}

function extractColorRgb(inner: string, tag: string): string | undefined | 'unmodeled' {
  const match = new RegExp(`<${tag}\\b([^>]*)\\/?>`).exec(inner)
  if (!match) return undefined
  const attrs = match[1] ?? ''
  const rgb = /\brgb="([0-9a-fA-F]{6,8})"/.exec(attrs)?.[1]
  if (rgb !== undefined) return `#${rgb.slice(-6).toUpperCase()}`
  if (/\b(?:theme|indexed|auto)="[^"]*"/.test(attrs)) return 'unmodeled'
  return undefined
}

function extractDxfFillColor(fillInner: string): string | undefined | 'unmodeled' {
  if (fillInner === '') return undefined
  if (/<gradientFill\b/.test(fillInner)) return 'unmodeled'
  const patternMatch = /<patternFill\b([^>]*)(?:\/>|>([\s\S]*?)<\/patternFill>)/.exec(fillInner)
  if (!patternMatch) return undefined
  const patternType = /\bpatternType="([^"]*)"/.exec(patternMatch[1] ?? '')?.[1]
  if (patternType === 'none') return undefined
  const patternInner = patternMatch[2] ?? ''
  const bg = extractColorRgb(patternInner, 'bgColor')
  const fg = extractColorRgb(patternInner, 'fgColor')
  if (typeof bg === 'string' && bg.startsWith('#')) return bg
  if (typeof fg === 'string' && fg.startsWith('#')) return fg
  if (bg === 'unmodeled' || fg === 'unmodeled') return 'unmodeled'
  return undefined
}

function unescapeXml(input: string): string {
  return input
    .replaceAll('&quot;', '"')
    .replaceAll('&apos;', "'")
    .replaceAll('&gt;', '>')
    .replaceAll('&lt;', '<')
    .replaceAll('&amp;', '&')
}

function isLine(value: unknown): boolean {
  return typeof value === 'object' && value !== null && (value as Record<string, unknown>).s === 1
}

function rgbOf(value: unknown): string | undefined {
  if (typeof value !== 'object' || value === null) return undefined
  const rgb = (value as Record<string, unknown>).rgb
  return typeof rgb === 'string' ? parseColor(rgb) : undefined
}

/// Univer stores colors as hex OR ColorKit's `rgb(r,g,b)` string form.
function parseColor(input: string): string | undefined {
  const value = input.trim()
  const hex = /^#?([0-9a-fA-F]{6})([0-9a-fA-F]{2})?$/.exec(value)
  if (hex?.[1]) return `#${hex[1].toUpperCase()}`
  const rgb = /^rgba?\(\s*(\d+)\s*[, ]\s*(\d+)\s*[, ]\s*(\d+)/.exec(value)
  if (!rgb) return undefined
  const channels = rgb
    .slice(1, 4)
    .map((channel) => Math.min(255, Number(channel)).toString(16).padStart(2, '0'))
    .join('')
  return `#${channels}`.toUpperCase()
}

function requireColor(input: unknown, what: string): string {
  const parsed = typeof input === 'string' ? parseColor(input) : undefined
  if (parsed === undefined) {
    throw new CfEditError(`The ${what} color "${String(input)}" cannot be saved.`)
  }
  return parsed
}

function toRef(range: CfCellArea): string {
  return range.startRow === range.endRow && range.startColumn === range.endColumn
    ? `${columnToLetters(range.startColumn)}${range.startRow + 1}`
    : `${columnToLetters(range.startColumn)}${range.startRow + 1}` +
        `:${columnToLetters(range.endColumn)}${range.endRow + 1}`
}

function normalizeSqref(sqref: string): string {
  return sqref
    .split(/\s+/)
    .filter(Boolean)
    .map((part) => {
      const [a, b] = part.replace(/\$/g, '').split(':')
      return b === undefined || b === a ? a! : `${a}:${b}`
    })
    .sort()
    .join(' ')
}

function columnToLetters(column: number): string {
  let letters = ''
  let remaining = column + 1
  while (remaining > 0) {
    remaining -= 1
    letters = String.fromCharCode(65 + (remaining % 26)) + letters
    remaining = Math.floor(remaining / 26)
  }
  return letters
}

function toArgb(hexColor: string): string {
  return `FF${hexColor.replace('#', '').toUpperCase()}`
}

function escapeXmlText(input: string): string {
  return input.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
}

function escapeXmlAttribute(input: string): string {
  return input
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
}
