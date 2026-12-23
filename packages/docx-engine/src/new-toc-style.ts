/**
 * A generated table of contents (or of figures) names Word's built-in entry
 * styles. A document that does not define them gets the definitions, as Word
 * adds them on first use, or has the reference point at its own style of the
 * same name (another Word language gives it another id).
 */
import type { SaveBlock } from './patch'
import type { StyleUpsert } from './style-upsert'
import type { StyleInfo } from './types'
import { escapeXmlAttr } from './xml-utils'

const REFERENCE = /<w:pStyle w:val="(TOC[1-9]|TableofFigures)"\s*\/>/g

/** Word's definition of one entry style */
function entryStyle(id: string, basedOn: string | undefined): { name: string; xml: string } {
  const level = Number(/^TOC([1-9])$/.exec(id)?.[1] ?? 0)
  const name = level ? `toc ${level}` : 'table of figures'
  const base = basedOn ? escapeXmlAttr(basedOn) : ''
  const ind = level > 1 ? `<w:ind w:left="${220 * (level - 1)}"/>` : ''
  return {
    name,
    xml:
      `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>` +
      (base ? `<w:basedOn w:val="${base}"/><w:next w:val="${base}"/>` : '') +
      `<w:uiPriority w:val="${level ? 39 : 99}"/><w:unhideWhenUsed/>` +
      `<w:pPr><w:spacing w:after="${level ? 100 : 0}"/>${ind}</w:pPr></w:style>`,
  }
}

export function resolveNewTocStyles(
  blocks: SaveBlock[],
  styles: ReadonlyMap<string, StyleInfo>,
  defaultParagraphStyleId: string | undefined,
  pending: readonly StyleUpsert[] = [],
): { blocks: SaveBlock[]; upserts: StyleUpsert[] } {
  const paragraphStyles = [...styles.values()].filter((s) => s.type === 'paragraph')
  const upserts: StyleUpsert[] = []
  const renamed = new Map<string, string>()
  for (const block of blocks) {
    if (block.kind !== 'xml') continue
    for (const [, id] of block.xml.matchAll(REFERENCE)) {
      if (styles.has(id) || renamed.has(id)) continue
      if ([...pending, ...upserts].some((u) => u.styleId === id)) continue
      const { name, xml } = entryStyle(id, defaultParagraphStyleId)
      const own = paragraphStyles.find((s) => s.name.toLowerCase() === name)
      if (own) renamed.set(id, own.styleId)
      else upserts.push({ styleId: id, type: 'paragraph', sourceXml: xml })
    }
  }
  if (renamed.size === 0) return { blocks, upserts }
  return {
    upserts,
    blocks: blocks.map((block) =>
      block.kind !== 'xml'
        ? block
        : {
            ...block,
            xml: block.xml.replace(REFERENCE, (all, id: string) => {
              const own = renamed.get(id)
              return own ? `<w:pStyle w:val="${own}"/>` : all
            }),
          },
    ),
  }
}
