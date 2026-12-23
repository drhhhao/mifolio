/**
 * A new table names Word's built-in table style (Insert Table writes "Table
 * Grid"). A document that does not define it gets the definition, or has the
 * reference point at its own style of the same name (another Word language
 * gives it another id).
 */
import { BUILT_IN_TABLE_NORMAL_XML, builtInTableStyle } from './builtin-table-styles'
import type { SaveBlock } from './patch'
import type { StyleUpsert } from './style-upsert'
import type { StyleInfo } from './types'

export function resolveNewTableStyles(
  blocks: SaveBlock[],
  styles: ReadonlyMap<string, StyleInfo>,
  pending: readonly StyleUpsert[] = [],
): { blocks: SaveBlock[]; upserts: StyleUpsert[] } {
  const tableStyles = [...styles.values()].filter((s) => s.type === 'table')
  const upserts: StyleUpsert[] = []
  const known = (id: string) =>
    styles.has(id) || [...pending, ...upserts].some((u) => u.styleId === id)
  const renamed = new Map<string, string>()
  const reference = /<w:tblStyle w:val="([^"]+)"\s*\/>/g
  for (const block of blocks) {
    if (block.kind !== 'xml') continue
    for (const [, id] of block.xml.matchAll(reference)) {
      const builtIn = builtInTableStyle(id)
      if (!builtIn || known(id) || renamed.has(id)) continue
      const own = tableStyles.find((s) => s.name.toLowerCase() === builtIn.name.toLowerCase())
      if (own) {
        renamed.set(id, own.styleId)
        continue
      }
      if (
        !known('TableNormal') &&
        !tableStyles.some((s) => s.name.toLowerCase() === 'normal table')
      )
        upserts.push({
          styleId: 'TableNormal',
          type: 'table',
          sourceXml: BUILT_IN_TABLE_NORMAL_XML,
        })
      upserts.push({ styleId: id, type: 'table', sourceXml: builtIn.xml })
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
            xml: block.xml.replace(reference, (all, id: string) => {
              const own = renamed.get(id)
              return own ? `<w:tblStyle w:val="${own}"/>` : all
            }),
          },
    ),
  }
}
