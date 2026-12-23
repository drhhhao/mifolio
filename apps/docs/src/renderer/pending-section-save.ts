/**
 * Saving a document with section breaks not saved yet. The new sections exist
 * only as generated break paragraphs, so their header and footer parts cannot
 * be addressed by a block of the file: the breaks are written first (in memory),
 * and the header/footer changes go into the sections as they read back.
 */
import {
  parseDocx,
  readSections,
  saveDocx,
  type ParsedDocFull,
  type SaveBlock,
  type SaveOptions,
  type SectionInfo,
} from '@mifolio/docx-engine'

const KINDS = ['header', 'footer'] as const
const VARIANTS = ['default', 'first', 'even'] as const

const untouched = (parsed: ParsedDocFull): SaveBlock[] =>
  parsed.blocks.flatMap((block) =>
    block.hidden || block.docxIndex === null
      ? []
      : [{ kind: 'original' as const, docxIndex: block.docxIndex }],
  )

/** `sections` is the model as the document stands: one entry per section the save writes */
export async function saveWithPendingSections(
  parsed: ParsedDocFull,
  blocks: SaveBlock[],
  options: SaveOptions,
  sections: readonly SectionInfo[],
): Promise<Uint8Array> {
  if (!sections.some((s) => s.pendingBreak)) return saveDocx(parsed, blocks, options)
  const {
    header,
    footer,
    headerFirst,
    footerFirst,
    headerEven,
    footerEven,
    sectionHf,
    sectionHfUnlink,
    watermark,
    ...body
  } = options
  let bytes = await saveDocx(parsed, blocks, body)
  let next = await parseDocx(bytes)
  let saved = readSections(next)
  if (saved.length !== sections.length) return saveDocx(parsed, blocks, options)

  // a break copies its section's references: the section after it inherits them instead
  const copied: NonNullable<SaveOptions['sectionHfUnlink']> = []
  for (let i = 1; i < saved.length; i++) {
    if (!sections[i - 1].pendingBreak) continue
    for (const kind of KINDS) {
      const refs = kind === 'header' ? 'headerRefs' : 'footerRefs'
      for (const variant of VARIANTS) {
        const rId = saved[i][refs][variant]
        if (rId && saved[i - 1][refs][variant] === rId)
          copied.push({ lastBlockIndex: saved[i].lastBlockIndex, kind, variant })
      }
    }
  }
  if (copied.length > 0) {
    bytes = await saveDocx(next, untouched(next), { sectionHfUnlink: copied })
    next = await parseDocx(bytes)
    saved = readSections(next)
  }

  const moved = <T extends { lastBlockIndex: number }>(entries: T[] | undefined): T[] =>
    (entries ?? []).flatMap((entry) => {
      const i = sections.findIndex((s) => s.lastBlockIndex === entry.lastBlockIndex)
      return i < 0 ? [] : [{ ...entry, lastBlockIndex: saved[i].lastBlockIndex }]
    })
  const strips: SaveOptions = {
    header,
    footer,
    headerFirst,
    footerFirst,
    headerEven,
    footerEven,
    watermark,
    sectionHf: moved(sectionHf),
    sectionHfUnlink: moved(sectionHfUnlink),
  }
  if (Object.values(strips).every((v) => v === undefined || (Array.isArray(v) && v.length === 0)))
    return bytes
  return saveDocx(next, untouched(next), { ...strips, pageCount: options.pageCount })
}
