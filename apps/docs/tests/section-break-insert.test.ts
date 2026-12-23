/**
 * Layout > Breaks > section break, as Word does it: the break goes immediately
 * before the caret, lives in memory until the user saves, and a header edited in
 * the new section before that save ends up in that section only.
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import {
  applySectionStartType,
  parseDocx,
  readSections,
  saveDocx,
  type SectionInfo,
} from '@mifolio/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { pendingSectionAt, sectionIndexAtBlock } from '../src/renderer/ai/pending-sections'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { insertSectionBreakNode, sectionBreakPlace } from '../src/renderer/editor/section-break'
import { hfSaveOptions, hfLinked, withHfEdit, withHfLink } from '../src/renderer/hf-sections'
import { liveSections } from '../src/renderer/pagination-sections'
import { saveWithPendingSections } from '../src/renderer/pending-section-save'

const OUT = process.env.PARITY_OUT

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
async function fixture(body: string) {
  const first = await parseDocx(await buildDocx({ bodyXml: body }))
  const blocks = first.blocks.flatMap((b) =>
    b.hidden || b.docxIndex === null ? [] : [{ kind: 'original' as const, docxIndex: b.docxIndex }],
  )
  const parsed = await parseDocx(await saveDocx(first, blocks, { header: { text: 'HDR one' } }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return { parsed, editor, sections: readSections(parsed) }
}

/** what App's insertSectionBreak does, minus React */
function insertBreak(editor: Editor, sections: SectionInfo[], type: SectionInfo['startType']) {
  const pmDoc = editor.state.doc
  const { $head } = editor.state.selection
  const at = sectionIndexAtBlock(pmDoc, sections, $head.depth > 0 ? $head.index(0) : 0)
  const target = sections[at]!
  const last = at === sections.length - 1
  // App's effectiveSectPrXml: the start type an earlier break chose travels with the copy
  const sectPr =
    last && at > 0 ? applySectionStartType(target.sectPrXml, target.startType) : target.sectPrXml
  const place = sectionBreakPlace(editor)
  insertSectionBreakNode(editor, `<w:p><w:pPr>${sectPr}</w:pPr></w:p>`, place)
  const created = pendingSectionAt(pmDoc, target, place.after, sectPr, sections)
  const next = [...sections]
  next.splice(at, 0, created)
  next[at + 1] = {
    ...next[at + 1]!,
    firstBlockIndex: Math.floor(created.lastBlockIndex) + 1,
    startType: type,
  }
  return next
}

/** caret `offset` characters into the paragraph holding `text` */
function caretIn(editor: Editor, text: string, offset: number) {
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (pos < 0 && node.isTextblock && node.textContent === text) pos = at + 1 + offset
    return pos < 0
  })
  editor.commands.setTextSelection(pos)
}

const shape = (editor: Editor) =>
  editor.state.doc.content.content.map((n) =>
    n.type.name === 'docProtected' ? '<break>' : n.textContent,
  )

async function save(
  parsed: Awaited<ReturnType<typeof fixture>>['parsed'],
  editor: Editor,
  sections: SectionInfo[],
  edits: Record<string, { text: string }> = {},
  links: Record<string, true> = {},
  name?: string,
) {
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const present = new Set<number>()
  editor.state.doc.forEach((n) => {
    if (typeof n.attrs.docxIndex === 'number') present.add(n.attrs.docxIndex)
  })
  const last = sections.length - 1
  const bytes = await saveWithPendingSections(
    parsed,
    plan.saveBlocks,
    {
      sectionStartType: sections[last]!.startType,
      ...hfSaveOptions({ sections, edits, links }),
    },
    liveSections(sections, [], present),
  )
  if (OUT && name) {
    mkdirSync(OUT, { recursive: true })
    writeFileSync(join(OUT, `${name}.docx`), bytes)
  }
  return parseDocx(bytes)
}

const paraTexts = (parsed: Awaited<ReturnType<typeof parseDocx>>) =>
  parsed.blocks.filter((b) => !b.hidden).map((b) => (b.runs ?? []).map((r) => r.text).join(''))

describe('section break goes where the caret is', () => {
  it('at a paragraph start: in front of it, no empty paragraph added', async () => {
    const { editor, sections, parsed } = await fixture(p('S1 text') + p('S2 text'))
    caretIn(editor, 'S2 text', 0)
    insertBreak(editor, sections, 'nextPage')
    expect(shape(editor)).toEqual(['S1 text', '<break>', 'S2 text'])
    expect(editor.state.selection.$from.parent.textContent).toBe('S2 text')
    expect(editor.state.selection.$from.parentOffset).toBe(0)
    const saved = await save(parsed, editor, sections)
    expect(paraTexts(saved)).toEqual(['S1 text', '', 'S2 text'])
    editor.destroy()
  })

  it('mid-paragraph: splits there, the rest opens the new section; one undo', async () => {
    const { editor, sections } = await fixture(p('alphabeta') + p('tail'))
    caretIn(editor, 'alphabeta', 5)
    insertBreak(editor, sections, 'continuous')
    expect(shape(editor)).toEqual(['alpha', '<break>', 'beta', 'tail'])
    expect(editor.state.selection.$from.parent.textContent).toBe('beta')
    editor.commands.undo()
    expect(shape(editor)).toEqual(['alphabeta', 'tail'])
    editor.destroy()
  })

  it('four breaks give five sections with the chosen start types', async () => {
    const body = ['S1', 'S2', 'S3', 'S4', 'S5'].map(p).join('')
    const { editor, sections, parsed } = await fixture(body)
    let model = sections
    const types = ['nextPage', 'continuous', 'oddPage', 'evenPage'] as const
    for (const [i, type] of types.entries()) {
      caretIn(editor, `S${i + 2}`, 0)
      model = insertBreak(editor, model, type)
    }
    const saved = await save(parsed, editor, model, {}, {}, 'sections-five')
    const out = readSections(saved)
    expect(out).toHaveLength(5)
    expect(out.map((s) => s.startType).slice(1)).toEqual([...types])
    editor.destroy()
  })

  it('a header typed into the new section before saving stays in that section', async () => {
    const { editor, sections, parsed } = await fixture(p('S1 text') + p('S2 text'))
    caretIn(editor, 'S2 text', 0)
    const model = insertBreak(editor, sections, 'nextPage')
    const state = {
      sections: model,
      edits: {},
      links: {},
      parsed: { hfParts: parsed.hfParts },
    }
    // Word: the section after a new break is linked to the one before
    expect(hfLinked(state, 1, 'header', 'default')).toBe(true)
    const unlinked = { ...state, ...withHfLink(state, 1, 'header', 'default', false)! }
    const typed = withHfEdit(unlinked, 1, 'header', 'default', { text: 'HDR two' })!
    const saved = await save(parsed, editor, model, typed.edits, typed.links, 'sections-hf-two')
    const out = readSections(saved)
    const textOf = (i: number) => saved.hfParts?.[out[i]!.headerRefs.default!]?.text
    expect(textOf(0)).toBe('HDR one')
    expect(textOf(1)).toBe('HDR two')
    editor.destroy()
  })

  it('an untouched new section inherits instead of repeating the reference', async () => {
    const { editor, sections, parsed } = await fixture(p('S1 text') + p('S2 text'))
    caretIn(editor, 'S2 text', 0)
    const model = insertBreak(editor, sections, 'nextPage')
    const saved = await save(parsed, editor, model, {}, {}, 'sections-hf-linked')
    const out = readSections(saved)
    expect(out[0]!.headerRefs.default).toBeTruthy()
    expect(out[1]!.headerRefs.default).toBeUndefined()
    editor.destroy()
  })

  it('editing the linked new section writes the shared part', async () => {
    const { editor, sections, parsed } = await fixture(p('S1 text') + p('S2 text'))
    caretIn(editor, 'S2 text', 0)
    const model = insertBreak(editor, sections, 'nextPage')
    const state = { sections: model, edits: {}, links: {}, parsed: { hfParts: parsed.hfParts } }
    const typed = withHfEdit(state, 1, 'header', 'default', { text: 'both' })!
    const saved = await save(parsed, editor, model, typed.edits, typed.links)
    const out = readSections(saved)
    expect(saved.hfParts?.[out[0]!.headerRefs.default!]?.text).toBe('both')
    expect(out[1]!.headerRefs.default).toBeUndefined()
    editor.destroy()
  })
})
