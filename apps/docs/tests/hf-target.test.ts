/**
 * Header / footer, page number and "different first page" act on the section
 * holding the caret (Word), not on the first or last section.
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { applyTitlePg, parseDocx, readSections, saveDocx } from '@mifolio/docx-engine'
import { expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { hfPageNumberOnly } from '../src/renderer/editor/hf-dom'
import { hfSaveOptions, withHfEdit, withHfLink } from '../src/renderer/hf-sections'
import { caretHfTarget } from '../src/renderer/hf-target'
import { applySectPrRewrites } from '../src/renderer/sectpr-rewrite'

const OUT = process.env.PARITY_OUT
const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
const BREAK =
  '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" ' +
  'w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:pPr></w:p>'

it('targets the caret section; Word reads page number and first-page choice where they were put', async () => {
  const parsed = await parseDocx(await buildDocx({ bodyXml: p('one') + BREAK + p('two') }))
  const sections = readSections(parsed)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editor.commands.setTextSelection(2)
  expect(caretHfTarget(editor, sections, null)).toEqual({ section: 0, variant: 'default' })
  editor.commands.setTextSelection(editor.state.doc.content.size - 1)
  expect(caretHfTarget(editor, sections, null).section).toBe(1)

  // caret in section 1: page number in its footer, different first page on
  editor.commands.setTextSelection(2)
  const si = caretHfTarget(editor, sections, null).section
  let state = { sections, edits: {}, links: {}, parsed: { hfParts: parsed.hfParts } }
  state = {
    ...state,
    ...withHfEdit(state, si, 'footer', 'default', hfPageNumberOnly('right'))!,
  }
  state.sections = state.sections.map((s, i) => (i === si ? { ...s, titlePg: true } : s))
  // section 2: header unlinked and typed
  state = { ...state, ...withHfLink(state, 1, 'header', 'default', false)! }
  state = { ...state, ...withHfEdit(state, 1, 'header', 'default', { text: 'HDR two' })! }

  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  editor.destroy()
  const sec = sections[si]!
  const blk = parsed.blocks.find((b) => b.docxIndex === sec.lastBlockIndex)!
  const saveBlocks = applySectPrRewrites(
    plan.saveBlocks,
    plan.saveBlockIndexByDocx,
    new Map([
      [
        sec.lastBlockIndex,
        {
          from: sec.sectPrXml,
          to: applyTitlePg(sec.sectPrXml, true),
          originalXml: blk.originalXml!,
        },
      ],
    ]),
  )
  const bytes = await saveDocx(parsed, saveBlocks, hfSaveOptions(state))
  if (OUT) {
    mkdirSync(OUT, { recursive: true })
    writeFileSync(join(OUT, 'hf-target.docx'), bytes)
  }
  const saved = await parseDocx(bytes)
  const out = readSections(saved)
  expect(out.map((s) => s.titlePg)).toEqual([true, false])
  expect(out[0]!.footerRefs.default).toBeTruthy()
  expect(out[1]!.footerRefs.default).toBeUndefined()
  expect(saved.hfParts?.[out[1]!.headerRefs.default!]?.text).toBe('HDR two')
  expect(out[0]!.headerRefs.default).toBeUndefined()
})
