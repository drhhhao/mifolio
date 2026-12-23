/**
 * References > Table of Contents, as Word builds it: levels 1-3, each line a
 * link to a `_Toc` bookmark on its heading with a PAGEREF page, and the TOC n
 * styles defined in a document that lacks them.
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@mifolio/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { insertToc } from '../src/renderer/commands/reference-commands'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const OUT = process.env.PARITY_OUT

const heading = (level: number, text: string) =>
  `<w:p><w:pPr><w:pStyle w:val="Heading${level}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
const BODY =
  '<w:p/>' +
  heading(1, 'First chapter') +
  '<w:p><w:r><w:t>Body one.</w:t></w:r></w:p>' +
  heading(2, 'A section') +
  '<w:p><w:pPr><w:outlineLvl w:val="3"/></w:pPr><w:r><w:t>Too deep</w:t></w:r></w:p>' +
  heading(1, 'Second chapter')

describe('insert table of contents', () => {
  it('lists levels 1-3 with links, PAGEREF pages and defined TOC styles, in one undo step', async () => {
    const parsed = await parseDocx(await buildDocx({ bodyXml: BODY }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    editor.commands.setTextSelection(1)
    const before = JSON.stringify(editor.getJSON())
    insertToc(
      editor,
      parsed.blocks,
      () => null,
      undefined,
      (positions) => positions.map((_, i) => i + 2),
    )
    const save = async () => {
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      return saveDocx(parsed, plan.saveBlocks)
    }
    const bytes = await save()
    if (OUT) {
      mkdirSync(OUT, { recursive: true })
      writeFileSync(join(OUT, 'toc.docx'), bytes)
    }
    const saved = await parseDocx(bytes)
    const xml = saved.internal.documentXml

    const anchors = [...xml.matchAll(/<w:hyperlink w:anchor="(_Toc\d+)"/g)].map((m) => m[1])
    expect(anchors).toHaveLength(3)
    expect(new Set(anchors).size).toBe(3)
    for (const anchor of anchors) {
      expect(xml).toContain(`PAGEREF ${anchor} \\h`)
      expect(xml).toContain(`w:name="${anchor}"`)
    }
    expect(xml).toContain('TOC \\o "1-3" \\h \\z \\u')
    expect(xml).toContain('<w:t>4</w:t>')
    expect(saved.styles.get('TOC1')?.name).toBe('toc 1')
    expect(saved.styles.get('TOC2')?.name).toBe('toc 2')

    // a repaginated document rewrites the PAGEREF result, nothing else
    const tr = editor.state.tr
    editor.state.doc.forEach((node, pos) => {
      const shown = node.attrs.fieldDisplay as { kind?: string; right?: string } | null
      if (shown?.kind === 'tocLine' && shown.right === '2')
        tr.setNodeAttribute(pos, 'fieldDisplay', { ...shown, right: '9' })
    })
    editor.view.dispatch(tr)
    const repaged = (await parseDocx(await save())).internal.documentXml
    expect(repaged).toContain('<w:t>9</w:t></w:r><w:r><w:rPr><w:noProof/></w:rPr><w:fldChar')
    expect(repaged).not.toContain('<w:t>2</w:t>')

    editor.commands.undo()
    editor.commands.undo()
    expect(JSON.stringify(editor.getJSON())).toBe(before)
    editor.destroy()
  })
})
