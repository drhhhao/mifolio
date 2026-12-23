import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { buildBlankDocx, generateTableModelXml, parseDocx, saveDocx } from '@mifolio/docx-engine'
import { insertTableAt } from '../src/renderer/components/ribbon-tabs'
import { parseHtmlFragment } from '../src/renderer/ai/protocol'
import { blocksToPmDoc, pmDocToSavePlan, pmTableToModel } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import type { PmNode } from '../src/renderer/editor/convert'

async function openBlank() {
  const parsed = await parseDocx(await buildBlankDocx())
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
}

const cellParagraphs = (table: PmNode): PmNode[] =>
  (table.content ?? []).flatMap((row) =>
    (row.content ?? []).flatMap((cell) =>
      (cell.content ?? []).filter((n) => n.type === 'docParagraph'),
    ),
  )

function expectWordLook(table: PmNode) {
  const borders = table.attrs?.borders as Record<string, { style: string; szEighths: number }>
  for (const side of ['top', 'bottom', 'left', 'right', 'insideH', 'insideV'])
    expect(borders[side]).toMatchObject({ style: 'single', szEighths: 4 })
  for (const row of table.content ?? [])
    for (const cell of row.content ?? []) expect(cell.attrs?.vAlign).toBe('center')
  const paras = cellParagraphs(table)
  expect(paras.length).toBeGreaterThan(0)
  for (const p of paras) expect(p.attrs).toMatchObject({ spaceAfter: 0, lineSpacing: 1 })
  const xml = generateTableModelXml(pmTableToModel(table))
  expect(xml).toContain('<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>')
  expect(xml).toContain('<w:vAlign w:val="center"/>')
  // the lines are the Table Grid style's, not direct formatting
  expect(xml).toContain('<w:tblStyle w:val="TableGrid"/>')
  expect(xml).not.toContain('<w:tblBorders>')
}

describe('new tables look like Word Insert Table', () => {
  it('saving defines Table Grid in a document that lacks it', async () => {
    const parsed = await parseDocx(await buildBlankDocx())
    const editor = await openBlank()
    insertTableAt(editor, 2, 2)
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const bytes = await saveDocx(parsed, plan.saveBlocks)
    const saved = await parseDocx(bytes)
    expect(saved.styles.get('TableGrid')?.name).toBe('Table Grid')
    editor.destroy()
  })

  it('ribbon insert: single borders, cell paragraphs at single spacing with no space after', async () => {
    const editor = await openBlank()
    insertTableAt(editor, 2, 3)
    expectWordLook(editor.state.doc.firstChild!.toJSON() as PmNode)
  })

  it('AI <table> fragment: same look, header row keeps bold + fill', () => {
    const [table] = parseHtmlFragment(
      '<table><tr><th>Item</th><th>Plan</th></tr><tr><td>Day 1</td><td>Museum</td></tr></table>',
      { bullet: null, ordered: null },
    )
    expectWordLook(table)
    const header = table.content![0].content![0]
    expect(header.type).toBe('docTableHeader')
    expect(header.attrs?.fill).toBe('F2F2F2')
    expect(header.content![0].content![0].marks?.some((m) => m.type === 'bold')).toBe(true)
  })
})
