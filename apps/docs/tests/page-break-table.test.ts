/**
 * Word in a table: Ctrl+Enter splits the table around a real page break,
 * Ctrl+Shift+Enter splits the table.
 */
import { Editor } from '@tiptap/core'
import { describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { insertColumnBreak, insertPageBreak } from '../src/renderer/editor/page-break'

const cell = (text: string) => ({
  type: 'docTableCell',
  content: [{ type: 'docParagraph', content: [{ type: 'text', text }] }],
})
const row = (...texts: string[]) => ({ type: 'docTableRow', content: texts.map(cell) })

function makeEditor(): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [{ type: 'docTable', content: [row('a1', 'b1'), row('a2', 'b2')] }],
    },
  })
}

/** caret into the cell holding `text` */
function caret(editor: Editor, text: string) {
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (pos < 0 && node.isText && node.text === text) pos = at + 1
    return pos < 0
  })
  editor.commands.setTextSelection(pos)
}

const shape = (editor: Editor) =>
  editor.state.doc.content.content.map((n) =>
    n.type.name === 'docTable'
      ? `table:${n.childCount}`
      : n.childCount && n.child(0).attrs.pageBreak
        ? 'break'
        : 'p',
  )

describe('breaks inside a table', () => {
  it('Ctrl+Enter splits the table and puts the page break between', () => {
    const editor = makeEditor()
    caret(editor, 'a2')
    insertPageBreak(editor)
    expect(shape(editor).slice(0, 3)).toEqual(['table:1', 'break', 'table:1'])
    expect(editor.state.selection.$from.parent.textContent).toBe('a2')
    editor.commands.undo()
    expect(shape(editor)[0]).toBe('table:2')
    editor.destroy()
  })

  it('Ctrl+Enter in the first row breaks the page above the table', () => {
    const editor = makeEditor()
    caret(editor, 'a1')
    insertPageBreak(editor)
    expect(shape(editor).slice(0, 2)).toEqual(['break', 'table:2'])
    expect(editor.state.selection.$from.parent.textContent).toBe('a1')
    editor.destroy()
  })

  it('Ctrl+Shift+Enter splits the table instead of typing a column break', () => {
    const editor = makeEditor()
    caret(editor, 'a2')
    insertColumnBreak(editor)
    expect(shape(editor).slice(0, 3)).toEqual(['table:1', 'p', 'table:1'])
    expect(editor.state.doc.textContent).toBe('a1b1a2b2')
    editor.destroy()
  })
})
