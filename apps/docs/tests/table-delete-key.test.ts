/** Word on a whole selected table: Delete empties the cells, Backspace removes the table. */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { CellSelection } from '@tiptap/pm/tables'
import { describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'

const cell = (text: string) => ({
  type: 'docTableCell',
  content: [{ type: 'docParagraph', content: [{ type: 'text', text }] }],
})

function makeEditor(): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docTable',
          content: [
            { type: 'docTableRow', content: [cell('a'), cell('b')] },
            { type: 'docTableRow', content: [cell('c'), cell('d')] },
          ],
        },
        { type: 'docParagraph', content: [{ type: 'text', text: 'after' }] },
      ],
    },
  })
}

const press = (editor: Editor, key: string) =>
  editor.view.dom.dispatchEvent(
    new KeyboardEvent('keydown', { key, code: key, bubbles: true, cancelable: true }),
  )

const select = (editor: Editor, kind: 'node' | 'cells') => {
  const { doc } = editor.state
  const selection =
    kind === 'node'
      ? NodeSelection.create(doc, 0)
      : CellSelection.create(doc, 2, doc.child(0).child(0).nodeSize + 1 + cellSize(editor))
  editor.view.dispatch(editor.state.tr.setSelection(selection))
}
const cellSize = (editor: Editor) => editor.state.doc.child(0).child(0).child(0).nodeSize + 1

describe('Delete and Backspace on a whole table', () => {
  for (const kind of ['node', 'cells'] as const) {
    it(`Delete clears the contents and keeps the table (${kind} selection)`, () => {
      const editor = makeEditor()
      select(editor, kind)
      press(editor, 'Delete')
      expect(editor.state.doc.child(0).type.name).toBe('docTable')
      expect(editor.state.doc.child(0).childCount).toBe(2)
      expect(editor.state.doc.textContent).toBe('after')
      press(editor, 'Delete')
      expect(editor.state.doc.child(0).type.name).toBe('docTable')
      editor.destroy()
    })

    it(`Backspace removes the table (${kind} selection)`, () => {
      const editor = makeEditor()
      select(editor, kind)
      press(editor, 'Backspace')
      expect(editor.state.doc.textContent).toBe('after')
      expect(editor.state.doc.child(0).type.name).toBe('docParagraph')
      editor.destroy()
    })
  }
})
