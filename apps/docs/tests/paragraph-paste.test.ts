/**
 * Word keeps paragraph styles with their marks: whole paragraphs pasted at a
 * paragraph start stay what they were, and Enter at the start of a heading
 * opens a heading above it.
 */
import { Editor } from '@tiptap/core'
import { afterEach, describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'

const editors: Editor[] = []
afterEach(() => editors.splice(0).forEach((e) => e.destroy()))

function open(): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docHeading',
          attrs: { level: 1, styleId: 'Heading1', docxIndex: 0 },
          content: [{ type: 'text', text: 'Title' }],
        },
        { type: 'docParagraph', content: [{ type: 'text', text: 'Second' }] },
        { type: 'docParagraph', content: [{ type: 'text', text: 'Third' }] },
      ],
    } as never,
  })
  editors.push(editor)
  return editor
}

const shape = (editor: Editor) =>
  editor.state.doc.content.content.map(
    (n) => `${n.type.name === 'docHeading' ? 'H' : 'p'}:${n.textContent}`,
  )

const start = (editor: Editor, index: number) => {
  let pos = 1
  for (let i = 0; i < index; i++) pos += editor.state.doc.child(i).nodeSize
  return pos
}

/** copy the range as the clipboard would carry it, paste it at `at` */
function copyPaste(editor: Editor, from: number, to: number, at: number) {
  editor.commands.setTextSelection({ from, to })
  const { dom } = editor.view.serializeForClipboard(editor.state.selection.content())
  editor.commands.setTextSelection(at)
  editor.view.pasteHTML(dom.innerHTML, new Event('paste') as ClipboardEvent)
}

describe('pasting whole paragraphs', () => {
  it('keeps the heading when a paragraph is pasted with its mark at a paragraph start', () => {
    const editor = open()
    copyPaste(editor, start(editor, 0), start(editor, 1), start(editor, 2))
    expect(shape(editor)).toEqual(['H:Title', 'p:Second', 'H:Title', 'p:Third'])
    expect(editor.state.selection.$from.parent.textContent).toBe('Third')
    expect(editor.state.selection.$from.parentOffset).toBe(0)
  })

  it('gives the text before a mid-paragraph caret the pasted paragraph mark', () => {
    const editor = open()
    copyPaste(editor, start(editor, 0), start(editor, 1), start(editor, 2) + 2)
    expect(shape(editor)).toEqual(['H:Title', 'p:Second', 'H:ThTitle', 'p:ird'])
  })

  it('leaves a copy without the paragraph mark to merge into the target', () => {
    const editor = open()
    copyPaste(editor, start(editor, 0), start(editor, 0) + 5, start(editor, 2))
    expect(shape(editor)).toEqual(['H:Title', 'p:Second', 'p:Title Third'])
  })
})

describe('Enter at the start of a heading', () => {
  it('opens an empty heading above, and the text stays the file block', () => {
    const editor = open()
    editor.commands.setTextSelection(1)
    // a real keydown: keyboardShortcut() re-maps a multi-step edit twice
    editor.view.dom.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    expect(shape(editor)).toEqual(['H:', 'H:Title', 'p:Second', 'p:Third'])
    const [above, below] = [editor.state.doc.child(0), editor.state.doc.child(1)]
    expect([above.attrs.styleId, above.attrs.level, above.attrs.docxIndex]).toEqual([
      'Heading1',
      1,
      null,
    ])
    expect(below.attrs.docxIndex).toBe(0)
    expect(editor.state.selection.$from.parent).toBe(below)
  })
})
