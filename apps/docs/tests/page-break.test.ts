/**
 * Word Ctrl+Enter parity: a real break character in a paragraph of its own,
 * between the halves of the paragraph split at the caret.
 */
import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { insertPageBreak } from '../src/renderer/editor/page-break'

const makeEditor = (text: string) =>
  new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [{ type: 'docParagraph', content: [{ type: 'text', text }] }],
    },
  })

const expectBreakParagraph = (node: PmNode) => {
  expect(node.childCount).toBe(1)
  expect(node.child(0).type.name).toBe('hardBreak')
  expect(node.child(0).attrs.pageBreak).toBe(true)
}

describe('insertPageBreak (r154)', () => {
  it('mid-paragraph: splits and puts a break paragraph between the halves', () => {
    const editor = makeEditor('hello world')
    editor.commands.setTextSelection(7) // before "world"
    insertPageBreak(editor)
    const { doc } = editor.state
    expect(doc.childCount).toBe(3)
    expect(doc.child(0).textContent).toBe('hello ')
    expectBreakParagraph(doc.child(1))
    expect(doc.child(2).textContent).toBe('world')
    expect(doc.child(2).attrs.pageBreakBefore).toBeFalsy()
    expect(editor.state.selection.$from.parent).toBe(doc.child(2))
    expect(editor.state.selection.$from.parentOffset).toBe(0)
    editor.destroy()
  })

  it('document start: the break paragraph goes in front', () => {
    const editor = makeEditor('world')
    editor.commands.setTextSelection(1)
    insertPageBreak(editor)
    const { doc } = editor.state
    expect(doc.childCount).toBe(2)
    expectBreakParagraph(doc.child(0))
    expect(doc.child(1).textContent).toBe('world')
    expect(editor.state.selection.$from.parent).toBe(doc.child(1))
    editor.destroy()
  })

  it('paragraph start elsewhere: the break paragraph goes between the two', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          { type: 'docParagraph', content: [{ type: 'text', text: 'hello' }] },
          { type: 'docParagraph', content: [{ type: 'text', text: 'world' }] },
        ],
      },
    })
    editor.commands.setTextSelection(8) // start of "world"
    insertPageBreak(editor)
    const { doc } = editor.state
    expect(doc.childCount).toBe(3)
    expectBreakParagraph(doc.child(1))
    expect(doc.child(2).textContent).toBe('world')
    expect(doc.child(2).attrs.pageBreakBefore).toBeFalsy()
    editor.destroy()
  })

  it('mid-paragraph: one undo reverts the whole break', () => {
    const editor = makeEditor('hello world')
    editor.commands.setTextSelection(7)
    insertPageBreak(editor)
    editor.commands.undo()
    const { doc } = editor.state
    expect(doc.childCount).toBe(1)
    expect(doc.child(0).textContent).toBe('hello world')
    expect(doc.child(0).attrs.pageBreakBefore).toBeFalsy()
    editor.destroy()
  })

  it('backspace from the second half removes the break and nothing else', () => {
    const editor = makeEditor('hello world')
    editor.commands.setTextSelection(7)
    insertPageBreak(editor)
    editor.commands.joinBackward()
    editor.commands.deleteRange({
      from: editor.state.selection.from - 1,
      to: editor.state.selection.from,
    })
    editor.commands.joinBackward()
    const { doc } = editor.state
    expect(doc.childCount).toBe(1)
    expect(doc.textContent).toBe('hello world')
    expect(doc.child(0).content.content.every((n) => n.isText)).toBe(true)
    editor.destroy()
  })

  it('paragraph end: break paragraph, then an empty line for what follows', () => {
    const editor = makeEditor('hello')
    editor.commands.setTextSelection(6)
    insertPageBreak(editor)
    const { doc } = editor.state
    expect(doc.childCount).toBe(3)
    expect(doc.child(0).textContent).toBe('hello')
    expectBreakParagraph(doc.child(1))
    expect(doc.child(2).childCount).toBe(0)
    editor.destroy()
  })
})
