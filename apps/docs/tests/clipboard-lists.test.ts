/**
 * Copying from the document: list items go on the clipboard as real lists (so
 * Word shows bullets and numbers) and paste back as the items they were.
 */
import { Editor } from '@tiptap/core'
import { AllSelection } from '@tiptap/pm/state'
import { describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'

const item = (kind: 'bullet' | 'ordered', ilvl: number, text: string) => ({
  type: 'docListItem',
  attrs: { kind, numId: kind === 'bullet' ? '1' : '2', ilvl },
  content: [{ type: 'text', text }],
})

describe('list items on the clipboard', () => {
  it('are written as nested lists and read back unchanged', () => {
    const open = (content?: unknown) =>
      new Editor({
        element: document.createElement('div'),
        extensions: editorExtensions,
        ...(content ? { content: content as never } : {}),
      })
    const source = open({
      type: 'doc',
      content: [item('bullet', 0, 'One'), item('bullet', 1, 'Inner'), item('ordered', 0, 'Step')],
    })
    source.view.dispatch(source.state.tr.setSelection(new AllSelection(source.state.doc)))
    const { dom } = source.view.serializeForClipboard(source.state.selection.content())
    expect([...dom.querySelectorAll('li')].map((li) => li.parentElement!.tagName)).toEqual([
      'UL',
      'UL',
      'OL',
    ])
    expect(dom.querySelector('ul > ul > li')?.textContent).toBe('Inner')

    const target = open()
    target.view.pasteHTML(dom.innerHTML, new Event('paste') as ClipboardEvent)
    const pasted = target.state.doc.content.content
      .filter((n) => n.type.name === 'docListItem')
      .map((n) => [n.attrs.kind, n.attrs.ilvl, n.textContent])
    expect(pasted).toEqual([
      ['bullet', 0, 'One'],
      ['bullet', 1, 'Inner'],
      ['ordered', 0, 'Step'],
    ])
    source.destroy()
    target.destroy()
  })
})
