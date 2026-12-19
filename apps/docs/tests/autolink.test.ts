/**
 * Word AutoFormat parity: a URL followed by space or
 * Enter becomes a hyperlink; trailing punctuation stays outside; existing
 * links and non-URLs are untouched.
 */
import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import { editorExtensions, textboxSubExtensions } from '../src/renderer/editor/extensions'

const makeEditor = (text: string) =>
  new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [{ type: 'docParagraph', ...(text ? { content: [{ type: 'text', text }] } : {}) }],
    },
  })

const pressAtEnd = (editor: Editor, key: string) => {
  editor.commands.setTextSelection(editor.state.doc.content.size - 1)
  const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })
  editor.view.dom.dispatchEvent(event)
}

const pressKey = (editor: Editor, key: string) => {
  const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })
  editor.view.dom.dispatchEvent(event)
}

const linkOf = (editor: Editor) => {
  const found: { href: string; from: number; to: number }[] = []
  editor.state.doc.descendants((node, pos) => {
    const mark = node.marks.find((m) => m.type.name === 'link')
    if (mark) found.push({ href: mark.attrs.href as string, from: pos, to: pos + node.nodeSize })
  })
  return found.at(-1) ?? null
}

describe('auto-link on delimiter (r151)', () => {
  it('linkifies a pasted/typed https URL on Enter', () => {
    const editor = makeEditor('see https://example.com/page')
    pressAtEnd(editor, 'Enter')
    expect(linkOf(editor)?.href).toBe('https://example.com/page')
    editor.destroy()
  })

  it('linkifies on space and keeps trailing punctuation outside', () => {
    const editor = makeEditor('see https://example.com/page.')
    pressAtEnd(editor, ' ')
    const link = linkOf(editor)
    expect(link?.href).toBe('https://example.com/page')
    editor.destroy()
  })

  it('prefixes www. links with http://', () => {
    const editor = makeEditor('go www.example.com')
    pressAtEnd(editor, 'Enter')
    expect(linkOf(editor)?.href).toBe('http://www.example.com')
    editor.destroy()
  })

  it('does not swallow an inline atom (hard break) into the URL', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            content: [
              { type: 'text', text: 'see https://example.com' },
              { type: 'hardBreak' },
              { type: 'text', text: 'tail' },
            ],
          },
        ],
      } as never,
    })
    pressAtEnd(editor, ' ')
    expect(linkOf(editor)).toBeNull()
    editor.destroy()
  })

  it('leaves plain text and existing links alone', () => {
    const plain = makeEditor('nothing to see here')
    pressAtEnd(plain, 'Enter')
    expect(linkOf(plain)).toBeNull()
    plain.destroy()

    const linked = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            content: [
              {
                type: 'text',
                text: 'https://kept.example.com',
                marks: [{ type: 'link', attrs: { href: 'https://original.example.com' } }],
              },
            ],
          },
        ],
      } as never,
    })
    pressAtEnd(linked, ' ')
    expect(linkOf(linked)?.href).toBe('https://original.example.com')
    linked.destroy()
  })

  it('linkifies email addresses with mailto: on space and Enter and excludes punctuation', () => {
    const e1 = makeEditor('contact user@example.com')
    pressAtEnd(e1, ' ')
    expect(linkOf(e1)?.href).toBe('mailto:user@example.com')
    expect(e1.state.doc.textContent).toBe('contact user@example.com ')
    e1.destroy()

    const e2 = makeEditor('send to (first.last+tag@sub.domain.co.uk).')
    pressAtEnd(e2, 'Enter')
    expect(linkOf(e2)?.href).toBe('mailto:first.last+tag@sub.domain.co.uk')
    e2.destroy()

    for (const bad of ['foo@localhost', '@example.com', 'a@b.c', 'bad.@example.com']) {
      const editor = makeEditor(bad)
      pressAtEnd(editor, ' ')
      expect(linkOf(editor), bad).toBeNull()
      editor.destroy()
    }
  })

  it('single Ctrl+Z unlinks only the auto-link mark on Space and Enter, leaving text intact', () => {
    const onSpace = makeEditor('mail user@example.com')
    pressAtEnd(onSpace, ' ')
    expect(linkOf(onSpace)?.href).toBe('mailto:user@example.com')
    expect(onSpace.commands.undo()).toBe(true)
    expect(linkOf(onSpace)).toBeNull()
    expect(onSpace.state.doc.textContent).toBe('mail user@example.com ')
    onSpace.destroy()

    const onEnter = makeEditor('visit https://example.com')
    pressAtEnd(onEnter, 'Enter')
    expect(linkOf(onEnter)?.href).toBe('https://example.com')
    expect(onEnter.state.doc.childCount).toBe(2)
    expect(onEnter.commands.undo()).toBe(true)
    expect(linkOf(onEnter)).toBeNull()
    // The URL text and newline split remain intact after the first undo
    expect(onEnter.state.doc.childCount).toBe(2)
    expect(onEnter.state.doc.firstChild?.textContent).toBe('visit https://example.com')
    onEnter.destroy()
  })

  it('immediate Backspace after Space or Enter auto-link unlinks cleanly', () => {
    const onSpace = makeEditor('see https://example.com')
    pressAtEnd(onSpace, ' ')
    expect(linkOf(onSpace)?.href).toBe('https://example.com')
    pressKey(onSpace, 'Backspace')
    expect(linkOf(onSpace)).toBeNull()
    expect(onSpace.state.doc.textContent).toBe('see https://example.com ')
    onSpace.destroy()

    const onEnter = makeEditor('email bob@example.org')
    pressAtEnd(onEnter, 'Enter')
    expect(linkOf(onEnter)?.href).toBe('mailto:bob@example.org')
    pressKey(onEnter, 'Backspace')
    expect(linkOf(onEnter)).toBeNull()
    expect(onEnter.state.doc.firstChild?.textContent).toBe('email bob@example.org')
    onEnter.destroy()
  })
})

describe('UndoRedo history depth configuration', () => {
  it('configures UndoRedo depth to 1000 in both main and textbox editors', () => {
    const mainUndo = editorExtensions.find((ext) => ext.name === 'undoRedo')
    const boxUndo = textboxSubExtensions.find((ext) => ext.name === 'undoRedo')
    expect((mainUndo?.options as { depth?: number } | undefined)?.depth).toBe(1000)
    expect((boxUndo?.options as { depth?: number } | undefined)?.depth).toBe(1000)

    // Functional check: more than the old 100-step cap (e.g. 150 distinct edits) can all be undone
    const editor = makeEditor('')
    for (let i = 0; i < 150; i++) {
      const pos = editor.state.doc.content.size - 1
      editor.view.dispatch(closeHistory(editor.state.tr.insertText('a', pos)))
    }
    expect(editor.state.doc.textContent.length).toBe(150)
    for (let i = 0; i < 150; i++) {
      expect(editor.commands.undo()).toBe(true)
    }
    expect(editor.state.doc.textContent).toBe('')
    editor.destroy()
  })
})
