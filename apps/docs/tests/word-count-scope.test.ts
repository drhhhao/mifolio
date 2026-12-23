/**
 * Word Count figures as Word reports them: paragraph marks are not characters,
 * a table of contents counts as the text it shows, and a selection is counted
 * on its own.
 */
import { Editor } from '@tiptap/core'
import { describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { documentTextForWordCount, rangeStats, textStats } from '../src/renderer/word-count'

const para = (text: string) => ({ type: 'docParagraph', content: [{ type: 'text', text }] })
const tocLine = (left: string, right: string) => ({
  type: 'docProtected',
  attrs: { blockType: 'passthrough', fieldDisplay: { kind: 'tocLine', left, right, level: 1 } },
})

describe('word count', () => {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [tocLine('Alpha beta', '3'), para('one two'), para('three')],
    } as never,
  })

  it('counts contents lines and no character for a paragraph mark', () => {
    const stats = textStats(documentTextForWordCount(editor.state.doc))
    // "Alpha", "beta", "3" from the table of contents, then the three body words
    expect(stats.words).toBe(6)
    expect(stats.charsWithSpace).toBe('Alpha beta\t3'.length + 'one two'.length + 'three'.length)
    expect(rangeStats(editor.state.doc, null)).toMatchObject({ words: 6, paragraphs: 3 })
  })

  it('counts a selection on its own', () => {
    const from = editor.state.doc.child(0).nodeSize + 1 + 4
    const to = editor.state.doc.content.size - 1
    expect(rangeStats(editor.state.doc, null, { from, to })).toMatchObject({
      words: 2,
      charsWithSpace: 'two'.length + 'three'.length,
      paragraphs: 2,
    })
  })
})
