import { Editor } from '@tiptap/core'
import { AllSelection } from '@tiptap/pm/state'
import { describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  applyPainterFormat,
  pickUpPainterFormat,
  type PainterFormat,
} from '../src/renderer/components/ribbon-painter'

const para = (text: string) => ({
  type: 'docParagraph',
  attrs: {},
  content: [{ type: 'text', text }],
})

const HEADING: PainterFormat = {
  marks: [],
  block: { type: 'docHeading', attrs: { level: 1, styleId: 'Heading1' } },
}

const types = (editor: Editor) => editor.state.doc.content.content.map((n) => n.type.name)

describe('format painter undo grouping', () => {
  it('undoes quick strokes on neighbouring paragraphs one at a time', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [para('alpha one'), para('beta two'), para('gamma')],
      } as never,
    })
    applyPainterFormat(editor, HEADING, 1, 6, 1)
    applyPainterFormat(editor, HEADING, 12, 16, 12)
    expect(types(editor)).toEqual(['docHeading', 'docHeading', 'docParagraph'])
    editor.commands.undo()
    expect(types(editor)).toEqual(['docHeading', 'docParagraph', 'docParagraph'])
    editor.commands.undo()
    expect(types(editor)).toEqual(['docParagraph', 'docParagraph', 'docParagraph'])
    editor.destroy()
  })
})

describe('format painter character-only vs paragraph-copy distinction', () => {
  function createStyledDoc(): Editor {
    return new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            attrs: {
              align: 'right',
              indentLeft: 720,
              spaceBefore: 240,
              borders: 'b',
            },
            content: [
              {
                type: 'text',
                text: 'alpha ',
                marks: [
                  { type: 'bold' },
                  { type: 'italic' },
                  {
                    type: 'docTextStyle',
                    attrs: { color: '#C00000', highlight: 'yellow', sizeHalfPoints: 28 },
                  },
                ],
              },
              { type: 'text', text: 'omega' },
            ],
          },
          {
            type: 'docHeading',
            attrs: {
              level: 2,
              styleId: 'Heading2',
              align: 'center',
              indentLeft: 360,
              spaceBefore: 120,
              borders: 't',
            },
            content: [{ type: 'text', text: 'target heading' }],
          },
        ],
      } as never,
    })
  }

  it('partial word pick sets includeParagraph=false and copies only character marks', () => {
    const editor = createStyledDoc()
    try {
      // Select only "alpha" inside "alpha omega" (partial single-paragraph selection)
      editor.commands.setTextSelection({ from: 1, to: 6 })
      const fmt = pickUpPainterFormat(editor)
      expect(fmt.includeParagraph).toBe(false)
      expect(fmt.block).toBeNull()
      expect(fmt.marks.map((m) => m.type)).toEqual(
        expect.arrayContaining(['bold', 'italic', 'docTextStyle']),
      )

      // Brush "target" inside the Heading 2 block
      const headingStart = editor.state.doc.child(0).nodeSize + 1
      applyPainterFormat(editor, fmt, headingStart, headingStart + 6, null)

      const second = editor.state.doc.child(1)
      // Block formatting of the target heading stays completely untouched
      expect(second.type.name).toBe('docHeading')
      expect(second.attrs.level).toBe(2)
      expect(second.attrs.align).toBe('center')
      expect(second.attrs.indentLeft).toBe(360)
      expect(second.attrs.spaceBefore).toBe(120)
      expect(second.attrs.borders).toBe('t')

      // Character marks were transferred to the brushed run
      const firstRunMarks = second.child(0).marks
      expect(firstRunMarks.some((m) => m.type.name === 'bold')).toBe(true)
      expect(firstRunMarks.some((m) => m.type.name === 'italic')).toBe(true)
      const ts = firstRunMarks.find((m) => m.type.name === 'docTextStyle')
      expect(ts?.attrs.color).toBe('#C00000')
      expect(ts?.attrs.highlight).toBe('yellow')
      expect(ts?.attrs.sizeHalfPoints).toBe(28)
    } finally {
      editor.destroy()
    }
  })

  it('collapsed caret pick sets includeParagraph=true and copies both character and paragraph formatting', () => {
    const editor = createStyledDoc()
    try {
      // Collapsed caret inside "alpha"
      editor.commands.setTextSelection(3)
      const fmt = pickUpPainterFormat(editor)
      expect(fmt.includeParagraph).toBe(true)
      expect(fmt.block?.type).toBe('docParagraph')
      expect(fmt.block?.attrs.align).toBe('right')
      expect(fmt.block?.attrs.indentLeft).toBe(720)
      expect(fmt.block?.attrs.spaceBefore).toBe(240)
      expect(fmt.block?.attrs.borders).toBe('b')

      const headingStart = editor.state.doc.child(0).nodeSize + 1
      applyPainterFormat(editor, fmt, headingStart, headingStart + 6, null)

      const second = editor.state.doc.child(1)
      expect(second.type.name).toBe('docParagraph')
      expect(second.attrs.align).toBe('right')
      expect(second.attrs.indentLeft).toBe(720)
      expect(second.attrs.spaceBefore).toBe(240)
      expect(second.attrs.borders).toBe('b')
      expect(second.child(0).marks.some((m) => m.type.name === 'bold')).toBe(true)
    } finally {
      editor.destroy()
    }
  })

  it('full paragraph, multi-paragraph, and AllSelection picks set includeParagraph=true', () => {
    const editor = createStyledDoc()
    try {
      const p0End = editor.state.doc.child(0).nodeSize - 1
      // Full paragraph selection ("alpha omega")
      editor.commands.setTextSelection({ from: 1, to: p0End })
      const fullFmt = pickUpPainterFormat(editor)
      expect(fullFmt.includeParagraph).toBe(true)
      expect(fullFmt.block?.type).toBe('docParagraph')

      // Multi-paragraph selection spanning paragraph 0 into heading 1
      editor.commands.setTextSelection({ from: 2, to: p0End + 5 })
      const multiFmt = pickUpPainterFormat(editor)
      expect(multiFmt.includeParagraph).toBe(true)
      expect(multiFmt.block?.type).toBe('docParagraph')

      // AllSelection
      editor.view.dispatch(editor.state.tr.setSelection(new AllSelection(editor.state.doc)))
      const allFmt = pickUpPainterFormat(editor)
      expect(allFmt.includeParagraph).toBe(true)
      expect(allFmt.block?.type).toBe('docParagraph')
    } finally {
      editor.destroy()
    }
  })
})
