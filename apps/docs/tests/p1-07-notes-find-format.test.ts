// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { NoteInfo } from '@genoffice/docx-engine'
import {
  domToRichParas,
  normalizeNoteHexColor,
  noteToRichParas,
  richParasToHtml,
  richParasToPlainText,
  sanitizeNoteHref,
  type RichNoteRun,
} from '../src/renderer/components/InlineNoteEditor'
import { PageFootnotes } from '../src/renderer/components/PageNoteAreas'
import {
  SPECIAL_TOKENS,
  applyReplaceFormat,
  compileFind,
  extractTextboxStories,
  findInDoc,
  searchExtraStories,
  type ExtraStoryItem,
} from '../src/renderer/editor/find'
import { editorExtensions } from '../src/renderer/editor/extensions'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

afterEach(() => {
  document.body.innerHTML = ''
  vi.restoreAllMocks()
})

describe('P1-07: Inline rich-text note serializer', () => {
  it('round-trips Bold, Italic, Underline, Font Color, Hyperlinks, and multiple paragraphs', () => {
    const richParas: RichNoteRun[][] = [
      [
        { text: 'See ' },
        { text: 'important', bold: true, italic: true, color: 'C00000' },
        { text: ' ' },
        { text: 'reference', underline: true, href: 'https://example.com/spec' },
      ],
      [{ text: 'Second paragraph note', italic: true }],
    ]
    const html = richParasToHtml(richParas)
    const host = document.createElement('div')
    host.innerHTML = html

    const parsed = domToRichParas(host)
    expect(parsed).toHaveLength(2)
    expect(parsed[0]).toEqual([
      { text: 'See ' },
      { text: 'important', bold: true, italic: true, color: 'C00000' },
      { text: ' ' },
      { text: 'reference', underline: true, href: 'https://example.com/spec' },
    ])
    expect(parsed[1]).toEqual([{ text: 'Second paragraph note', italic: true }])
    expect(richParasToPlainText(parsed)).toBe('See important reference\nSecond paragraph note')
  })

  it('normalizes RGB and short hex colors and sanitizes unsafe URLs', () => {
    expect(normalizeNoteHexColor('rgb(192, 0, 0)')).toBe('C00000')
    expect(normalizeNoteHexColor('#0f8')).toBe('00FF88')
    expect(sanitizeNoteHref('javascript:alert(1)')).toBeUndefined()
    expect(sanitizeNoteHref('example.com/doc')).toBe('https://example.com/doc')
    expect(noteToRichParas({ id: '1', text: 'Line 1\nLine 2' })).toEqual([
      [{ text: 'Line 1' }],
      [{ text: 'Line 2' }],
    ])
  })

  it('enters in-place rich-text editing on click and commits richParas on Esc via onSaveRichNote', () => {
    const onSaveRichNote = vi.fn()
    const onEdit = vi.fn()
    const notes: NoteInfo[] = [
      {
        id: 'f1',
        text: 'Initial note',
        richParas: [[{ text: 'Initial ', bold: true }, { text: 'note' }]],
      },
    ]
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    act(() => {
      root.render(
        createElement(PageFootnotes, {
          notes,
          skipIds: new Set<string>(),
          onEdit,
          onSaveRichNote,
          onDelete: vi.fn(),
        }),
      )
    })

    const noteText = host.querySelector<HTMLElement>('.page-note-text')!
    act(() => noteText.click())

    const surface = host.querySelector<HTMLElement>('.inline-note-surface')!
    expect(surface).not.toBeNull()
    surface.innerHTML =
      '<p><strong>Updated</strong> <a href="https://example.org">link</a></p><p><em>Para 2</em></p>'

    act(() => {
      surface.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })

    expect(onSaveRichNote).toHaveBeenCalledTimes(1)
    const payload = onSaveRichNote.mock.calls[0][0]
    expect(payload.id).toBe('f1')
    expect(payload.text).toBe('Updated link\nPara 2')
    expect(payload.richParas).toEqual([
      [
        { text: 'Updated', bold: true },
        { text: ' ' },
        { text: 'link', href: 'https://example.org' },
      ],
      [{ text: 'Para 2', italic: true }],
    ])
    expect(onEdit).not.toHaveBeenCalled()
    act(() => root.unmount())
  })
})

describe('P1-07: Formatting Find/Replace and Cross-Story Search', () => {
  function makeFormattedEditor(): Editor {
    return new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docHeading',
            attrs: { level: 1, styleId: 'Heading1' },
            content: [{ type: 'text', text: 'Alpha Title' }],
          },
          {
            type: 'docParagraph',
            content: [
              { type: 'text', text: 'Normal ' },
              {
                type: 'text',
                text: 'BoldAlpha',
                marks: [
                  { type: 'bold' },
                  { type: 'docTextStyle', attrs: { font: 'Georgia', color: '0070C0' } },
                ],
              },
              { type: 'text', text: ' and ' },
              {
                type: 'text',
                text: 'PlainAlpha',
                marks: [{ type: 'docTextStyle', attrs: { highlight: 'yellow' } }],
              },
            ],
          },
          {
            type: 'docProtected',
            attrs: {
              blockType: 'textbox',
              textboxes: [
                {
                  widthPx: 180,
                  heightPx: 60,
                  paras: [
                    {
                      text: 'Textbox Alpha note',
                      runs: [
                        { text: 'Textbox ' },
                        { text: 'Alpha', bold: true },
                        { text: ' note' },
                      ],
                    },
                  ],
                },
              ],
            },
          },
        ],
      },
    })
  }

  it('finds matches satisfying text + format predicates and paragraph style', () => {
    const editor = makeFormattedEditor()
    const opts = {
      matchCase: false,
      wholeWord: false,
      format: { bold: true, fontFamily: 'Georgia', color: '#0070c0' },
    }
    const compiled = compileFind('Alpha', opts)
    expect(compiled.ok).toBe(true)
    if (!compiled.ok) return
    const hits = findInDoc(editor.state.doc, compiled.query, opts)
    expect(hits.map((h) => h.text)).toEqual(['Alpha'])
    expect(hits[0].blockText).toContain('BoldAlpha')

    // Paragraph style predicate: Heading1 only
    const hOpts = { matchCase: false, wholeWord: false, format: { paragraphStyle: 'Heading1' } }
    const hComp = compileFind('Alpha', hOpts)
    expect(hComp.ok).toBe(true)
    if (!hComp.ok) return
    const hHits = findInDoc(editor.state.doc, hComp.query, hOpts)
    expect(hHits).toHaveLength(1)
    expect(hHits[0].blockText).toBe('Alpha Title')
    editor.destroy()
  })

  it('supports format-only Find (empty text) and format-only Replace (e.g. Bold -> Italic Red)', () => {
    const editor = makeFormattedEditor()
    const findOpts = { matchCase: false, wholeWord: false, format: { bold: true } }
    const compiled = compileFind('', findOpts)
    expect(compiled.ok).toBe(true)
    if (!compiled.ok) return
    expect(compiled.query.formatOnly).toBe(true)

    const hits = findInDoc(editor.state.doc, compiled.query, findOpts)
    expect(hits.map((h) => h.text)).toEqual(['BoldAlpha'])

    // Apply format-only replace: remove bold, add italic + red color
    const tr = editor.state.tr
    applyReplaceFormat(tr, editor.state.schema, hits[0].from, hits[0].to, {
      bold: false,
      italic: true,
      color: 'FF0000',
    })
    editor.view.dispatch(tr)

    // Bold search now returns 0; Italic + Red search returns 'BoldAlpha' (text preserved!)
    expect(findInDoc(editor.state.doc, compiled.query, findOpts)).toHaveLength(0)
    const afterOpts = {
      matchCase: false,
      wholeWord: false,
      format: { italic: true, color: 'FF0000' },
    }
    const afterComp = compileFind('', afterOpts)
    expect(afterComp.ok).toBe(true)
    if (!afterComp.ok) return
    const afterHits = findInDoc(editor.state.doc, afterComp.query, afterOpts)
    expect(afterHits.map((h) => h.text)).toEqual(['BoldAlpha'])
    editor.destroy()
  })

  it('supports all Word Special tokens (^p, ^t, ^l, ^s, ^#, ^$, ^w)', () => {
    expect(SPECIAL_TOKENS.map((t) => t.code)).toEqual(['^p', '^t', '^l', '^s', '^#', '^$', '^w'])
    for (const tok of SPECIAL_TOKENS) {
      const pattern = tok.code === '^p' ? '^pStart' : tok.code
      const compiled = compileFind(pattern, { matchCase: false, wholeWord: false, mode: 'literal' })
      expect(compiled.ok).toBe(true)
    }
  })

  it('scans headers, footers, footnotes, endnotes, and textboxes via searchExtraStories', () => {
    const editor = makeFormattedEditor()
    const tbStories = extractTextboxStories(editor.state.doc)
    expect(tbStories).toHaveLength(1)

    const stories: ExtraStoryItem[] = [
      {
        story: 'header',
        storyId: 'default',
        label: 'Header',
        paragraphs: [{ text: 'Alpha Header' }],
      },
      {
        story: 'footer',
        storyId: 'default',
        label: 'Footer',
        paragraphs: [{ text: 'Footer Alpha' }],
      },
      {
        story: 'footnote',
        storyId: '1',
        label: 'Footnote 1',
        paragraphs: [
          { text: 'See Alpha', runs: [{ text: 'See ' }, { text: 'Alpha', bold: true }] },
        ],
      },
      { story: 'endnote', storyId: '1', label: 'Endnote i', paragraphs: [{ text: 'End Alpha' }] },
      ...tbStories,
    ]
    const opts = { matchCase: false, wholeWord: false }
    const compiled = compileFind('Alpha', opts)
    expect(compiled.ok).toBe(true)
    if (!compiled.ok) return

    const hits = searchExtraStories(stories, compiled.query, opts)
    expect(hits.map((h) => h.story)).toEqual(['header', 'footer', 'footnote', 'endnote', 'textbox'])

    // Format filter across stories: only bold Alpha in footnote & textbox
    const boldOpts = { matchCase: false, wholeWord: false, format: { bold: true } }
    const boldComp = compileFind('Alpha', boldOpts)
    expect(boldComp.ok).toBe(true)
    if (!boldComp.ok) return
    const boldHits = searchExtraStories(stories, boldComp.query, boldOpts)
    expect(boldHits.map((h) => h.story)).toEqual(['footnote', 'textbox'])
    editor.destroy()
  })
})
