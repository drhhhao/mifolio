/**
 * Rich content copied from Word (markup as Word itself writes it): lists stay
 * lists without their typed-out markers, standard colors and highlights stay,
 * and cell shading comes along.
 */
import { Editor } from '@tiptap/core'
import { DOMParser as PmDOMParser } from '@tiptap/pm/model'
import { describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { inlineCellFills, pushDownWebInlineStyles } from '../src/renderer/editor/paste-web-html'
import { stripConditionalBlocks, wordListsToHtml } from '../src/renderer/editor/paste-word-lists'

const item = (level: number, marker: string, text: string) =>
  `<p class=MsoListParagraphCxSpMiddle style='margin-left:22.0pt;text-indent:-22.0pt;\nmso-list:l0 level${level} lfo1'><!--[if !supportLists]--><span\nlang=EN-US style='font-family:Wingdings'><span style='mso-list:Ignore'>${marker}<span\nstyle='font:7.0pt "Times New Roman"'>&nbsp; </span></span></span><!--[endif]--><span lang=EN-US>${text}</span></p>\n\n`

const HTML =
  `<p class=MsoNormal><span style='color:red'>red</span> and ` +
  `<span style='background:yellow;mso-highlight:yellow'>lit</span></p>\n\n` +
  item(1, 'l', 'First') +
  item(2, 'n', 'Inner') +
  item(1, 'l', 'Second') +
  item(1, '1.', 'Step') +
  item(1, '2.', 'Next') +
  `<p class=MsoNormal>After</p>`

describe('paste from Word', () => {
  it('drops hidden conditional blocks without taking the text before them', () => {
    const html =
      '<p><!--[if !supportLists]-->1.<!--[endif]--> Kept text</p>' +
      '<!--[if gte vml 1]><v:shape></v:shape><![endif]--><p>After</p>'
    expect(stripConditionalBlocks(html)).toBe(
      '<p><!--[if !supportLists]-->1.<!--[endif]--> Kept text</p><p>After</p>',
    )
  })

  it('rebuilds lists and keeps colors and highlights', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    const html = pushDownWebInlineStyles(inlineCellFills(wordListsToHtml(HTML)))
    const dom = new window.DOMParser().parseFromString(html, 'text/html')
    const doc = PmDOMParser.fromSchema(editor.schema).parse(dom.body)

    expect(
      doc.content.content.map((n) =>
        n.type.name === 'docListItem'
          ? `${n.attrs.kind} ${n.attrs.ilvl} ${n.textContent}`
          : n.textContent,
      ),
    ).toEqual([
      'red and lit',
      'bullet 0 First',
      'bullet 1 Inner',
      'bullet 0 Second',
      'ordered 0 Step',
      'ordered 0 Next',
      'After',
    ])
    const style = (index: number) => doc.child(0).child(index).marks[0]?.attrs
    expect(style(0)).toMatchObject({ color: 'FF0000' })
    expect(style(2)).toMatchObject({ highlight: 'yellow' })
    editor.destroy()
  })
})
