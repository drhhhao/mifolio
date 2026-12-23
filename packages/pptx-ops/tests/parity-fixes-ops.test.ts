/**
 * Regression tests for Office <-> Mifolio Slides parity fixes (pptx-ops).
 */
import { describe, expect, it } from 'vitest'
import { createBlankPptx, openPptx, type TextElement } from '@mifolio/pptx-engine'
import { applyEditParagraphs } from '../src/edit-text'
import { runTxn } from '../src/index'

describe('Slides parity fixes (pptx-ops)', () => {
  it('E-L8: newly typed English text in a zh-CN empty placeholder gets lang="en-US" altLang="zh-CN"', () => {
    const oldParas = [{ runs: [{ text: '', lang: 'zh-CN', altLang: 'en-US' }] }]
    const en = applyEditParagraphs(oldParas, [{ runs: [{ text: 'My Title' }] }])
    expect(en[0]!.runs[0]!.lang).toBe('en-US')
    expect(en[0]!.runs[0]!.altLang).toBe('zh-CN')

    const zh = applyEditParagraphs(oldParas, [{ runs: [{ text: '中文标题' }] }])
    expect(zh[0]!.runs[0]!.lang).toBe('zh-CN')
    expect(zh[0]!.runs[0]!.altLang).toBe('en-US')
  })

  it('E-H1 / E-M8: addElement with themeStyle materializes resolved theme fill, stroke, and font', async () => {
    const opened = await openPptx(await createBlankPptx({ lang: 'zh-CN', firstSlide: 'blank' }))
    const r = runTxn(opened, {
      ops: [
        {
          op: 'addElement',
          target: { slide: 0 },
          kind: 'rect',
          offset: { x: 914400, y: 914400, cx: 914400, cy: 914400 },
          themeStyle: true,
        },
        {
          op: 'addElement',
          target: { slide: 0 },
          kind: 'textbox',
          offset: { x: 2000000, y: 914400, cx: 1828800, cy: 457200 },
          themeStyle: true,
        },
      ],
    })
    expect(r.applied).toBe(true)
    const rect = opened.deck.slides[0]!.elements[0] as TextElement
    const tb = opened.deck.slides[0]!.elements[1] as TextElement
    expect(rect.fill).toMatchObject({ type: 'solid', color: '#156082' })
    expect(rect.stroke).toBeDefined()
    expect(rect.text?.anchor).toBe('middle')
    expect(rect.text?.paragraphs[0]?.runs[0]?.fontFamily).toBe('等线')
    expect(tb.text?.paragraphs[0]?.runs[0]?.fontFamily).toBe('等线')
  })
})
