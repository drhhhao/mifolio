import { describe, expect, it } from 'vitest'
import { createBlankPptx, insertBlankSlide, openPptx, readHeaderFooter } from '@mifolio/pptx-engine'
import { applyEditParagraphs, runTxn } from '../src/index'

describe('Phase 2A pptx-ops fixes', () => {
  it('E-M6: applyEditParagraphs clears direct formatting when clearFormat is true', () => {
    const oldParas = [
      {
        runs: [
          {
            text: 'Hello',
            bold: true,
            italic: true,
            underline: true,
            fontSize: 32,
            fontFamily: 'Impact',
            color: '#FF0000',
            lang: 'en-US',
            hyperlink: 'https://example.com',
          },
        ],
      },
    ]
    const next = applyEditParagraphs(oldParas, [
      {
        srcPara: 0,
        runs: [{ text: 'Hello', srcRun: 0, clearFormat: true }],
      },
    ])
    const run = next[0]!.runs[0]!
    expect(run.clearDirectFormat).toBe(true)
    expect(run.bold).toBeUndefined()
    expect(run.italic).toBeUndefined()
    expect(run.underline).toBeUndefined()
    expect(run.fontSize).toBeUndefined()
    expect(run.fontFamily).toBeUndefined()
    expect(run.color).toBeUndefined()
    expect(run.lang).toBe('en-US')
    expect(run.hyperlink).toBe('https://example.com')
  })

  it('D-M8: applyHeaderFooter op supports hideOnTitle and slideIndexes', async () => {
    const opened = await openPptx(await createBlankPptx({ lang: 'en', firstSlide: 'title' }))
    insertBlankSlide(opened, 0)
    insertBlankSlide(opened, 1)

    runTxn(opened, {
      ops: [
        {
          op: 'applyHeaderFooter',
          settings: {
            footer: 'Deck Footer',
            slideNum: true,
            date: null,
            hideOnTitle: true,
          },
        },
      ],
    })
    expect(readHeaderFooter(opened.deck.slides[0]!)).toEqual({
      footer: null,
      slideNum: false,
      date: null,
    })
    expect(readHeaderFooter(opened.deck.slides[1]!).footer).toBe('Deck Footer')
    expect(readHeaderFooter(opened.deck.slides[2]!).footer).toBe('Deck Footer')

    runTxn(opened, {
      ops: [
        {
          op: 'applyHeaderFooter',
          settings: {
            footer: 'Slide 2 Only',
            slideNum: false,
            date: null,
          },
          slideIndexes: [1],
        },
      ],
    })
    expect(readHeaderFooter(opened.deck.slides[1]!).footer).toBe('Slide 2 Only')
    expect(readHeaderFooter(opened.deck.slides[2]!).footer).toBe('Deck Footer')
  })
})
