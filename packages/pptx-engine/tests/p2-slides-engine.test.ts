import { describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  applyHeaderFooter,
  createBlankPptx,
  insertBlankSlide,
  openPptx,
  readHeaderFooter,
  savePptx,
  saveShowToFile,
  type TextElement,
} from '../src/index'
import { isTitleSlide } from '../src/headerfooter'
import { packageKind } from '../src/package-kind'

describe('Phase 2A pptx-engine fixes', () => {
  it('D-M8: applyHeaderFooter supports hideOnTitle and per-slide scope', async () => {
    const bytes = await createBlankPptx({ lang: 'zh', firstSlide: 'title' })
    const opened = await openPptx(bytes)
    // Slide 0 is Title Slide (layout type="title"); insert slide 1 (Title and Content) and slide 2
    insertBlankSlide(opened, 0)
    insertBlankSlide(opened, 1)
    expect(opened.deck.slides.length).toBe(3)
    expect(isTitleSlide(opened, opened.deck.slides[0]!)).toBe(true)
    expect(isTitleSlide(opened, opened.deck.slides[1]!)).toBe(false)

    // Apply to All with hideOnTitle = true
    const changed = applyHeaderFooter(opened, {
      footer: 'Confidential',
      slideNum: true,
      date: '2026-12-22',
      hideOnTitle: true,
    })
    expect(changed).toBe(true)

    const hf0 = readHeaderFooter(opened.deck.slides[0]!)
    const hf1 = readHeaderFooter(opened.deck.slides[1]!)
    const hf2 = readHeaderFooter(opened.deck.slides[2]!)
    expect(hf0).toEqual({ footer: null, slideNum: false, date: null })
    expect(hf1).toEqual({ footer: 'Confidential', slideNum: true, date: '2026-12-22' })
    expect(hf2).toEqual({ footer: 'Confidential', slideNum: true, date: '2026-12-22' })

    // Re-open saved bytes to confirm XML persistence
    const roundTripped = await openPptx(await savePptx(opened))
    expect(readHeaderFooter(roundTripped.deck.slides[0]!)).toEqual({
      footer: null,
      slideNum: false,
      date: null,
    })
    expect(readHeaderFooter(roundTripped.deck.slides[1]!).footer).toBe('Confidential')
    expect(readHeaderFooter(roundTripped.deck.slides[1]!).slideNum).toBe(true)

    // Apply to current slide only (slide 2) with different footer
    const singleChanged = applyHeaderFooter(
      roundTripped,
      { footer: 'Only Slide 3', slideNum: false, date: null },
      [2],
    )
    expect(singleChanged).toBe(true)
    expect(readHeaderFooter(roundTripped.deck.slides[1]!).footer).toBe('Confidential')
    expect(readHeaderFooter(roundTripped.deck.slides[2]!)).toEqual({
      footer: 'Only Slide 3',
      slideNum: false,
      date: null,
    })

    // First apply to all including title slide, then re-apply with hideOnTitle = true removes title footer
    applyHeaderFooter(roundTripped, { footer: 'Shown Everywhere', slideNum: true, date: null })
    expect(readHeaderFooter(roundTripped.deck.slides[0]!).footer).toBe('Shown Everywhere')
    applyHeaderFooter(roundTripped, {
      footer: 'Shown Everywhere',
      slideNum: true,
      date: null,
      hideOnTitle: true,
    })
    expect(readHeaderFooter(roundTripped.deck.slides[0]!)).toEqual({
      footer: null,
      slideNum: false,
      date: null,
    })
  })

  it('E-M6: clearDirectFormat strips direct rPr formatting while preserving lang and text', async () => {
    const bytes = await createBlankPptx({ lang: 'en', firstSlide: 'title' })
    const opened = await openPptx(bytes)
    const slide = opened.deck.slides[0]!
    const titleEl = slide.elements.find((e) => e.type === 'text') as TextElement
    expect(titleEl).toBeDefined()

    // First write direct bold/italic/underline/size/color
    titleEl.text = {
      paragraphs: [
        {
          runs: [
            {
              text: 'Styled',
              bold: true,
              italic: true,
              underline: true,
              fontSize: 36,
              color: '#FF0000',
              lang: 'en-US',
            },
          ],
        },
      ],
    }
    titleEl.dirty = true
    const styledBytes = await savePptx(opened)
    const reopened = await openPptx(styledBytes)
    const el2 = reopened.deck.slides[0]!.elements.find((e) => e.type === 'text') as TextElement
    expect(el2.text?.paragraphs[0]?.runs[0]?.bold).toBe(true)
    expect(el2.text?.paragraphs[0]?.runs[0]?.italic).toBe(true)
    expect(el2.text?.paragraphs[0]?.runs[0]?.underline).toBe(true)

    // Clear direct formatting
    el2.text = {
      paragraphs: [
        {
          runs: [
            {
              text: 'Styled',
              lang: 'en-US',
              clearDirectFormat: true,
            },
          ],
        },
      ],
    }
    el2.dirty = true
    const clearedBytes = await savePptx(reopened)
    const reopened2 = await openPptx(clearedBytes)
    const slideXml = reopened2.archive.readText(reopened2.deck.slides[0]!.path) ?? ''
    expect(slideXml).not.toContain('FF0000')
    expect(slideXml).not.toContain('sz="3600"')
    const run2 = (
      reopened2.deck.slides[0]!.elements.find((e) => e.type === 'text') as TextElement
    ).text?.paragraphs[0]?.runs[0]
    expect(run2?.text).toBe('Styled')
    expect(run2?.bold).toBeFalsy()
    expect(run2?.italic).toBeFalsy()
    expect(run2?.underline).toBeFalsy()
  })

  it('C-H5: saveShowToFile writes a valid .ppsx package without mutating opened deck', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'p2-ppsx-'))
    try {
      const opened = await openPptx(await createBlankPptx({ lang: 'en', firstSlide: 'title' }))
      const outPath = join(dir, 'deck.ppsx')
      await saveShowToFile(opened, outPath)
      expect(packageKind(opened.archive)).toBe('presentation')
      const reopenedShow = await openPptx(await readFile(outPath))
      expect(packageKind(reopenedShow.archive)).toBe('slideshow')
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  })
})
