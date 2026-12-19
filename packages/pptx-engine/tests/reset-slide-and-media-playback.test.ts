import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import {
  addMedia,
  DEFAULT_MEDIA_PLAYBACK,
  getMediaPlayback,
  openPptx,
  resetSlideLayout,
  savePptx,
  setMediaPlayback,
  setSlideBackground,
} from '../src/index'
import type { TextElement } from '../src/types'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))

describe('resetSlideLayout full PowerPoint Reset Slide semantics', () => {
  it('resets placeholder xfrm, spPr fill/stroke, text formatting overrides, and slide <p:bg> while preserving text and hyperlinks', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const slide = opened.deck.slides[0]!
    const ph = slide.elements.find(
      (e) => e.placeholder && (e.type === 'text' || e.type === 'shape'),
    ) as TextElement
    expect(ph).toBeDefined()

    // Apply slide background override (<p:bg>)
    setSlideBackground(opened, slide, '#FF00AA')
    expect(slide.bgOwn).toBe(true)
    expect(slide.bodyPrefix).toContain('<p:bg>')

    // Inject explicit transform, solidFill, ln, pPr algn/lvl, rPr overrides, and a hyperlink onto the placeholder
    ph.anchor.originalXml = ph.anchor.originalXml
      .replace(
        /<p:spPr\b(?:[^/>]|\/(?!>))*>[\s\S]*?<\/p:spPr>|<p:spPr\b[^>]*\/>/,
        '<p:spPr>' +
          '<a:xfrm><a:off x="123456" y="654321"/><a:ext cx="2000000" cy="500000"/></a:xfrm>' +
          '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>' +
          '<a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>' +
          '</p:spPr>',
      )
      .replace(
        /<p:txBody>[\s\S]*?<\/p:txBody>/,
        '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="6400"/></a:lvl1pPr></a:lstStyle>' +
          '<a:p><a:pPr lvl="1" algn="r" marL="500000"/>' +
          '<a:r><a:rPr lang="en-US" sz="4800" b="1" i="1"><a:solidFill><a:srgbClr val="FF00FF"/></a:solidFill>' +
          '<a:latin typeface="Comic Sans MS"/><a:hlinkClick r:id="rId99"/></a:rPr><a:t>Keep Me</a:t></a:r>' +
          '</a:p></p:txBody>',
      )
    slide.structureDirty = true

    const fresh = resetSlideLayout(opened, 0)
    expect(fresh).not.toBeNull()

    // 1) Slide background override <p:bg> is stripped
    expect(fresh!.bgOwn).toBeUndefined()
    expect(fresh!.bodyPrefix).not.toContain('<p:bg')

    // 2) Placeholder geometry, fill, stroke, and text formatting overrides are stripped
    const ph2 = fresh!.elements.find((e) => e.placeholder === ph.placeholder) as TextElement
    expect(ph2).toBeDefined()
    expect(ph2.transform.offset.x).not.toBe(123456)
    expect(ph2.anchor.originalXml).not.toContain('<a:xfrm')
    expect(ph2.anchor.originalXml).not.toContain('00FF00')
    expect(ph2.anchor.originalXml).not.toContain('FF0000')
    expect(ph2.anchor.originalXml).not.toContain('<a:ln')
    expect(ph2.anchor.originalXml).not.toContain('sz="4800"')
    expect(ph2.anchor.originalXml).not.toContain('Comic Sans MS')
    expect(ph2.anchor.originalXml).not.toContain('FF00FF')
    expect(ph2.anchor.originalXml).not.toContain('algn="r"')

    // 3) Text content, outline level (lvl="1"), language, and hyperlink are preserved
    expect(ph2.anchor.originalXml).toContain('<a:t>Keep Me</a:t>')
    expect(ph2.anchor.originalXml).toContain('lvl="1"')
    expect(ph2.anchor.originalXml).toContain('lang="en-US"')
    expect(ph2.anchor.originalXml).toContain('<a:hlinkClick r:id="rId99"/>')
  })
})

describe('getMediaPlayback / setMediaPlayback', () => {
  it('persists trim, fade, start, volume, loop, hideDuringShow, fullScreen, and rewindAfterPlaying across save/reopen', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const added = addMedia(opened, 0, {
      kind: 'video',
      bytes: new Uint8Array([0x00, 0x00, 0x00, 0x18, 0x66, 0x74, 0x79, 0x70]),
      ext: 'mp4',
      offset: { x: 914400, y: 914400, cx: 4572000, cy: 2571750 },
      name: 'Demo Video',
    })
    expect(added).not.toBeNull()

    // Defaults on freshly inserted media
    expect(getMediaPlayback(opened, 0, added!.elementId)).toEqual(DEFAULT_MEDIA_PLAYBACK)

    // Update playback settings
    const updatedSlide = setMediaPlayback(opened, 0, added!.elementId, {
      start: 'acrossSlides',
      loop: true,
      hideDuringShow: true,
      fullScreen: true,
      rewindAfterPlaying: true,
      volume: 'medium',
      trimStartMs: 1200,
      trimEndMs: 8500,
      fadeInMs: 400,
      fadeOutMs: 600,
    })
    expect(updatedSlide).not.toBeNull()

    // Verify OOXML <p14:trim> and <p14:fade> were written on <p14:media>
    const picEl = updatedSlide!.elements.find((e) => e.type === 'picture' && e.media)!
    expect(picEl.anchor.originalXml).toContain('<p14:trim st="1200" end="8500"/>')
    expect(picEl.anchor.originalXml).toContain('<p14:fade in="400" out="600"/>')

    // Round-trip save & reopen preserves every setting
    const reopened = await openPptx(await savePptx(opened))
    const reopenedPic = reopened.deck.slides[0]!.elements.find(
      (e) => e.type === 'picture' && e.media,
    )!
    expect(getMediaPlayback(reopened, 0, reopenedPic.id)).toEqual({
      start: 'acrossSlides',
      loop: true,
      hideDuringShow: true,
      fullScreen: true,
      rewindAfterPlaying: true,
      volume: 'medium',
      trimStartMs: 1200,
      trimEndMs: 8500,
      fadeInMs: 400,
      fadeOutMs: 600,
    })
  })
})
