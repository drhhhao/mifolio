/**
 * Regression tests for Office <-> Mifolio Slides parity fixes (phase 1).
 */
import { describe, expect, it } from 'vitest'
import {
  addElement,
  animDefaultDuration,
  buildTimingXml,
  createBlankPptx,
  insertBlankSlide,
  insertSlideLayout,
  listMasterParts,
  listSlideLayouts,
  openPptx,
  parseTheme,
  patchParagraphPPrXml,
  patchSlideTimingXml,
  readSlideTimingXml,
  savePptx,
  setSlideSize,
  setSlideTransition,
  type Paragraph,
  type SlideAnimation,
  type TextElement,
} from '../src/index'
import { resolveColorNode } from '../src/color'
import { transitionElement } from '../src/transition-kinds'

describe('Slides parity fixes (pptx-engine)', () => {
  it('D-H1 (+ sweep): gallery, ferrisWheel, conveyor, switch, and flip transitions always emit dir attribute', async () => {
    const cases: Array<[kind: 'gallery' | 'ferrisWheel' | 'conveyor' | 'switch' | 'flip', el: string, variant?: 'left']> = [
      ['gallery', 'gallery'],
      ['ferrisWheel', 'ferris'],
      ['conveyor', 'conveyor'],
      ['switch', 'switch', 'left'],
      ['flip', 'flip', 'left'],
    ]
    for (const [kind, el, variant] of cases) {
      const { xml } = transitionElement(kind, variant)
      expect(xml, `${kind}:${variant ?? 'default'}`).toContain('dir="l"')

      const opened = await openPptx(await createBlankPptx())
      setSlideTransition(opened.deck.slides[0]!, kind)
      if (variant) {
        const { setSlideTransitionOptions } = await import('../src/index')
        setSlideTransitionOptions(opened.deck.slides[0]!, { variant })
      }
      const saved = await openPptx(await savePptx(opened))
      const slideXml = saved.archive.readText(saved.deck.slides[0]!.path)!
      expect(slideXml, `${kind}:${variant ?? 'default'}`).toMatch(new RegExp(`<p14:${el}[^>]*\\bdir="l"`))
    }
  })

  it('D-H2: timing is inserted outside <p:cSld>, ignoring p14:creationId extLst inside cSld', () => {
    const bodySuffix =
      '</p:spTree>' +
      '<p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId val="123"/></p:ext></p:extLst>' +
      '</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
    const anims: SlideAnimation[] = [
      { spid: 2, effect: 'fade', trigger: 'onClick', durationMs: 500, delayMs: 0 },
    ]
    const patched = patchSlideTimingXml(bodySuffix, anims)
    const cSldClose = patched.indexOf('</p:cSld>')
    const timingOpen = patched.indexOf('<p:timing>')
    const sldClose = patched.indexOf('</p:sld>')
    expect(timingOpen).toBeGreaterThan(cSldClose)
    expect(timingOpen).toBeLessThan(sldClose)

    // Relocates a misplaced <p:timing> previously written inside <p:cSld>
    const misplaced =
      '</p:spTree>' +
      buildTimingXml(anims) +
      '<p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"/></p:extLst>' +
      '</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
    const fixed = patchSlideTimingXml(misplaced, anims)
    expect(fixed.indexOf('<p:timing>')).toBeGreaterThan(fixed.indexOf('</p:cSld>'))
  })

  it('D-H3: insertSlideLayout writes valid OOXML type="cust" instead of "custom"', async () => {
    const opened = await openPptx(await createBlankPptx())
    const masterPath = listMasterParts(opened.archive)[0]!.partPath
    const added = insertSlideLayout(opened, masterPath, 'Custom Grid')!
    const xml = opened.archive.readText(added.partPath)!
    expect(xml).toContain('type="cust"')
    expect(xml).not.toContain('type="custom"')
  })

  it('D-M4 & D-L9 & D-L10: afterPrev opens its own parent par, pulse is 500ms, transparency is indefinite', () => {
    expect(animDefaultDuration('pulse')).toBe(500)
    expect(animDefaultDuration('transparency')).toBe(0)

    const anims: SlideAnimation[] = [
      { spid: 2, effect: 'fade', trigger: 'onClick', durationMs: 500, delayMs: 0 },
      { spid: 3, effect: 'spin', trigger: 'afterPrev', durationMs: 2000, delayMs: 0 },
      { spid: 4, effect: 'transparency', trigger: 'onClick', durationMs: 0, delayMs: 0 },
    ]
    const xml = buildTimingXml(anims)
    // After Previous: parent par has delay="500"; effect node has delay="0"
    expect(xml).toMatch(
      /<p:cTn id="\d+" fill="hold"><p:stCondLst><p:cond delay="500"\/><\/p:stCondLst><p:childTnLst><p:par><p:cTn id="\d+"[^>]*nodeType="afterEffect"><p:stCondLst><p:cond delay="0"\/>/,
    )
    // Transparency writes dur="indefinite"
    expect(xml).toContain('dur="indefinite"')
    const read = readSlideTimingXml(`</p:cSld>${xml}</p:sld>`)
    expect(read.map((a) => [a.effect, a.trigger, a.delayMs])).toEqual([
      ['fade', 'onClick', 0],
      ['spin', 'afterPrev', 0],
      ['transparency', 'onClick', 0],
    ])
  })

  it('E-H4: demoted paragraph without explicit marL/indent omits level-1 indent attributes', () => {
    const paraXml = '<a:p><a:r><a:t>Sub item</a:t></a:r></a:p>'
    const p: Paragraph = {
      runs: [{ text: 'Sub item' }],
      level: 1,
      marL: 228600,
      indent: -228600,
      pPrExplicit: {},
    }
    const patched = patchParagraphPPrXml(paraXml, p, { level: true, indents: true })
    expect(patched).toContain('lvl="1"')
    expect(patched).not.toContain('marL=')
    expect(patched).not.toContain('indent=')
  })

  it('E-H2 / D-M7 / D-L13: new blank presentation has 11 Office layouts, Title Slide, and Office 2023+ theme', async () => {
    const zh = await openPptx(await createBlankPptx({ lang: 'zh-CN', firstSlide: 'title' }))
    const layouts = listSlideLayouts(zh.archive)
    expect(layouts).toHaveLength(11)
    expect(layouts[0]!.layoutType).toBe('title')
    expect(layouts[1]!.layoutType).toBe('obj')
    // Inherited master placeholders are resolved for Title and Content
    expect(layouts[1]!.placeholders).toHaveLength(2)
    expect(zh.deck.slides[0]!.elements.map((e) => e.placeholder)).toEqual(['ctrTitle', 'subTitle'])
    const theme = parseTheme(zh.archive.readText('ppt/theme/theme1.xml')!)
    expect(theme.colors.dk2).toBe('#0E2841')
    expect(theme.colors.accent1).toBe('#156082')
    expect(theme.majorFont).toBe('等线 Light')
    expect(theme.minorFont).toBe('等线')
  })

  it('E-H3 / E-M3: insertBlankSlide switches Title Slide to Title and Content and instantiates placeholders', async () => {
    const opened = await openPptx(await createBlankPptx({ lang: 'en-US', firstSlide: 'title' }))
    const s2 = insertBlankSlide(opened, 0)!
    expect(s2.layoutPath).toBe('ppt/slideLayouts/slideLayout2.xml')
    expect(s2.elements.map((e) => e.placeholder)).toEqual(['title', 'body'])
    // Subsequent insert keeps Title and Content and also instantiates placeholders
    const s3 = insertBlankSlide(opened, 1)!
    expect(s3.layoutPath).toBe('ppt/slideLayouts/slideLayout2.xml')
    expect(s3.elements.map((e) => e.placeholder)).toEqual(['title', 'body'])
    // Slide XML omits explicit xfrm so placeholders follow layout resize
    const xml = opened.archive.readText(s2.path)!
    expect(xml).toContain('<p:spPr/>')
  })

  it('E-H1 / E-M9: themeStyle writes p:style for shapes and lines', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const rect = addElement(slide, {
      kind: 'rect',
      offset: { x: 914400, y: 914400, cx: 914400, cy: 914400 },
      themeStyle: true,
    })
    const line = addElement(slide, {
      kind: 'line',
      offset: { x: 914400, y: 2000000, cx: 1828800, cy: 0 },
      themeStyle: true,
    })
    expect(rect.anchor.originalXml).toContain('<p:style>')
    expect(rect.anchor.originalXml).toContain('anchor="ctr"')
    expect(rect.anchor.originalXml).toContain('algn="ctr"')
    expect(line.anchor.originalXml).toContain('<p:style>')
    expect(line.anchor.originalXml).toContain('<a:lnRef idx="2">')
  })

  it('D-M5 / D-M6: setSlideSize scales layout/master placeholders by aspect without double-scaling slide placeholders', async () => {
    // 16:9 -> 4:3 ensureFit (matches PowerPoint COM reference resize-169to43.pptx)
    const opened = await openPptx(await createBlankPptx({ lang: 'en-US', firstSlide: 'title' }))
    const s2 = insertBlankSlide(opened, 0)!
    addElement(s2, {
      kind: 'rect',
      offset: { x: 1270000, y: 2540000, cx: 2540000, cy: 1270000 },
      themeStyle: true,
    })
    setSlideSize(opened, 9144000, 6858000, 'ensureFit')
    const reopened = await openPptx(await savePptx(opened))
    const s2After = reopened.deck.slides[1]!
    const titlePh = s2After.elements.find((e) => e.placeholder === 'title')!
    const rect = s2After.elements.find((e) => !e.placeholder)!
    // Inheriting title placeholder follows master/layout (x*0.75, y unchanged, cx*0.75, cy unchanged)
    expect(titlePh.transform.offset).toEqual({
      x: 628650,
      y: 365125,
      cx: 7886700,
      cy: 1325563,
    })
    // No explicit xfrm stamped onto the slide placeholder
    expect(titlePh.anchor.originalXml).not.toContain('<a:xfrm')
    // Free shape uses uniform 0.75 scale + vertical letterbox offset (+857250 EMU)
    expect(rect.transform.offset).toEqual({
      x: 952500,
      y: 2762250,
      cx: 1905000,
      cy: 952500,
    })

    // 4:3 -> 16:9 ensureFit widens placeholders back to 16:9 width and centers free shape
    setSlideSize(reopened, 12192000, 6858000, 'ensureFit')
    const titleBack = reopened.deck.slides[1]!.elements.find((e) => e.placeholder === 'title')!
    const rectBack = reopened.deck.slides[1]!.elements.find((e) => !e.placeholder)!
    expect(titleBack.transform.offset).toEqual({
      x: 838200,
      y: 365125,
      cx: 10515600,
      cy: 1325563,
    })
    expect(rectBack.transform.offset).toEqual({
      x: 952500 + 1524000,
      y: 2762250,
      cx: 1905000,
      cy: 952500,
    })
  })

  it('D-L20: resolveColorNode parses scrgbClr and hslClr so PowerPoint outerShdw is preserved', async () => {
    expect(resolveColorNode({ 'a:scrgbClr': { '@_r': '0', '@_g': '0', '@_b': '0' } }, undefined)).toBe(
      '#000000',
    )
    expect(
      resolveColorNode({ 'a:scrgbClr': { '@_r': '100000', '@_g': '0', '@_b': '0' } }, undefined),
    ).toBe('#FF0000')
    expect(
      resolveColorNode({ 'a:hslClr': { '@_hue': '0', '@_sat': '100000', '@_lum': '50000' } }, undefined),
    ).toBe('#FF0000')

    const opened = await openPptx(await createBlankPptx())
    const slidePath = opened.deck.slides[0]!.path
    const spXml =
      '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Shadowed"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="1828800"/></a:xfrm>' +
      '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="156082"/></a:solidFill>' +
      '<a:effectLst><a:outerShdw blurRad="63500" dist="107763" dir="2699994" rotWithShape="0">' +
      '<a:scrgbClr r="0" g="0" b="0"/></a:outerShdw></a:effectLst></p:spPr></p:sp>'
    const orig = opened.archive.readText(slidePath)!
    opened.archive.entries.set(
      slidePath,
      Buffer.from(orig.replace('</p:spTree>', `${spXml}</p:spTree>`), 'utf8'),
    )
    const reopened = await openPptx(await savePptx(opened))
    const el = reopened.deck.slides[0]!.elements[0] as TextElement
    expect(el.shadow).toMatchObject({
      color: '#000000',
      blurRad: 63500,
      dist: 107763,
    })
  })
})
