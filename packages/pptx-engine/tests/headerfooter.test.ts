import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { applyHeaderFooter, openPptx, readHeaderFooter, savePptx } from '../src/index'
import type { TextElement } from '../src/types'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))

function injectLayoutFooterPlaceholders(layoutXml: string): string {
  const placeholders =
    '<p:sp>' +
    '<p:nvSpPr><p:cNvPr id="901" name="Date Placeholder 901"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' +
    '<p:nvPr><p:ph type="dt" sz="half" idx="10"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="400000" y="6100000"/><a:ext cx="2500000" cy="350000"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle>' +
    '<a:lvl1pPr algn="l"><a:defRPr sz="1000" b="1"><a:solidFill><a:srgbClr val="114488"/></a:solidFill></a:defRPr></a:lvl1pPr>' +
    '</a:lstStyle><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>' +
    '<p:sp>' +
    '<p:nvSpPr><p:cNvPr id="902" name="Footer Placeholder 902"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' +
    '<p:nvPr><p:ph type="ftr" sz="quarter" idx="11"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="3100000" y="6050000"/><a:ext cx="5200000" cy="400000"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle>' +
    '<a:lvl1pPr algn="ctr"><a:defRPr sz="900"><a:solidFill><a:srgbClr val="225533"/></a:solidFill></a:defRPr></a:lvl1pPr>' +
    '</a:lstStyle><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>' +
    '<p:sp>' +
    '<p:nvSpPr><p:cNvPr id="903" name="Slide Number Placeholder 903"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' +
    '<p:nvPr><p:ph type="sldNum" sz="quarter" idx="12"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="9800000" y="6120000"/><a:ext cx="1800000" cy="360000"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle>' +
    '<a:lvl1pPr algn="r"><a:defRPr sz="1100"><a:solidFill><a:srgbClr val="AA3300"/></a:solidFill></a:defRPr></a:lvl1pPr>' +
    '</a:lstStyle><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
  // Remove any existing dt/ftr/sldNum shapes from the layout first so our definitions win unambiguously
  const cleaned = layoutXml.replace(
    /<p:sp\b[^>]*>(?:(?!<\/p:sp>)[\s\S])*?<p:ph\b[^>]*type="(?:dt|ftr|sldNum)"[^>]*\/?>(?:(?!<\/p:sp>)[\s\S])*?<\/p:sp>/g,
    '',
  )
  return cleaned.replace('</p:spTree>', `${placeholders}</p:spTree>`)
}

function stripHfPlaceholders(xml: string): string {
  return xml.replace(
    /<p:sp\b[^>]*>(?:(?!<\/p:sp>)[\s\S])*?<p:ph\b[^>]*type="(?:dt|ftr|sldNum)"[^>]*\/?>(?:(?!<\/p:sp>)[\s\S])*?<\/p:sp>/g,
    '',
  )
}

describe('applyHeaderFooter master/layout placeholder fidelity', () => {
  it('inherits position, size, and text style from layout/master dt, ftr, sldNum placeholders', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const slide0 = opened.deck.slides[0]!
    const chain = opened.archive.resolveSlideChain(slide0.path)
    expect(chain.layoutPath).toBeTruthy()
    const origLayout = opened.archive.readText(chain.layoutPath!)!
    opened.archive.entries.set(
      chain.layoutPath!,
      Buffer.from(injectLayoutFooterPlaceholders(origLayout), 'utf8'),
    )

    const changed = applyHeaderFooter(
      opened,
      { date: '2026-12-19', footer: 'Confidential Q4', slideNum: true },
      [0],
    )
    expect(changed).toBe(true)

    const updated = opened.deck.slides[0]!
    const dt = updated.elements.find((e) => e.placeholder === 'dt') as TextElement
    const ftr = updated.elements.find((e) => e.placeholder === 'ftr') as TextElement
    const sldNum = updated.elements.find((e) => e.placeholder === 'sldNum') as TextElement
    expect(dt).toBeDefined()
    expect(ftr).toBeDefined()
    expect(sldNum).toBeDefined()

    // Inherits exact layout xfrm (not hardcoded 0.93 * cy) and omits redundant slide-level <a:xfrm>
    expect(dt.transform.offset).toEqual({ x: 400000, y: 6100000, cx: 2500000, cy: 350000 })
    expect(ftr.transform.offset).toEqual({ x: 3100000, y: 6050000, cx: 5200000, cy: 400000 })
    expect(sldNum.transform.offset).toEqual({ x: 9800000, y: 6120000, cx: 1800000, cy: 360000 })
    expect(ftr.anchor.originalXml).not.toContain('<a:xfrm')

    // Inherits layout lstStyle defRPr fontSize, color, bold, and alignment
    const dtRun = dt.text?.paragraphs[0]?.runs[0]
    const ftrRun = ftr.text?.paragraphs[0]?.runs[0]
    const numRun = sldNum.text?.paragraphs[0]?.runs[0]
    expect(dtRun?.fontSize).toBe(10)
    expect(dtRun?.color?.toUpperCase()).toBe('#114488')
    expect(dtRun?.bold).toBe(true)
    expect(ftrRun?.fontSize).toBe(9)
    expect(ftrRun?.color?.toUpperCase()).toBe('#225533')
    expect(ftr.text?.paragraphs[0]?.align).toBe('center')
    expect(numRun?.fontSize).toBe(11)
    expect(numRun?.color?.toUpperCase()).toBe('#AA3300')
    expect(sldNum.text?.paragraphs[0]?.align).toBe('right')

    // Round-trip save & reopen preserves inherited geometry and echo-back state
    const reopened = await openPptx(await savePptx(opened))
    expect(readHeaderFooter(reopened.deck.slides[0]!)).toEqual({
      date: '2026-12-19',
      footer: 'Confidential Q4',
      slideNum: true,
    })
    const reopenedFtr = reopened.deck.slides[0]!.elements.find((e) => e.placeholder === 'ftr')!
    expect(reopenedFtr.transform.offset).toEqual({
      x: 3100000,
      y: 6050000,
      cx: 5200000,
      cy: 400000,
    })
  })

  it('falls back to PowerPoint standard bottom-bar defaults when layout and master lack placeholders', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const slide0 = opened.deck.slides[0]!
    const chain = opened.archive.resolveSlideChain(slide0.path)
    if (chain.layoutPath) {
      const xml = opened.archive.readText(chain.layoutPath)!
      opened.archive.entries.set(chain.layoutPath, Buffer.from(stripHfPlaceholders(xml), 'utf8'))
    }
    if (chain.masterPath) {
      const xml = opened.archive.readText(chain.masterPath)!
      opened.archive.entries.set(chain.masterPath, Buffer.from(stripHfPlaceholders(xml), 'utf8'))
    }

    applyHeaderFooter(opened, { footer: 'Fallback Footer', slideNum: true }, [0])
    const updated = opened.deck.slides[0]!
    const ftr = updated.elements.find((e) => e.placeholder === 'ftr') as TextElement
    expect(ftr).toBeDefined()
    expect(ftr.transform.offset.y).toBe(Math.round(opened.deck.size.cy * 0.93))
    expect(ftr.text?.paragraphs[0]?.runs[0]?.fontSize).toBe(12)
    expect(ftr.text?.paragraphs[0]?.runs[0]?.color?.toUpperCase()).toBe('#898989')
    expect(ftr.text?.paragraphs[0]?.align).toBe('center')
  })
})
