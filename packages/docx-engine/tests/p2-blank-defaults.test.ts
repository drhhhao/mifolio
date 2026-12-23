import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { buildBlankDocx, parseDocx, readSectionSettings } from '../src/index'

describe('Phase 2A blank docx defaults (S-M17 / S-M18 / S-M19 / S-M20 / S-M21)', () => {
  it('uses Word 2024 Chinese defaults when wordDefaults and uiLang=zh are passed', async () => {
    const bytes = await buildBlankDocx({
      wordDefaults: true,
      uiLang: 'zh',
      eastAsiaFont: 'DengXian',
      paperSize: 'A4',
    })
    const zip = await JSZip.loadAsync(bytes)
    const stylesXml = await zip.file('word/styles.xml')!.async('string')
    const settingsXml = await zip.file('word/settings.xml')!.async('string')
    const themeXml = await zip.file('word/theme/theme1.xml')!.async('string')

    // S-M17: docDefaults uses theme minor fonts and theme carries DengXian / DengXian Light
    expect(stylesXml).toContain('w:asciiTheme="minorHAnsi"')
    expect(stylesXml).toContain('w:eastAsiaTheme="minorEastAsia"')
    expect(themeXml).toContain('<a:minorFont><a:latin typeface="Aptos"/><a:ea typeface="DengXian"/>')
    expect(themeXml).toContain('<a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface="DengXian Light"/>')

    // S-M18: default paragraph spacing after is 160 twips (8pt)
    expect(stylesXml).toContain('w:after="160"')

    // S-M19: Word 2024 zh Heading 1 (24pt = 48 half-pts, not bold, accent1, major font) & Heading 2 (20pt = 40)
    const h1 = stylesXml.match(/<w:style[^>]*w:styleId="Heading1"[\s\S]*?<\/w:style>/)?.[0] ?? ''
    expect(h1).toContain('w:sz w:val="48"')
    expect(h1).toContain('w:themeColor="accent1"')
    expect(h1).toContain('w:asciiTheme="majorHAnsi"')
    expect(h1).not.toContain('<w:b/>')
    const h2 = stylesXml.match(/<w:style[^>]*w:styleId="Heading2"[\s\S]*?<\/w:style>/)?.[0] ?? ''
    expect(h2).toContain('w:sz w:val="40"')
    expect(h2).not.toContain('<w:b/>')

    // S-M20: zh defaultTabStop is 420 twips (21pt)
    expect(settingsXml).toContain('<w:defaultTabStop w:val="420"/>')

    // S-M21: zh left/right margins are 1800 twips (3.18cm), top/bottom stay 1440 twips
    const parsed = await parseDocx(bytes)
    const sect = readSectionSettings(parsed)
    expect(sect.marginTop).toBe(1440)
    expect(sect.marginBottom).toBe(1440)
    expect(sect.marginLeft).toBe(1800)
    expect(sect.marginRight).toBe(1800)
    expect(parsed.defaultTabStopTwips).toBe(420)
  })

  it('preserves en-US defaults for non-zh wordDefaults documents', async () => {
    const bytes = await buildBlankDocx({
      wordDefaults: true,
      uiLang: 'en',
      paperSize: 'Letter',
    })
    const zip = await JSZip.loadAsync(bytes)
    const stylesXml = await zip.file('word/styles.xml')!.async('string')
    const settingsXml = await zip.file('word/settings.xml')!.async('string')

    expect(settingsXml).toContain('<w:defaultTabStop w:val="720"/>')
    const h1 = stylesXml.match(/<w:style[^>]*w:styleId="Heading1"[\s\S]*?<\/w:style>/)?.[0] ?? ''
    expect(h1).toContain('w:sz w:val="40"')

    const parsed = await parseDocx(bytes)
    const sect = readSectionSettings(parsed)
    expect(sect.marginLeft).toBe(1440)
    expect(sect.marginRight).toBe(1440)
    expect(parsed.defaultTabStopTwips).toBe(720)
  })
})
