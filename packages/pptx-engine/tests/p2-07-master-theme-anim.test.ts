/**
 * Unit tests for P2-07 engine features:
 * - master-edit structural operations (insert/duplicate/rename/delete layout, insert placeholder, editMasterTextStyle)
 * - theme-apply custom 12-slot colors + Latin / East Asian / Complex Script fonts
 * - animation.ts extended effect options XML emission and round-trip
 */
import { describe, expect, it } from 'vitest'
import {
  applyCustomThemeColors,
  applyThemeFonts,
  buildTimingXml,
  createBlankPptx,
  deleteSlideLayout,
  duplicateSlideLayout,
  editMasterTextStyle,
  getSlideAnimations,
  insertLayoutPlaceholder,
  insertSlideLayout,
  listMasterParts,
  openPptx,
  parseMasterPart,
  parseMasterTextStyles,
  parseTheme,
  readSlideTimingXml,
  readThemeFonts,
  readThemeScheme,
  renameSlideLayout,
  savePptx,
  setSlideAnimations,
  type SlideAnimation,
  type ThemeColorSlot,
} from '../src/index'

describe('P2-07a: Slide Master structural operations', () => {
  it('inserts, duplicates, renames, and safely deletes slide layouts', async () => {
    const opened = await openPptx(await createBlankPptx())
    const masterPath = listMasterParts(opened.archive)[0]!.partPath
    const initialLayoutPath = opened.deck.slides[0]!.layoutPath!

    // Slide 1 uses initialLayoutPath -> deleteSlideLayout must refuse safely
    const refused = deleteSlideLayout(opened, initialLayoutPath)
    expect(refused).toEqual({ deleted: false, reason: 'in-use' })
    expect(opened.archive.entries.has(initialLayoutPath)).toBe(true)

    // Insert a new layout
    const inserted = insertSlideLayout(opened, masterPath, 'Agenda Layout')
    expect(inserted).not.toBeNull()
    expect(inserted!.kind).toBe('layout')
    expect(inserted!.name).toBe('Agenda Layout')
    expect(opened.archive.entries.has(inserted!.partPath)).toBe(true)
    expect(opened.archive.readText('[Content_Types].xml')).toContain(
      `PartName="/${inserted!.partPath}"`,
    )
    expect(opened.archive.readText(masterPath)).toContain('<p:sldLayoutId')

    // Duplicate the new layout
    const dup = duplicateSlideLayout(opened, inserted!.partPath)
    expect(dup).not.toBeNull()
    expect(dup!.name).toBe('Agenda Layout (Copy)')
    expect(dup!.partPath).not.toBe(inserted!.partPath)

    // Rename the duplicated layout
    expect(renameSlideLayout(opened, dup!.partPath, 'Comparison & Notes')).toBe(true)
    const partsAfter = listMasterParts(opened.archive)
    expect(partsAfter.find((p) => p.partPath === dup!.partPath)?.name).toBe('Comparison & Notes')

    // Persist and reopen to verify OOXML structural integrity
    const reopened = await openPptx(await savePptx(opened))
    const reopenedParts = listMasterParts(reopened.archive)
    expect(reopenedParts.map((p) => p.name)).toContain('Agenda Layout')
    expect(reopenedParts.map((p) => p.name)).toContain('Comparison & Notes')

    // Delete the unreferenced duplicate layout cleanly
    const del = deleteSlideLayout(reopened, dup!.partPath)
    expect(del).toEqual({ deleted: true })
    expect(reopened.archive.entries.has(dup!.partPath)).toBe(false)
    expect(reopened.archive.readText('[Content_Types].xml')).not.toContain(
      `PartName="/${dup!.partPath}"`,
    )
    expect(listMasterParts(reopened.archive).some((p) => p.partPath === dup!.partPath)).toBe(false)
  })

  it('inserts body, pic, chart, tbl, and title placeholders onto a layout', async () => {
    const opened = await openPptx(await createBlankPptx())
    const masterPath = listMasterParts(opened.archive)[0]!.partPath
    const layout = insertSlideLayout(opened, masterPath, 'Custom Grid')!

    const kinds = ['title', 'body', 'pic', 'chart', 'tbl'] as const
    const boxes = kinds.map((_, i) => ({
      x: 500000 + i * 200000,
      y: 400000 + i * 300000,
      cx: 4000000,
      cy: 1500000,
    }))

    const created = kinds.map((kind, i) =>
      insertLayoutPlaceholder(opened, layout.partPath, kind, boxes[i]!),
    )
    expect(created.every((c) => c !== null)).toBe(true)
    expect(new Set(created.map((c) => c!.spid)).size).toBe(5)
    expect(new Set(created.map((c) => c!.idx)).size).toBe(5)

    const xml = opened.archive.readText(layout.partPath)!
    for (let i = 0; i < kinds.length; i++) {
      expect(xml).toContain(`<p:ph type="${kinds[i]}" idx="${created[i]!.idx}"/>`)
    }

    const reopened = await openPptx(await savePptx(opened))
    const parsed = parseMasterPart(reopened.archive, layout.partPath)!
    expect(parsed.elements.length).toBe(5)
  })

  it('edits master txStyles across titleStyle, bodyStyle, and otherStyle levels', async () => {
    const opened = await openPptx(await createBlankPptx())
    const masterPath = listMasterParts(opened.archive)[0]!.partPath

    expect(
      editMasterTextStyle(opened, masterPath, 'titleStyle', 1, {
        fontFamily: 'Georgia',
        fontSizePt: 40,
        bold: true,
        italic: false,
        color: '#1A3B6E',
      }),
    ).toBe(true)

    expect(
      editMasterTextStyle(opened, masterPath, 'bodyStyle', 2, {
        fontFamily: 'Segoe UI',
        fontSizePt: 18,
        bold: false,
        italic: true,
        color: '#334455',
      }),
    ).toBe(true)

    expect(
      editMasterTextStyle(opened, masterPath, 'otherStyle', 1, {
        fontFamily: 'Calibri',
        fontSizePt: 14,
        color: '#555555',
      }),
    ).toBe(true)

    // Invalid level is rejected safely
    expect(editMasterTextStyle(opened, masterPath, 'bodyStyle', 0, { bold: true })).toBe(false)
    expect(editMasterTextStyle(opened, masterPath, 'bodyStyle', 10, { bold: true })).toBe(false)

    const reopened = await openPptx(await savePptx(opened))
    const styles = parseMasterTextStyles(reopened.archive.readText(masterPath)!)
    expect(styles.title?.levels[0]).toMatchObject({
      latinFont: 'Georgia',
      fontSize: 40,
      bold: true,
      italic: false,
      color: '#1A3B6E',
    })
    expect(styles.body?.levels[1]).toMatchObject({
      latinFont: 'Segoe UI',
      fontSize: 18,
      bold: false,
      italic: true,
      color: '#334455',
    })
    expect(styles.other?.levels[0]).toMatchObject({
      latinFont: 'Calibri',
      fontSize: 14,
      color: '#555555',
    })
  })
})

describe('P2-07b: Custom 12-slot Theme Colors & Latin/EA/CS Theme Fonts', () => {
  it('writes all 12 theme color slots and round-trips through save/reopen', async () => {
    const opened = await openPptx(await createBlankPptx())
    const customColors: Record<ThemeColorSlot, string> = {
      dk1: '#111111',
      lt1: '#FAFAFA',
      dk2: '#223344',
      lt2: '#EAEFF5',
      accent1: '#0066CC',
      accent2: '#FF6600',
      accent3: '#33AA55',
      accent4: '#CC3388',
      accent5: '#7744CC',
      accent6: '#2299AA',
      hlink: '#0055BB',
      folHlink: '#883399',
    }
    expect(applyCustomThemeColors(opened, 'Corporate Custom', customColors)).toBe(1)

    const reopened = await openPptx(await savePptx(opened))
    const scheme = readThemeScheme(reopened)!
    expect(scheme.name).toBe('Corporate Custom')
    expect(scheme.colors.dk1).toBe('111111')
    expect(scheme.colors.lt1).toBe('FAFAFA')
    expect(scheme.colors.accent1).toBe('0066CC')
    expect(scheme.colors.accent6).toBe('2299AA')
    expect(scheme.colors.hlink).toBe('0055BB')
    expect(scheme.colors.folHlink).toBe('883399')

    const parsed = parseTheme(reopened.archive.readText('ppt/theme/theme1.xml')!)
    expect(parsed.colors.accent2).toBe('#FF6600')
  })

  it('writes Latin, East Asian (<a:ea>), and Complex Script (<a:cs>) theme fonts cleanly', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(
      applyThemeFonts(opened, 'Global Editorial', {
        majorLatin: 'Georgia',
        minorLatin: 'Segoe UI',
        majorEa: 'Microsoft YaHei',
        minorEa: 'PingFang SC',
        majorCs: 'Arial',
        minorCs: 'Tahoma',
      }),
    ).toBe(1)

    const reopened = await openPptx(await savePptx(opened))
    const fonts = readThemeFonts(reopened)!
    expect(fonts).toEqual({
      name: 'Global Editorial',
      majorLatin: 'Georgia',
      minorLatin: 'Segoe UI',
      majorEa: 'Microsoft YaHei',
      minorEa: 'PingFang SC',
      majorCs: 'Arial',
      minorCs: 'Tahoma',
    })

    const parsed = parseTheme(reopened.archive.readText('ppt/theme/theme1.xml')!)
    expect(parsed.majorFont).toBe('Georgia')
    expect(parsed.minorFont).toBe('Segoe UI')
    expect(parsed.majorEaFont).toBe('Microsoft YaHei')
    expect(parsed.minorEaFont).toBe('PingFang SC')
    expect(parsed.majorCsFont).toBe('Arial')
    expect(parsed.minorCsFont).toBe('Tahoma')
  })
})

describe('P2-07c: Animation Effect Options OOXML round-trip', () => {
  const wrap = (timing: string) => `</p:cSld>${timing}</p:sld>`

  it('round-trips repeatCount (numeric, untilNextClick, untilEndOfSlide) and afterPrev spacing', () => {
    const anims: SlideAnimation[] = [
      {
        spid: 4,
        effect: 'fade',
        trigger: 'onClick',
        durationMs: 500,
        delayMs: 0,
        repeatCount: 3,
      },
      {
        spid: 5,
        effect: 'flyIn',
        trigger: 'afterPrev',
        durationMs: 500,
        delayMs: 200,
        repeatCount: 'untilNextClick',
      },
      {
        spid: 6,
        effect: 'pulse',
        trigger: 'onClick',
        durationMs: 1000,
        delayMs: 0,
        repeatCount: 'untilEndOfSlide',
      },
    ]
    const xml = buildTimingXml(anims)
    expect(xml).toContain('repeatCount="3000"')
    // PowerPoint structure: parent par waits for all 3 passes (1500ms); effect carries its own delay (200ms)
    expect(xml).toContain('<p:cond delay="1500"/>')
    expect(xml).toContain('<p:cond delay="200"/>')
    expect(xml).toContain('<p:endCondLst><p:cond evt="onNext" delay="0"/></p:endCondLst>')

    const read = readSlideTimingXml(wrap(xml))
    expect(read[0]!.repeatCount).toBe(3)
    expect(read[1]!.repeatCount).toBe('untilNextClick')
    expect(read[1]!.delayMs).toBe(200)
    expect(read[2]!.repeatCount).toBe('untilEndOfSlide')
  })

  it('round-trips rewind, autoReverse, smoothStartSec, smoothEndSec, soundName, and afterAnimation', () => {
    const anims: SlideAnimation[] = [
      {
        spid: 10,
        effect: 'flyIn',
        trigger: 'onClick',
        durationMs: 2000,
        delayMs: 100,
        rewind: true,
        autoReverse: true,
        smoothStartSec: 0.5,
        smoothEndSec: 0.4,
        soundName: 'Chime',
        afterAnimation: { dimColor: '#667788' },
      },
      {
        spid: 11,
        effect: 'fade',
        trigger: 'onClick',
        durationMs: 500,
        delayMs: 0,
        afterAnimation: 'hideAfter',
      },
      {
        spid: 12,
        effect: 'zoom',
        trigger: 'onClick',
        durationMs: 500,
        delayMs: 0,
        afterAnimation: 'hideOnNextClick',
      },
    ]
    const xml = buildTimingXml(anims)
    expect(xml).toContain('fill="remove"')
    expect(xml).toContain('autoRev="1"')
    expect(xml).toContain('accel="25000"')
    expect(xml).toContain('decel="20000"')
    expect(xml).toContain('name="Chime"')
    expect(xml).toContain('<a:srgbClr val="667788"/>')

    const read = readSlideTimingXml(wrap(xml))
    expect(read[0]).toMatchObject({
      spid: 10,
      rewind: true,
      autoReverse: true,
      smoothStartSec: 0.5,
      smoothEndSec: 0.4,
      soundName: 'Chime',
      afterAnimation: { dimColor: '#667788' },
    })
    expect(read[1]!.afterAnimation).toBe('hideAfter')
    expect(read[2]!.afterAnimation).toBe('hideOnNextClick')
  })

  it('round-trips textAnimateBy byWord and byLetter with delay percentage and persists through savePptx', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const anims: SlideAnimation[] = [
      {
        spid: 2,
        effect: 'fade',
        trigger: 'onClick',
        durationMs: 1000,
        delayMs: 0,
        textAnimateBy: 'byWord',
        textAnimateDelayPct: 15,
      },
      {
        spid: 3,
        effect: 'flyIn',
        trigger: 'afterPrev',
        durationMs: 800,
        delayMs: 100,
        textAnimateBy: 'byLetter',
        textAnimateDelayPct: 20,
      },
    ]

    setSlideAnimations(slide, anims)
    expect(slide.bodySuffix).toContain('<p:iterate type="wd"><p:tmPct val="15000"/></p:iterate>')
    expect(slide.bodySuffix).toContain('<p:iterate type="lt"><p:tmPct val="20000"/></p:iterate>')

    const reopened = await openPptx(await savePptx(opened))
    const read = getSlideAnimations(reopened.deck.slides[0]!)
    expect(read).toHaveLength(2)
    expect(read[0]).toMatchObject({ textAnimateBy: 'byWord', textAnimateDelayPct: 15 })
    expect(read[1]).toMatchObject({ textAnimateBy: 'byLetter', textAnimateDelayPct: 20 })
  })
})
