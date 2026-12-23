/** Slide size switching: sldSz write-back + uniform ensureFit/maximize scaling + table/font scaling + stretch mode. */
import { describe, it, expect } from 'vitest'
import {
  openPptx,
  savePptx,
  setSlideSize,
  createBlankPptx,
  addElement,
  addTable,
  groupElements,
  type TableElement,
  type TextElement,
  type GroupElement,
} from '../src/index'

describe('setSlideSize', () => {
  it('4:3 -> 16:9 (default ensureFit): 100x100 circle/square stays 1:1 and centers horizontally', async () => {
    const opened = await openPptx(await createBlankPptx())
    // Start with a 4:3 deck that carries type="screen4x3"
    expect(setSlideSize(opened, 9144000, 6858000)).toBe(true)
    expect(opened.archive.readText('ppt/presentation.xml')).toMatch(
      /<p:sldSz\b[^>]*cx="9144000"[^>]*cy="6858000"[^>]*type="screen4x3"/,
    )

    const slide = opened.deck.slides[0]!
    const shape = addElement(slide, {
      kind: 'ellipse',
      offset: { x: 1000000, y: 2000000, cx: 1000000, cy: 1000000 },
      fillColor: '#123456',
      paragraphs: [{ runs: [{ text: 'Circle', fontSize: 20 }] }],
    })
    expect(shape.id).toBeTruthy()

    expect(setSlideSize(opened, 12192000, 6858000, 'ensureFit')).toBe(true)
    expect(opened.deck.size).toEqual({ cx: 12192000, cy: 6858000 })

    // s = min(12192000/9144000, 6858000/6858000) = 1; dx = (12192000 - 9144000) / 2 = 1524000
    const el = opened.deck.slides[0]!.elements[0]!
    expect(el.transform.offset).toEqual({
      x: 1000000 + 1524000,
      y: 2000000,
      cx: 1000000,
      cy: 1000000,
    })
    // Aspect ratio must remain 1:1 (NOT stretched to 1.333:1)
    expect(el.transform.offset.cx).toBe(el.transform.offset.cy)

    // Stale type="screen4x3" must be replaced with type="screen16x9"
    const presXml = opened.archive.readText('ppt/presentation.xml')!
    expect(presXml).toContain('type="screen16x9"')
    expect(presXml).not.toContain('type="screen4x3"')

    const reopened = await openPptx(await savePptx(opened))
    expect(reopened.deck.size).toEqual({ cx: 12192000, cy: 6858000 })
    const reEl = reopened.deck.slides[0]!.elements[0]!
    expect(reEl.transform.offset.cx).toBe(reEl.transform.offset.cy)
  })

  it('16:9 -> 4:3 (default ensureFit): uniform 0.75 scale, centers vertically, scales table metrics & font sizes', async () => {
    const opened = await openPptx(await createBlankPptx()) // blank is 16:9 (12192000 x 6858000)
    const slide = opened.deck.slides[0]!

    addElement(slide, {
      kind: 'rect',
      offset: { x: 1000000, y: 1000000, cx: 2000000, cy: 2000000 },
      fillColor: '#123456',
      paragraphs: [{ runs: [{ text: 'Hello World', fontSize: 24 }] }],
    })

    const tblRes = addTable(opened, 0, {
      rows: 2,
      cols: 2,
      offset: { x: 4000000, y: 1000000, cx: 4000000, cy: 2000000 },
      colWidthsEmu: [1600000, 2400000],
      rowHeightsEmu: [800000, 1200000],
    })
    expect(tblRes).toBeTruthy()

    const beforeTable = opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'table',
    ) as TableElement
    const origCols = [...beforeTable.colWidths]
    const origRows = [...beforeTable.rowHeights]
    expect(origCols.length).toBe(2)
    expect(origRows.length).toBe(2)

    expect(setSlideSize(opened, 9144000, 6858000)).toBe(true)
    expect(opened.deck.size).toEqual({ cx: 9144000, cy: 6858000 })

    // s = min(0.75, 1) = 0.75; dx = 0; dy = (6858000 - 6858000 * 0.75) / 2 = 857250
    const s = 9144000 / 12192000
    const dy = (6858000 - 6858000 * s) / 2

    const afterSlide = opened.deck.slides[0]!
    const afterRect = afterSlide.elements[0] as TextElement
    expect(afterRect.transform.offset).toEqual({
      x: Math.round(1000000 * s),
      y: Math.round(1000000 * s + dy),
      cx: Math.round(2000000 * s),
      cy: Math.round(2000000 * s),
    })
    // Square remains 1:1
    expect(afterRect.transform.offset.cx).toBe(afterRect.transform.offset.cy)
    // Font size scaled proportionally: 24pt * 0.75 = 18pt
    expect(afterRect.text?.paragraphs[0]?.runs[0]?.fontSize).toBeCloseTo(18, 1)

    // Table colWidths and rowHeights scaled uniformly by 0.75
    const afterTable = afterSlide.elements.find((e) => e.type === 'table') as TableElement
    expect(afterTable.colWidths).toEqual(origCols.map((w) => Math.round(w * s)))
    expect(afterTable.rowHeights).toEqual(origRows.map((h) => Math.round(h * s)))
    expect(afterTable.transform.offset).toEqual({
      x: Math.round(4000000 * s),
      y: Math.round(1000000 * s + dy),
      cx: Math.round(4000000 * s),
      cy: Math.round(2000000 * s),
    })

    // Save & reopen preserves everything
    const reopened = await openPptx(await savePptx(opened))
    expect(reopened.deck.size).toEqual({ cx: 9144000, cy: 6858000 })
    const reRect = reopened.deck.slides[0]!.elements[0] as TextElement
    expect(reRect.text?.paragraphs[0]?.runs[0]?.fontSize).toBeCloseTo(18, 1)
    const reTable = reopened.deck.slides[0]!.elements.find(
      (e) => e.type === 'table',
    ) as TableElement
    expect(reTable.colWidths).toEqual(origCols.map((w) => Math.round(w * s)))
    expect(reTable.rowHeights).toEqual(origRows.map((h) => Math.round(h * s)))
  })

  it('4:3 -> 16:9 (maximize): scales uniformly by 4/3 with zero distortion and scales fonts & tables', async () => {
    const opened = await openPptx(await createBlankPptx())
    setSlideSize(opened, 9144000, 6858000)

    const slide = opened.deck.slides[0]!
    addElement(slide, {
      kind: 'rect',
      offset: { x: 1000000, y: 1000000, cx: 1200000, cy: 1200000 },
      fillColor: '#123456',
      paragraphs: [{ runs: [{ text: 'Max', fontSize: 18 }] }],
    })

    expect(setSlideSize(opened, 12192000, 6858000, 'maximize')).toBe(true)
    const s = 12192000 / 9144000 // 4/3
    const dy = (6858000 - 6858000 * s) / 2 // -1143000

    const el = opened.deck.slides[0]!.elements[0] as TextElement
    expect(el.transform.offset).toEqual({
      x: Math.round(1000000 * s),
      y: Math.round(1000000 * s + dy),
      cx: Math.round(1200000 * s),
      cy: Math.round(1200000 * s),
    })
    expect(el.transform.offset.cx).toBe(el.transform.offset.cy)
    // Font size scaled proportionally: 18pt * (4/3) = 24pt
    expect(el.text?.paragraphs[0]?.runs[0]?.fontSize).toBeCloseTo(24, 1)
  })

  it('custom size sets type="custom" and removes stale screen type', async () => {
    const opened = await openPptx(await createBlankPptx())
    setSlideSize(opened, 9144000, 6858000)
    expect(opened.archive.readText('ppt/presentation.xml')).toContain('type="screen4x3"')

    expect(setSlideSize(opened, 10000000, 5000000)).toBe(true)
    const presXml = opened.archive.readText('ppt/presentation.xml')!
    expect(presXml).toContain('cx="10000000"')
    expect(presXml).toContain('cy="5000000"')
    expect(presXml).toContain('type="custom"')
    expect(presXml).not.toContain('screen4x3')
  })

  it('grouped shapes preserve uniform aspect ratio and scale nested child font sizes', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const a = addElement(slide, {
      kind: 'rect',
      offset: { x: 1000000, y: 1000000, cx: 1000000, cy: 1000000 },
      paragraphs: [{ runs: [{ text: 'Child A', fontSize: 20 }] }],
    })
    const b = addElement(slide, {
      kind: 'ellipse',
      offset: { x: 3000000, y: 1000000, cx: 1000000, cy: 1000000 },
      paragraphs: [{ runs: [{ text: 'Child B', fontSize: 16 }] }],
    })
    groupElements(opened, 0, [a.id, b.id])

    expect(setSlideSize(opened, 9144000, 6858000, 'ensureFit')).toBe(true)
    const grp = opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
    expect(grp).toBeTruthy()
    // Group outer box was 3000000 x 1000000 (3:1); after 0.75 uniform scale it stays 3:1
    expect(grp.transform.offset.cx).toBe(2250000)
    expect(grp.transform.offset.cy).toBe(750000)
    const childA = grp.children[0] as TextElement
    const childB = grp.children[1] as TextElement
    expect(childA.text?.paragraphs[0]?.runs[0]?.fontSize).toBeCloseTo(15, 1)
    expect(childB.text?.paragraphs[0]?.runs[0]?.fontSize).toBeCloseTo(12, 1)
  })

  it('scales a:defRPr font sizes inside paragraph defaults and slide master txStyles', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const shape = addElement(slide, {
      kind: 'textbox',
      offset: { x: 1000000, y: 1000000, cx: 4000000, cy: 1000000 },
      paragraphs: [{ runs: [{ text: 'Default-sized run' }] }],
    })
    // Inject explicit <a:defRPr sz="2400"/> into the shape's paragraph properties
    const el = slide.elements.find((e) => e.id === shape.id)!
    el.anchor.originalXml = el.anchor.originalXml.replace(
      '<a:p>',
      '<a:p><a:pPr><a:defRPr sz="2400"/></a:pPr>',
    )

    // 16:9 -> 4:3 with ensureFit (s = 0.75): 2400 * 0.75 = 1800
    expect(setSlideSize(opened, 9144000, 6858000, 'ensureFit')).toBe(true)
    const afterXml = opened.deck.slides[0]!.elements[0]!.anchor.originalXml
    expect(afterXml).toContain('<a:defRPr sz="1800"/>')
  })

  it('explicit stretch mode: A -> B -> A restores original layout (idempotent round-trip)', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    addElement(slide, {
      kind: 'rect',
      offset: { x: 1234567, y: 765432, cx: 4567890, cy: 2345678 },
      fillColor: '#123456',
    })
    const before = { ...slide.elements[0]!.transform.offset }
    // 16:9 -> 3:4 portrait -> back
    setSlideSize(opened, 6858000, 9144000, 'stretch')
    setSlideSize(opened, 12192000, 6858000, 'stretch')
    const after = opened.deck.slides[0]!.elements[0]!.transform.offset
    expect(Math.abs(after.x - before.x)).toBeLessThanOrEqual(2)
    expect(Math.abs(after.y - before.y)).toBeLessThanOrEqual(2)
    expect(Math.abs(after.cx - before.cx)).toBeLessThanOrEqual(2)
    expect(Math.abs(after.cy - before.cy)).toBeLessThanOrEqual(2)
    expect(opened.deck.size).toEqual({ cx: 12192000, cy: 6858000 })
  })

  it('same size rejected (no empty history step created)', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(setSlideSize(opened, 12192000, 6858000)).toBe(false)
  })

  /**
   * sldSz was rewritten with a double-quoted cx=/cy= pattern only, so a deck
   * that single-quotes its attributes kept the old size in the saved file while
   * every element offset was rescaled in the model to match a size never written.
   */
  it('rewrites a single-quoted p:sldSz and saves the size it rescaled to', async () => {
    const opened = await openPptx(await createBlankPptx())
    const presPath = 'ppt/presentation.xml'
    const pres = opened.archive.readText(presPath)!
    const singleQuoted = pres.replace(/<p:sldSz\b[^>]*\/>/, (tag) =>
      tag.replace(/="([^"]*)"/g, "='$1'"),
    )
    expect(singleQuoted).toMatch(/<p:sldSz\b[^>]*cx='\d+'/)
    opened.archive.entries.set(presPath, Buffer.from(singleQuoted))

    const slide = opened.deck.slides[0]!
    addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: 12192000, cy: 6858000 } })

    expect(setSlideSize(opened, 9144000, 6858000)).toBe(true)
    expect(slide.elements[0]!.transform.offset.cx).toBe(9144000)
    // The file must carry the same size the model was rescaled to
    const after = opened.archive.readText(presPath)!
    expect(after).toMatch(/<p:sldSz\b[^>]*cx="9144000"/)
    expect(after).toMatch(/<p:sldSz\b[^>]*cy="6858000"/)
    expect(after).toMatch(/<p:sldSz\b[^>]*type="screen4x3"/)

    const reopened = await openPptx(await savePptx(opened))
    expect(reopened.deck.size).toEqual({ cx: 9144000, cy: 6858000 })
  })

  it('reports failure when p:sldSz carries no cx or cy to rewrite', async () => {
    const opened = await openPptx(await createBlankPptx())
    const presPath = 'ppt/presentation.xml'
    const pres = opened.archive.readText(presPath)!
    opened.archive.entries.set(
      presPath,
      Buffer.from(pres.replace(/<p:sldSz\b[^>]*\/>/, '<p:sldSz type="screen16x9"/>')),
    )

    // Rescaling here would rewrite every offset against a size the file never gets
    expect(setSlideSize(opened, 9144000, 6858000)).toBe(false)
    expect(opened.deck.size).toEqual({ cx: 12192000, cy: 6858000 })
  })
})

describe('setSlideSize scales masters in sync', () => {
  it('when shrinking with ensureFit, layout/master elements scale uniformly and center, part bytes written back', async () => {
    const { listMasterParts, parseMasterPart } = await import('../src/master-edit')
    const { readFileSync } = await import('node:fs')
    const { fileURLToPath } = await import('node:url')
    const { dirname, join } = await import('node:path')
    const here = dirname(fileURLToPath(import.meta.url))
    const opened = await openPptx(readFileSync(join(here, 'fixtures', '01_standard_business.pptx')))
    const parts = listMasterParts(opened.archive)
    expect(parts.length).toBeGreaterThan(0)
    const before = parseMasterPart(opened.archive, parts[0]!.partPath)!
    const el0 = before.elements.find((e) => e.transform.offset.cx > 0)
    expect(el0).toBeTruthy()
    const oldCx = el0!.transform.offset.cx

    const oldSize = { ...opened.deck.size }
    setSlideSize(opened, 9144000, 6858000, 'ensureFit')
    const after = parseMasterPart(opened.archive, parts[0]!.partPath)!
    const sx = 9144000 / oldSize.cx
    const sy = 6858000 / oldSize.cy
    const s = Math.min(sx, sy)
    const dx = (9144000 - oldSize.cx * s) / 2
    const dy = (6858000 - oldSize.cy * s) / 2
    before.elements.forEach((b, i) => {
      // Passthrough without p:xfrm cannot be patched; skip it (the engine skips it too)
      if (!b.transform.offset.cx || b.type === 'passthrough') return
      const a = after.elements[i]!
      // PowerPoint scales master/layout placeholders with the canvas aspect (sx, sy, no letterbox);
      // non-placeholder decorations scale uniformly with centering offset.
      const xScale = b.placeholder ? sx : s
      const yScale = b.placeholder ? sy : s
      const xOff = b.placeholder ? 0 : dx
      const yOff = b.placeholder ? 0 : dy
      expect(
        Math.abs(a.transform.offset.cx - Math.round(b.transform.offset.cx * xScale)),
      ).toBeLessThanOrEqual(1)
      expect(
        Math.abs(a.transform.offset.cy - Math.round(b.transform.offset.cy * yScale)),
      ).toBeLessThanOrEqual(1)
      expect(
        Math.abs(a.transform.offset.x - Math.round(b.transform.offset.x * xScale + xOff)),
      ).toBeLessThanOrEqual(1)
      expect(
        Math.abs(a.transform.offset.y - Math.round(b.transform.offset.y * yScale + yOff)),
      ).toBeLessThanOrEqual(1)
    })
    expect(oldCx).toBeGreaterThan(0)
  })

  it('when enlarging width with maximize, master decorations scale uniformly while placeholders follow canvas aspect', async () => {
    const { listMasterParts, parseMasterPart } = await import('../src/master-edit')
    const { readFileSync } = await import('node:fs')
    const { fileURLToPath } = await import('node:url')
    const { dirname, join } = await import('node:path')
    const here = dirname(fileURLToPath(import.meta.url))
    const opened = await openPptx(readFileSync(join(here, 'fixtures', '01_standard_business.pptx')))
    const parts = listMasterParts(opened.archive)
    expect(parts.length).toBeGreaterThan(0)
    const before = parseMasterPart(opened.archive, parts[0]!.partPath)!

    const old = { ...opened.deck.size }
    expect(setSlideSize(opened, old.cx * 2, old.cy, 'maximize')).toBe(true)
    const after = parseMasterPart(opened.archive, parts[0]!.partPath)!
    before.elements.forEach((b, i) => {
      if (!b.transform.offset.cx || b.type === 'passthrough') return
      const a = after.elements[i]!
      expect(
        Math.abs(a.transform.offset.cx - Math.round(b.transform.offset.cx * 2)),
      ).toBeLessThanOrEqual(1)
      const expectedCy = b.placeholder ? b.transform.offset.cy : Math.round(b.transform.offset.cy * 2)
      expect(Math.abs(a.transform.offset.cy - expectedCy)).toBeLessThanOrEqual(1)
    })
  })
})

describe('setElementImageFill', () => {
  it('shape fill replaced by blipFill, media/rels land in the package', async () => {
    const { setElementImageFill } = await import('../src/index')
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const r = addElement(slide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: 1000, cy: 1000 },
      fillColor: '#FF0000',
    })
    const png = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
      'base64',
    )
    const mediaPath = setElementImageFill(opened, slide, r.id, { bytes: png, ext: 'png' })
    expect(mediaPath).toMatch(/^ppt\/media\/image\d+\.png$/)
    const el = slide.elements.find((e) => e.id === r.id)!
    expect(el.anchor.originalXml).toContain('<a:blipFill rotWithShape="1"><a:blip r:embed="rId')
    expect(el.anchor.originalXml).not.toContain('FF0000')
    expect((el as import('../src/types').TextElement).fill).toMatchObject({
      type: 'image',
      mediaRef: mediaPath,
    })
    // Save and reopen: media part exists, blipFill parses back to a picture fill
    const reopened = await openPptx(await savePptx(opened))
    expect(reopened.archive.entries.has(mediaPath!)).toBe(true)
  })

  it('tile mode + landed-media reuse: second shape adds no media part, both tile', async () => {
    const { setElementImageFill } = await import('../src/index')
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const a = addElement(slide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: 1000, cy: 1000 },
      fillColor: '#FF0000',
    })
    const b = addElement(slide, {
      kind: 'rect',
      offset: { x: 2000, y: 0, cx: 1000, cy: 1000 },
      fillColor: '#00FF00',
    })
    const png = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
      'base64',
    )
    const mediaCount = () =>
      [...opened.archive.entries.keys()].filter((p) => p.startsWith('ppt/media/')).length
    const before = mediaCount()
    const landed = setElementImageFill(
      opened,
      slide,
      a.id,
      { bytes: png, ext: 'png' },
      {
        tile: true,
      },
    )
    expect(landed).toMatch(/^ppt\/media\/image\d+\.png$/)
    expect(mediaCount()).toBe(before + 1)
    // second target reuses the landed part: only a fill swap, no new media
    const reused = setElementImageFill(opened, slide, b.id, { mediaPath: landed! }, { tile: true })
    expect(reused).toBe(landed)
    expect(mediaCount()).toBe(before + 1)
    for (const id of [a.id, b.id]) {
      const el = slide.elements.find((e) => e.id === id)!
      expect(el.anchor.originalXml).toContain('<a:tile')
      // tile metrics mirror what parse restores, so pre-save render scales tiles correctly
      expect((el as import('../src/types').TextElement).fill).toMatchObject({
        type: 'image',
        mode: 'tile',
        tile: { tx: 0, ty: 0, sx: 1, sy: 1, algn: 'tl' },
      })
    }
    // a failed lookup must not land an orphaned media part
    expect(setElementImageFill(opened, slide, 'no-such-id', { bytes: png, ext: 'png' })).toBeNull()
    expect(mediaCount()).toBe(before + 1)
  })
})
