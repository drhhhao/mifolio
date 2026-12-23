import { test } from '@playwright/test'
import {
  blurToCanvas,
  closeDeck,
  cmd,
  deckOutline,
  fixtureCopy,
  key,
  nodes,
  openDeck,
  railSelect,
  record,
  renderSlides,
  save,
  scratchPptx,
  zipEntry,
  zipList,
} from './lib'

const F = 'slides'

test('new blank deck defaults', async () => {
  test.setTimeout(120_000)
  const path = await scratchPptx('blank.pptx')
  const d = await openDeck(path, 'blank')
  try {
    const size = await d.page.evaluate(() => (window as any).slidesApi.getSlideSize())
    const layouts = await d.page.evaluate(() => (window as any).slidesApi.getLayouts())
    const s = await renderSlides(d)
    const n0 = await nodes(d, 0)
    await blurToCanvas(d)
    await key(d, 'Control+m', 800)
    const n1 = await nodes(d, 1)
    const cur = await d.page.evaluate(() => document.querySelector('.slide-list .thumb.active')?.getAttribute('data-index'))
    await save(d)
    const theme = await zipEntry(path, 'ppt/theme/theme1.xml')
    const master = await zipEntry(path, 'ppt/slideMasters/slideMaster1.xml')
    record(F, 'blankDeck', {
      sizeEmu: size,
      slideCount: s.length,
      slide1Nodes: n0,
      layoutsApi: layouts,
      afterCtrlM: { count: (await renderSlides(d)).length, current: cur, slide2Nodes: n1 },
      outline: await deckOutline(path),
      parts: (await zipList(path)).filter((p) => /slideLayouts\/slideLayout\d+\.xml$/.test(p)),
      accent1: /<a:accent1>.*?val="([0-9A-F]{6})"/.exec(theme)?.[1],
      majorLatin: /<a:majorFont><a:latin typeface="([^"]*)"/.exec(theme)?.[1],
      minorLatin: /<a:minorFont><a:latin typeface="([^"]*)"/.exec(theme)?.[1],
      masterTxStyles: /<p:txStyles>.*<\/p:txStyles>|<p:txStyles>.*?\/>/.exec(master)?.[0]?.slice(0, 400),
    })
  } finally {
    await closeDeck(d, 'blank')
  }
})

test('new slide layout and position (PowerPoint fixture)', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-newslide.pptx')
  const d = await openDeck(path, 'newslide')
  try {
    const before = await deckOutline(path)
    // On slide 1 (Title Slide) press Ctrl+M
    await railSelect(d, 0)
    await blurToCanvas(d)
    await key(d, 'Control+m', 800)
    const cur1 = await d.page.evaluate(() => document.querySelector('.slide-list .thumb.active')?.getAttribute('data-index'))
    // now on new slide 2; go to blank slide (index 3 now) and Ctrl+M
    await railSelect(d, 3)
    await blurToCanvas(d)
    await key(d, 'Control+m', 800)
    const cur2 = await d.page.evaluate(() => document.querySelector('.slide-list .thumb.active')?.getAttribute('data-index'))
    // Title Only slide (last = index 6) Ctrl+M
    const count = (await renderSlides(d)).length
    await railSelect(d, count - 1)
    await blurToCanvas(d)
    await key(d, 'Control+m', 800)
    await save(d)
    const after = await deckOutline(path)
    const newSlideNodes = await nodes(d, 1)
    record(F, 'newSlideLayout', {
      before: before.map((s) => s.layout),
      after: after.map((s) => ({ layout: s.layout, ph: s.ph })),
      activeAfterFirstCtrlM: cur1,
      activeAfterSecondCtrlM: cur2,
      newSlide2Nodes: newSlideNodes.map((n) => ({ type: n.type, ph: n.ph, text: n.text, box: n.box })),
    })
  } finally {
    await closeDeck(d, 'newslide')
  }
})

test('thumbnail rail keys: Enter, Ctrl+D, Delete, Ctrl+Up/Down, hide', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-rail.pptx')
  const d = await openDeck(path, 'rail')
  const out: Record<string, unknown> = {}
  const parts = async () => (await renderSlides(d)).map((s: any) => s.partPath)
  try {
    const p0 = await parts()
    out.initial = p0
    // Enter in rail
    await railSelect(d, 1)
    await key(d, 'Enter', 700)
    const p1 = await parts()
    out.enterInRail = { count: p1.length, active: await d.page.evaluate(() => document.querySelector('.slide-list .thumb.active')?.getAttribute('data-index')), changed: p1.length !== p0.length }
    // Ctrl+D in rail
    await railSelect(d, 1)
    await key(d, 'Control+d', 700)
    const p2 = await parts()
    out.ctrlDInRail = {
      count: p2.length,
      active: await d.page.evaluate(() => document.querySelector('.slide-list .thumb.active')?.getAttribute('data-index')),
      order: p2,
    }
    // Delete in rail
    const nBefore = p2.length
    await railSelect(d, 2)
    await key(d, 'Delete', 700)
    const p3 = await parts()
    out.deleteInRail = {
      countBefore: nBefore,
      countAfter: p3.length,
      active: await d.page.evaluate(() => document.querySelector('.slide-list .thumb.active')?.getAttribute('data-index')),
    }
    // Ctrl+Down / Ctrl+Up move slide (PowerPoint: Ctrl+Down moves selected slide down one)
    await railSelect(d, 0)
    const q0 = await parts()
    await key(d, 'Control+ArrowDown', 700)
    const q1 = await parts()
    out.ctrlDownInRail = { before: q0.slice(0, 3), after: q1.slice(0, 3), moved: q0[0] !== q1[0] }
    await railSelect(d, 2)
    await key(d, 'Control+Shift+ArrowUp', 700)
    const q2 = await parts()
    out.ctrlShiftUpInRail = { before: q1.slice(0, 3), after: q2.slice(0, 3), moved: q2[0] !== q1[0] }
    // Hide slide via command
    await railSelect(d, 1)
    await cmd(d, 'hide-slide')
    const s = await renderSlides(d)
    out.hideSlide = { hidden: s[1]?.hidden ?? false }
    // Ctrl+Z after delete-slide etc. skipped
    // Drag reorder: drag thumb 0 below thumb 2
    const t0 = d.page.locator('.slide-list .thumb[data-index="0"]')
    const t2 = d.page.locator('.slide-list .thumb[data-index="2"]')
    const b0 = await t0.boundingBox()
    const b2 = await t2.boundingBox()
    const r0 = await parts()
    if (b0 && b2) {
      await d.page.mouse.move(b0.x + b0.width / 2, b0.y + b0.height / 2)
      await d.page.mouse.down()
      await d.page.mouse.move(b0.x + b0.width / 2, b0.y + b0.height / 2 + 10, { steps: 3 })
      await d.page.mouse.move(b2.x + b2.width / 2, b2.y + b2.height * 0.9, { steps: 10 })
      await d.page.mouse.up()
      await d.page.waitForTimeout(700)
    }
    const r1 = await parts()
    out.dragReorder = { before: r0.slice(0, 4), after: r1.slice(0, 4) }
    record(F, 'rail', out)
  } finally {
    record(F, 'rail', out)
    await closeDeck(d, 'rail')
  }
})
