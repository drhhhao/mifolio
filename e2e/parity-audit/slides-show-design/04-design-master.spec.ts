/**
 * Design / master / sections / header-footer / views, recorded and read back through PowerPoint.
 */
import { test } from '@playwright/test'
import {
  api,
  blur,
  clickRibbonTab,
  closeDeck,
  cmd,
  openDeck,
  pptDump,
  record,
  save,
  scratchCopy,
  shot,
  zipEntry,
} from './lib'

const F = '04-design-master'

const boxes = async (d: any) => {
  const s = (await api<any[]>(d, 'getRenderSlides'))[0]
  const k = 960 / s.widthPx // px → pt at the 16:9 width; recomputed below per size
  return {
    widthPx: s.widthPx,
    heightPx: s.heightPx,
    nodes: s.nodes
      .filter((n: any) => !n.decoration)
      .map((n: any) => ({ name: n.name, x: n.box.x, y: n.box.y, w: n.box.w, h: n.box.h, k })),
  }
}

for (const [fixture, target, mode] of [
  ['size43.pptx', [12192000, 6858000], 'ensureFit'],
  ['size43.pptx', [12192000, 6858000], 'maximize'],
  ['size169.pptx', [9144000, 6858000], 'ensureFit'],
  ['size169.pptx', [9144000, 6858000], 'maximize'],
] as const) {
  test(`slide size ${fixture} -> ${target.join('x')} ${mode}`, async () => {
    test.setTimeout(180_000)
    const path = await scratchCopy(`sz-${mode}-${fixture}`, fixture)
    const d = await openDeck(path, `sz-${mode}`)
    const res: Record<string, any> = {}
    try {
      res.before = await api(d, 'getSlideSize')
      res.boxesBefore = await boxes(d)
      res.set = !!(await api(d, 'setSlideSize', { cx: target[0], cy: target[1], scaleMode: mode }))
      res.after = await api(d, 'getSlideSize')
      res.boxesAfter = await boxes(d)
      res.save = (await save(d))?.ok
      const ppt = pptDump(path, `sz-${mode}-${fixture.replace('.pptx', '')}`)
      res.ppt = { size: ppt.size, shapes: ppt.slides?.[0]?.shapes?.map((s: any) => ({ n: s.name, l: s.l, t: s.t, w: s.w, h: s.h, size: s.size })), error: ppt.error }
    } finally {
      record(F, `size:${fixture}:${mode}`, res)
      await closeDeck(d, `sz-${mode}`)
    }
  })
}

test('blank deck: layouts, master, theme; themes / variants galleries', async () => {
  test.setTimeout(180_000)
  const path = await scratchCopy('blank.pptx')
  const d = await openDeck(path, 'blank')
  const res: Record<string, any> = {}
  try {
    const lay = await api<any>(d, 'getLayouts')
    res.layouts = lay?.layouts?.map((l: any) => `${l.name}|${l.layoutType}|${l.path}`)
    res.firstSlide = (await api<any[]>(d, 'getRenderSlides'))[0]?.nodes?.map((n: any) => n.placeholder ?? n.type)
    res.themeFonts = await api(d, 'getThemeFonts').catch((e: Error) => String(e))
    res.themeColors = await api(d, 'getThemeColors').catch((e: Error) => String(e))
    res.size = await api(d, 'getSlideSize')
    await clickRibbonTab(d, 'Design')
    await shot(d, 'design-tab')
    res.designTabButtons = await d.page.evaluate(() =>
      [...document.querySelectorAll('.ribbon-body button')].map((b) => (b.textContent ?? '').trim() || b.getAttribute('data-tip') || b.getAttribute('aria-label')).filter(Boolean),
    )
    // new slide after the first: which layout
    await blur(d)
    await cmd(d, 'new-slide')
    res.secondSlide = (await api<any[]>(d, 'getRenderSlides'))[1]?.nodes?.map((n: any) => n.placeholder ?? n.type)
    res.save = (await save(d))?.ok
    const ppt = pptDump(path, 'blank')
    res.ppt = { layouts: ppt.layouts, masterPlaceholders: ppt.masterPlaceholders, themeFonts: ppt.themeFonts, slides: ppt.slides?.map((s: any) => ({ layout: s.layout, shapes: s.shapes?.map((x: any) => x.name) })), error: ppt.error }
  } finally {
    record(F, 'blank', res)
    await closeDeck(d, 'blank')
  }
})

test('master: title font change propagates; layout insert/rename/delete-used', async () => {
  test.setTimeout(180_000)
  const path = await scratchCopy('master.pptx', 'rich.pptx')
  const d = await openDeck(path, 'master')
  const res: Record<string, any> = {}
  try {
    const ent = await api<any>(d, 'masterEnter', 1280)
    res.items = ent?.items?.map((i: any) => `${i.kind}:${i.name}:${i.partPath}`)
    const master = ent?.items?.[0]?.partPath
    res.edit = !!(await api(d, 'masterEditTextStyle', { masterPartPath: master, role: 'titleStyle', level: 1, patch: { fontFamily: 'Arial', color: '#FF0000' } }).catch((e: Error) => String(e)))
    const ins = await api<any[]>(d, 'masterInsertLayout', { masterPartPath: master })
    const added = ins?.find((i: any) => !ent.items.some((o: any) => o.partPath === i.partPath))
    res.inserted = added && { name: added.name, ph: added.slide?.nodes?.map((n: any) => n.placeholder ?? n.type) }
    if (added) res.renamed = (await api<any[]>(d, 'masterRenameLayout', { layoutPartPath: added.partPath, newName: 'My Layout' }))?.map((i: any) => i.name)
    // delete a layout in use (Title and Content is used by slide 2)
    const used = ent.items.find((i: any) => i.kind === 'layout' && /Title and Content|标题和内容/.test(i.name))
    res.deleteUsed = used ? (await api<any[]>(d, 'masterDeleteLayout', { layoutPartPath: used.partPath }).catch((e: Error) => String(e))) : 'no layout'
    if (Array.isArray(res.deleteUsed)) res.deleteUsed = res.deleteUsed.map((i: any) => i.name)
    await api(d, 'masterClose')
    const s = await api<any[]>(d, 'getRenderSlides')
    const font = (n: any) => n?.text?.lines?.[0]?.runs?.find((r: any) => !r.isBullet)
    res.slideTitles = s.slice(0, 4).map((sl: any) => {
      const t = sl.nodes.find((n: any) => n.placeholder === 'title' || n.placeholder === 'ctrTitle')
      return t ? { font: font(t)?.fontFamily, color: font(t)?.color } : null
    })
    res.save = (await save(d))?.ok
    const ppt = pptDump(path, 'master')
    res.ppt = {
      error: ppt.error,
      masterTitleFont: ppt.masterTitleFont,
      layouts: ppt.layouts,
      slideTitleFonts: ppt.slides?.map((x: any) => x.shapes?.find((y: any) => y.ph === 1 || y.ph === 3)?.font),
    }
  } finally {
    record(F, 'master', res)
    await closeDeck(d, 'master')
  }
})

test('sections, header/footer, hidden flag, notes; read back by PowerPoint', async () => {
  test.setTimeout(180_000)
  const path = await scratchCopy('sections.pptx', 'show.pptx')
  const d = await openDeck(path, 'sections')
  const res: Record<string, any> = {}
  try {
    res.sec0 = await api(d, 'getSections')
    res.add = await api(d, 'addSection', { atSlideIndex: 2, name: 'Sec B' })
    const secs = res.add as any[]
    if (secs?.length) {
      res.rename = await api(d, 'renameSection', { id: secs[0].id, name: 'Renamed' })
      res.move = (await api<any>(d, 'moveSection', { id: secs[secs.length - 1].id, dir: 'up' }))?.sections
    }
    res.hf = !!(await api(d, 'applyHeaderFooter', { footer: 'FOOT', slideNum: true, date: null, dateAuto: false, fitWidthPx: 1280 }))
    res.hfRead = await api(d, 'getHeaderFooter', 0).catch((e: Error) => String(e))
    res.save = (await save(d))?.ok
    const ppt = pptDump(path, 'sections')
    res.ppt = { error: ppt.error, sections: ppt.sections, slides: ppt.slides?.map((s: any) => ({ i: s.i, hidden: s.hidden, hf: s.hf, names: s.shapes?.map((x: any) => x.name).join(','), title: s.shapes?.[0]?.text })) }
    res.presXmlSections = /<p14:sectionLst[\s\S]*?<\/p14:sectionLst>/.exec(await zipEntry(path, 'ppt/presentation.xml'))?.[0]
  } finally {
    record(F, 'sections-hf', res)
    await closeDeck(d, 'sections')
  }
})

test('views: normal / outline / sorter / notes page / reading, zoom fit', async () => {
  test.setTimeout(180_000)
  const path = await scratchCopy('views.pptx', 'rich.pptx')
  const d = await openDeck(path, 'views')
  const res: Record<string, any> = {}
  const probe = () =>
    d.page.evaluate(() => ({
      outline: !!document.querySelector('.outline-view, .outline-pane, [class*="outline-"]'),
      sorter: !!document.querySelector('.sorter, .slide-sorter, [class*="sorter"]'),
      notesPage: !!document.querySelector('.notes-page-view, [class*="notes-page"]'),
      reading: !!document.querySelector('.slideshow'),
      stage: !!document.querySelector('.stage-wrap canvas'),
      zoom: (document.querySelector('.zoom-label, .status-zoom, [class*="zoom-pct"]') as HTMLElement | null)?.textContent ?? null,
    }))
  try {
    for (const v of ['view-outline', 'view-sorter', 'view-notes', 'view-reading', 'view-normal']) {
      await cmd(d, v)
      await d.page.waitForTimeout(800)
      res[v] = await probe()
      await shot(d, v)
      if (v === 'view-reading') {
        await d.page.keyboard.press('Escape')
        await d.page.waitForTimeout(600)
      }
    }
    await cmd(d, 'zoom-in')
    res.zoomIn = await probe()
    await cmd(d, 'zoom-fit')
    res.zoomFit = await probe()
    // Ctrl+Shift+Tab: PowerPoint toggles Outline / Thumbnails pane
    await blur(d)
    await d.page.keyboard.press('Control+Shift+Tab')
    await d.page.waitForTimeout(600)
    res.ctrlShiftTab = await probe()
  } finally {
    record(F, 'views', res)
    await closeDeck(d, 'views')
  }
})
