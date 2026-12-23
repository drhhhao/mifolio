/**
 * Save fidelity, both ways.
 * 1) rich.pptx made by PowerPoint COM (layouts, bullet levels, link, table, chart, picture, gradient,
 *    shadow, group, rotation, flips, arrow line, animations, transitions, notes, hidden slide,
 *    sections, auto-advance) -> Mifolio opens, exports each slide as PNG (compared with PowerPoint's
 *    Slide.Export PNGs), saves -> PowerPoint COM reads the object model back.
 * 2) A deck made from scratch in Mifolio -> PowerPoint COM opens it (repair? objects intact?).
 */
import { test } from '@playwright/test'
import { mkdirSync, readdirSync, copyFileSync } from 'node:fs'
import { join } from 'node:path'
import { OUT, api, blur, closeDeck, cmd, openDeck, pptDump, record, save, scratchCopy, shot, type Deck } from './lib'

const F = '05-fidelity'

async function exportPngs(d: Deck, dir: string): Promise<string[]> {
  mkdirSync(dir, { recursive: true })
  await d.app.evaluate(({ ipcMain }, target) => {
    try {
      ipcMain.removeHandler('slides:pick-export-dir')
    } catch {}
    ipcMain.handle('slides:pick-export-dir', () => target)
  }, dir)
  await cmd(d, 'export-images')
  for (let i = 0; i < 60; i++) {
    await d.page.waitForTimeout(500)
    const files = readdirSync(dir).filter((f) => f.endsWith('.png'))
    if (files.length > 0) {
      await d.page.waitForTimeout(1500)
      return readdirSync(dir).filter((f) => f.endsWith('.png'))
    }
  }
  return []
}

test('PowerPoint deck -> Mifolio render + save -> PowerPoint readback', async () => {
  test.setTimeout(360_000)
  const path = await scratchCopy('rich-roundtrip.pptx', 'rich.pptx')
  const d = await openDeck(path, 'rich')
  const res: Record<string, any> = {}
  try {
    const slides = await api<any[]>(d, 'getRenderSlides')
    res.mifSlides = slides.map((s: any, i: number) => ({
      i: i + 1,
      hidden: s.hidden,
      nodes: s.nodes.filter((n: any) => !n.decoration).map((n: any) => `${n.type}:${n.name ?? ''}`),
    }))
    res.sections = await api(d, 'getSections')
    res.notes = []
    for (let i = 0; i < slides.length; i++) res.notes.push(await api(d, 'getNotes', i).catch(() => null))
    res.anims = []
    for (let i = 0; i < slides.length; i++) res.anims.push((await api<any[]>(d, 'getAnimations', i)).map((a) => `${a.targetName}:${a.effect}:${a.trigger}:${a.durationMs}`))
    res.trans = []
    for (let i = 0; i < slides.length; i++) res.trans.push(await api(d, 'getTransitionInfo', i))
    res.pngs = await exportPngs(d, join(OUT, 'png-mifolio'))
    await shot(d, 'rich-open')
    // a no-op edit, so the save writes every part again
    await blur(d)
    res.save = (await save(d))?.ok
    copyFileSync(path, join(OUT, 'rich-saved-by-mifolio.pptx'))
    res.ppt = pptDump(path, 'rich-after-mifolio', join(OUT, 'png-office-after-mifolio'))
  } finally {
    record(F, 'rich', res)
    await closeDeck(d, 'rich')
  }
})

test('master edited in PowerPoint (title Arial red): Mifolio renders slide titles from it', async () => {
  test.setTimeout(180_000)
  const path = await scratchCopy('master-arial.pptx', 'master-arial.pptx')
  const d = await openDeck(path, 'master-arial')
  const res: Record<string, any> = {}
  try {
    const s = await api<any[]>(d, 'getRenderSlides')
    res.titles = s.slice(0, 4).map((sl: any) => {
      const t = sl.nodes.find((n: any) => n.placeholder === 'title' || n.placeholder === 'ctrTitle')
      const r = t?.text?.lines?.[0]?.runs?.find((x: any) => !x.isBullet)
      return r ? { font: r.fontFamily, color: r.color } : null
    })
    await shot(d, 'master-arial')
  } finally {
    record(F, 'master-arial', res)
    await closeDeck(d, 'master-arial')
  }
})

test('deck made in Mifolio -> PowerPoint opens it', async () => {
  test.setTimeout(360_000)
  const path = await scratchCopy('made-in-mifolio.pptx', 'size169.pptx')
  const d = await openDeck(path, 'made')
  const res: Record<string, any> = {}
  const step = async (name: string, fn: () => Promise<unknown>) => {
    try {
      res[name] = await fn()
    } catch (e) {
      res[name] = `ERR ${String(e).slice(0, 200)}`
    }
  }
  try {
    await blur(d)
    // slide 2: new slide (layout as Mifolio picks), table, chart, SmartArt, picture-less shapes
    await cmd(d, 'new-slide')
    await step('addTable', () => api(d, 'addTable', { slideIndex: 1, rows: 3, cols: 3, xPx: 80, yPx: 80, wPx: 600, hPx: 200, fitWidthPx: 1280 }))
    await step('addChart', () => api(d, 'addChart', { slideIndex: 1, kind: 'bar', categories: ['A', 'B', 'C'], series: [{ name: 'S1', values: [1, 3, 2] }], xPx: 700, yPx: 300, wPx: 500, hPx: 350, fitWidthPx: 1280 }))
    await cmd(d, 'new-slide')
    await step('addSmartArt', () => api(d, 'addSmartArt', { slideIndex: 2, layout: 'list', items: ['One', 'Two', 'Three'], xPx: 100, yPx: 100, wPx: 900, hPx: 450, fitWidthPx: 1280 }))
    // transitions, animations (fresh timing on a PowerPoint-made slide and on new slides), notes, hidden, section
    await step('trans1', () => api(d, 'setTransition', { slideIndex: 0, kind: 'fade' }))
    await step('trans2', () => api(d, 'setTransition', { slideIndex: 1, kind: 'gallery' }))
    const ids = (await api<any[]>(d, 'getRenderSlides'))[0].nodes.filter((n: any) => !n.decoration).map((n: any) => n.sourceId)
    await step('anim', () =>
      api(d, 'setAnimations', {
        slideIndex: 0,
        items: [
          { sourceId: ids[2], effect: 'flyIn', trigger: 'onClick', durationMs: 500, delayMs: 0 },
          { sourceId: ids[3], effect: 'fade', trigger: 'afterPrev', durationMs: 500, delayMs: 0 },
        ],
      }),
    )
    await step('notes', () => api(d, 'setNotes', { slideIndex: 0, text: 'Mifolio notes' }))
    await step('hidden', () => api(d, 'setSlideHidden', { slideIndex: 1, hidden: true }))
    await step('section', () => api(d, 'addSection', { atSlideIndex: 1, name: 'Second' }))
    res.mifSlides = (await api<any[]>(d, 'getRenderSlides')).map((s: any) => s.nodes.filter((n: any) => !n.decoration).map((n: any) => `${n.type}:${n.name ?? ''}`))
    res.save = (await save(d))?.ok
    copyFileSync(path, join(OUT, 'made-in-mifolio.pptx'))
    res.ppt = pptDump(path, 'made-in-mifolio', join(OUT, 'png-office-made-in-mifolio'))
  } finally {
    record(F, 'made', res)
    await closeDeck(d, 'made')
  }
})
