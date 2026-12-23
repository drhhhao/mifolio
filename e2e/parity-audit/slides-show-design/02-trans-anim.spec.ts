/**
 * Transitions and animations: what Mifolio applies by default (duration, trigger, numbering,
 * apply-to-all) and what PowerPoint reads back from the deck Mifolio saves (COM, read-only).
 */
import { test } from '@playwright/test'
import {
  api,
  blur,
  clickNode,
  clickRibbonTab,
  closeDeck,
  cmd,
  openDeck,
  pptDump,
  railSelect,
  record,
  save,
  scratchCopy,
  shot,
  zipEntry,
  type Deck,
} from './lib'

const F = '02-trans-anim'

const KINDS = [
  'morph', 'fade', 'push', 'wipe', 'split', 'reveal', 'cut', 'randomBars', 'shape', 'pull', 'cover', 'flash',
  'fallOver', 'drape', 'curtains', 'wind', 'prestige', 'fracture', 'crush', 'peelOff', 'pageCurl', 'airplane',
  'origami', 'dissolve', 'checkerboard', 'blinds', 'clock', 'ripple', 'honeycomb', 'glitter', 'vortex', 'shred',
  'switch', 'flip', 'gallery', 'cube', 'doors', 'box', 'comb', 'zoom', 'pan', 'ferrisWheel', 'conveyor', 'rotate',
  'window', 'orbit', 'flyThrough', 'random',
]

async function transitionDurationField(d: Deck): Promise<string | null> {
  return d.page.evaluate(() => {
    const labels = [...document.querySelectorAll('.ribbon-body label')]
    const l = labels.find((x) => /Duration/.test(x.textContent ?? ''))
    return (l?.querySelector('input[type="number"]') as HTMLInputElement | null)?.value ?? null
  })
}

test('transitions: every kind applied, read back by Mifolio and by PowerPoint', async () => {
  test.setTimeout(420_000)
  const path = await scratchCopy('trans.pptx')
  const d = await openDeck(path, 'trans')
  const res: Record<string, any> = { kinds: {} }
  try {
    await blur(d)
    for (let i = 1; i < KINDS.length; i++) await cmd(d, 'new-slide')
    const n = (await api<any[]>(d, 'getRenderSlides')).length
    res.slides = n
    for (let i = 0; i < KINDS.length && i < n; i++) {
      const ok = await api(d, 'setTransition', { slideIndex: i, kind: KINDS[i] })
      const info = await api(d, 'getTransitionInfo', i)
      res.kinds[KINDS[i]!] = { ok, info }
    }
    // the ribbon Duration box for a few kinds (what the user sees right after applying)
    await clickRibbonTab(d, 'Transitions')
    for (const k of ['fade', 'push', 'wipe', 'split', 'cover', 'morph', 'random', 'shape', 'reveal']) {
      const i = KINDS.indexOf(k)
      await railSelect(d, i)
      await d.page.waitForTimeout(300)
      res.kinds[k].ribbonSeconds = await transitionDurationField(d)
    }
    await shot(d, 'transitions-tab')
    res.save = await save(d)
    // xml of a few
    for (const k of ['fade', 'push', 'wipe', 'cover', 'morph', 'random']) {
      const xml = await zipEntry(path, `ppt/slides/slide${KINDS.indexOf(k) + 1}.xml`)
      res.kinds[k].xml = /<mc:AlternateContent[\s\S]*?<\/mc:AlternateContent>|<p:transition[\s\S]*?<\/p:transition>|<p:transition[^>]*\/>/.exec(xml)?.[0]?.slice(0, 700)
    }
    // the same deck reopened in Mifolio
    res.ppt = pptDump(path, 'trans')
  } finally {
    record(F, 'transitions', res)
    await closeDeck(d, 'trans')
  }
})

test('transitions: Apply To All copies effect, duration and advance time', async () => {
  test.setTimeout(240_000)
  const path = await scratchCopy('trans-all.pptx', 'show.pptx')
  const d = await openDeck(path, 'trans-all')
  const res: Record<string, any> = {}
  try {
    await api(d, 'setTransition', { slideIndex: 1, kind: 'fade' })
    await api(d, 'setTransitionOptions', { slideIndex: 1, durationMs: 1500, advanceMs: 2000, advanceOnClick: false }).catch((e: Error) => (res.optErr = String(e)))
    res.src = await api(d, 'getTransitionInfo', 1)
    await railSelect(d, 1)
    await clickRibbonTab(d, 'Transitions')
    await d.page.locator('.ribbon-body button').filter({ hasText: /^Apply To All$/i }).first().click({ timeout: 10_000 })
    await d.page.waitForTimeout(600)
    res.after = []
    for (let i = 0; i < 6; i++) res.after.push(await api(d, 'getTransitionInfo', i))
    await save(d)
    res.ppt = pptDump(path, 'trans-all').slides?.map((s: any) => ({ i: s.i, trans: s.trans, dur: s.dur, onClick: s.onClick, onTime: s.onTime, time: s.time, hidden: s.hidden }))
    // new slide after a slide with a transition: does it inherit?
    await railSelect(d, 1)
    await blur(d)
    await cmd(d, 'new-slide')
    res.newSlideInherits = await api(d, 'getTransitionInfo', 2)
  } finally {
    record(F, 'apply-all', res)
    await closeDeck(d, 'trans-all')
  }
})

test('animations: gallery picks (defaults, replace vs add), Start, pane numbering, PowerPoint readback', async () => {
  test.setTimeout(420_000)
  const path = await scratchCopy('anim.pptx', 'size169.pptx')
  const d = await openDeck(path, 'anim')
  const res: Record<string, any> = { picks: {} }
  const anims = () => api<any[]>(d, 'getAnimations', 0)
  try {
    // node 2 = "Corner" rectangle (title, body, Corner, Center, Edge)
    await clickNode(d, 0, 2)
    await clickRibbonTab(d, 'Animations')
    const picks: Array<[string, string]> = [
      ['entr', 'appear'], ['entr', 'fade'], ['entr', 'flyIn'], ['entr', 'wipe'], ['entr', 'splitIn'], ['entr', 'shapeIn'],
      ['entr', 'wheel'], ['entr', 'randomBars'], ['entr', 'growTurn'], ['entr', 'fadedZoom'], ['entr', 'swivel'], ['entr', 'bounce'],
      ['emph', 'pulse'], ['emph', 'colorPulse'], ['emph', 'teeter'], ['emph', 'spin'], ['emph', 'grow'], ['emph', 'transparency'], ['emph', 'blink'],
      ['exit', 'disappear'], ['exit', 'fadeOut'], ['exit', 'flyOut'],
    ]
    for (const [cls, kind] of picks) {
      const more = d.page.locator(`.ribbon-body button[data-anim-more="${cls}"]`)
      if (await more.isVisible().catch(() => false)) await more.click({ timeout: 5_000 }).catch(() => {})
      const btn = d.page.locator(`[data-anim-gallery="${cls}"] [data-anim-effect="${kind}"]`).first()
      const direct = d.page.locator(`.ribbon-body [data-anim-effect="${kind}"]`).first()
      try {
        if (await btn.isVisible().catch(() => false)) await btn.click({ timeout: 5_000 })
        else await direct.click({ timeout: 5_000 })
        await d.page.waitForTimeout(500)
        const list = await anims()
        res.picks[`${cls}:${kind}`] = { count: list.length, last: list.map((a) => ({ e: a.effect, t: a.trigger, dur: a.durationMs, delay: a.delayMs })) }
      } catch (e) {
        res.picks[`${cls}:${kind}`] = { err: String(e).slice(0, 160) }
        await d.page.keyboard.press('Escape')
      }
    }
    // Motion path Lines from the gallery
    try {
      const more = d.page.locator('.ribbon-body button[data-anim-more="path"]')
      if (await more.isVisible().catch(() => false)) await more.click({ timeout: 5_000 })
      await d.page.locator('[data-anim-path-family]').first().click({ timeout: 5_000 })
      await d.page.waitForTimeout(500)
      res.picks['path:first'] = (await anims()).map((a) => ({ e: a.effect, t: a.trigger, dur: a.durationMs, pathPreset: a.pathPreset }))
    } catch (e) {
      res.picks['path:first'] = String(e).slice(0, 160)
    }
    // Add Animation appends instead of replacing
    try {
      await d.page.locator('.ribbon-body button').filter({ hasText: /^Add Animation/ }).first().click({ timeout: 5_000 })
      await d.page.locator('[data-anim-add="fade"]').first().click({ timeout: 5_000 })
      await d.page.waitForTimeout(500)
      res.addAnimation = (await anims()).map((a) => ({ e: a.effect, t: a.trigger, dur: a.durationMs }))
    } catch (e) {
      res.addAnimation = String(e).slice(0, 160)
    }
    await shot(d, 'animations-tab')
    // numbering with triggers
    const ids = (await api<any[]>(d, 'getRenderSlides'))[0].nodes.filter((n: any) => !n.decoration).map((n: any) => n.sourceId)
    const mk = (i: number, effect: string, trigger: string) => ({ sourceId: ids[i], effect, trigger, durationMs: 500, delayMs: 0 })
    res.setNumbering = await api(d, 'setAnimations', {
      slideIndex: 0,
      items: [mk(2, 'fade', 'withPrev'), mk(3, 'fade', 'onClick'), mk(4, 'fade', 'withPrev'), mk(2, 'spin', 'afterPrev'), mk(3, 'fadeOut', 'onClick')],
    }).catch((e: Error) => String(e))
    await clickRibbonTab(d, 'Animations')
    await d.page.locator('.ribbon-body button').filter({ hasText: /Animation Pane/ }).first().click({ timeout: 5_000 }).catch(() => {})
    await d.page.waitForTimeout(800)
    res.paneNumbers = await d.page.evaluate(() =>
      [...document.querySelectorAll('.anim-pane .anim-row')].map((r) => ({
        no: r.querySelector('.anim-row-no')?.textContent ?? '',
        effect: r.querySelector('.anim-row-effect')?.textContent ?? '',
      })),
    )
    await shot(d, 'animation-pane')
    res.save = await save(d)
    res.ppt = pptDump(path, 'anim').slides?.[0]?.anims
  } finally {
    record(F, 'animations', res)
    await closeDeck(d, 'anim')
  }
})
