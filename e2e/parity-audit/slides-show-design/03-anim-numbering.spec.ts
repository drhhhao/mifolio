/**
 * Animation pane numbering with On Click / With Previous / After Previous, and the saved
 * effects as PowerPoint reads them (trigger, duration, order).
 */
import { test } from '@playwright/test'
import { api, clickNode, clickRibbonTab, closeDeck, openDeck, pptDump, record, save, scratchCopy, shot, zipEntry } from './lib'

test('animation numbering and PowerPoint readback', async () => {
  test.setTimeout(240_000)
  const path = await scratchCopy('anim-num.pptx', 'size169.pptx')
  const d = await openDeck(path, 'anim-num')
  const res: Record<string, any> = {}
  try {
    await clickNode(d, 0, 2)
    await clickRibbonTab(d, 'Animations')
    const more = d.page.locator('.ribbon-body button[data-anim-more="entr"]')
    if (await more.isVisible().catch(() => false)) await more.click({ timeout: 5_000 })
    await d.page.locator('[data-anim-gallery="entr"] [data-anim-effect="fade"]').first().click({ timeout: 8_000 })
    await d.page.waitForTimeout(500)
    const base = (await api<any[]>(d, 'getAnimations', 0))[0]
    res.base = base
    const ids = (await api<any[]>(d, 'getRenderSlides'))[0].nodes.filter((n: any) => !n.decoration).map((n: any) => n.sourceId)
    res.ids = ids
    const { targetName: _t, triggerName: _n, ...b } = base
    const mk = (i: number, effect: string, trigger: string) => ({ ...b, sourceId: ids[i], effect, trigger })
    const items = [mk(2, 'fade', 'withPrev'), mk(3, 'fade', 'onClick'), mk(4, 'fade', 'withPrev'), mk(2, 'spin', 'afterPrev'), mk(3, 'fadeOut', 'onClick')]
    res.set = await api(d, 'setAnimations', { slideIndex: 0, items })
    res.after = (await api<any[]>(d, 'getAnimations', 0)).map((a) => `${a.targetName}:${a.effect}:${a.trigger}:${a.durationMs}`)
    // make the renderer re-read: move to slide and back via reload of tab state
    await d.page.locator('.ribbon-body button').filter({ hasText: /Animation Pane/ }).first().click({ timeout: 5_000 }).catch(() => {})
    await d.page.waitForTimeout(800)
    res.pane = await d.page.evaluate(() =>
      [...document.querySelectorAll('.anim-pane .anim-row')].map((r) => `${r.querySelector('.anim-row-no')?.textContent ?? ''}|${r.querySelector('.anim-row-effect')?.textContent ?? ''}`),
    )
    res.onSlideTags = await d.page.evaluate(() =>
      [...document.querySelectorAll('.anim-badge, .anim-tag, [class*="anim-num"]')].map((e) => e.textContent).slice(0, 10),
    )
    await shot(d, 'anim-numbering')
    res.save = (await save(d))?.ok
    const xml = await zipEntry(path, 'ppt/slides/slide1.xml')
    res.timingXml = /<p:timing>[\s\S]*<\/p:timing>/.exec(xml)?.[0]?.slice(0, 3000) ?? null
    res.ppt = pptDump(path, 'anim-num').slides?.[0]?.anims
  } finally {
    record('03-anim-numbering', 'numbering', res)
    await closeDeck(d, 'anim-num')
  }
})
