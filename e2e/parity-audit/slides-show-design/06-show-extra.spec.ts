/**
 * Show follow-ups: Set Up Show dialog (loop), rehearse timings, presenter view command,
 * animation stepping (with a check that requestAnimationFrame runs in the hidden window).
 */
import { test } from '@playwright/test'
import { blur, closeDeck, cmd, key, openDeck, record, scratchCopy, shot, showState, showUp } from './lib'

const F = '06-show-extra'

test('set up show dialog, loop, rehearse, presenter view, animation steps', async () => {
  test.setTimeout(300_000)
  const path = await scratchCopy('show-extra.pptx', 'show.pptx')
  const d = await openDeck(path, 'show-extra')
  const res: Record<string, any> = {}
  try {
    res.rafRuns = await d.page.evaluate(
      () =>
        new Promise((r) => {
          const t = setTimeout(() => r(false), 1500)
          requestAnimationFrame(() => {
            clearTimeout(t)
            r(true)
          })
        }),
    )
    // Set Up Show dialog
    await cmd(d, 'set-up-show')
    await d.page.waitForTimeout(600)
    res.setupDialog = await d.page.evaluate(() => {
      const dlg = document.querySelector('.setup-show-dlg')
      if (!dlg) return null
      return {
        legends: [...dlg.querySelectorAll('legend')].map((l) => l.textContent),
        labels: [...dlg.querySelectorAll('label')].map((l) => (l.textContent ?? '').trim()).filter(Boolean),
        selects: dlg.querySelectorAll('select').length,
      }
    })
    await shot(d, 'setup-show-dialog')
    const loop = d.page.locator('.setup-show-dlg label').filter({ hasText: /Loop continuously/i }).locator('input')
    if (await loop.count()) await loop.first().check()
    await d.page.locator('.setup-show-dlg .modal-actions button.primary').click()
    await d.page.waitForTimeout(500)
    await blur(d)
    await key(d, 'F5', 1200)
    await key(d, 'End', 500)
    await key(d, 'n', 900)
    res.loopPastLast = await showState(d)
    await key(d, 'Escape', 800)
    // animation stepping on S2: count presses until the show leaves S2
    await blur(d)
    await key(d, 'F5', 1200)
    await key(d, 'n', 1200)
    const seq: string[] = []
    for (let i = 0; i < 5; i++) {
      await key(d, 'n', 1500)
      seq.push((await showState(d))?.counter ?? 'none')
    }
    res.animStepSeq = seq
    await key(d, 'Escape', 800)
    // rehearse timings
    await cmd(d, 'rehearse-timings')
    await d.page.waitForTimeout(1500)
    res.rehearse = { show: await showState(d), bar: await d.page.evaluate(() => document.querySelector('.ss-rehearse')?.textContent ?? null) }
    await shot(d, 'rehearse')
    await key(d, 'n', 1200)
    await key(d, 'Escape', 1200)
    res.rehearseAfterEsc = await d.page.evaluate(() =>
      [...document.querySelectorAll('.modal, [role="dialog"], .toast, .status-bar')].map((e) => (e.textContent ?? '').trim().slice(0, 200)),
    )
    await shot(d, 'rehearse-after')
    await d.page.keyboard.press('Escape').catch(() => {})
    // presenter view command (single display)
    await cmd(d, 'presenter-view')
    await d.page.waitForTimeout(1500)
    res.presenter = await d.page.evaluate(() => ({
      pv: !!document.querySelector('[class^="pv-"], [class*=" pv-"]'),
      classes: [...new Set([...document.querySelectorAll('[class*="pv-"]')].map((e) => e.className))].slice(0, 12),
      show: !!document.querySelector('.slideshow'),
    }))
    await shot(d, 'presenter-view')
    await key(d, 'Escape', 1000)
    res.presenterEsc = { show: await showUp(d), pv: await d.page.evaluate(() => !!document.querySelector('[class*="pv-"]')) }
  } finally {
    record(F, 'extra', res)
    await closeDeck(d, 'show-extra')
  }
})
