/**
 * Parity audit: Ctrl+F / Ctrl+H surfaces, hit counts with match case / whole word / wildcards,
 * Replace All (case-adjusted replacement, ^t), on the Word-made review fixture.
 * Word truth: word-truth.json "find" + find-word.json (COM Find.Execute).
 */
import { test, type Page } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, openCopy, place, writeJson } from './kit'

test.setTimeout(240_000)

const panelState = (p: Page) =>
  p.evaluate(() => {
    const panel = document.querySelector('.find-panel') as HTMLElement | null
    const nav = document.querySelector('.nav-pane, .navigation-pane, [class*="nav-pane"]') as HTMLElement | null
    return {
      panel: !!panel && panel.getBoundingClientRect().width > 0,
      navPane: !!nav && nav.getBoundingClientRect().width > 0,
      tab: document.querySelector('.find-panel .find-tab.on')?.textContent ?? null,
      tabs: Array.from(document.querySelectorAll('.find-panel .find-tab')).map((t) => t.textContent),
      chips: Array.from(document.querySelectorAll('.find-panel .find-options .find-opt')).map(
        (c) => `${c.textContent}${c.classList.contains('on') || c.getAttribute('aria-pressed') === 'true' ? '(on)' : ''}`,
      ),
      count: document.querySelector('.find-panel .find-count')?.textContent ?? null,
      actions: Array.from(document.querySelectorAll('.find-panel .find-action')).map((a) => a.textContent),
      toast: Array.from(document.querySelectorAll('.toast, [role="status"], [role="alert"]')).map((t) => (t as HTMLElement).innerText).join(' | ').slice(0, 200),
    }
  })

const paraText = (p: Page, start: string) =>
  p.evaluate((start) => {
    let out = ''
    ;(window as any).__aidocs.editor.state.doc.descendants((n: any) => {
      if (out || !n.isTextblock) return !out
      if (n.textContent.startsWith(start)) out = n.textContent
      return false
    })
    return out
  }, start)

test('find and replace', async () => {
  const s = await openCopy(join(FIXTURES, 'review-fixture.docx'), 'find.docx', 'en')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  try {
    await place(p, 'RV Original', 'start')
    await p.keyboard.press('Control+KeyF')
    await p.waitForTimeout(700)
    log.ctrlF = await panelState(p)
    const panel = p.locator('.find-panel')
    const findInput = panel.locator('.find-input').first()
    await findInput.fill('cat')
    await p.waitForTimeout(700)
    log.plain = await panelState(p)
    const chip = (re: RegExp) =>
      panel.locator('.find-options .find-opt').nth(/case/i.test(re.source) ? 0 : /whole/i.test(re.source) ? 1 : 2)
    await chip(/case/i).click().catch((e) => (log.caseErr = String(e)))
    await p.waitForTimeout(600)
    log.matchCase = await panelState(p)
    await chip(/case/i).click().catch(() => {})
    await chip(/whole/i).click().catch((e) => (log.wholeErr = String(e)))
    await p.waitForTimeout(600)
    log.wholeWord = await panelState(p)
    await chip(/whole/i).click().catch(() => {})
    await chip(/wildcard/i).click().catch((e) => (log.wildErr = String(e)))
    await findInput.fill('<[Cc]at>')
    await p.waitForTimeout(300)
    log.wildChipTitle = await chip(/wildcard/).getAttribute('title')
    await p.waitForTimeout(700)
    log.wildcard = await panelState(p)
    await chip(/wildcard/i).click().catch(() => {})
    await p.keyboard.press('Escape')
    await place(p, 'RV Original', 'start')
    await p.keyboard.press('Control+KeyH')
    await p.waitForTimeout(700)
    log.ctrlH = await panelState(p)
    await findInput.fill('cat')
    await panel.locator('.find-input').nth(1).fill('dog')
    await panel.locator('.find-action', { hasText: /Replace All/i }).click()
    await p.waitForTimeout(800)
    log.replaceAll = { state: await panelState(p), text: await paraText(p, 'Find') }
    await findInput.fill('^t')
    await panel.locator('.find-input').nth(1).fill('[TAB]')
    await p.waitForTimeout(400)
    log.tabCount = await panelState(p)
    await panel.locator('.find-action', { hasText: /Replace All/i }).click()
    await p.waitForTimeout(800)
    log.replaceTab = { state: await panelState(p), text: await paraText(p, 'next') }
  } finally {
    writeJson('find-mifolio.json', log)
    await s.close()
  }
})
