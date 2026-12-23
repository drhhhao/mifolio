/** Chords whose effect the generic sweep cannot see (view state, hidden text that conflicts with the shell menu). */
import { test, type Page } from '@playwright/test'
import { closeAndSaveVideo } from '../../helpers'
import { launchDocs, resetDoc, setSel, snap, writeJson, closeStray } from './harness'

const T1 = ['Alpha beta gamma delta. Second sentence here.', 'Next paragraph text.', 'Third one.']
const viewState = (ed: Page) =>
  ed.evaluate(() => {
    const cls = (sel: string) => (document.querySelector(sel) as HTMLElement | null)?.className ?? null
    return {
      body: document.body.className,
      page: cls('.doc-page'),
      scroll: cls('.editor-scroll'),
      outline: document.querySelectorAll('[class*="outline-view"],[class*="outlineView"],.outline-mode').length,
      marks: document.querySelectorAll('[class*="pilcrow"],[class*="formatting-mark"],[class*="fmark"],.show-marks').length,
      pages: document.querySelectorAll('.doc-page').length,
      pressed: [...document.querySelectorAll('[aria-pressed="true"]')].map((e) => e.getAttribute('aria-label')).filter(Boolean).slice(0, 12),
    }
  })

test('misc chords', async () => {
  test.setTimeout(150_000)
  const { launched, app, ed } = await launchDocs('misc')
  const out: Record<string, unknown> = {}
  try {
    for (const key of ['Control+Shift+KeyH', 'Control+Shift+Digit8', 'Control+Alt+KeyO', 'Control+Alt+KeyN', 'Control+Alt+KeyP', 'Alt+F9', 'F10', 'Control+Shift+KeyE']) {
      await closeStray(ed)
      await resetDoc(ed, T1)
      await setSel(ed, 6, 10)
      const before = await viewState(ed)
      await ed.keyboard.press(key)
      await ed.waitForTimeout(600)
      const after = await viewState(ed)
      const s = await snap(ed)
      const urls = await app.evaluate(({ webContents }) => webContents.getAllWebContents().map((w) => w.getURL().replace(/\?.*/, '')))
      out[key] = { before, after, runs: s.runs.filter((r: any) => r.marks), text: s.text, urls }
      // undo view toggles
      if (key !== 'Control+Shift+KeyH' && key !== 'F10') await ed.keyboard.press(key === 'Control+Alt+KeyO' || key === 'Control+Alt+KeyN' ? 'Control+Alt+KeyP' : key)
      await ed.keyboard.press('Escape')
      await ed.waitForTimeout(300)
    }
  } finally {
    writeJson('mifolio-misc.json', out)
    await closeAndSaveVideo(launched, 'pa-docs-editing-misc')
  }
})
