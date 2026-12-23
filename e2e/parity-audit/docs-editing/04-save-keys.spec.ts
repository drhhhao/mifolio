/**
 * Which save chords write an untitled document, and where (the default folder is
 * redirected to a scratch dir by the harness).
 */
import { test } from '@playwright/test'
import { readdirSync, existsSync } from 'node:fs'
import { join } from 'node:path'
import { closeAndSaveVideo } from '../../helpers'
import { SAVE_ROOT, launchDocs, mainCalls, pwKey, resetDoc, setSel, writeJson } from './harness'

const T1 = ['Alpha beta gamma delta. Second sentence here.', 'Next paragraph text.', 'Third one.']
const results: Record<string, unknown> = {}
for (const chord of ['Ctrl+S', 'F12', 'Shift+F12', 'Alt+Shift+F2', 'Ctrl+Shift+S', '(close only)']) {
  test(`save chord ${chord}`, async () => {
    test.setTimeout(90_000)
    const label = `save-${chord.replace(/\W/g, '_')}`
    const { launched, app, ed } = await launchDocs(label)
    const dir = join(SAVE_ROOT, label)
    const r: Record<string, unknown> = {}
    try {
      await resetDoc(ed, T1)
      await ed.keyboard.type('x')
      await setSel(ed, 6, 10)
      await mainCalls(app)
      if (chord !== '(close only)') await ed.keyboard.press(pwKey(chord))
      await ed.waitForTimeout(2500)
      r.calls = await mainCalls(app)
      r.filesAfterKey = existsSync(dir) ? readdirSync(dir) : []
      r.title = await ed.evaluate(() => document.title)
    } finally {
      await closeAndSaveVideo(launched, 'pa-docs-editing-save')
      r.filesAfterClose = existsSync(dir) ? readdirSync(dir) : []
      results[chord] = r
      writeJson('mifolio-save-keys.json', results)
    }
  })
}
