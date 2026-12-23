/**
 * Parity audit: section breaks, header with different first page, page number, per-section
 * orientation, margins preset and columns on a Word-authored fixture. Word ran the same
 * operations through COM (sections-word.json); the Docs result is read back by Word COM.
 */
import { test } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, blocks, command, openCopy, place, saveTo, snap, writeJson } from './kit'

test.setTimeout(240_000)

test('sections, header/footer, page setup', async () => {
  const s = await openCopy(join(FIXTURES, 'sections-fixture.docx'), 'sections.docx', 'zh')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  const step = async (id: string, fn: () => Promise<void>) => {
    try {
      await fn()
      log[id] = 'ok'
    } catch (e) {
      log[id] = `ERR ${String(e).slice(0, 300)}`
    }
    await p.waitForTimeout(700)
  }
  const hf = (action: object) => command(s.app, 'header-footer', JSON.stringify(action))
  try {
    await step('nextPage', async () => {
      await place(p, 'S2', 'start')
      await command(s.app, 'insert-section-break', 'nextPage')
    })
    await step('continuous', async () => {
      await place(p, 'S3', 'start')
      await command(s.app, 'insert-section-break', 'continuous')
    })
    await step('oddPage', async () => {
      await place(p, 'S4', 'start')
      await command(s.app, 'insert-section-break', 'oddPage')
    })
    await step('evenPage', async () => {
      await place(p, 'S5', 'start')
      await command(s.app, 'insert-section-break', 'evenPage')
    })
    await step('header', async () => {
      await place(p, 'S1 para one', 'start')
      await hf({ type: 'edit', kind: 'header' })
      await p.waitForTimeout(800)
      await p.keyboard.type('HDR one')
      await p.waitForTimeout(300)
      log.headerEditing = await p.evaluate(() => {
        const sub = (window as any).__aidocs.subEditor?.()
        return sub ? sub.state.doc.textContent : null
      })
    })
    await step('titlePg', async () => {
      await hf({ type: 'titlePg', on: true })
    })
    await step('pageNum', async () => {
      await hf({ type: 'close' })
      await p.waitForTimeout(500)
      await place(p, 'S1 para one', 'start')
      await command(s.app, 'page-number', 'footer,right')
    })
    await step('landscape', async () => {
      await hf({ type: 'close' })
      await p.waitForTimeout(500)
      await place(p, 'S4', 'end')
      await command(s.app, 'page-orientation', 'landscape')
    })
    await step('narrow', async () => {
      await place(p, 'S1 para one', 'end')
      await command(s.app, 'page-margins', JSON.stringify({ top: 720, right: 720, bottom: 720, left: 720 }))
    })
    await step('columns', async () => {
      await place(p, 'S2', 'end')
      await command(s.app, 'page-columns', '2')
    })
    log.pagesShown = await p.evaluate(() => document.querySelectorAll('.doc-page').length)
    log.blocks = (await blocks(p)).map((b) => `${b.type}:${b.text}:${JSON.stringify(b.attrs).slice(0, 200)}`)
    await snap(s, 'sections-after.png')
    log.saved = await saveTo(s, 'sections-mifolio.docx')
  } finally {
    writeJson('sections-mifolio.json', log)
    await s.close()
  }
})
