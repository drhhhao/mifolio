/**
 * Parity audit: header/footer on a Word-made two-section document: double-click into the
 * header, type, page number in the footer, different first page, unlink section 2, odd/even;
 * and whether inserting a section break saves the file by itself.
 */
import { test } from '@playwright/test'
import { statSync } from 'node:fs'
import { join } from 'node:path'
import { FIXTURES, command, openCopy, place, saveTo, snap, writeJson } from './kit'

test.setTimeout(240_000)

test('header footer on two sections', async () => {
  const s = await openCopy(join(FIXTURES, 'hf-fixture.docx'), 'hf.docx', 'zh')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  const hf = (action: object) => command(s.app, 'header-footer', JSON.stringify(action))
  const sub = () => p.evaluate(() => (window as any).__aidocs.subEditor?.()?.state.doc.textContent ?? null)
  try {
    // double-click the top margin of page 1
    const page1 = await p.locator('.doc-page').first().boundingBox()
    log.page1 = page1
    if (page1) {
      await p.mouse.dblclick(page1.x + page1.width / 2, page1.y + 40)
      await p.waitForTimeout(800)
      log.afterDblClickHeader = { sub: await sub(), hfClass: await p.evaluate(() => document.body.innerHTML.includes('hf-editing')) }
      await p.keyboard.type('HDR one')
      await p.waitForTimeout(300)
      log.typedInHeader = await sub()
      // double-click the body to leave
      await p.mouse.dblclick(page1.x + page1.width / 2, page1.y + page1.height / 2)
      await p.waitForTimeout(800)
      log.afterDblClickBody = await sub()
    }
    await place(p, 'H1 first', 'start')
    await command(s.app, 'page-number', 'footer,right')
    await p.waitForTimeout(800)
    await hf({ type: 'close' })
    await place(p, 'H1 first', 'start')
    await hf({ type: 'edit', kind: 'header' })
    await p.waitForTimeout(600)
    await hf({ type: 'titlePg', on: true })
    await p.waitForTimeout(600)
    await hf({ type: 'evenOddHf', on: true })
    await p.waitForTimeout(600)
    await hf({ type: 'close' })
    await place(p, 'H2 second', 'start')
    await hf({ type: 'edit', kind: 'header' })
    await p.waitForTimeout(600)
    log.section2HeaderBefore = await sub()
    await hf({ type: 'linkToPrevious', on: false })
    await p.waitForTimeout(600)
    await p.keyboard.press('Control+A')
    await p.keyboard.type('HDR two')
    await p.waitForTimeout(300)
    log.section2HeaderTyped = await sub()
    await hf({ type: 'close' })
    await p.waitForTimeout(500)
    await snap(s, 'hf-after.png')
    log.saved = await saveTo(s, 'hf-mifolio.docx')
    // a section break: does the file get saved by itself?
    const before = statSync(s.docPath).mtimeMs
    await place(p, 'H2 more', 'start')
    await command(s.app, 'insert-section-break', 'continuous')
    await p.waitForTimeout(4000)
    log.sectionBreakAutoSaved = statSync(s.docPath).mtimeMs !== before
    log.editedFlagAfterBreak = await p.evaluate(() => (window as any).__aidocs.edited?.())
  } finally {
    writeJson('hf-mifolio.json', log)
    await s.close()
  }
})
