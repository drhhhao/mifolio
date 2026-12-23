/** Parity audit: merge two cells by a mouse drag; Ctrl+Shift+Enter in a table's first row; Ctrl+Tab in a cell. */
import { test } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, blocks, command, openCopy, place, press, saveTo, selectionInfo, writeJson } from './kit'

test.setTimeout(240_000)

const box = (page: import('@playwright/test').Page, text: string) =>
  page.evaluate((text) => {
    const walker = document.createTreeWalker(document.querySelector('.doc-page')!.parentElement!, NodeFilter.SHOW_TEXT)
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (n.textContent === text) {
        const r = document.createRange()
        r.selectNodeContents(n)
        const b = r.getBoundingClientRect()
        return { x: b.x, y: b.y, w: b.width, h: b.height }
      }
    }
    return null
  }, text)

test('merge by drag, split first row, ctrl+tab', async () => {
  const s = await openCopy(join(FIXTURES, 'tables-fixture.docx'), 'tables-merge.docx', 'zh')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  try {
    // merge t6r1c1 + t6r1c2 by dragging
    await place(p, 't6r1c1', 'start')
    const a = await box(p, 't6r1c1')
    const b = await box(p, 't6r1c2')
    log.boxes = { a, b }
    if (a && b) {
      await p.mouse.move(a.x + 3, a.y + a.h / 2)
      await p.mouse.down()
      await p.mouse.move((a.x + b.x) / 2, a.y + a.h / 2, { steps: 5 })
      await p.mouse.move(b.x + b.w / 2, b.y + b.h / 2, { steps: 5 })
      await p.mouse.up()
      await p.waitForTimeout(400)
      log.dragSel = await p.evaluate(() => {
        const sel = (window as any).__aidocs.editor.state.selection
        let cells = 0
        if (sel.forEachCell) sel.forEachCell(() => cells++)
        return { kind: sel.constructor?.name, cells }
      })
      await command(s.app, 'table-merge-cells')
      await p.waitForTimeout(600)
    }
    // Ctrl+Shift+Enter in the FIRST row of the table that opens the document
    await place(p, 't1r1c1', 'start')
    await press(p, ['Control+Shift+Enter'])
    log.splitFirstRow = { sel: await selectionInfo(p), first: (await blocks(p)).slice(0, 2) }
    // Ctrl+Tab in a cell: does the shell switch tabs, does a tab go in?
    const tabsBefore = await s.launched.page.evaluate(() => document.querySelector('.tab.active, [aria-selected="true"]')?.textContent ?? null)
    await place(p, 't8r1c1', 'end')
    await press(p, ['Control+Tab'])
    log.ctrlTab = {
      sel: await selectionInfo(p),
      tabsBefore,
      tabsAfter: await s.launched.page.evaluate(() => document.querySelector('.tab.active, [aria-selected="true"]')?.textContent ?? null),
    }
    // the command the menu offers for a split
    await place(p, 't7r3c1', 'start')
    await command(s.app, 'table-split-table')
    await p.waitForTimeout(500)
    log.saved = await saveTo(s, 'tables-merge-mifolio.docx')
  } finally {
    writeJson('tables-merge-mifolio.json', log)
    await s.close()
  }
})
