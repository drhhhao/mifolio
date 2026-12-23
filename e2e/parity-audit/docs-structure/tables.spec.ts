/**
 * Parity audit: table operations on a Word-authored fixture (tables-fixture.docx).
 * Word ran the same operations through COM (tables-word.docx / tables-word.json);
 * this spec runs them in Docs, saves, and the saved file is read back by Word COM.
 */
import { test } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, blocks, command, openCopy, place, press, saveTo, selectionInfo, snap, writeJson } from './kit'

test.setTimeout(300_000)

const tableSel = (page: import('@playwright/test').Page) =>
  page.evaluate(() => {
    const ed = (window as any).__aidocs.editor
    const sel = ed.state.selection
    const text = ed.state.doc.textBetween(sel.from, sel.to, '|')
    let cells = 0
    if (sel.forEachCell) sel.forEachCell(() => cells++)
    return { kind: sel.constructor?.name, from: sel.from, to: sel.to, text, cells, parentText: sel.$from.parent.textContent }
  })

test('table operations on fixture', async () => {
  const s = await openCopy(join(FIXTURES, 'tables-fixture.docx'), 'tables.docx', 'zh')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  const step = async (id: string, fn: () => Promise<void>) => {
    try {
      await fn()
      if (!(id in log)) log[id] = 'ok'
    } catch (e) {
      log[id] = `ERR ${String(e).slice(0, 300)}`
    }
  }
  try {
    await step('TA', async () => {
      await place(p, 'TA insert', 'end')
      await press(p, ['Enter'])
      await command(s.app, 'insert-table-grid', '3,3')
      await p.waitForTimeout(800)
      log.TA = await tableSel(p)
    })
    await step('T1', async () => {
      await place(p, 't1r1c1', 'start')
      await press(p, ['Enter'])
      log.T1 = { sel: await selectionInfo(p), first: (await blocks(p))[0] }
    })
    await step('T2', async () => {
      await place(p, 't2r2c2', 'end')
      await press(p, ['Tab'])
      log.T2 = await tableSel(p)
    })
    await step('T3', async () => {
      await place(p, 't3r1c1', 'start')
      await command(s.app, 'table-select-table')
      await p.waitForTimeout(400)
      log.T3_sel = await tableSel(p)
      await press(p, ['Delete'])
    })
    await step('T4', async () => {
      await place(p, 't4r1c1', 'start')
      await command(s.app, 'table-select-table')
      await p.waitForTimeout(400)
      log.T4_sel = await tableSel(p)
      await press(p, ['Backspace'])
    })
    await step('T5', async () => {
      await place(p, 't5r1c1', 'end')
      await command(s.app, 'table-insert-rows-below')
      await p.waitForTimeout(500)
      log.T5_afterRow = await tableSel(p)
      await place(p, 't5r1c2', 'end')
      await command(s.app, 'table-insert-cols-right')
      await p.waitForTimeout(500)
      log.T5_afterCol = await tableSel(p)
    })
    await step('T6', async () => {
      await place(p, 't6r1c1', 'start')
      await press(p, ['Shift+ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight'], 60)
      log.T6_sel = await tableSel(p)
      await command(s.app, 'table-merge-cells')
      await p.waitForTimeout(500)
      await place(p, 't6r2c1', 'end')
      await command(s.app, 'table-split-cells')
      await p.waitForTimeout(800)
      log.T6_dialog = await p.evaluate(() =>
        Array.from(document.querySelectorAll('[role="dialog"], .dialog, .modal')).map((d) => (d.textContent ?? '').slice(0, 200)),
      )
      log.T6_inputs = await p.evaluate(() =>
        Array.from(document.querySelectorAll('[role="dialog"] input')).map((i) => (i as HTMLInputElement).value),
      )
      await press(p, ['Enter'])
    })
    await step('T7', async () => {
      await place(p, 't7r3c1', 'start')
      await press(p, ['Control+Shift+Enter'])
      log.T7_sel = await selectionInfo(p)
    })
    await step('T8', async () => {
      await place(p, 't8r1c1', 'end')
      await press(p, ['Control+Tab'])
      log.T8_sel = await selectionInfo(p)
    })
    await step('T9', async () => {
      await place(p, 't9r1c1', 'end')
      await command(s.app, 'table-repeat-header')
    })
    await step('T10', async () => {
      await place(p, 't10r1c1', 'end')
      await command(s.app, 'table-insert-rows-above')
      await p.waitForTimeout(500)
      log.T10_sel = await tableSel(p)
    })
    await step('T11', async () => {
      await place(p, 't11r1c1', 'end')
      await press(p, ['Tab'])
      log.T11_sel = await tableSel(p)
    })
    await step('T12', async () => {
      await place(p, 't12r1c3', 'end')
      await press(p, ['Shift+Tab'])
      log.T12_sel = await tableSel(p)
    })
    await step('T13', async () => {
      await place(p, 't13r1c2', 'end')
      await command(s.app, 'table-delete-columns')
      await p.waitForTimeout(500)
    })
    await snap(s, 'tables-after.png')
    log.saved = await saveTo(s, 'tables-mifolio.docx')
  } finally {
    writeJson('tables-mifolio.json', log)
    await s.close()
  }
})
