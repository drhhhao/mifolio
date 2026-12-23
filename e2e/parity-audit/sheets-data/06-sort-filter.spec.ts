import { test, type Page } from '@playwright/test'
import { openWorkbook, closeSession, uv, settle, saveJson, snap, focusGrid } from './lib'

/** same data/sequence as excel-sort.ps1 */
const FILL = `
  await ws.getRange('A1:C20').clear()
  const S = (v) => ({ v, t: 1 }), N = (v) => ({ v, t: 2 })
  const names = ['张三','李四','王五','阿明','apple','Banana','banana',10,9,'10a',null]
  const sc = [5,3,8,1,7,2,6,4,9,10,11], gp = ['x','y','x','y','x','y','x','y','x','y','x']
  const rows = [[S('Name'), S('Score'), S('Grp')]]
  for (let i = 0; i < 11; i++) rows.push([names[i] === null ? { v: null } : typeof names[i] === 'number' ? N(names[i]) : S(names[i]), N(sc[i]), S(gp[i])])
  await ws.getRange(0, 0, 12, 3).setValues(rows)
`
const ROWS = `return ws.getRange('A1:C12').getRawValues().map((r) => r.map((v) => v ?? '').join('|'))`

async function keytips(page: Page, keys: string[]): Promise<void> {
  await page.keyboard.press('Alt')
  await page.waitForTimeout(250)
  for (const k of keys) { await page.keyboard.press(k); await page.waitForTimeout(250) }
  await page.waitForTimeout(500)
}
const status = (page: Page) => page.evaluate(() => (document.querySelector('.workbook-status') as HTMLElement | null)?.innerText ?? null)

test('sort: ribbon Sort A->Z (KeyTips Alt,A,S,A), header detection, Chinese/mixed order, multi-key', async () => {
  test.setTimeout(240_000)
  const s = await openWorkbook('sort')
  const page = s.sheets
  const res: Record<string, unknown> = {}
  try {
    await focusGrid(page)
    for (const [tag, sel] of [['T1_dataOnly', 'A2:C12'], ['T2_withHeader', 'A1:C12'], ['T3_singleCell', 'A5']] as const) {
      await uv(page, FILL)
      await uv(page, `ws.getRange(arg).activate()`, sel)
      await keytips(page, ['a', 's', 'a'])
      await settle(page, 600)
      res[tag] = { rows: await uv(page, ROWS), status: await status(page) }
    }
    // multi key: Grp asc, Score desc (the Custom Sort dialog's command)
    await uv(page, FILL)
    await uv(page, `ws.getRange('A2:C12').sort([{ column: 2, ascending: true }, { column: 1, ascending: false }])`)
    await settle(page, 600)
    res.T4_multi = { rows: await uv(page, ROWS) }
    await saveJson('mifolio-sort.json', res)
    await snap(s.app, 'sort.png')
  } finally {
    await saveJson('mifolio-sort.json', res)
    await closeSession(s, 'sort')
  }
})

test('filter: copy visible rows; remove duplicates; text to columns', async () => {
  test.setTimeout(240_000)
  const s = await openWorkbook('filter')
  const page = s.sheets
  const res: Record<string, unknown> = {}
  try {
    await focusGrid(page)
    await uv(page, FILL)
    try {
      await uv(page, `const f = ws.getRange('A1:C12').createFilter(); f.setColumnFilterCriteria(2, { colId: 2, filters: { filters: ['x'] } })`)
    } catch (e) { res.filterErr = String(e).slice(0, 200) }
    await settle(page, 800)
    res.T5_hiddenRows = await uv(page, `const out = []; for (let r = 0; r < 12; r++) if (!ws.isRowVisible?.(r) || ws.isRowHiddenByUser?.(r) || ws.isRowFiltered?.(r)) out.push(r + 1); return out`)
    res.T5_filteredOut = await uv(page, `try { return ws.getFilter().getFilteredOutRows().map((r) => r + 1) } catch (e) { return String(e) }`)
    await uv(page, `ws.getRange('A1:C12').activate()`)
    await page.keyboard.press('Control+c'); await page.waitForTimeout(400)
    await uv(page, `ws.getRange('E1').activate()`)
    await page.keyboard.press('Control+v'); await page.waitForTimeout(800)
    res.T5_pastedVisible = await uv(page, `return ws.getRange('E1:E12').getRawValues().map((r) => r[0] ?? null)`)
    await snap(s.app, 'filter-copy.png')
    try { await uv(page, `ws.getFilter()?.remove()`) } catch {}
    // remove duplicates (Alt,A,M -> dialog, header checked)
    await uv(page, `
      const vals = [['Key',1],['Banana',1],['banana',1],[' banana',1],['1',1],[1,2],[true,3],['x',1],['x ',1]]
      for (let i = 0; i < vals.length; i++) await ws.getRange(i, 8).setValue({ v: vals[i][0] === true ? 1 : vals[i][0], t: vals[i][1] })
      ws.getRange('I1:I9').activate()`)
    await keytips(page, ['a', 'm'])
    const dlg = page.locator('[role="dialog"]').filter({ hasText: /重复|Duplicates/ })
    res.T6_dialog = await dlg.count()
    if (await dlg.count()) {
      const box = dlg.locator('input[type=checkbox]').first()
      res.T6_headerDefault = await box.isChecked()
      if (!(await box.isChecked())) await box.check()
      await dlg.locator('button.primary').click()
      await page.waitForTimeout(800)
    }
    res.T6_dedupe = await uv(page, `return ws.getRange('I1:I9').getRawValues().map((r) => r[0] ?? null)`)
    res.T6_status = await status(page)
    // text to columns preset "comma" from the Data ribbon menu
    await uv(page, `await ws.getRange('K1').setValue({ v: 'a,b,,c', t: 1 }); await ws.getRange('K2').setValue({ v: '"x,y",z', t: 1 }); await ws.getRange('K3').setValue({ v: '001,2024/1/5,1e3', t: 1 }); ws.getRange('K1:K3').activate()`)
    await page.getByRole('button', { name: '数据', exact: true }).click().catch(() => {})
    await page.waitForTimeout(300)
    const ttc = page.locator('button, .ribbon-tool').filter({ hasText: '分列' }).first()
    res.T7_button = await ttc.count()
    if (await ttc.count()) {
      await ttc.click(); await page.waitForTimeout(300)
      const opt = page.getByRole('option', { name: /逗号|Comma/ }).first()
      res.T7_option = await opt.count()
      if (await opt.count()) { await opt.click(); await page.waitForTimeout(800) }
      else { const any = page.locator('text=/逗号/').first(); if (await any.count()) { await any.click(); await page.waitForTimeout(800) } }
    }
    res.T7_textToColumns = await uv(page, `return ws.getRange('K1:O3').getDisplayValues().map((r) => r.join('|'))`)
    res.T7_status = await status(page)
    await saveJson('mifolio-filter.json', res)
    await snap(s.app, 'filter-dedupe-ttc.png')
  } finally {
    await saveJson('mifolio-filter.json', res)
    await closeSession(s, 'filter')
  }
})
