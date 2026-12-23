import { test } from '@playwright/test'
import { join } from 'node:path'
import { openWorkbook, closeSession, uv, settle, saveJson, snap, focusGrid, gridBox, cellRect, TMP } from './lib'

test('circular reference typed with the keyboard', async () => {
  test.setTimeout(120_000)
  const s = await openWorkbook('circ')
  const page = s.sheets
  const out: Record<string, unknown> = {}
  try {
    await focusGrid(page)
    await uv(page, `ws.getRange('B1').activate()`)
    await page.keyboard.type('=B1+1', { delay: 30 }); await page.keyboard.press('Enter'); await page.waitForTimeout(1200)
    out.dialog = await page.evaluate(() => (document.querySelector('[role="dialog"], [role="alertdialog"]') as HTMLElement | null)?.innerText.slice(0, 200) ?? null)
    out.status = await page.evaluate(() => (document.querySelector('.status-bar') as HTMLElement | null)?.innerText.replace(/\n/g, ' | ').slice(0, 300) ?? null)
    out.toast = await page.evaluate(() => document.body.innerText.match(/[^\n]*(循环|circular)[^\n]*/i)?.[0] ?? null)
    await uv(page, `ws.getRange('C1').activate()`)
    await page.keyboard.type('=D1', { delay: 30 }); await page.keyboard.press('Enter')
    await page.keyboard.type('=C1*2', { delay: 30 }); await page.keyboard.press('Enter') // C2? no: D1 is right of C1 - set via api
    await uv(page, `await ws.getRange('D1').setValue('=C1*2')`)
    await settle(page, 1200)
    out.values = await uv(page, `return { B1: ws.getRange('B1').getRawValue() ?? null, B1d: ws.getRange('B1').getDisplayValue(), C1: ws.getRange('C1').getRawValue() ?? null, D1: ws.getRange('D1').getRawValue() ?? null }`)
    await snap(s.app, 'circular.png')
    await saveJson('mifolio-circular.json', out)
  } finally { await saveJson('mifolio-circular.json', out); await closeSession(s, 'circ') }
})

test('double-click fill handle after a real mouse click; Ctrl+Enter relative refs', async () => {
  test.setTimeout(120_000)
  const s = await openWorkbook('dbl')
  const page = s.sheets
  const out: Record<string, unknown> = {}
  try {
    await focusGrid(page)
    const grid = await gridBox(page)
    await uv(page, `for (let r = 0; r < 10; r++) await ws.getRange(r, 0).setValue(r + 1); await ws.getRange('B1').setValue('=A1*3')`)
    await page.waitForTimeout(500)
    const b1 = await cellRect(page, 'B1')
    await page.mouse.click(grid.x + b1.x + b1.width / 2, grid.y + b1.y + b1.height / 2)
    await page.waitForTimeout(300)
    out.active = await uv(page, `return wb.getActiveRange().getA1Notation()`)
    // the fill handle square sits on the bottom-right corner
    for (const [dx, dy] of [[-2, -2], [0, 0], [-1, 1]]) {
      await page.mouse.dblclick(grid.x + b1.x + b1.width + dx, grid.y + b1.y + b1.height + dy)
      await page.waitForTimeout(800)
      const f = await uv<string[]>(page, `return ws.getRange('B1:B11').getFormulas().map((r) => r[0])`)
      if (f[1]) { out.at = [dx, dy]; break }
    }
    out.dblclick = await uv(page, `return ws.getRange('B1:B11').getFormulas().map((r) => r[0])`)
    await snap(s.app, 'dblclick-fill.png')
    // Ctrl+Enter into D1:D4 with a relative formula
    await uv(page, `ws.getRange('D1:D4').activate()`)
    await page.keyboard.type('=A1*10', { delay: 30 })
    await page.keyboard.press('Control+Enter'); await page.waitForTimeout(600)
    out.ctrlEnter = await uv(page, `return { f: ws.getRange('D1:D4').getFormulas().map((r) => r[0]), v: ws.getRange('D1:D4').getRawValues().map((r) => r[0]) }`)
    // Ctrl+Enter with a constant
    await uv(page, `ws.getRange('E1:E3').activate()`)
    await page.keyboard.type('x', { delay: 30 }); await page.keyboard.press('Control+Enter'); await page.waitForTimeout(600)
    out.ctrlEnterText = await uv(page, `return ws.getRange('E1:E3').getRawValues().map((r) => r[0])`)
    await saveJson('mifolio-dblclick-ctrlenter.json', out)
  } finally { await saveJson('mifolio-dblclick-ctrlenter.json', out); await closeSession(s, 'dbl') }
})

test('Excel file: formula bar for table/name/dynamic-array formulas', async () => {
  test.setTimeout(120_000)
  const s = await openWorkbook('complex2', join(TMP, 'excel-complex.xlsx'))
  const page = s.sheets
  const out: Record<string, unknown> = {}
  try {
    await settle(page, 2000)
    await focusGrid(page)
    for (const a of ['F2', 'F3', 'F6', 'F10', 'C22']) {
      await uv(page, `ws.getRange(arg).activate()`, a)
      await page.waitForTimeout(400)
      out[a] = await page.evaluate(() => {
        const bar = document.querySelector('[data-u-comp="formula-bar"], .univer-formula-bar, [class*="formula-bar"]') as HTMLElement | null
        return bar ? bar.innerText.replace(/\n/g, ' ').slice(0, 120) : null
      })
    }
    await uv(page, `ws.getRange('F2').activate()`)
    await snap(s.app, 'excel-complex-formula-bar.png')
    await saveJson('mifolio-formula-bar.json', out)
  } finally { await saveJson('mifolio-formula-bar.json', out); await closeSession(s, 'complex2') }
})
