import { test, type Page } from '@playwright/test'
import { openWorkbook, closeSession, uv, settle, saveJson, snap, focusGrid } from './lib'

/**
 * Same sequence as excel-paste.ps1, driven with real Ctrl+C / Ctrl+X / Ctrl+V
 * and the Paste Special dialog (Ctrl+Alt+V). The system clipboard is shared
 * with parallel agents, so each copy->paste pair is kept tight.
 */
async function snapCells(page: Page, addrs: string[]) {
  return uv<Record<string, unknown>>(
    page,
    `const o = {}; for (const a of arg) { const r = ws.getRange(a); o[a] = { v: r.getRawValue() ?? null, f: r.getFormula(), merged: r.isPartOfMerge ? r.isPartOfMerge() : null } } return o`,
    addrs,
  )
}
const range = (from: string, to: string): string[] => {
  const col = from.replace(/\d+/g, '')
  const a = +from.replace(/\D+/g, ''), b = +to.replace(/\D+/g, '')
  return Array.from({ length: b - a + 1 }, (_, i) => `${col}${a + i}`)
}

test('copy / cut / paste / paste special like Excel', async () => {
  test.setTimeout(300_000)
  const s = await openWorkbook('paste')
  const page = s.sheets
  const res: Record<string, unknown> = {}
  const sel = (a: string) => uv(page, `ws.getRange(arg).activate()`, a).then(() => page.waitForTimeout(150))
  const key = async (k: string) => { await page.keyboard.press(k); await page.waitForTimeout(450) }
  const special = async (opts: { type?: number; op?: number; skip?: boolean; transpose?: boolean }) => {
    await page.keyboard.press('Control+Alt+v')
    const dialog = page.locator('.paste-special-dialog')
    await dialog.waitFor({ state: 'visible', timeout: 5_000 })
    if (opts.type !== undefined) await dialog.locator('.paste-special-types input[type=radio]').nth(opts.type).check()
    if (opts.op !== undefined) await dialog.locator('.paste-special-operations input[type=radio]').nth(opts.op).check()
    if (opts.skip) await dialog.locator('.paste-special-flags input[type=checkbox]').nth(0).check()
    if (opts.transpose) await dialog.locator('.paste-special-flags input[type=checkbox]').nth(1).check()
    await dialog.locator('.dialog-actions .primary-action').click()
    await page.waitForTimeout(500)
  }
  const step = async (name: string, fn: () => Promise<unknown>) => {
    try { res[name] = await fn() } catch (e) { res[name] = { error: String(e).slice(0, 300) } }
  }
  try {
    await uv(page, `for (let r = 0; r < 5; r++) await ws.getRange(r, 0).setValue(r + 1); await ws.getRange('B1').setValue('=A1*2'); await ws.getRange('C1').setValue('=$A$1+A1'); await ws.getRange('D1').setValue('=SUM(A1:A5)'); await ws.getRange('L1').setValue('=A3*10')`)
    await focusGrid(page)
    await step('P1', async () => { await sel('B1'); await key('Control+c'); await sel('F3'); await key('Control+v'); return snapCells(page, ['F3']) })
    await step('P2', async () => { await sel('C1'); await key('Control+c'); await sel('G5'); await key('Control+v'); return snapCells(page, ['G5']) })
    await step('P3', async () => { await sel('B1'); await key('Control+c'); await sel('H1:H4'); await key('Control+v'); return snapCells(page, range('H1', 'H5')) })
    await step('P4', async () => { await sel('A1:A2'); await key('Control+c'); await sel('I1:I6'); await key('Control+v'); return snapCells(page, range('I1', 'I7')) })
    await step('P5', async () => { await sel('A1:A2'); await key('Control+c'); await sel('J1:J5'); await key('Control+v'); return snapCells(page, range('J1', 'J6')) })
    await key('Escape')
    await step('P6', async () => { await sel('A3'); await key('Control+x'); await sel('K3'); await key('Control+v'); await settle(page, 500); return snapCells(page, ['A3', 'K3', 'L1', 'D1']) })
    await step('P7', async () => { await sel('B1'); await key('Control+x'); await sel('M1'); await key('Control+v'); await settle(page, 500); return snapCells(page, ['B1', 'M1']) })
    await step('P8', async () => { await sel('D1'); await key('Control+c'); await sel('N1'); await special({ type: 2 }); return snapCells(page, ['N1']) })
    await step('P9', async () => { await sel('A1:B2'); await key('Control+c'); await sel('P1'); await special({ transpose: true }); return snapCells(page, ['P1', 'Q1', 'P2', 'Q2']) })
    await step('P10', async () => { await sel('A1'); await key('Control+c'); await sel('A4:A5'); await special({ type: 2, op: 1 }); return snapCells(page, ['A4', 'A5']) })
    await step('P11', async () => {
      await uv(page, `await ws.getRange('R1').setValue(7); await ws.getRange('R3').setValue(9); for (const a of ['S1','S2','S3']) await ws.getRange(a).setValue({ v: 'x', t: 1 })`)
      await sel('R1:R3'); await key('Control+c'); await sel('S1'); await special({ skip: true }); return snapCells(page, ['S1', 'S2', 'S3'])
    })
    await step('P12', async () => {
      await uv(page, `ws.setColumnWidth(19, 215); await ws.getRange('T1').setValue({ v: 'w', t: 1 })`)
      await sel('T1'); await key('Control+c'); await sel('U1'); await special({ type: 8 })
      return uv(page, `return { T: ws.getColumnWidth(19), U: ws.getColumnWidth(20), U1v: ws.getRange('U1').getRawValue() ?? null }`)
    })
    await step('P13', async () => {
      await uv(page, `for (let i = 0; i < 4; i++) await ws.getRange(19 + i, 21).setValue({ v: 'abcd'[i], t: 1 }); ws.hideRows(20, 1)`)
      await sel('V20:V23'); await key('Control+c'); await sel('W20'); await key('Control+v'); return snapCells(page, range('W20', 'W23'))
    })
    await step('P15a', async () => {
      await uv(page, `ws.getRange('X1:Y2').merge()`)
      await sel('A1'); await key('Control+c'); await sel('X1'); await key('Control+v')
      const toast = await page.evaluate(() => document.body.innerText.match(/[^\n]*合并[^\n]*/)?.[0] ?? null)
      return { toast, cells: await snapCells(page, ['X1', 'Y1', 'X2', 'Y2']) }
    })
    await step('P15b', async () => {
      await uv(page, `ws.getRange('X5:Y6').merge()`)
      await sel('A1:A3'); await key('Control+c'); await sel('X5'); await key('Control+v')
      const toast = await page.evaluate(() => document.body.innerText.match(/[^\n]*合并[^\n]*/)?.[0] ?? null)
      return { toast, cells: await snapCells(page, ['X5', 'Y5', 'X6', 'Y6', 'X7', 'Y7']) }
    })
    await step('P17', async () => {
      await uv(page, `await ws.getRange('Z1').setValue(1234.5); ws.getRange('Z1').setNumberFormat('0.00%'); ws.getRange('Z1').setBackgroundColor('#ff0000'); await ws.getRange('Z3').setValue(7)`)
      await sel('Z1'); await key('Control+c'); await sel('Z3'); await special({ type: 3 })
      return uv(page, `const r = ws.getRange('Z3'); return { v: r.getRawValue(), text: r.getDisplayValue(), bg: r.getBackground(), style: r.getCellStyleData?.() ?? null }`)
    })
    await key('Escape')
    await saveJson('mifolio-paste.json', res)
    await snap(s.app, 'paste.png')
  } finally {
    await saveJson('mifolio-paste.json', res)
    await closeSession(s, 'paste')
  }
})
