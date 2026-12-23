import { test } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { openWorkbook, closeSession, uv, settle, saveJson, snap, CASES, focusGrid, cellRect, gridBox } from './lib'

interface Src { n?: number; s?: string; b?: boolean; f?: string; fmt?: string }
interface FillCase { id: string; src: Src[]; xl: number; mf: string; dir?: string }

/** same layout as excel-fill.ps1: helper A1:A20 = 100..119, down cases from column C */
async function layout(cases: FillCase[]) {
  let i = 0
  let rowR = 199
  return cases.map((k) => {
    const n = k.src.length
    const dir = k.dir ?? 'down'
    if (dir === 'right') { const r = rowR++; return { k, src: [r, 2, 1, n], dst: [r, 2, 1, 8] } }
    const band = Math.floor(i / 20), c = 2 + (i % 20), base = 40 * band
    i++
    if (dir === 'down') return { k, src: [base, c, n, 1], dst: [base, c, 8, 1] }
    return { k, src: [base + 20 - n, c, n, 1], dst: [base + 12, c, 8, 1] }
  })
}

test('autofill via facade (Univer auto-fill service)', async () => {
  test.setTimeout(240_000)
  const cases = JSON.parse(await readFile(join(CASES, 'fill.json'), 'utf8')) as FillCase[]
  const plan = await layout(cases)
  const s = await openWorkbook('fill')
  try {
    await uv(s.sheets, `for (let r = 0; r < 20; r++) await ws.getRange(r, 0).setValue(100 + r); for (let c = 11; c <= 21; c++) await ws.getRange(0, c).setValue(0)`)
    const out: unknown[] = []
    for (const p of plan) {
      const r = await uv(
        s.sheets,
        `
        const { k, src, dst } = arg
        const ok = { setErr: null, fillErr: null, filled: null }
        for (let i = 0; i < k.src.length; i++) {
          const sc = k.src[i]
          const row = src[0] + (src[2] > 1 ? i : 0), col = src[1] + (src[3] > 1 ? i : 0)
          const cell = ws.getRange(row, col)
          try {
            if (sc.fmt) cell.setNumberFormat(sc.fmt)
            if (sc.n !== undefined) await cell.setValue({ v: sc.n, t: 2 })
            else if (sc.s !== undefined) await cell.setValue({ v: sc.s, t: 1 })
            else if (sc.b !== undefined) await cell.setValue({ v: sc.b ? 1 : 0, t: 3 })
            else if (sc.f !== undefined) await cell.setValue(sc.f)
          } catch (e) { ok.setErr = String(e) }
        }
        const s1 = ws.getRange(src[0], src[1], src[2], src[3])
        const d1 = ws.getRange(dst[0], dst[1], dst[2], dst[3])
        try {
          if (k.mf === 'COPY' || k.mf === 'SERIES') ok.filled = await s1.autoFill(d1, k.mf)
          else ok.filled = await s1.autoFill(d1)
        } catch (e) { ok.fillErr = String(e) }
        return ok
        `,
        p,
      )
      out.push({ id: p.k.id, mf: p.k.mf, ...(r as object), dst: p.dst })
    }
    await settle(s.sheets, 1500)
    const read = await uv<unknown[]>(
      s.sheets,
      `return arg.map((d) => { const r = ws.getRange(d[0], d[1], d[2], d[3]); return { values: r.getRawValues().flat(), shown: r.getValues().flat(), texts: r.getDisplayValues().flat(), formulas: r.getFormulas().flat() } })`,
      plan.map((p) => p.dst),
    )
    await saveJson('mifolio-fill.json', out.map((o, i) => ({ ...(o as object), ...(read[i] as object) })))
    await snap(s.app, 'fill-facade.png')
  } finally {
    await closeSession(s, 'fill')
  }
})

/** real fill-handle drags with the CDP mouse, plain and with Ctrl, plus double-click */
test('autofill by dragging the fill handle (mouse)', async () => {
  test.setTimeout(240_000)
  const s = await openWorkbook('fill-drag')
  const page = s.sheets
  try {
    await focusGrid(page)
    const grid = await gridBox(page)
    const drag = async (srcTop: string, srcBottom: string, rows: number, mod?: string) => {
      await uv(page, `ws.getRange(arg).activate()`, `${srcTop}:${srcBottom}`)
      await page.waitForTimeout(200)
      const last = await cellRect(page, srcBottom)
      const hx = grid.x + last.x + last.width
      const hy = grid.y + last.y + last.height
      const ty = hy + rows * last.height - last.height / 2
      if (mod) await page.keyboard.down(mod)
      await page.mouse.move(hx - 1, hy - 1)
      await page.mouse.down()
      await page.mouse.move(hx - 1, hy + 8, { steps: 3 })
      await page.mouse.move(hx - 4, ty, { steps: 12 })
      await page.mouse.up()
      if (mod) await page.keyboard.up(mod)
      await page.waitForTimeout(500)
    }
    const seeds: [string, unknown][] = [
      ['B1', { v: 1, t: 2 }], ['C1', { v: 1, t: 2 }], ['D1', { v: 1, t: 2 }], ['D2', { v: 2, t: 2 }],
      ['E1', { v: '星期一', t: 1 }], ['F1', { v: 'Item1', t: 1 }], ['G1', { v: 45322, t: 2 }], ['H1', { v: '甲', t: 1 }],
      ['I1', '=$A1*2'], ['J1', { v: 'Q1', t: 1 }],
    ]
    await uv(page, `for (let r = 0; r < 20; r++) await ws.getRange(r, 0).setValue(100 + r); for (const [a, v] of arg) await ws.getRange(a).setValue(v); ws.getRange('G1').setNumberFormat('yyyy-mm-dd')`, seeds)
    await page.waitForTimeout(800)
    // retry first drag until the grid accepts it (fresh workbooks stream in)
    for (let i = 0; i < 3; i++) {
      await drag('B1', 'B1', 5)
      const v = await uv<unknown>(page, `return ws.getRange('B5').getValue()`)
      if (v !== null && v !== undefined && v !== '') break
    }
    await drag('C1', 'C1', 5, 'Control')
    await drag('D1', 'D2', 4)
    await drag('E1', 'E1', 5)
    await drag('F1', 'F1', 5)
    await drag('G1', 'G1', 5)
    await drag('H1', 'H1', 5)
    await drag('I1', 'I1', 5)
    await drag('J1', 'J1', 5)
    await settle(page, 800)
    const afterDrags = await uv(page, `const r = ws.getRange('B1:K8'); return { values: r.getRawValues(), formulas: r.getFormulas() }`)
    await saveJson('mifolio-fill-drag-before-dblclick.json', afterDrags)
    await snap(s.app, 'fill-drag-before-dblclick.png')
    // double-click fill handle: M1 = =A1*3, column L empty, A1:A20 not adjacent -> Excel fills nothing;
    // N1 = =A1*3 with M1:M20 filled -> Excel fills N1:N20
    await uv(page, `for (let r = 0; r < 20; r++) await ws.getRange(r, 12).setValue(r + 1); await ws.getRange('N1').setValue('=A1*3'); ws.getRange('N1').activate()`)
    await page.waitForTimeout(400)
    const n1 = await cellRect(page, 'N1')
    await page.mouse.move(grid.x + n1.x + n1.width - 1, grid.y + n1.y + n1.height - 1)
    await page.waitForTimeout(200)
    const cursor = await page.evaluate(() => getComputedStyle(document.querySelector('#univer-container canvas') ?? document.body).cursor)
    await page.mouse.dblclick(grid.x + n1.x + n1.width - 1, grid.y + n1.y + n1.height - 1)
    await page.waitForTimeout(1000)
    const dbl = await uv(page, `const r = ws.getRange('N1:N22'); return { cursor: arg, values: r.getRawValues().flat(), formulas: r.getFormulas().flat() }`, cursor)
    await saveJson('mifolio-fill-dblclick.json', dbl)
    await settle(page, 800)
    const res = await uv(page, `const r = ws.getRange('B1:K22'); return { values: r.getRawValues(), texts: r.getDisplayValues(), formulas: r.getFormulas() }`)
    await saveJson('mifolio-fill-drag.json', res)
    await snap(s.app, 'fill-drag.png')
  } finally {
    await closeSession(s, 'fill-drag')
  }
})

/** Ctrl+D / Ctrl+R / Ctrl+Enter / Ctrl+E (flash fill) through the keyboard */
test('fill shortcuts: Ctrl+D, Ctrl+R, Ctrl+Enter, Ctrl+E', async () => {
  test.setTimeout(180_000)
  const s = await openWorkbook('fill-keys')
  const page = s.sheets
  try {
    await focusGrid(page)
    await uv(page, `
      for (let r = 0; r < 6; r++) await ws.getRange(r, 0).setValue(10 * (r + 1))
      await ws.getRange('B1').setValue('=A1+1')
      await ws.getRange('D1').setValue('=$A1*2')
      const names = ['Zhang San','Li Si','Wang Wu','Zhao Liu','Sun Qi','Zhou Ba']
      for (let r = 0; r < 6; r++) await ws.getRange(r, 7).setValue({ v: names[r], t: 1 })
      await ws.getRange('I1').setValue({ v: 'Zhang', t: 1 })
      await ws.getRange('J1').setValue({ v: 'san.zhang', t: 1 })
    `)
    await page.waitForTimeout(500)
    await uv(page, `ws.getRange('B1:B6').activate()`)
    await page.keyboard.press('Control+d')
    await page.waitForTimeout(500)
    await uv(page, `ws.getRange('D1:G1').activate()`)
    await page.keyboard.press('Control+r')
    await page.waitForTimeout(500)
    // Ctrl+Enter: type into a multi-cell selection
    await uv(page, `ws.getRange('L1:L4').activate()`)
    await page.keyboard.type('=A1*10', { delay: 30 })
    await page.keyboard.press('Control+Enter')
    await page.waitForTimeout(500)
    // flash fill
    await uv(page, `ws.getRange('I2').activate()`)
    await page.keyboard.press('Control+e')
    await page.waitForTimeout(1200)
    await uv(page, `ws.getRange('J2').activate()`)
    await page.keyboard.press('Control+e')
    await page.waitForTimeout(1200)
    await settle(page, 800)
    const res = await uv(page, `const r = ws.getRange('A1:L6'); return { values: r.getValues(), formulas: r.getFormulas(), active: wb.getActiveRange().getA1Notation() }`)
    const toast = await page.evaluate(() => document.body.innerText.match(/(快速填充|Flash Fill)[^\n]{0,60}/)?.[0] ?? null)
    await saveJson('mifolio-fill-keys.json', { ...(res as object), toast })
    await snap(s.app, 'fill-keys.png')
  } finally {
    await closeSession(s, 'fill-keys')
  }
})
