import { test } from '@playwright/test'
import { openWorkbook, closeSession, seed, uv, settle, saveJson, snap, readTsv, focusGrid } from './lib'

/**
 * Formulas typed with the real keyboard (CDP key events, silent window):
 * checks the commit path (autocomplete popups, auto-closing parentheses,
 * case normalisation) against the facade path and Excel.
 */
test('formulas typed with the keyboard', async () => {
  test.setTimeout(300_000)
  const cases = await readTsv('keyboard.tsv')
  const s = await openWorkbook('kbd')
  try {
    await seed(s.sheets)
    await uv(s.sheets, `ws.setColumnWidth(10, 300)`)
    await focusGrid(s.sheets)
    const res: unknown[] = []
    for (let i = 0; i < cases.length; i++) {
      const addr = `K${i + 2}`
      await uv(s.sheets, `ws.getRange(arg).activate()`, addr)
      await s.sheets.waitForTimeout(150)
      await s.sheets.keyboard.type(cases[i]!.f, { delay: 25 })
      await s.sheets.waitForTimeout(200)
      const popup = await s.sheets.evaluate(() => {
        const el = document.querySelector('[class*="formula-search"], [class*="search-function"], [class*="formula-help"]')
        return el ? (el as HTMLElement).innerText.slice(0, 80) : null
      })
      await s.sheets.keyboard.press('Enter')
      await s.sheets.waitForTimeout(400)
      const dialog = await s.sheets.evaluate(() => {
        const d = document.querySelector('[role="dialog"], [role="alertdialog"], .univer-confirm-modal, .univer-dialog')
        return d ? (d as HTMLElement).innerText.slice(0, 200) : null
      })
      const mode = await s.sheets.locator('.status-mode').innerText().catch(() => '')
      if (dialog) await s.sheets.keyboard.press('Escape')
      if (mode && mode !== 'Ready' && mode !== '就绪') await s.sheets.keyboard.press('Escape')
      const active = await s.sheets.locator('[data-u-comp="defined-name"] input').inputValue().catch(() => '')
      res.push({ addr, typed: cases[i]!.f, popupBeforeEnter: popup, dialogAfterEnter: dialog, modeAfterEnter: mode, activeAfterEnter: active })
    }
    await settle(s.sheets, 2000)
    const vals = await uv<unknown[]>(
      s.sheets,
      `return arg.map((a) => { const r = ws.getRange(a); const cd = r.getCellData() || {}; return { formula: r.getFormula(), raw: r.getRawValue(), value: r.getValue(), t: cd.t ?? null, display: r.getDisplayValue() } })`,
      cases.map((_, i) => `K${i + 2}`),
    )
    const merged = res.map((r, i) => ({ ...(r as object), ...(vals[i] as object) }))
    await saveJson('mifolio-keyboard.json', merged)
    await uv(s.sheets, `ws.getRange('K2').activate()`)
    await snap(s.app, 'keyboard-formulas.png')
  } finally {
    await closeSession(s, 'kbd')
  }
})
