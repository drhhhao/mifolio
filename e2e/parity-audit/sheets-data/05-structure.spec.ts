import { test } from '@playwright/test'
import { openWorkbook, closeSession, uv, settle, saveJson, snap } from './lib'

/** insert/delete rows & columns, rename/move sheets: same sequence as excel-struct.ps1 */
test('structure edits update references like Excel', async () => {
  test.setTimeout(200_000)
  const s = await openWorkbook('struct')
  const page = s.sheets
  const log: unknown[] = []
  const rec = async (tag: string) => {
    await settle(page, 2500)
    log.push(
      await uv(
        page,
        `
        const o = { tag: arg, sheets: wb.getSheets().map((w) => w.getSheetName()), s1: {}, s2: {}, name: null }
        const s1 = wb.getSheetByName('Sheet1')
        const cols = 'ABC'
        for (let r = 0; r < 12; r++) for (let c = 0; c < 3; c++) {
          const rg = s1.getRange(r, c); const f = rg.getFormula(); const v = rg.getRawValue()
          if (f || (v !== null && v !== undefined && v !== '')) o.s1[cols[c] + (r + 1)] = (f || String(v)) + ' => ' + v
        }
        for (const w of wb.getSheets()) if (w.getSheetName() !== 'Sheet1') for (let r = 0; r < 3; r++) {
          const rg = w.getRange(r, 0); const f = rg.getFormula(); const v = rg.getRawValue()
          if (f || (v !== null && v !== undefined && v !== '')) o.s2['A' + (r + 1)] = (f || String(v)) + ' => ' + v
        }
        try { const dn = wb.getDefinedNames().find((d) => d.getName() === 'myRange'); o.name = dn ? dn.getFormulaOrRefString() : null } catch (e) { o.name = String(e) }
        return o
        `,
        tag,
      ),
    )
  }
  const step = async (tag: string, body: string) => {
    try { await uv(page, body) } catch (e) { log.push({ tag, error: String(e).slice(0, 300) }) }
    await rec(tag)
  }
  try {
    await uv(
      page,
      `
      const s1 = ws
      const s2 = wb.insertSheet('Sheet2')
      wb.setActiveSheet(s1)
      for (let r = 0; r < 5; r++) await s1.getRange(r, 0).setValue(r + 1)
      wb.insertDefinedName('myRange', 'Sheet1!$A$1:$A$5')
      const f = ['=SUM(A1:A5)','=A3*2','=A5','=SUM(A:A)','=Sheet2!A1','=INDIRECT("A3")','=OFFSET(A1,2,0)','=A2+A4','=SUM(myRange)','=A$3+$A3']
      for (let i = 0; i < f.length; i++) await s1.getRange(i, 1).setValue(f[i])
      await s2.getRange('A1').setValue(100); await s2.getRange('A2').setValue('=Sheet1!A3'); await s2.getRange('A3').setValue('=SUM(Sheet1!A1:A5)')
      `,
    )
    await rec('initial')
    // whole row / column selected with Shift+Space / Ctrl+Space, then Ctrl+Shift+= / Ctrl+- (Excel keys)
    const kb = async (tag: string, cell: string, select: string, act: string) => {
      await uv(page, `ws.getRange(arg).activate()`, cell)
      await page.waitForTimeout(200)
      await page.keyboard.press(select)
      await page.waitForTimeout(200)
      await page.keyboard.press(act)
      await page.waitForTimeout(600)
      const dlg = await page.evaluate(() => (document.querySelector('[role="dialog"]') as HTMLElement | null)?.innerText.slice(0, 120) ?? null)
      if (dlg) { log.push({ tag, dialog: dlg }); await page.keyboard.press('Escape') }
      await rec(tag)
    }
    await page.mouse.click((await page.evaluate(() => { const c = [...document.querySelectorAll('canvas')].find((x) => x.getBoundingClientRect().width > 400)!.getBoundingClientRect(); return c.x + 120 })), (await page.evaluate(() => { const c = [...document.querySelectorAll('canvas')].find((x) => x.getBoundingClientRect().width > 400)!.getBoundingClientRect(); return c.y + 36 })))
    await kb('insert row 3', 'A3', 'Shift+Space', 'Control+Shift+Equal')
    await kb('delete row 4 (old A3)', 'A4', 'Shift+Space', 'Control+Minus')
    await kb('insert column A', 'A1', 'Control+Space', 'Control+Shift+Equal')
    await step('rename Sheet2 -> 数据 2', `wb.getSheetByName('Sheet2').setName('数据 2')`)
    await step('move 数据 2 before Sheet1', `wb.moveSheet(wb.getSheetByName('数据 2'), 0)`)
    await step('delete cell B1 shift up', `wb.getSheetByName('Sheet1').getRange('B1').deleteCells(api.Enum.Dimension.ROWS)`)
    await saveJson('mifolio-struct.json', log)
    await snap(s.app, 'struct.png')
  } finally {
    await saveJson('mifolio-struct.json', log)
    await closeSession(s, 'struct')
  }
})
