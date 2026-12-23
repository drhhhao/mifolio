import { test } from '@playwright/test'
import { Recorder, attempt, cell, clickSelect, closeSession, onSheet, openBlankWorkbook, overlays, press, snap, state } from './harness'
import type { Session } from './harness'

const NUMBER_KEYS: [string, string][] = [
  ['Control+Shift+Digit1', '#,##0.00 (Excel: two decimals, thousands separator, minus sign)'],
  ['Control+Shift+Digit2', 'h:mm AM/PM'],
  ['Control+Shift+Digit3', 'd-mmm-yy'],
  ['Control+Shift+Digit4', 'currency 2 decimals, negatives in parentheses (zh-CN: ¥#,##0.00;¥-#,##0.00 style)'],
  ['Control+Shift+Digit5', '0%'],
  ['Control+Shift+Digit6', '0.00E+00'],
  ['Control+Shift+Backquote', 'General'],
]

test.describe('sheets-input: format & command shortcuts', () => {
  test('font, number-format and border chords', async () => {
    const rec = new Recorder('format-keys.json')
    let s: Session | undefined
    try {
      s = await openBlankWorkbook('format-keys')
      const k = s
      await onSheet(k, `for (const r of ['B2','B3','B4','B5','B6','B7','B8','B9','B10','B11','B12','B13','B14']) await sheet.getRange(r).setValue(1234.5); return 1`)
      let row = 2
      for (const key of ['Control+b', 'Control+i', 'Control+u', 'Control+Digit5', 'Control+Digit2', 'Control+Digit3', 'Control+Digit4']) {
        const ref = `B${row++}`
        await attempt(rec, key, async () => {
          await clickSelect(k, ref)
          await press(k, key)
          const style1 = (await cell(k, ref)).style
          await press(k, key)
          const style2 = (await cell(k, ref)).style
          return { ref, styleAfterOnce: style1, styleAfterTwice: style2 }
        })
      }
      for (const [key, excel] of NUMBER_KEYS) {
        const ref = `B${row++}`
        await attempt(rec, key, async () => {
          await clickSelect(k, ref)
          await press(k, key)
          const c = await cell(k, ref)
          return { ref, excel, numFmt: c.numFmt, display: c.display }
        })
      }
      await attempt(rec, 'Control+Shift+Digit7 outline border', async () => {
        await clickSelect(k, 'D2:E3')
        await press(k, 'Control+Shift+Digit7')
        const a = (await cell(k, 'D2')).style
        const b = (await cell(k, 'E3')).style
        await press(k, 'Control+Shift+Minus')
        const c = (await cell(k, 'D2')).style
        return { excel: 'outline around D2:E3; Ctrl+Shift+_ removes all borders', D2: a, E3: b, D2AfterClear: c }
      })
      await snap(k, 'format-keys')
    } finally {
      await rec.flush()
      await closeSession(s, 'format-keys')
    }
  })

  test('structure and dialog chords', async () => {
    test.setTimeout(180_000)
    const rec = new Recorder('command-keys.json')
    let s: Session | undefined
    try {
      s = await openBlankWorkbook('command-keys')
      const k = s
      await onSheet(k, `
        const rows = [['Name','Qty'],['a',1],['b',2],['c',3]]
        for (let r = 0; r < rows.length; r++) for (let c = 0; c < 2; c++) await sheet.getRange(r, c).setValue(rows[r][c])
        return 1`)
      const hidden = async () =>
        onSheet<unknown>(k, `
          const ws = sheet.getSheet()
          const rows = [], cols = []
          for (let i = 0; i < 12; i++) { if (ws.getRowVisible && !ws.getRowVisible(i)) rows.push(i + 1); if (ws.getColVisible && !ws.getColVisible(i)) cols.push(i) }
          return { hiddenRows: rows, hiddenCols: cols }`)
      await attempt(rec, 'Ctrl+9 / Ctrl+Shift+9 rows', async () => {
        await clickSelect(k, 'A6')
        await press(k, 'Control+Digit9')
        const a = await hidden()
        await clickSelect(k, 'A5:A7')
        await press(k, 'Control+Shift+Digit9')
        return { excel: 'row 6 hidden, then unhidden', afterHide: a, afterUnhide: await hidden() }
      })
      await attempt(rec, 'Ctrl+0 / Ctrl+Shift+0 cols', async () => {
        await clickSelect(k, 'D6')
        await press(k, 'Control+Digit0')
        const a = await hidden()
        await clickSelect(k, 'C6:E6')
        await press(k, 'Control+Shift+Digit0')
        return { excel: 'col D hidden, then unhidden (Windows may intercept Ctrl+Shift+0 for IME)', afterHide: a, afterUnhide: await hidden() }
      })
      const dialogKey = async (start: string, key: string, excel: string) => {
        await attempt(rec, key, async () => {
          await clickSelect(k, start)
          const before = await onSheet<unknown>(k, `return { sheets: wb.getSheets().map((x) => x.getSheetName()), maxRows: sheet.getLastRow(), a2: sheet.getRange('A2').getValue() }`)
          await press(k, key)
          await k.sheets.waitForTimeout(500)
          const ov = await overlays(k)
          const st = await state(k)
          const after = await onSheet<unknown>(k, `return { sheets: wb.getSheets().map((x) => x.getSheetName()), maxRows: sheet.getLastRow(), a2: sheet.getRange('A2').getValue() }`)
          await press(k, 'Escape')
          await k.sheets.waitForTimeout(200)
          await press(k, 'Escape')
          return { excel, overlays: ov.filter((o) => !o.startsWith('svg')).slice(0, 4), ranges: st.ranges, mode: st.mode, before, after }
        })
      }
      await dialogKey('B6', 'Control+1', 'Format Cells dialog')
      await dialogKey('B6', 'Control+Minus', 'Delete dialog (cell selection)')
      await dialogKey('B6', 'Control+Shift+Equal', 'Insert dialog (cell selection)')
      await dialogKey('A2', 'Control+t', 'Create Table dialog (range A1:B4, has headers)')
      await dialogKey('A2', 'Control+l', 'Create Table dialog (same as Ctrl+T)')
      await dialogKey('A2', 'Control+k', 'Insert Hyperlink dialog')
      await dialogKey('A2', 'Control+f', 'Find and Replace (Find tab)')
      await dialogKey('A2', 'Control+h', 'Find and Replace (Replace tab)')
      await dialogKey('A2', 'Shift+F2', 'Edit/insert note on A2')
      await dialogKey('A2', 'Shift+F3', 'Insert Function dialog')
      await dialogKey('A2', 'Control+F3', 'Name Manager')
      await dialogKey('A2', 'F11', 'Chart sheet "Chart1" inserted from current region')
      await dialogKey('A2', 'Alt+F1', 'Embedded default chart from current region')
      await dialogKey('A2', 'Control+Alt+v', 'Paste Special dialog (needs clipboard)')
      await dialogKey('A2', 'Alt+Equal', 'AutoSum: in A2 within data? (Excel puts =SUM above)')
      await dialogKey('A2', 'F7', 'Spelling')
      await dialogKey('A2', 'Control+Shift+F3', 'Create Names from Selection')
      await dialogKey('A2', 'Control+Shift+a', 'in formula only: insert argument names')
      await dialogKey('A2', 'Control+Digit6', 'hide/show objects toggle')
      await dialogKey('A2', 'Control+Digit8', 'outline symbols toggle')
      await dialogKey('A2', 'Control+F1', 'collapse ribbon')
      await dialogKey('A2', 'Control+Shift+F1', 'full screen-ish (hide ribbon+tabs)')
      await dialogKey('A2', 'Alt+Shift+F1', 'new worksheet (alternate of Shift+F11)')
      await attempt(rec, 'Ctrl+Shift+L filter toggle', async () => {
        await clickSelect(k, 'A2')
        await press(k, 'Control+Shift+l')
        await k.sheets.waitForTimeout(400)
        const f = await onSheet<unknown>(k, `const fl = sheet.getFilter?.(); return fl ? fl.getRange().getA1Notation() : null`)
        await press(k, 'Control+Shift+l')
        await k.sheets.waitForTimeout(400)
        const g = await onSheet<unknown>(k, `const fl = sheet.getFilter?.(); return fl ? fl.getRange().getA1Notation() : null`)
        return { excel: 'AutoFilter on A1:B4, toggles off', filterOn: f, filterAfterSecond: g }
      })
      await attempt(rec, 'Ctrl+` show formulas', async () => {
        await onSheet(k, `await sheet.getRange('D2').setValue('=B2*2'); return 1`)
        await clickSelect(k, 'D2')
        await press(k, 'Control+Backquote')
        await k.sheets.waitForTimeout(400)
        const flag = await k.sheets.evaluate(() => (document.querySelector('.status-left') as HTMLElement | null)?.innerText ?? null)
        await snap(k, 'show-formulas')
        await press(k, 'Control+Backquote')
        return { excel: 'cells show formulas, column widths double', statusLeft: flag }
      })
      await attempt(rec, 'Ctrl+Shift+U formula bar expand', async () => {
        const h0 = await k.sheets.evaluate(() => (document.querySelector('[data-u-comp="formula-bar"]') as HTMLElement | null)?.getBoundingClientRect().height ?? null)
        await clickSelect(k, 'A2')
        await press(k, 'Control+Shift+u')
        await k.sheets.waitForTimeout(400)
        const h1 = await k.sheets.evaluate(() => (document.querySelector('[data-u-comp="formula-bar"]') as HTMLElement | null)?.getBoundingClientRect().height ?? null)
        await press(k, 'Control+Shift+u')
        return { excel: 'formula bar expands/collapses', heightBefore: h0, heightAfter: h1 }
      })
      await attempt(rec, 'Alt key tips', async () => {
        await clickSelect(k, 'A2')
        await k.sheets.keyboard.press('Alt')
        await k.sheets.waitForTimeout(400)
        const tips = await k.sheets.evaluate(() => [...document.querySelectorAll('[class*="keytip"], [class*="key-tip"], [data-keytip]')].filter((e) => (e as HTMLElement).offsetParent !== null).map((e) => (e as HTMLElement).innerText).slice(0, 20))
        await k.sheets.keyboard.press('h')
        await k.sheets.waitForTimeout(300)
        const tips2 = await k.sheets.evaluate(() => [...document.querySelectorAll('[class*="keytip"], [class*="key-tip"], [data-keytip]')].filter((e) => (e as HTMLElement).offsetParent !== null).map((e) => (e as HTMLElement).innerText).slice(0, 30))
        await press(k, 'Escape', 'Escape', 'Escape')
        return { excel: 'Alt shows KeyTips (H, N, P, M, A, R, W); Alt,H shows Home tips incl. O for Format', tips, tipsAfterH: tips2 }
      })
      await attempt(rec, 'Alt H O I autofit column', async () => {
        await onSheet(k, `await sheet.getRange('F2').setValue('a fairly long piece of text here'); return 1`)
        const w0 = await onSheet(k, `return sheet.getColumnWidth(5)`)
        await clickSelect(k, 'F2')
        for (const key of ['Alt', 'h', 'o', 'i']) {
          await k.sheets.keyboard.press(key)
          await k.sheets.waitForTimeout(300)
        }
        const w1 = await onSheet(k, `return sheet.getColumnWidth(5)`)
        await press(k, 'Escape', 'Escape')
        return { excel: 'column F autofits (COM AutoFit: 24.92 chars)', widthBefore: w0, widthAfter: w1 }
      })
      await attempt(rec, 'F9 recalculates', async () => {
        await clickSelect(k, 'A2')
        await press(k, 'F9')
        return { excel: 'recalc (no visible change in automatic mode)', mode: (await state(k)).mode }
      })
    } finally {
      await rec.flush()
      await closeSession(s, 'command-keys')
    }
  })
})
