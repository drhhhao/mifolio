import { test } from '@playwright/test'
import { Recorder, attempt, cell, clickSelect, closeSession, onSheet, openBlankWorkbook, overlays, press, state, typeText } from './harness'
import type { Session } from './harness'

const brief = async (k: Session, refs: string[]) => {
  const out: Record<string, unknown> = {}
  for (const r of refs) {
    const c = await cell(k, r)
    out[r] = { raw: c.raw, formula: c.formula, t: c.t, display: c.display, numFmt: c.numFmt, style: c.style }
  }
  return out
}

test('edit re-checks: fill formulas, redo, alt+enter wrap, backspace, pick list, shift+enter ready', async () => {
  test.setTimeout(150_000)
  const rec = new Recorder('edit2.json')
  let s: Session | undefined
  try {
    s = await openBlankWorkbook('edit2')
    const k = s
    await attempt(rec, 'Ctrl+D formula', async () => {
      await onSheet(k, `const a = sheet.getRange('B2'); await a.setValue(5); a.setFontWeight('bold'); a.setNumberFormat('0.00'); await sheet.getRange('C2').setValue('=B2*2'); return 1`)
      await clickSelect(k, 'B2:C4')
      await press(k, 'Control+d')
      await k.sheets.waitForTimeout(300)
      return { excel: 'B4=5 bold 0.00; C4 formula =B4*2 value 10', ...(await brief(k, ['B4', 'C4'])) }
    })
    await attempt(rec, 'Ctrl+R formula', async () => {
      await onSheet(k, `await sheet.getRange('B7').setValue('=B2+1'); return 1`)
      await clickSelect(k, 'B7:D7')
      await press(k, 'Control+r')
      await k.sheets.waitForTimeout(300)
      return { excel: 'D7 formula =D2+1', ...(await brief(k, ['C7', 'D7'])) }
    })
    await attempt(rec, 'Undo then Ctrl+Y redo', async () => {
      await clickSelect(k, 'F2')
      await typeText(k, 'u')
      await press(k, 'Enter')
      await k.sheets.waitForTimeout(300)
      await press(k, 'Control+z')
      await k.sheets.waitForTimeout(400)
      const a = await brief(k, ['F2'])
      const st = await state(k)
      await press(k, 'Control+y')
      await k.sheets.waitForTimeout(600)
      return { excel: 'empty after undo, "u" after Ctrl+Y', afterUndo: a, activeAfterUndo: st.active, afterCtrlY: await brief(k, ['F2']) }
    })
    await attempt(rec, 'Undo then Ctrl+Shift+Z? (Excel: no binding) / redo via API', async () => {
      await clickSelect(k, 'F4')
      await typeText(k, 'v')
      await press(k, 'Enter')
      await k.sheets.waitForTimeout(300)
      await press(k, 'Control+z')
      await k.sheets.waitForTimeout(400)
      const st = await state(k)
      await onSheet(k, `await api.redo(); return 1`)
      await k.sheets.waitForTimeout(400)
      return { excel: 'n/a', activeAfterUndo: st.active, afterApiRedo: await brief(k, ['F4']) }
    })
    await attempt(rec, 'Alt+Enter sets wrap', async () => {
      await clickSelect(k, 'H2')
      await typeText(k, 'a')
      await press(k, 'Alt+Enter')
      await typeText(k, 'b')
      await press(k, 'Enter')
      await k.sheets.waitForTimeout(300)
      const style = await onSheet(k, `return sheet.getRange('H2').getCellStyleData()`)
      const wrap = await onSheet(k, `return sheet.getRange('H2').getWrap()`)
      const strategy = await onSheet(k, `return sheet.getRange('H2').getWrapStrategy?.()`)
      return { excel: 'WrapText=True set automatically (COM shows WrapText true after newline entry)', style, wrap, strategy, rowHeight: await onSheet(k, `return sheet.getRowHeight(1)`) }
    })
    await attempt(rec, 'Formula Edit mode: F2 ArrowLeft types inside', async () => {
      await onSheet(k, `await sheet.getRange('H5').setValue('=1+2'); return 1`)
      await clickSelect(k, 'H5')
      await press(k, 'F2', 'ArrowLeft')
      const m = await state(k)
      await typeText(k, '5')
      await press(k, 'Enter')
      return { excel: '=1+52 -> 53 (mode 编辑, arrows move the caret)', mode: m.mode, ...(await brief(k, ['H5'])) }
    })
    await attempt(rec, 'Backspace on single cell', async () => {
      await onSheet(k, `await sheet.getRange('H8').setValue('old'); return 1`)
      await clickSelect(k, 'H8')
      await press(k, 'Backspace')
      await k.sheets.waitForTimeout(200)
      const mid = await state(k)
      const midCell = await brief(k, ['H8'])
      await typeText(k, 'n')
      const mid2 = await state(k)
      await press(k, 'Escape')
      return { excel: 'Backspace: cell editor opens empty (输入); typing n then Esc restores "old"', modeAfterBackspace: mid.mode, cellAfterBackspace: midCell, modeAfterTyping: mid2.mode, afterEsc: await brief(k, ['H8']) }
    })
    await attempt(rec, 'Alt+Down pick list', async () => {
      await onSheet(k, `await sheet.getRange('J2').setValue('Pear'); await sheet.getRange('J3').setValue('Apple'); await sheet.getRange('J4').setValue('Pear'); return 1`)
      await clickSelect(k, 'J5')
      await press(k, 'Alt+ArrowDown')
      await k.sheets.waitForTimeout(500)
      const ov = await overlays(k)
      const any = await k.sheets.evaluate(() => [...document.querySelectorAll('[data-u-comp="sheets-dropdown-list"], .pick-list, [class*="pick"]')].map((e) => (e as HTMLElement).innerText.slice(0, 60)))
      await press(k, 'Escape')
      return { excel: 'dropdown: Apple, Pear', overlays: ov.slice(0, 6), pickNodes: any }
    })
    await attempt(rec, 'Shift+Enter in Ready mode after keyboard move', async () => {
      await clickSelect(k, 'L5')
      await press(k, 'ArrowDown')
      const a = (await state(k)).active
      await press(k, 'Shift+Enter')
      const b = await state(k)
      return { excel: 'L6 -> L5', afterArrow: a, afterShiftEnter: b.active, ranges: b.ranges }
    })
    await attempt(rec, 'Ctrl+Shift+Enter', async () => {
      await clickSelect(k, 'N2:N3')
      await typeText(k, '=1+1')
      await press(k, 'Control+Shift+Enter')
      return { excel: 'legacy array formula {=1+1} in N2:N3', ...(await brief(k, ['N2', 'N3'])) }
    })
  } finally {
    await rec.flush()
    await closeSession(s, 'edit2')
  }
})
