import { test } from '@playwright/test'
import {
  Recorder,
  attempt,
  cell,
  clickSelect,
  closeSession,
  onSheet,
  openBlankWorkbook,
  overlays,
  press,
  snap,
  state,
  typeText,
} from './harness'
import type { Session } from './harness'

const brief = async (k: Session, refs: string[]) => {
  const out: Record<string, unknown> = {}
  for (const r of refs) {
    const c = await cell(k, r)
    out[r] = { raw: c.raw, formula: c.formula, t: c.t, display: c.display, numFmt: c.numFmt, style: c.style }
  }
  return out
}

test.describe('sheets-input: editing', () => {
  test('enter/edit/point modes, esc, delete, backspace, alt+enter', async () => {
    const rec = new Recorder('edit-modes.json')
    let s: Session | undefined
    try {
      s = await openBlankWorkbook('edit-modes')
      const k = s
      await onSheet(k, `await sheet.getRange('B2').setValue('abc'); await sheet.getRange('B3').setValue('abc'); await sheet.getRange('B4').setValue('abc'); return 1`)
      await attempt(rec, 'direct typing replaces', async () => {
        await clickSelect(k, 'B2')
        await typeText(k, 'X')
        const mid = await state(k)
        await press(k, 'Enter')
        return { excel: 'X; mode 输入 while typing', mode: mid.mode, ...(await brief(k, ['B2'])) }
      })
      await attempt(rec, 'F2 appends at end', async () => {
        await clickSelect(k, 'B3')
        await press(k, 'F2')
        const mid = await state(k)
        await typeText(k, 'X')
        await press(k, 'Enter')
        return { excel: 'abcX; mode 编辑', mode: mid.mode, ...(await brief(k, ['B3'])) }
      })
      await attempt(rec, 'F2 then ArrowLeft moves caret', async () => {
        await clickSelect(k, 'B4')
        await press(k, 'F2', 'ArrowLeft')
        await typeText(k, 'X')
        const mid = await state(k)
        await press(k, 'Enter')
        return { excel: 'abXc; still B4 editing after arrow', midActive: mid.active, mode: mid.mode, ...(await brief(k, ['B4'])) }
      })
      await attempt(rec, 'Enter-mode ArrowRight commits and moves', async () => {
        await clickSelect(k, 'D2')
        await typeText(k, '12')
        await press(k, 'ArrowRight')
        const st = await state(k)
        return { excel: 'D2=12, active E2, mode 就绪', active: st.active, mode: st.mode, ...(await brief(k, ['D2'])) }
      })
      await attempt(rec, 'Enter-mode then F2 toggles to Edit: ArrowLeft moves caret', async () => {
        await clickSelect(k, 'D3')
        await typeText(k, '12')
        await press(k, 'F2')
        const m1 = (await state(k)).mode
        await press(k, 'ArrowLeft')
        await typeText(k, 'X')
        await press(k, 'Enter')
        return { excel: '1X2 (F2 switches 输入->编辑)', modeAfterF2: m1, ...(await brief(k, ['D3'])) }
      })
      await attempt(rec, 'Point mode: = ArrowUp ArrowUp Enter in D8', async () => {
        await clickSelect(k, 'D8')
        await typeText(k, '=')
        await press(k, 'ArrowUp')
        const m1 = await state(k)
        await press(k, 'ArrowUp')
        const m2 = await state(k)
        await press(k, 'Enter')
        return { excel: '=D6 ; mode 点', mode1: m1.mode, editor1: m1.editorText, editor2: m2.editorText, ...(await brief(k, ['D8'])) }
      })
      await attempt(rec, 'Point mode: =SUM( ArrowDown Shift+ArrowDown ) Enter in F2', async () => {
        await clickSelect(k, 'F2')
        await typeText(k, '=SUM(')
        await press(k, 'ArrowDown', 'Shift+ArrowDown')
        const m = await state(k)
        await typeText(k, ')')
        await press(k, 'Enter')
        return { excel: '=SUM(F3:F4)', editor: m.editorText, mode: m.mode, ...(await brief(k, ['F2'])) }
      })
      await attempt(rec, 'Point mode: =1+ ArrowLeft', async () => {
        await clickSelect(k, 'F6')
        await typeText(k, '=1+')
        await press(k, 'ArrowLeft')
        const m = await state(k)
        await press(k, 'Enter')
        return { excel: '=1+E6', editor: m.editorText, mode: m.mode, ...(await brief(k, ['F6'])) }
      })
      await attempt(rec, 'Edit mode in formula: F2 then ArrowLeft moves caret (no reference)', async () => {
        await onSheet(k, `await sheet.getRange('F8').setValue('=1+2'); return 1`)
        await clickSelect(k, 'F8')
        await press(k, 'F2', 'ArrowLeft')
        await typeText(k, '0')
        await press(k, 'Enter')
        return { excel: '=1+02 -> value 3, formula =1+02', ...(await brief(k, ['F8'])) }
      })
      await attempt(rec, 'F4 cycles reference', async () => {
        await clickSelect(k, 'H2')
        await typeText(k, '=A1')
        const seq: unknown[] = []
        for (let i = 0; i < 4; i++) {
          await press(k, 'F4')
          seq.push((await state(k)).editorText)
        }
        await press(k, 'Escape')
        return { excel: ['=$A$1', '=A$1', '=$A1', '=A1'], seq }
      })
      await attempt(rec, 'Esc cancels edit', async () => {
        await onSheet(k, `await sheet.getRange('H4').setValue('keep'); return 1`)
        await clickSelect(k, 'H4')
        await typeText(k, 'zzz')
        await press(k, 'Escape')
        const st = await state(k)
        return { excel: 'keep, active H4, mode 就绪', active: st.active, mode: st.mode, ...(await brief(k, ['H4'])) }
      })
      await attempt(rec, 'Delete clears content keeps format', async () => {
        await onSheet(k, `const r = sheet.getRange('H6'); await r.setValue(7); r.setFontWeight('bold'); r.setNumberFormat('0.0%'); return 1`)
        await clickSelect(k, 'H6')
        await press(k, 'Delete')
        const a = await brief(k, ['H6'])
        await typeText(k, '0.5')
        await press(k, 'Enter')
        return { excel: 'after Delete empty but bold+0.0% kept; 0.5 shows 50.0%', afterDelete: a, afterRetype: await brief(k, ['H6']) }
      })
      await attempt(rec, 'Backspace clears and enters edit', async () => {
        await onSheet(k, `await sheet.getRange('H8').setValue('old'); return 1`)
        await clickSelect(k, 'H8')
        await press(k, 'Backspace')
        const mid = await state(k)
        await press(k, 'Escape')
        const afterEsc = await brief(k, ['H8'])
        await clickSelect(k, 'H8')
        await press(k, 'Backspace', 'Enter')
        return { excel: 'mode 输入 with empty editor; Esc restores old; Enter clears', mode: mid.mode, editor: mid.editorText, afterEsc, afterEnter: await brief(k, ['H8']) }
      })
      await attempt(rec, 'Alt+Enter line break', async () => {
        await clickSelect(k, 'J2')
        const h0 = await onSheet(k, `return sheet.getRowHeight(1)`)
        await typeText(k, 'a')
        await press(k, 'Alt+Enter')
        await typeText(k, 'b')
        await press(k, 'Alt+Enter')
        await typeText(k, 'c')
        await press(k, 'Enter')
        await k.sheets.waitForTimeout(300)
        const h1 = await onSheet(k, `return sheet.getRowHeight(1)`)
        const wrap = await onSheet(k, `return sheet.getRange('J2').getWrap()`)
        const ds = await onSheet(k, `const d = sheet.getRange('J2').getCellData(); return JSON.stringify(d?.p?.body?.dataStream ?? d?.v)`)
        return { excel: 'a\\nb\\nc, WrapText auto on, row height 14 -> 42pt (3 lines)', rowHeightBefore: h0, rowHeightAfter: h1, wrap, ds }
      })
      await snap(k, 'edit-modes')
    } finally {
      await rec.flush()
      await closeSession(s, 'edit-modes')
    }
  })

  test('fill keys, date/time keys, ctrl+quote, undo granularity, autocomplete, pick list, repeat', async () => {
    const rec = new Recorder('edit-fill.json')
    let s: Session | undefined
    try {
      s = await openBlankWorkbook('edit-fill')
      const k = s
      await attempt(rec, 'Ctrl+Enter fills selection', async () => {
        await clickSelect(k, 'B2:C3')
        await typeText(k, '7')
        await press(k, 'Control+Enter')
        const st = await state(k)
        return { excel: 'B2:C3 all 7, selection stays B2:C3, active B2', active: st.active, ranges: st.ranges, ...(await brief(k, ['B2', 'C3'])) }
      })
      await attempt(rec, 'Ctrl+Enter relative formula', async () => {
        await clickSelect(k, 'E2:E4')
        await typeText(k, '=ROW()*10')
        await press(k, 'Control+Enter')
        return { excel: 'E4 =ROW()*10 -> 40', ...(await brief(k, ['E2', 'E4'])) }
      })
      await attempt(rec, 'Ctrl+Z after Ctrl+Enter undoes all cells in one step', async () => {
        await press(k, 'Control+z')
        return { excel: 'E2:E4 all empty after one undo', ...(await brief(k, ['E2', 'E4'])) }
      })
      await attempt(rec, 'Ctrl+Z granularity for three typed cells', async () => {
        for (const [r, v] of [['G2', '1'], ['G3', '2'], ['G4', '3']]) {
          await clickSelect(k, r)
          await typeText(k, v)
          await press(k, 'Enter')
        }
        await press(k, 'Control+z')
        const one = await brief(k, ['G2', 'G3', 'G4'])
        const st = await state(k)
        return { excel: 'only G4 undone; selection returns to G4', afterOneUndo: one, active: st.active }
      })
      await attempt(rec, 'Ctrl+D fills down value, format and formula', async () => {
        await onSheet(k, `const a = sheet.getRange('I2'); await a.setValue(5); a.setFontWeight('bold'); a.setNumberFormat('0.00'); await sheet.getRange('J2').setValue('=I2*2'); return 1`)
        await clickSelect(k, 'I2:J4')
        await press(k, 'Control+d')
        return { excel: 'I4=5 bold 0.00; J4 =I4*2', ...(await brief(k, ['I4', 'J4'])) }
      })
      await attempt(rec, 'Ctrl+D on single cell copies from above', async () => {
        await clickSelect(k, 'I5')
        await press(k, 'Control+d')
        return { excel: 'I5=5 (from I4)', ...(await brief(k, ['I5'])) }
      })
      await attempt(rec, 'Ctrl+R fills right formula', async () => {
        await onSheet(k, `await sheet.getRange('I8').setValue('=I2'); return 1`)
        await clickSelect(k, 'I8:K8')
        await press(k, 'Control+r')
        return { excel: 'K8 =K2', ...(await brief(k, ['K8'])) }
      })
      await attempt(rec, 'Ctrl+; inserts date', async () => {
        await clickSelect(k, 'B10')
        await press(k, 'Control+Semicolon')
        const mid = await state(k)
        if (mid.mode !== '就绪') await press(k, 'Enter')
        return { excel: 'date text put in editor (mode 输入), Enter commits a constant date, format yyyy/m/d', modeAfterKey: mid.mode, editor: mid.editorText, ...(await brief(k, ['B10'])) }
      })
      await attempt(rec, 'Ctrl+Shift+; inserts time', async () => {
        await clickSelect(k, 'B11')
        await press(k, 'Control+Shift+Semicolon')
        const mid = await state(k)
        if (mid.mode !== '就绪') await press(k, 'Enter')
        return { excel: 'time text in editor, constant, format h:mm', modeAfterKey: mid.mode, editor: mid.editorText, ...(await brief(k, ['B11'])) }
      })
      await attempt(rec, 'Ctrl+; then space then Ctrl+Shift+; in one edit', async () => {
        await clickSelect(k, 'B12')
        await press(k, 'Control+Semicolon')
        await typeText(k, ' ')
        await press(k, 'Control+Shift+Semicolon')
        const mid = await state(k)
        await press(k, 'Enter')
        return { excel: 'date and time in one cell (yyyy/m/d h:mm)', editor: mid.editorText, ...(await brief(k, ['B12'])) }
      })
      await attempt(rec, "Ctrl+' copies formula from above unadjusted", async () => {
        await onSheet(k, `await sheet.getRange('D14').setValue('=B14+1'); return 1`)
        await clickSelect(k, 'D15')
        await press(k, 'Control+Quote')
        const mid = await state(k)
        if (mid.mode !== '就绪') await press(k, 'Enter')
        return { excel: 'editor shows =B14+1 (not shifted), Enter -> D15 formula =B14+1', modeAfterKey: mid.mode, editor: mid.editorText, ...(await brief(k, ['D15'])) }
      })
      await attempt(rec, 'AutoComplete from column', async () => {
        await onSheet(k, `await sheet.getRange('L2').setValue('Apple'); await sheet.getRange('L3').setValue('Banana'); return 1`)
        await clickSelect(k, 'L4')
        await typeText(k, 'ap')
        const mid = await state(k)
        await press(k, 'Enter')
        return { excel: 'editor shows "apple" with "ple" selected; Enter -> "Apple"', editor: mid.editorText, ...(await brief(k, ['L4'])) }
      })
      await attempt(rec, 'Alt+Down pick from list', async () => {
        await clickSelect(k, 'L5')
        await press(k, 'Alt+ArrowDown')
        await k.sheets.waitForTimeout(400)
        const ov = await overlays(k)
        await press(k, 'Escape')
        return { excel: 'dropdown listing Apple, Banana (unique values of the column block)', overlays: ov.slice(0, 6) }
      })
      await attempt(rec, 'F4 repeats last action (bold)', async () => {
        await onSheet(k, `await sheet.getRange('N2').setValue(1); await sheet.getRange('N4').setValue(2); return 1`)
        await clickSelect(k, 'N2')
        await press(k, 'Control+b')
        await clickSelect(k, 'N4')
        await press(k, 'F4')
        return { excel: 'N4 becomes bold', ...(await brief(k, ['N2', 'N4'])) }
      })
      await attempt(rec, 'Ctrl+Y repeats last action when redo empty', async () => {
        await onSheet(k, `await sheet.getRange('N6').setValue(3); return 1`)
        await clickSelect(k, 'N6')
        await press(k, 'Control+y')
        return { excel: 'N6 becomes bold (repeat)', ...(await brief(k, ['N6'])) }
      })
      await attempt(rec, 'Undo then Ctrl+Y redoes', async () => {
        await clickSelect(k, 'P2')
        await typeText(k, 'u')
        await press(k, 'Enter', 'Control+z')
        const a = await brief(k, ['P2'])
        await press(k, 'Control+y')
        return { excel: 'empty then u', afterUndo: a, afterRedo: await brief(k, ['P2']) }
      })
      await snap(k, 'edit-fill')
    } finally {
      await rec.flush()
      await closeSession(s, 'edit-fill')
    }
  })
})
