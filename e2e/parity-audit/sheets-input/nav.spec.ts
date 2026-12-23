import { test } from '@playwright/test'
import {
  Recorder,
  attempt,
  cell,
  cellPoint,
  closeSession,
  onSheet,
  openBlankWorkbook,
  overlays,
  press,
  select,
  snap,
  state,
  typeText,
} from './harness'
import type { Session } from './harness'

/** Excel truth for the same data comes from excel-probe.ps1 (Range.End / SpecialCells / CurrentRegion). */
async function seedNavData(s: Session): Promise<void> {
  await onSheet(s, `
    for (const ref of ['A1','B1','C1','A2','B2','C2','A3','C3','E1','A6','A7','A10']) await sheet.getRange(ref).setValue(1)
    await sheet.getRange('B3').setValue('=""')
    sheet.getRange('H20').setBackground('#ff0000')
    return true
  `)
  await s.sheets.waitForTimeout(400)
}

test.describe('sheets-input: navigation & selection', () => {
  test('enter/tab movement and in-selection cycling', async () => {
    const rec = new Recorder('nav-move.json')
    let s: Session | undefined
    try {
      s = await openBlankWorkbook('nav-move')
      const k = s
      const after = async (start: string, ...keys: string[]) => {
        await select(k, start)
        await press(k, ...keys)
        return state(k)
      }
      await attempt(rec, 'Enter from B2', async () => ({ ...(await after('B2', 'Enter')) }))
      await attempt(rec, 'Shift+Enter from B2', async () => ({ ...(await after('B2', 'Shift+Enter')) }))
      await attempt(rec, 'Tab from B2', async () => ({ ...(await after('B2', 'Tab')) }))
      await attempt(rec, 'Shift+Tab from B2', async () => ({ ...(await after('B2', 'Shift+Tab')) }))
      await attempt(rec, 'Shift+Tab from A2 (left edge)', async () => ({ ...(await after('A2', 'Shift+Tab')) }))
      await attempt(rec, 'Shift+Enter from B1 (top edge)', async () => ({ ...(await after('B1', 'Shift+Enter')) }))
      // Excel: Tab, Tab, Enter returns to the column where tabbing began (B) on the next row
      await attempt(rec, 'type a Tab b Tab c Enter from B5 (Excel -> B6)', async () => {
        await select(k, 'B5')
        await typeText(k, 'a')
        await press(k, 'Tab')
        await typeText(k, 'b')
        await press(k, 'Tab')
        await typeText(k, 'c')
        await press(k, 'Enter')
        return { ...(await state(k)), C5: (await cell(k, 'C5')).raw, D5: (await cell(k, 'D5')).raw }
      })
      await attempt(rec, 'Tab Tab Enter without typing from B8 (Excel -> B9)', async () => ({
        ...(await after('B8', 'Tab', 'Tab', 'Enter')),
      }))
      await attempt(rec, 'Enter cycles inside B12:C13 (Excel: B13,C12,C13,B12)', async () => {
        await select(k, 'B12:C13')
        const seq: unknown[] = []
        for (let i = 0; i < 4; i++) {
          await press(k, 'Enter')
          const st = await state(k)
          seq.push(`${st.active}|${st.ranges.join(',')}`)
        }
        return { seq }
      })
      await attempt(rec, 'Tab cycles inside B12:C13 (Excel: C12,B13,C13,B12)', async () => {
        await select(k, 'B12:C13')
        const seq: unknown[] = []
        for (let i = 0; i < 4; i++) {
          await press(k, 'Tab')
          const st = await state(k)
          seq.push(`${st.active}|${st.ranges.join(',')}`)
        }
        return { seq }
      })
      await attempt(rec, 'Shift+Enter cycles inside B12:C13 backwards (Excel: C13,C12,B13,B12)', async () => {
        await select(k, 'B12:C13')
        const seq: unknown[] = []
        for (let i = 0; i < 4; i++) {
          await press(k, 'Shift+Enter')
          const st = await state(k)
          seq.push(`${st.active}|${st.ranges.join(',')}`)
        }
        return { seq }
      })
      await attempt(rec, 'Arrow inside selection collapses (Excel: ArrowDown -> B13 single)', async () => ({
        ...(await after('B12:C13', 'ArrowDown')),
      }))
      await attempt(rec, 'Typing inside multi-cell selection then Enter stays in selection', async () => {
        await select(k, 'E12:F13')
        await typeText(k, 'x')
        await press(k, 'Enter')
        return { ...(await state(k)) }
      })
    } finally {
      await rec.flush()
      await closeSession(s, 'nav-move')
    }
  })

  test('ctrl+arrow data edges, ctrl+home/end, home, pages, sheets', async () => {
    const rec = new Recorder('nav-jump.json')
    let s: Session | undefined
    try {
      s = await openBlankWorkbook('nav-jump')
      const k = s
      await seedNavData(k)
      const jump = async (start: string, ...keys: string[]) => {
        await select(k, start)
        await press(k, ...keys)
        const st = await state(k)
        return { active: st.active, ranges: st.ranges }
      }
      const cases: [string, string, string][] = [
        ['A1', 'Control+ArrowDown', 'A3'],
        ['A3', 'Control+ArrowDown', 'A6'],
        ['A4', 'Control+ArrowDown', 'A6'],
        ['A7', 'Control+ArrowDown', 'A10'],
        ['A10', 'Control+ArrowDown', 'A1048576'],
        ['A1', 'Control+ArrowRight', 'C1'],
        ['C1', 'Control+ArrowRight', 'E1'],
        ['E1', 'Control+ArrowRight', 'XFD1'],
        ['B5', 'Control+ArrowUp', 'B3'],
        ['D1', 'Control+ArrowLeft', 'C1'],
        ['B1', 'Control+ArrowDown', 'B3'],
      ]
      for (const [start, key, excel] of cases) {
        await attempt(rec, `${key} from ${start}`, async () => ({ excel, ...(await jump(start, key)) }))
      }
      await attempt(rec, 'Ctrl+Shift+Down from A1', async () => ({ excel: 'A1:A3', ...(await jump('A1', 'Control+Shift+ArrowDown')) }))
      await attempt(rec, 'Ctrl+Shift+Right from A1', async () => ({ excel: 'A1:C1', ...(await jump('A1', 'Control+Shift+ArrowRight')) }))
      await attempt(rec, 'Ctrl+Shift+Down twice from A1', async () => ({ excel: 'A1:A6', ...(await jump('A1', 'Control+Shift+ArrowDown', 'Control+Shift+ArrowDown')) }))
      await attempt(rec, 'Ctrl+End', async () => ({ excel: 'H20 (formatting counts)', ...(await jump('B2', 'Control+End')) }))
      await attempt(rec, 'Ctrl+Home', async () => ({ excel: 'A1', ...(await jump('D9', 'Control+Home')) }))
      await attempt(rec, 'Ctrl+Shift+End from B2', async () => ({ excel: 'B2:H20', ...(await jump('B2', 'Control+Shift+End')) }))
      await attempt(rec, 'Ctrl+Shift+Home from C5', async () => ({ excel: 'A1:C5', ...(await jump('C5', 'Control+Shift+Home')) }))
      await attempt(rec, 'Home from D5', async () => ({ excel: 'A5', ...(await jump('D5', 'Home')) }))
      await attempt(rec, 'End then ArrowDown (End mode) from A1', async () => ({ excel: 'A3 (End mode = Ctrl+Down)', ...(await jump('A1', 'End', 'ArrowDown')) }))
      await attempt(rec, 'Shift+Home from D5', async () => ({ excel: 'A5:D5', ...(await jump('D5', 'Shift+Home')) }))
      await attempt(rec, 'PageDown from A1', async () => ({ excel: 'one screen down, same column', ...(await jump('A1', 'PageDown')) }))
      await attempt(rec, 'PageUp after PageDown', async () => ({ excel: 'back to A1', ...(await jump('A1', 'PageDown', 'PageUp')) }))
      await attempt(rec, 'Alt+PageDown from A1', async () => ({ excel: 'one screen right, same row', ...(await jump('A1', 'Alt+PageDown')) }))
      await attempt(rec, 'Shift+PageDown from A1', async () => ({ excel: 'extend one screen down', ...(await jump('A1', 'Shift+PageDown')) }))
      await attempt(rec, 'Ctrl+Backspace keeps selection', async () => {
        await select(k, 'Z200')
        await press(k, 'Control+Backspace')
        const st = await state(k)
        const scroll = await onSheet<unknown>(k, `return sheet.getScrollState ? sheet.getScrollState() : null`)
        return { excel: 'selection unchanged, scrolls to active cell', active: st.active, scroll }
      })
      await select(k, 'A1')
      // sheets: Shift+F11 then Ctrl+PgUp/PgDn
      await attempt(rec, 'Shift+F11 new sheet', async () => {
        await press(k, 'Shift+F11')
        await k.sheets.waitForTimeout(600)
        const names = await onSheet<string[]>(k, `return wb.getSheets().map((x) => x.getSheetName())`)
        return { excel: 'inserts Sheet2 BEFORE active sheet and activates it', names, active: (await state(k)).sheet }
      })
      await attempt(rec, 'Ctrl+PageDown / Ctrl+PageUp', async () => {
        const seq: string[] = []
        await press(k, 'Control+PageDown')
        await k.sheets.waitForTimeout(400)
        seq.push((await state(k)).sheet)
        await press(k, 'Control+PageDown')
        await k.sheets.waitForTimeout(400)
        seq.push((await state(k)).sheet)
        await press(k, 'Control+PageUp')
        await k.sheets.waitForTimeout(400)
        seq.push((await state(k)).sheet)
        await press(k, 'Control+PageUp')
        await k.sheets.waitForTimeout(400)
        seq.push((await state(k)).sheet)
        return { excel: 'no wrap at either end', seq }
      })
      await snap(k, 'nav-jump')
    } finally {
      await rec.flush()
      await closeSession(s, 'nav-jump')
    }
  })

  test('selection keys: rows, columns, ctrl+A, F8, shift+F8, ctrl+click, current region, goto, name box', async () => {
    const rec = new Recorder('nav-select.json')
    let s: Session | undefined
    try {
      s = await openBlankWorkbook('nav-select')
      const k = s
      await seedNavData(k)
      const sel = async (start: string, ...keys: string[]) => {
        await select(k, start)
        await press(k, ...keys)
        const st = await state(k)
        return { active: st.active, ranges: st.ranges, nameBox: st.nameBox }
      }
      await attempt(rec, 'Shift+Space', async () => ({ excel: 'A2:XFD2 (row 2)', ...(await sel('B2', 'Shift+Space')) }))
      await attempt(rec, 'Ctrl+Space', async () => ({ excel: 'B1:B1048576 (column B)', ...(await sel('B2', 'Control+Space')) }))
      await attempt(rec, 'Shift+Space on B2:C3', async () => ({ excel: 'rows 2:3', ...(await sel('B2:C3', 'Shift+Space')) }))
      await attempt(rec, 'Ctrl+A in data', async () => ({ excel: 'A1:C3 (current region)', ...(await sel('B2', 'Control+a')) }))
      await attempt(rec, 'Ctrl+A twice in data', async () => ({ excel: 'whole sheet', ...(await sel('B2', 'Control+a', 'Control+a')) }))
      await attempt(rec, 'Ctrl+A in empty cell', async () => ({ excel: 'whole sheet', ...(await sel('M30', 'Control+a')) }))
      await attempt(rec, 'Ctrl+Shift+* (Digit8)', async () => ({ excel: 'A1:C3', ...(await sel('B2', 'Control+Shift+Digit8')) }))
      await attempt(rec, 'Shift+Arrow x2', async () => ({ excel: 'B2:D2', ...(await sel('B2', 'Shift+ArrowRight', 'Shift+ArrowRight')) }))
      await attempt(rec, 'Shift+Arrow then back', async () => ({ excel: 'B2:C2', ...(await sel('B2', 'Shift+ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowLeft')) }))
      await attempt(rec, 'F8 extend then arrows', async () => {
        const r = await sel('B2', 'F8', 'ArrowRight', 'ArrowDown')
        const status = (await state(k)).stats
        const statusLeft = await k.sheets.evaluate(() => (document.querySelector('.status-left') as HTMLElement | null)?.innerText ?? null)
        await press(k, 'F8')
        const r2 = await sel('E5', 'ArrowRight')
        return { excel: 'B2:C3 and status bar shows "扩展式选定"; after F8 off arrows move', ...r, status, statusLeft, afterOff: r2 }
      })
      await attempt(rec, 'Shift+F8 add mode', async () => {
        await select(k, 'B2')
        await press(k, 'Shift+F8', 'ArrowRight', 'ArrowRight')
        const statusLeft = await k.sheets.evaluate(() => (document.querySelector('.status-left') as HTMLElement | null)?.innerText ?? null)
        const st = await state(k)
        await press(k, 'Escape')
        return { excel: 'B2 kept + D2 active as new range (status "添加到所选内容")', active: st.active, ranges: st.ranges, statusLeft }
      })
      await attempt(rec, 'Ctrl+click multi-select', async () => {
        await select(k, 'B2')
        const p = await cellPoint(k, 'D4')
        await k.sheets.keyboard.down('Control')
        await k.sheets.mouse.click(p.x, p.y)
        await k.sheets.keyboard.up('Control')
        await k.sheets.waitForTimeout(200)
        const st = await state(k)
        return { excel: 'B2,D4 (two ranges, D4 active)', active: st.active, ranges: st.ranges }
      })
      await attempt(rec, 'Shift+click extend', async () => {
        await select(k, 'B2')
        const p = await cellPoint(k, 'D4')
        await k.sheets.keyboard.down('Shift')
        await k.sheets.mouse.click(p.x, p.y)
        await k.sheets.keyboard.up('Shift')
        await k.sheets.waitForTimeout(200)
        const st = await state(k)
        return { excel: 'B2:D4 active B2', active: st.active, ranges: st.ranges }
      })
      await attempt(rec, 'F5 opens Go To', async () => {
        await select(k, 'A1')
        await press(k, 'F5')
        await k.sheets.waitForTimeout(400)
        const ov = await overlays(k)
        const input = k.sheets.locator('.dialog-backdrop input').first()
        let after: unknown = null
        if ((await input.count()) > 0) {
          await input.fill('D10')
          await press(k, 'Enter')
          await k.sheets.waitForTimeout(400)
          after = await state(k)
        } else {
          await press(k, 'Escape')
        }
        return { excel: 'Go To dialog; reference D10 + Enter selects D10', overlays: ov.slice(0, 5), after }
      })
      await attempt(rec, 'Ctrl+G opens Go To', async () => {
        await select(k, 'A1')
        await press(k, 'Control+g')
        await k.sheets.waitForTimeout(400)
        const ov = await overlays(k)
        await press(k, 'Escape')
        return { excel: 'Go To dialog', overlays: ov.slice(0, 5) }
      })
      const nameBox = async (text: string) => {
        const box = k.sheets.locator('[data-u-comp="defined-name"] input')
        await box.click()
        await box.fill(text)
        await box.press('Enter')
        await k.sheets.waitForTimeout(400)
        const st = await state(k)
        return { active: st.active, ranges: st.ranges, nameBox: st.nameBox, sheet: st.sheet }
      }
      await attempt(rec, 'Name box C5', async () => ({ excel: 'C5', ...(await nameBox('C5')) }))
      await attempt(rec, 'Name box b2:d4 lowercase', async () => ({ excel: 'B2:D4', ...(await nameBox('b2:d4')) }))
      await attempt(rec, 'Name box Z100', async () => ({ excel: 'Z100', ...(await nameBox('Z100')) }))
      await attempt(rec, 'Name box new name defines name', async () => {
        await select(k, 'A1:C3')
        const r = await nameBox('MyBlock')
        const names = await onSheet<unknown>(k, `return (wb.getDefinedNames?.() ?? []).map((n) => [n.getName(), n.getFormulaOrRefString?.()])`)
        await select(k, 'H8')
        const back = await nameBox('MyBlock')
        return { excel: 'defines MyBlock=Sheet1!$A$1:$C$3; typing it again selects A1:C3', r, names, back }
      })
      await attempt(rec, 'Name box row ref 5:5', async () => ({ excel: 'row 5 selected', ...(await nameBox('5:5')) }))
      await attempt(rec, 'Name box multi B2,D4', async () => ({ excel: 'B2 and D4 (two ranges)', ...(await nameBox('B2,D4')) }))
    } finally {
      await rec.flush()
      await closeSession(s, 'nav-select')
    }
  })
})
