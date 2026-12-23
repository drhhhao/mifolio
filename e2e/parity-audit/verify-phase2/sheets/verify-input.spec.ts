import { test } from '@playwright/test'
import {
  closeSession,
  focusGrid,
  getCellScreenRect,
  getFormulaBarText,
  getSelectionInfo,
  getStatusBarInfo,
  inspectCell,
  openNewBlankSheets,
  saveResult,
  selectRange,
  settle,
  typeIntoCell,
  uv,
} from './helpers'

test.describe('Phase 2A Sheets Verify: Input & Navigation (Items 1, 5-12)', () => {
  test('Item 1 (I-H4): Single-cell Backspace enters empty edit + Esc restores; multi-cell Backspace clears', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item1-ih4', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await uv(
        s.sheets,
        `
        await ws.getRange('A1').setValue('Hello')
        await ws.getRange('B1').setValue('B1v')
        await ws.getRange('A2').setValue('A2v')
        await ws.getRange('B2').setValue('B2v')
        `,
      )
      await settle(s.sheets, 300)

      // Single cell A1 + Backspace -> edit mode
      await selectRange(s.sheets, 'A1')
      await s.sheets.keyboard.press('Backspace')
      await s.sheets.waitForTimeout(300)
      out.afterSingleBackspaceStatus = await getStatusBarInfo(s.sheets)

      // Type xyz + Esc -> restores "Hello"
      await s.sheets.keyboard.type('xyz', { delay: 30 })
      await s.sheets.waitForTimeout(200)
      await s.sheets.keyboard.press('Escape')
      await settle(s.sheets, 400)
      out.afterEscStatus = await getStatusBarInfo(s.sheets)
      out.A1AfterEsc = await inspectCell(s.sheets, 'A1')

      // Multi-cell A1:B2 + Backspace -> clears all 4 cells immediately, stays Ready
      await selectRange(s.sheets, 'A1:B2')
      await s.sheets.keyboard.press('Backspace')
      await settle(s.sheets, 400)
      out.afterMultiBackspaceStatus = await getStatusBarInfo(s.sheets)
      out.multiCellsAfterBackspace = await uv(
        s.sheets,
        `return ws.getRange('A1:B2').getValues()`,
      )
      await saveResult('item1-ih4.json', out)
    } finally {
      await saveResult('item1-ih4.json', out)
      await closeSession(s, 'item1-ih4')
    }
  })

  test('Item 5 (I-M1): AutoComplete unique match, ambiguity suppression, and Backspace cancel', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item5-im1', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await uv(
        s.sheets,
        `
        await ws.getRange('L2').setValue('Apple')
        await ws.getRange('L3').setValue('Banana')
        `,
      )
      await settle(s.sheets, 300)

      // Unique match: type "ap" in L4 -> Enter -> "Apple"
      await selectRange(s.sheets, 'L4')
      await s.sheets.keyboard.type('ap', { delay: 60 })
      await s.sheets.waitForTimeout(300)
      await s.sheets.keyboard.press('Enter')
      await settle(s.sheets, 400)
      out.L4_uniqueMatch = await inspectCell(s.sheets, 'L4')

      // Backspace cancels completion: in L5 type "ba" -> Backspace -> Enter -> "ba"
      await selectRange(s.sheets, 'L5')
      await s.sheets.keyboard.type('ba', { delay: 60 })
      await s.sheets.waitForTimeout(300)
      await s.sheets.keyboard.press('Backspace')
      await s.sheets.waitForTimeout(200)
      await s.sheets.keyboard.press('Enter')
      await settle(s.sheets, 400)
      out.L5_backspaceCancel = await inspectCell(s.sheets, 'L5')

      // Ambiguity: M2="Apple", M3="Apricot", type "ap" in M4 -> Enter -> "ap" (NOT Apple or Apricot)
      await uv(
        s.sheets,
        `
        await ws.getRange('M2').setValue('Apple')
        await ws.getRange('M3').setValue('Apricot')
        `,
      )
      await settle(s.sheets, 300)
      await selectRange(s.sheets, 'M4')
      await s.sheets.keyboard.type('ap', { delay: 60 })
      await s.sheets.waitForTimeout(300)
      await s.sheets.keyboard.press('Enter')
      await settle(s.sheets, 400)
      out.M4_ambiguous = await inspectCell(s.sheets, 'M4')

      await saveResult('item5-im1.json', out)
    } finally {
      await saveResult('item5-im1.json', out)
      await closeSession(s, 'item5-im1')
    }
  })

  test('Item 6 (I-M2 & I-M3): Ready-state Shift+Enter & multi-cell reverse cycling', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item6-im2-im3', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)

      // Ready-state B2 + Shift+Enter -> B1
      await selectRange(s.sheets, 'B2')
      out.beforeSingleShiftEnter = await getSelectionInfo(s.sheets)
      await s.sheets.keyboard.press('Shift+Enter')
      await s.sheets.waitForTimeout(250)
      out.afterSingleShiftEnter = await getSelectionInfo(s.sheets)

      // Selection B4:C5 repeated Shift+Enter -> B4 -> C5 -> C4 -> B5 -> B4
      await selectRange(s.sheets, 'B4:C5')
      const enterSteps: string[] = [(await getSelectionInfo(s.sheets)).activeA1]
      for (let i = 0; i < 4; i++) {
        await s.sheets.keyboard.press('Shift+Enter')
        await s.sheets.waitForTimeout(200)
        enterSteps.push((await getSelectionInfo(s.sheets)).activeA1)
      }
      out.shiftEnterCycle = enterSteps

      // Selection B4:C5 repeated Shift+Tab -> B4 -> C5 -> B5 -> C4 -> B4
      await selectRange(s.sheets, 'B4:C5')
      const tabSteps: string[] = [(await getSelectionInfo(s.sheets)).activeA1]
      for (let i = 0; i < 4; i++) {
        await s.sheets.keyboard.press('Shift+Tab')
        await s.sheets.waitForTimeout(200)
        tabSteps.push((await getSelectionInfo(s.sheets)).activeA1)
      }
      out.shiftTabCycle = tabSteps

      await saveResult('item6-im2-im3.json', out)
    } finally {
      await saveResult('item6-im2-im3.json', out)
      await closeSession(s, 'item6-im2-im3')
    }
  })

  test('Item 7 (I-M4 & I-M5): 1048576x16384 Ctrl+Arrow jump & Shift+Space / Ctrl+Space / Ctrl+A bounds', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item7-im4-im5', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await selectRange(s.sheets, 'C2')

      const t0 = Date.now()
      await s.sheets.keyboard.press('Control+ArrowDown')
      await s.sheets.waitForTimeout(300)
      out.ctrlDownMs = Date.now() - t0
      out.afterCtrlDown = await getSelectionInfo(s.sheets)

      const t1 = Date.now()
      await s.sheets.keyboard.press('Control+ArrowUp')
      await s.sheets.waitForTimeout(300)
      out.ctrlUpMs = Date.now() - t1
      out.afterCtrlUp = await getSelectionInfo(s.sheets)

      const t2 = Date.now()
      await s.sheets.keyboard.press('Control+ArrowRight')
      await s.sheets.waitForTimeout(300)
      out.ctrlRightMs = Date.now() - t2
      out.afterCtrlRight = await getSelectionInfo(s.sheets)

      // Shift+Space on B2 -> A2:XFD2
      await selectRange(s.sheets, 'B2')
      await s.sheets.keyboard.press('Shift+Space')
      await s.sheets.waitForTimeout(250)
      out.afterShiftSpace = await getSelectionInfo(s.sheets)

      // Ctrl+Space on B2 -> B1:B1048576
      await selectRange(s.sheets, 'B2')
      await s.sheets.keyboard.press('Control+Space')
      await s.sheets.waitForTimeout(250)
      out.afterCtrlSpace = await getSelectionInfo(s.sheets)

      // Two-stage Ctrl+A (with small data block at A1:B2)
      await uv(
        s.sheets,
        `
        await ws.getRange('A1').setValue(1)
        await ws.getRange('B2').setValue(2)
        `,
      )
      await settle(s.sheets, 250)
      await selectRange(s.sheets, 'A1')
      await s.sheets.keyboard.press('Control+a')
      await s.sheets.waitForTimeout(250)
      out.afterFirstCtrlA = await getSelectionInfo(s.sheets)
      await s.sheets.keyboard.press('Control+a')
      await s.sheets.waitForTimeout(250)
      out.afterSecondCtrlA = await getSelectionInfo(s.sheets)

      await saveResult('item7-im4-im5.json', out)
    } finally {
      await saveResult('item7-im4-im5.json', out)
      await closeSession(s, 'item7-im4-im5')
    }
  })

  test('Item 8 (I-M7): Formula bar displays dates/times in locale short date / long time', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item8-im7', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'A1', '1/2')
      await typeIntoCell(s.sheets, 'A2', '12:30')
      await typeIntoCell(s.sheets, 'A3', '1:2:3 PM')
      await typeIntoCell(s.sheets, 'A4', '2024/3/5 14:30')

      const readFormulaBarForCell = async (a1: string) => {
        await selectRange(s.sheets, a1)
        await s.sheets.waitForTimeout(300)
        // Inspect both DOM formula bar and F2 edit state / cell snapshot
        const snap = await inspectCell(s.sheets, a1)
        const domText = await getFormulaBarText(s.sheets)
        // Also check Univer's formula bar editor service document stream directly if available
        const fbStream = await s.sheets.evaluate(() => {
          const el = document.querySelector('[data-u-comp="formula-bar"]')
          // Check any canvas or text or active editor value
          return {
            innerText: (el as HTMLElement | null)?.innerText ?? '',
            textContent: el?.textContent ?? '',
          }
        })
        // Enter edit mode (F2) to inspect the exact BEFORE_CELL_EDIT string loaded into the editor!
        await s.sheets.keyboard.press('F2')
        await s.sheets.waitForTimeout(250)
        const editText = await s.sheets.evaluate(() => {
          // Select all in active editor and check window selection or editor DOM
          const sel = window.getSelection()?.toString() ?? ''
          return sel
        })
        // Better: read via Ctrl+A + Ctrl+C or Univer editor
        await s.sheets.keyboard.press('Control+a')
        await s.sheets.waitForTimeout(100)
        await s.sheets.keyboard.press('Control+c')
        await s.sheets.waitForTimeout(150)
        const copiedEditText = await s.sheets.evaluate(() => navigator.clipboard.readText().catch(() => ''))
        await s.sheets.keyboard.press('Escape')
        await s.sheets.waitForTimeout(200)
        return { snap, domText, fbStream, editText, copiedEditText }
      }

      out.A1_1_2 = await readFormulaBarForCell('A1')
      out.A2_12_30 = await readFormulaBarForCell('A2')
      out.A3_1_2_3_PM = await readFormulaBarForCell('A3')
      out.A4_2024_3_5_14_30 = await readFormulaBarForCell('A4')

      await saveResult('item8-im7.json', out)
    } finally {
      await saveResult('item8-im7.json', out)
      await closeSession(s, 'item8-im7')
    }
  })

  test('Item 9 (I-M10): Ctrl+; enters edit mode with date; space + Ctrl+Shift+; + Enter produces date time', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item9-im10', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await selectRange(s.sheets, 'A1')

      await s.sheets.keyboard.press('Control+Semicolon')
      await s.sheets.waitForTimeout(350)
      out.statusAfterCtrlSemi = await getStatusBarInfo(s.sheets)

      await s.sheets.keyboard.type(' ', { delay: 30 })
      await s.sheets.waitForTimeout(150)
      await s.sheets.keyboard.press('Control+Shift+Semicolon')
      await s.sheets.waitForTimeout(300)
      out.statusAfterCtrlShiftSemi = await getStatusBarInfo(s.sheets)

      await s.sheets.keyboard.press('Enter')
      await settle(s.sheets, 450)
      out.A1 = await inspectCell(s.sheets, 'A1')

      // Also test standalone Ctrl+Shift+; in B1
      await selectRange(s.sheets, 'B1')
      await s.sheets.keyboard.press('Control+Shift+Semicolon')
      await s.sheets.waitForTimeout(300)
      out.B1_statusAfterCtrlShiftSemi = await getStatusBarInfo(s.sheets)
      await s.sheets.keyboard.press('Enter')
      await settle(s.sheets, 400)
      out.B1 = await inspectCell(s.sheets, 'B1')

      await saveResult('item9-im10.json', out)
    } finally {
      await saveResult('item9-im10.json', out)
      await closeSession(s, 'item9-im10')
    }
  })

  test('Item 10 (I-M11): Alt+ArrowDown pick list on cell without data validation', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item10-im11', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await uv(
        s.sheets,
        `
        await ws.getRange('J2').setValue('Pear')
        await ws.getRange('J3').setValue('Apple')
        await ws.getRange('J4').setValue('Pear')
        `,
      )
      await settle(s.sheets, 300)

      await selectRange(s.sheets, 'J5')
      await s.sheets.keyboard.press('Alt+ArrowDown')
      await s.sheets.waitForTimeout(500)

      const dropdownInfo = await s.sheets.evaluate(() => {
        const candidates = [
          ...document.querySelectorAll(
            '[data-u-comp*="dropdown"], [class*="pick-list"], [role="listbox"], [role="menu"], .univer-popup, [class*="dropdown"]',
          ),
        ]
          .filter((el) => {
            const r = el.getBoundingClientRect()
            return r.width > 20 && r.height > 20
          })
          .map((el) => ({
            tag: el.tagName,
            cls: el.className,
            role: el.getAttribute('role'),
            text: (el as HTMLElement).innerText?.trim(),
          }))
        // Specifically look for items matching Apple / Pear
        const items = [...document.querySelectorAll('button, li, [role="option"], [role="menuitem"], div')]
          .filter((el) => {
            const t = (el as HTMLElement).innerText?.trim()
            if (t !== 'Apple' && t !== 'Pear') return false
            const r = el.getBoundingClientRect()
            return r.width > 10 && r.height > 10 && el.children.length === 0
          })
          .map((el) => ({
            text: (el as HTMLElement).innerText.trim(),
            tag: el.tagName,
            cls: el.className,
          }))
        return { candidates, items }
      })
      out.dropdownInfo = dropdownInfo

      // Click 'Apple' item in the pick list
      const clicked = await s.sheets.evaluate(() => {
        const el = [...document.querySelectorAll('button, li, [role="option"], [role="menuitem"], div')]
          .find((n) => {
            const t = (n as HTMLElement).innerText?.trim()
            const r = n.getBoundingClientRect()
            return t === 'Apple' && r.width > 10 && r.height > 10 && n.children.length === 0
          }) as HTMLElement | undefined
        if (!el) return false
        el.click()
        return true
      })
      out.clickedApple = clicked
      await settle(s.sheets, 400)
      out.J5 = await inspectCell(s.sheets, 'J5')

      await saveResult('item10-im11.json', out)
    } finally {
      await saveResult('item10-im11.json', out)
      await closeSession(s, 'item10-im11')
    }
  })

  test('Item 11 (I-M12 & I-M13): F8 Extend Selection & Shift+F8 Add to Selection', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item11-im12-im13', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await selectRange(s.sheets, 'B2')

      // F8 Extend Selection
      await s.sheets.keyboard.press('F8')
      await s.sheets.waitForTimeout(250)
      out.afterF8Status = await getStatusBarInfo(s.sheets)

      await s.sheets.keyboard.press('ArrowRight')
      await s.sheets.waitForTimeout(200)
      await s.sheets.keyboard.press('ArrowDown')
      await s.sheets.waitForTimeout(250)
      out.afterF8ArrowsSel = await getSelectionInfo(s.sheets)

      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(250)
      out.afterF8EscStatus = await getStatusBarInfo(s.sheets)

      // Shift+F8 Add to Selection
      await selectRange(s.sheets, 'B2')
      await s.sheets.keyboard.press('Shift+F8')
      await s.sheets.waitForTimeout(250)
      out.afterShiftF8Status = await getStatusBarInfo(s.sheets)

      // Click D4 (row=3, col=3)
      const d4 = await getCellScreenRect(s.sheets, 3, 3)
      out.d4Rect = d4
      await s.sheets.mouse.click(d4.x + d4.width / 2, d4.y + d4.height / 2)
      await s.sheets.waitForTimeout(350)
      out.afterShiftF8ClickD4Sel = await getSelectionInfo(s.sheets)

      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(250)
      out.afterShiftF8EscStatus = await getStatusBarInfo(s.sheets)

      await saveResult('item11-im12-im13.json', out)
    } finally {
      await saveResult('item11-im12-im13.json', out)
      await closeSession(s, 'item11-im12-im13')
    }
  })

  test('Item 12 (I-M14): Shift+F2 opens note and focuses textarea immediately', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item12-im14', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await selectRange(s.sheets, 'A2')

      await s.sheets.keyboard.press('Shift+F2')
      await s.sheets.waitForTimeout(500)

      out.afterShiftF2Focus = await s.sheets.evaluate(() => {
        const ta = document.querySelector('[data-u-comp="note-textarea"]') as HTMLTextAreaElement | null
        const active = document.activeElement as HTMLElement | null
        return {
          hasTextarea: Boolean(ta),
          isFocused: Boolean(ta && document.activeElement === ta),
          activeTag: active?.tagName ?? null,
          activeUComp: active?.dataset?.uComp ?? null,
        }
      })

      await s.sheets.keyboard.type('hello note', { delay: 30 })
      await s.sheets.waitForTimeout(300)

      out.textareaValueAfterType = await s.sheets.evaluate(() => {
        const ta = document.querySelector('[data-u-comp="note-textarea"]') as HTMLTextAreaElement | null
        return ta?.value ?? null
      })

      // Click outside (e.g. C5) to commit/close note and verify note persisted on A2
      const c5 = await getCellScreenRect(s.sheets, 4, 2)
      await s.sheets.mouse.click(c5.x + c5.width / 2, c5.y + c5.height / 2)
      await settle(s.sheets, 400)

      out.persistedNote = await uv(
        s.sheets,
        `
        try {
          return ws.getRange('A2').getNote?.() ?? null
        } catch (e) {
          return 'ERR:' + String(e)
        }
        `,
      )

      await saveResult('item12-im14.json', out)
    } finally {
      await saveResult('item12-im14.json', out)
      await closeSession(s, 'item12-im14')
    }
  })
})
