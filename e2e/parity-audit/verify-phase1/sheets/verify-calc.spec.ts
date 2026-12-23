import { test } from '@playwright/test'
import JSZip from 'jszip'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import {
  TEMP_DIR,
  closeSession,
  focusGrid,
  getStatusText,
  inspectCell,
  openSheetsFile,
  saveExistingWorkbook,
  saveResult,
  selectRange,
  sendKeyTips,
  settle,
  typeIntoCell,
  uv,
} from './helpers'

test.describe('Phase 1 Verify: fix-sheets-calc (Items 1-7)', () => {
  test('Item 1: Header-aware sort (A1:C12 with header; single cell B5 auto-expand & sort by col B)', async () => {
    test.setTimeout(180_000)
    const file = join(TEMP_DIR, 'work-item1-sort.xlsx')
    const s = await openSheetsFile('item1', file, 'zh')
    const out: Record<string, unknown> = {}
    const SEED_SORT = `
      await ws.getRange('A1:C15').clear()
      const S = (v) => ({ v, t: 1 }), N = (v) => ({ v, t: 2 })
      const names = ['张三','李四','王五','阿明','apple','Banana','banana',10,9,'10a','Echo']
      const scores = [5,3,8,1,7,2,6,4,9,10,11]
      const grps = ['x','y','x','y','x','y','x','y','x','y','x']
      const rows = [[S('Name'), S('Score'), S('Grp')]]
      for (let i = 0; i < names.length; i++) {
        rows.push([typeof names[i] === 'number' ? N(names[i]) : S(names[i]), N(scores[i]), S(grps[i])])
      }
      await ws.getRange(0, 0, 12, 3).setValues(rows)
    `
    const READ_ROWS = `return ws.getRange('A1:C12').getRawValues().map((r) => r.map((v) => v ?? '').join('|'))`
    try {
      await focusGrid(s.sheets)

      // Part A: Select A1:C12 (with header) -> Sort Ascending
      await uv(s.sheets, SEED_SORT)
      await selectRange(s.sheets, 'A1:C12')
      await sendKeyTips(s.sheets, ['a', 's', 'a'])
      await settle(s.sheets, 700)
      out.partA_A1C12_rows = await uv(s.sheets, READ_ROWS)
      out.partA_status = await getStatusText(s.sheets)

      // Part B: Select single cell B5 -> Sort Ascending (must auto-expand A1:C12 and sort by col B!)
      await uv(s.sheets, SEED_SORT)
      await selectRange(s.sheets, 'B5')
      await sendKeyTips(s.sheets, ['a', 's', 'a'])
      await settle(s.sheets, 700)
      out.partB_singleB5_rows = await uv(s.sheets, READ_ROWS)
      out.partB_status = await getStatusText(s.sheets)

      await saveResult('item1-sort.json', out)
    } finally {
      await saveResult('item1-sort.json', out)
      await closeSession(s, 'item1')
    }
  })

  test('Item 2: Custom sort with =B2*2 formula row translation + Ctrl+Z undo', async () => {
    test.setTimeout(180_000)
    const file = join(TEMP_DIR, 'work-item2-custom-sort.xlsx')
    const s = await openSheetsFile('item2', file, 'zh')
    const out: Record<string, unknown> = {}
    const READ = `
      const r = ws.getRange('A1:C5')
      return {
        values: r.getRawValues(),
        formulas: r.getFormulas(),
        display: r.getDisplayValues ? r.getDisplayValues() : [],
      }
    `
    try {
      await focusGrid(s.sheets)
      await uv(
        s.sheets,
        `
        await ws.getRange('A1:C6').clear()
        await ws.getRange('A1').setValue('Item')
        await ws.getRange('B1').setValue('Val')
        await ws.getRange('C1').setValue('Double')
        await ws.getRange('A2').setValue('Cherry'); await ws.getRange('B2').setValue(30); await ws.getRange('C2').setValue('=B2*2')
        await ws.getRange('A3').setValue('Apple');  await ws.getRange('B3').setValue(10); await ws.getRange('C3').setValue('=B3*2')
        await ws.getRange('A4').setValue('Date');   await ws.getRange('B4').setValue(40); await ws.getRange('C4').setValue('=B4*2')
        await ws.getRange('A5').setValue('Banana'); await ws.getRange('B5').setValue(20); await ws.getRange('C5').setValue('=B5*2')
        `,
      )
      await settle(s.sheets, 700)
      out.before = await uv(s.sheets, READ)

      await selectRange(s.sheets, 'A1:C5')
      await sendKeyTips(s.sheets, ['a', 's', 's'])
      await s.sheets.waitForTimeout(500)

      const dlg = s.sheets.locator('.custom-sort-dialog, [role="dialog"]').filter({ hasText: /排序|Sort/ }).first()
      out.dialogVisible = await dlg.isVisible().catch(() => false)
      if (out.dialogVisible) {
        // Ensure header checkbox is checked
        const headerCb = dlg.locator('input[type="checkbox"]').first()
        out.headerCheckedBefore = await headerCb.isChecked().catch(() => null)
        if (out.headerCheckedBefore === false) await headerCb.check()
        // Default level 1 sorts by column 0 (Item) ascending; click OK
        const okBtn = dlg.locator('button.primary-action, button.primary').last()
        await okBtn.click()
        await settle(s.sheets, 800)
      }
      out.afterSort = await uv(s.sheets, READ)
      out.statusAfterSort = await getStatusText(s.sheets)

      // Focus grid & Ctrl+Z undo
      await focusGrid(s.sheets)
      await s.sheets.keyboard.press('Control+z')
      await settle(s.sheets, 800)
      out.afterUndo = await uv(s.sheets, READ)

      await saveResult('item2-custom-sort.json', out)
    } finally {
      await saveResult('item2-custom-sort.json', out)
      await closeSession(s, 'item2')
    }
  })

  test('Item 3: Circular reference (=B1+1 in B1 -> 0 + notice "循环引用：B1")', async () => {
    test.setTimeout(150_000)
    const file = join(TEMP_DIR, 'work-item3-circular.xlsx')
    const s = await openSheetsFile('item3', file, 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'B1', '=B1+1')
      await settle(s.sheets, 1000)
      out.cellB1 = await inspectCell(s.sheets, 'B1')
      out.status = await getStatusText(s.sheets)
      out.allNotices = await s.sheets.evaluate(() => {
        const els = [...document.querySelectorAll('.workbook-status, .status-msg, [role="status"], [role="alert"], [class*="toast"], [class*="message"]')]
        return els.map((e) => (e as HTMLElement).innerText?.trim()).filter(Boolean)
      })
      await saveResult('item3-circular.json', out)
    } finally {
      await saveResult('item3-circular.json', out)
      await closeSession(s, 'item3')
    }
  })

  test('Item 4: Result format inheritance (=A1+1 inherits date format; Ctrl+Z reverts format)', async () => {
    test.setTimeout(150_000)
    const file = join(TEMP_DIR, 'fixture-item4-date.xlsx')
    const s = await openSheetsFile('item4', file, 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      out.a1Initial = await inspectCell(s.sheets, 'A1')
      out.b1Before = await inspectCell(s.sheets, 'B1')

      await typeIntoCell(s.sheets, 'B1', '=A1+1')
      await settle(s.sheets, 800)
      out.b1AfterFormula = await inspectCell(s.sheets, 'B1')

      await s.sheets.keyboard.press('Control+z')
      await settle(s.sheets, 800)
      out.b1AfterUndo = await inspectCell(s.sheets, 'B1')

      await saveResult('item4-format-inherit.json', out)
    } finally {
      await saveResult('item4-format-inherit.json', out)
      await closeSession(s, 'item4')
    }
  })

  test('Item 5: Remove Duplicates keeps BOTH 1 (number) and TRUE (boolean)', async () => {
    test.setTimeout(150_000)
    const file = join(TEMP_DIR, 'work-item5-dedupe.xlsx')
    const s = await openSheetsFile('item5', file, 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await uv(
        s.sheets,
        `
        await ws.getRange('A1:A10').clear()
        const rows = [
          [{ v: 'Key', t: 1 }],
          [{ v: 1, t: 2 }],
          [{ v: 1, t: 3 }],
          [{ v: 1, t: 2 }],
          [{ v: 1, t: 3 }],
          [{ v: 2, t: 2 }],
        ]
        await ws.getRange(0, 0, 6, 1).setValues(rows)
        `,
      )
      await settle(s.sheets, 500)
      out.before = await uv(
        s.sheets,
        `
        const out = []
        for (let r = 0; r < 6; r++) {
          const c = ws.getSheet().getCellRaw(r, 0)
          out.push({ row: r + 1, v: c?.v ?? null, t: c?.t ?? null, d: ws.getRange(r, 0).getDisplayValue() })
        }
        return out
        `,
      )

      await selectRange(s.sheets, 'A1:A6')
      await sendKeyTips(s.sheets, ['a', 'm'])
      await s.sheets.waitForTimeout(400)
      const dlg = s.sheets.locator('[role="dialog"]').filter({ hasText: /重复|Duplicates/ }).first()
      out.dialogVisible = await dlg.isVisible().catch(() => false)
      if (out.dialogVisible) {
        const cb = dlg.locator('input[type="checkbox"]').first()
        if (!(await cb.isChecked())) await cb.check()
        await dlg.locator('button.primary, button.primary-action').last().click()
        await settle(s.sheets, 800)
      }
      out.status = await getStatusText(s.sheets)
      out.after = await uv(
        s.sheets,
        `
        const out = []
        for (let r = 0; r < 6; r++) {
          const c = ws.getSheet().getCellRaw(r, 0)
          out.push({ row: r + 1, v: c?.v ?? null, t: c?.t ?? null, d: ws.getRange(r, 0).getDisplayValue() })
        }
        return out
        `,
      )
      await saveResult('item5-dedupe.json', out)
    } finally {
      await saveResult('item5-dedupe.json', out)
      await closeSession(s, 'item5')
    }
  })

  test('Item 6: zh-CN display (dddd, h:mm AM/PM in English; blocked spill #溢出!)', async () => {
    test.setTimeout(150_000)
    const file = join(TEMP_DIR, 'work-item6-display.xlsx')
    const s = await openSheetsFile('item6', file, 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await uv(
        s.sheets,
        `
        await ws.getRange('A1:C5').clear()
        // 45356 = 2024-03-05 (Tuesday)
        await ws.getRange('A1').setValue(45356)
        ws.getRange('A1').setNumberFormat('dddd')
        // 0.625 = 15:00 (3:00 PM)
        await ws.getRange('A2').setValue(0.625)
        ws.getRange('A2').setNumberFormat('h:mm AM/PM')
        // Blocked spill
        await ws.getRange('B2').setValue('block')
        await ws.getRange('B1').setValue('=SEQUENCE(3)')
        // Widen columns so no ### hash overflow
        ws.setColumnWidths(0, 2, 120)
        `,
      )
      await settle(s.sheets, 1000)
      out.a1_dddd = await inspectCell(s.sheets, 'A1')
      out.a2_ampm = await inspectCell(s.sheets, 'A2')
      out.b1_spill = await inspectCell(s.sheets, 'B1')
      // Also check worksheet.getCell(r,c) directly (view model)
      out.viewModel = await uv(
        s.sheets,
        `
        const sh = ws.getSheet()
        return {
          A1: sh.getCell(0, 0)?.v ?? null,
          A2: sh.getCell(1, 0)?.v ?? null,
          B1_view: sh.getCell(0, 1)?.v ?? null,
          B1_raw: sh.getCellRaw(0, 1)?.v ?? null,
        }
        `,
      )
      await saveResult('item6-display.json', out)
    } finally {
      await saveResult('item6-display.json', out)
      await closeSession(s, 'item6')
    }
  })

  test('Item 7: Excel-authored =SUM((A1:A2,A4)) cache preserved after unrelated edit & save', async () => {
    test.setTimeout(180_000)
    const file = join(TEMP_DIR, 'fixture-item7-union-sum.xlsx')
    const s = await openSheetsFile('item7', file, 'zh')
    const out: Record<string, unknown> = { file }
    try {
      await focusGrid(s.sheets)
      await settle(s.sheets, 1000)
      out.b1OnOpen = await inspectCell(s.sheets, 'B1')
      out.c1OnOpen = await inspectCell(s.sheets, 'C1')

      // Edit unrelated cell C1
      await typeIntoCell(s.sheets, 'C1', 'edited')
      await settle(s.sheets, 800)
      out.b1AfterEditC1 = await inspectCell(s.sheets, 'B1')
      out.c1AfterEditC1 = await inspectCell(s.sheets, 'C1')

      out.saved = await saveExistingWorkbook(s)

      // Inspect saved sheet1.xml directly before Excel touches it
      const buf = await readFile(file)
      const zip = await JSZip.loadAsync(buf)
      const sheetXml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      const b1Match = sheetXml.match(/<c r="B1"[^>]*>[\s\S]*?<\/c>/)
      const c1Match = sheetXml.match(/<c r="C1"[^>]*>[\s\S]*?<\/c>/)
      out.savedXmlB1 = b1Match ? b1Match[0] : null
      out.savedXmlC1 = c1Match ? c1Match[0] : null

      await saveResult('item7-union-cache.json', out)
    } finally {
      await saveResult('item7-union-cache.json', out)
      await closeSession(s, 'item7')
    }
  })
})
