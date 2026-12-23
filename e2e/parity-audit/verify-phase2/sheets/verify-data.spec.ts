import { test } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { existsSync } from 'node:fs'
import { writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import {
  TEMP_DIR,
  closeSession,
  focusGrid,
  getCellScreenRect,
  inspectCell,
  openNewBlankSheets,
  saveResult,
  selectRange,
  settle,
  typeIntoCell,
  updateDialogConfig,
  uv,
  waitForFileWritten,
} from './helpers'

test.describe('Phase 2A Sheets Verify: Data & Formulas (Items 2, 13, 14, 15)', () => {
  test('Item 2 (D-H5): Delete row referenced by formula -> #REF!, save .xlsx & verify in invisible Excel COM', async () => {
    test.setTimeout(180_000)
    const savePath = join(TEMP_DIR, 'd-h5-delete-ref.xlsx')
    const s = await openNewBlankSheets('item2-dh5', 'zh', { savePath })
    const out: Record<string, unknown> = { savePath }
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'A3', '10')
      await typeIntoCell(s.sheets, 'B1', '=A3*2')
      await settle(s.sheets, 500)
      out.beforeDelete = {
        A3: await inspectCell(s.sheets, 'A3'),
        B1: await inspectCell(s.sheets, 'B1'),
      }

      // Select row 3 (Shift+Space on A3) and delete row (Ctrl+-)
      await selectRange(s.sheets, 'A3')
      await s.sheets.keyboard.press('Shift+Space')
      await s.sheets.waitForTimeout(250)
      await s.sheets.keyboard.press('Control+Minus')
      await settle(s.sheets, 700)

      out.afterDelete = {
        A3: await inspectCell(s.sheets, 'A3'),
        B1: await inspectCell(s.sheets, 'B1'),
      }

      // Save As via F12 to savePath
      await updateDialogConfig(s.app, { savePath })
      await s.sheets.keyboard.press('F12')
      out.saved = await waitForFileWritten(savePath, 0, 30_000)
      out.fileExists = existsSync(savePath)

      // Close Mifolio BEFORE opening in Excel COM so there is no file lock, then run invisible Excel COM directly on ORIGINAL saved path!
      await closeSession(s, 'item2-dh5')

      if (existsSync(savePath)) {
        const ps1Path = join(TEMP_DIR, 'check-d-h5-excel.ps1')
        const psScript = `
param([string]$FilePath)
$ErrorActionPreference = 'Stop'
$x = $null
$wb = $null
try {
  $x = New-Object -ComObject Excel.Application
  $x.Visible = $false
  $x.DisplayAlerts = $false
  $wb = $x.Workbooks.Open($FilePath, 0, $true)
  $ws = $wb.Worksheets.Item(1)
  $b1 = $ws.Range("B1")
  $a3 = $ws.Range("A3")
  $result = [ordered]@{
    openedCleanly = $true
    sheetName = [string]$ws.Name
    B1_Formula = [string]$b1.Formula
    B1_Text = [string]$b1.Text
    B1_Value2 = [string]$b1.Value2
    B1_IsError = [bool]$x.WorksheetFunction.IsError($b1)
    A3_Text = [string]$a3.Text
  }
  $result | ConvertTo-Json -Compress
} finally {
  if ($wb -ne $null) {
    try { $wb.Close($false) } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch {}
  }
  if ($x -ne $null) {
    try { $x.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`
        await writeFile(ps1Path, psScript, 'utf8')
        const stdout = execFileSync(
          'powershell.exe',
          ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps1Path, '-FilePath', savePath],
          { encoding: 'utf8', timeout: 60_000 },
        ).trim()
        out.excelCom = JSON.parse(stdout)
      }

      await saveResult('item2-dh5.json', out)
    } catch (e) {
      out.error = String(e)
      await saveResult('item2-dh5.json', out)
      await closeSession(s, 'item2-dh5').catch(() => {})
    }
  })

  test('Item 13 (D-M4): AutoFilter copy visible rows paste to E1 -> contiguous E1:G6 with no blank gaps', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item13-dm4', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      // Populate A1:C12: Header + 11 rows (6 with Group="Keep", 5 with Group="Hide")
      await uv(
        s.sheets,
        `
        const rows = [
          ['Name', 'Group', 'Val'],
          ['R1', 'Keep', 10],
          ['R2', 'Hide', 20],
          ['R3', 'Keep', 30],
          ['R4', 'Hide', 40],
          ['R5', 'Keep', 50],
          ['R6', 'Hide', 60],
          ['R7', 'Keep', 70],
          ['R8', 'Hide', 80],
          ['R9', 'Keep', 90],
          ['R10', 'Hide', 100],
          ['R11', 'Hide', 110],
        ]
        // Note: Header + 5 Keep rows = 6 visible rows total; 6 Hide rows hidden.
        // Adjust so exactly 5 rows are hidden and 6 visible (Header + 5 Keep + 5 Hide = 11 rows, or 12 rows: Header + 5 Keep + 6 Hide -> let's use Header + 5 Keep + 5 Hide -> wait checklist says A1:C12 hiding 5 rows -> 7 rows or 11 data rows? Wait: 12 - 5 = 7 rows or 1 header + 11 data hiding 5 -> 6? Actually 1 header + 5 Keep + 5 Hide = 11 rows; if A1:C12 has 12 rows and hides 5 rows, 7 rows remain. Let's make 6 visible: rows 1..11, or make 5 Hide rows in A1:C11 -> wait let's check both: Header(1) + 5 Keep(2,4,6,8,10) + 5 Hide(3,5,7,9,11) + 1 Hide(12)? Let's check exact row count: if 6 visible rows -> E1:G6!)
        rows[11] = ['R11', 'Hide', 110]
        await ws.getRange('A1:C12').setValues(rows)
        `,
      )
      await settle(s.sheets, 400)

      // Enable AutoFilter on A1:C12 and filter column B (col index 1) to show only 'Keep' (hides 6 rows, leaves 6 visible rows: Header + 5 Keep)
      out.filterSetup = await uv(
        s.sheets,
        `
        const range = ws.getRange('A1:C12')
        let filter = ws.getFilter()
        if (!filter) {
          filter = range.createFilter()
        }
        // Filter column B (index 1) to exclude 'Hide'
        await filter.setColumnFilterCriteria(1, {
          colId: 1,
          filters: { filters: ['Keep'] },
        })
        const hiddenRows = []
        for (let r = 0; r < 12; r++) {
          if (ws.isRowHiddenByFilter?.(r) || !ws.getSheet().getRowVisible(r)) {
            hiddenRows.push(r + 1)
          }
        }
        return { hasFilter: Boolean(filter), hiddenRows }
        `,
      )
      await settle(s.sheets, 500)

      // Select A1:C12, Ctrl+C, select E1, Ctrl+V
      await selectRange(s.sheets, 'A1:C12')
      await s.sheets.keyboard.press('Control+c')
      await settle(s.sheets, 400)

      await selectRange(s.sheets, 'E1')
      await s.sheets.keyboard.press('Control+v')
      await settle(s.sheets, 600)

      // Clear filter
      await uv(
        s.sheets,
        `
        const filter = ws.getFilter()
        if (filter) {
          await filter.removeFilterCriteria?.()
          await filter.remove?.()
        }
        `,
      )
      await settle(s.sheets, 400)

      out.E1_G12 = await uv(s.sheets, `return ws.getRange('E1:G12').getValues()`)
      await saveResult('item13-dm4.json', out)
    } finally {
      await saveResult('item13-dm4.json', out)
      await closeSession(s, 'item13-dm4')
    }
  })

  test('Item 14 (D-M6, D-M7, D-M18): Autofill time, month-end dates, linear trend, date options menu, quarters & ordinals', async () => {
    test.setTimeout(180_000)
    const s = await openNewBlankSheets('item14-autofill', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)

      // Helper to drag fill handle from bottom-right of `srcRange` down to `endRow` (0-indexed)
      const dragFillDown = async (
        a1: string,
        endRowIdx: number,
        endColIdx: number,
      ) => {
        await selectRange(s.sheets, a1)
        await s.sheets.waitForTimeout(200)
        const srcRect = await uv<{ startRow: number; endRow: number; startColumn: number; endColumn: number }>(
          s.sheets,
          `return ws.getRange(arg).getRange()`,
          a1,
        )
        const brCell = await getCellScreenRect(s.sheets, srcRect.endRow, srcRect.endColumn)
        const targetCell = await getCellScreenRect(s.sheets, endRowIdx, endColIdx)
        // Fill handle sits at the bottom-right corner of brCell
        const handleX = brCell.x + brCell.width - 1
        const handleY = brCell.y + brCell.height - 1
        const destX = targetCell.x + targetCell.width / 2
        const destY = targetCell.y + targetCell.height / 2
        await s.sheets.mouse.move(handleX, handleY)
        await s.sheets.waitForTimeout(100)
        await s.sheets.mouse.down()
        await s.sheets.mouse.move(destX, destY, { steps: 10 })
        await s.sheets.waitForTimeout(150)
        await s.sheets.mouse.up()
        await settle(s.sheets, 500)
      }

      // 1) Pure time 9:00 in A1 -> drag down to A4 => 10:00, 11:00, 12:00
      await typeIntoCell(s.sheets, 'A1', '9:00')
      await dragFillDown('A1', 3, 0)
      out.time_A1_A4 = await uv(
        s.sheets,
        `
        const r = ws.getRange('A1:A4')
        return {
          raw: r.getRawValues().map((x) => x[0]),
          display: [0,1,2,3].map((i) => ws.getRange(i, 0).getDisplayValue()),
        }
        `,
      )

      // 2) Month-end dates: B1=2024/1/31, B2=2024/2/29 -> drag down to B4 => 2024/3/31, 2024/4/30
      await typeIntoCell(s.sheets, 'B1', '2024/1/31')
      await typeIntoCell(s.sheets, 'B2', '2024/2/29')
      await dragFillDown('B1:B2', 3, 1)
      out.monthEnd_B1_B4 = await uv(
        s.sheets,
        `
        const r = ws.getRange('B1:B4')
        return {
          raw: r.getRawValues().map((x) => x[0]),
          display: [0,1,2,3].map((i) => ws.getRange(i, 1).getDisplayValue()),
        }
        `,
      )

      // 3) Linear trend: C1=1, C2=2, C3=4 -> drag down to C5 => 5.3333..., 6.8333...
      await uv(
        s.sheets,
        `
        await ws.getRange('C1').setValue(1)
        await ws.getRange('C2').setValue(2)
        await ws.getRange('C3').setValue(4)
        `,
      )
      await settle(s.sheets, 250)
      await dragFillDown('C1:C3', 4, 2)
      out.linearTrend_C1_C5 = await uv(
        s.sheets,
        `return ws.getRange('C1:C5').getRawValues().map((x) => x[0])`,
      )

      // 4) Quarters & Ordinals:
      // D1="Q1" -> D5; E1="第1季度" -> E5; F1="第一季" -> F5; G1="1st" -> G4
      await uv(
        s.sheets,
        `
        await ws.getRange('D1').setValue('Q1')
        await ws.getRange('E1').setValue('第1季度')
        await ws.getRange('F1').setValue('第一季')
        await ws.getRange('G1').setValue('1st')
        `,
      )
      await settle(s.sheets, 250)
      await dragFillDown('D1', 4, 3)
      await dragFillDown('E1', 4, 4)
      await dragFillDown('F1', 4, 5)
      await dragFillDown('G1', 3, 6)
      out.quartersAndOrdinals = await uv(
        s.sheets,
        `
        return {
          Q1: ws.getRange('D1:D5').getRawValues().map((x) => x[0]),
          cjkNum: ws.getRange('E1:E5').getRawValues().map((x) => x[0]),
          cjkWord: ws.getRange('F1:F5').getRawValues().map((x) => x[0]),
          ordinal: ws.getRange('G1:G4').getRawValues().map((x) => x[0]),
        }
        `,
      )

      // 5) Single date autofill options menu: H1=2024/1/5 (Friday) -> drag down to H5
      await typeIntoCell(s.sheets, 'H1', '2024/1/5')
      await dragFillDown('H1', 4, 7)
      out.singleDateBeforeMenu = await uv(
        s.sheets,
        `return [0,1,2,3,4].map((i) => ws.getRange(i, 7).getDisplayValue())`,
      )

      // Find and click the Univer AutoFill popup icon in the DOM
      const popupInfo = await s.sheets.evaluate(() => {
        const candidates = [...document.querySelectorAll('[class*="autofill"], [data-u-comp*="autofill"], button, div')]
          .filter((el) => {
            const cls = String(el.className ?? '')
            const r = el.getBoundingClientRect()
            return (
              r.width > 12 &&
              r.width < 60 &&
              r.height > 12 &&
              r.height < 60 &&
              (/autofill/i.test(cls) || el.getAttribute('data-u-comp')?.includes('autofill'))
            )
          })
          .map((el) => {
            const r = el.getBoundingClientRect()
            return { tag: el.tagName, cls: String(el.className), uComp: el.getAttribute('data-u-comp'), x: r.x, y: r.y, w: r.width, h: r.height }
          })
        // Also look for any small floating popup button near H5
        const popups = [...document.querySelectorAll('.univer-popup, [class*="popup"]')]
          .filter((el) => {
            const r = el.getBoundingClientRect()
            return r.width > 0 && r.height > 0 && r.y > 100
          })
          .map((el) => {
            const r = el.getBoundingClientRect()
            return { cls: String(el.className), x: r.x, y: r.y, w: r.width, h: r.height, html: el.innerHTML.slice(0, 200) }
          })
        return { candidates, popups }
      })
      out.autofillPopupIcon = popupInfo

      // Try clicking the autofill popup trigger (usually a button/div inside .univer-popup or near H5)
      const clickedIcon = await s.sheets.evaluate(() => {
        const btns = [...document.querySelectorAll('button, [role="button"], [class*="autofill"]')]
          .filter((el) => {
            const r = el.getBoundingClientRect()
            return r.width >= 14 && r.width <= 48 && r.height >= 14 && r.height <= 48 && r.y > 180 && r.x > 400
          })
        const target = btns.find((el) => /autofill|popup|dropdown/i.test(String(el.className) + String(el.parentElement?.className))) ?? btns[0]
        if (target) {
          ;(target as HTMLElement).click()
          return { clicked: true, cls: String(target.className), parentCls: String(target.parentElement?.className) }
        }
        return { clicked: false }
      })
      out.clickedAutofillIcon = clickedIcon
      await s.sheets.waitForTimeout(400)

      // Read visible menu items
      const menuItems = await s.sheets.evaluate(() => {
        return [...document.querySelectorAll('li, [role="menuitem"], [role="option"], [class*="menu-item"]')]
          .filter((el) => {
            const r = el.getBoundingClientRect()
            return r.width > 20 && r.height > 10
          })
          .map((el) => (el as HTMLElement).innerText?.trim())
          .filter(Boolean)
      })
      out.autofillMenuItems = menuItems

      // Click '以月填充' / 'Fill Months'
      const clickedMonths = await s.sheets.evaluate(() => {
        const el = [...document.querySelectorAll('li, [role="menuitem"], [role="option"], [class*="menu-item"], div, span')]
          .find((n) => {
            const t = (n as HTMLElement).innerText?.trim()
            const r = n.getBoundingClientRect()
            return (t === '以月填充' || t === 'Fill Months') && r.width > 10 && r.height > 10
          }) as HTMLElement | undefined
        if (!el) return false
        el.click()
        return true
      })
      out.clickedFillMonths = clickedMonths
      await settle(s.sheets, 500)
      out.singleDateAfterFillMonths = await uv(
        s.sheets,
        `return [0,1,2,3,4].map((i) => ws.getRange(i, 7).getDisplayValue())`,
      )

      await saveResult('item14-autofill.json', out)
    } finally {
      await saveResult('item14-autofill.json', out)
      await closeSession(s, 'item14-autofill')
    }
  })

  test('Item 15 (D-M12): Flash Fill (Ctrl+E) in I2 with example in I1 above fills I2:I6', async () => {
    test.setTimeout(120_000)
    const s = await openNewBlankSheets('item15-dm12', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await uv(
        s.sheets,
        `
        await ws.getRange('H1:H6').setValues([
          ['Zhang San'],
          ['Li Si'],
          ['Wang Wu'],
          ['Zhao Liu'],
          ['Chen Qi'],
          ['Zhou Ba'],
        ])
        await ws.getRange('I1').setValue('Zhang')
        `,
      )
      await settle(s.sheets, 350)

      await selectRange(s.sheets, 'I2')
      await s.sheets.keyboard.press('Control+e')
      await settle(s.sheets, 600)

      out.I1_I6 = await uv(
        s.sheets,
        `return ws.getRange('I1:I6').getRawValues().map((x) => x[0])`,
      )
      await saveResult('item15-dm12.json', out)
    } finally {
      await saveResult('item15-dm12.json', out)
      await closeSession(s, 'item15-dm12')
    }
  })
})
