import { test } from '@playwright/test'
import {
  closeSession,
  focusGrid,
  getCellScreenRect,
  getSelectionInfo,
  getStatusBarInfo,
  inspectCell,
  openNewBlankSheets,
  saveResult,
  selectRange,
  settle,
  uv,
} from './helpers'

test.describe('Phase 2A Sheets Re-verify Fixes: Item 7 (I-M4/I-M5) & Item 11 (I-M12/I-M13)', () => {
  test('Item 7 (I-M4 & I-M5): 1048576x16384 Ctrl+Arrow, Shift/Ctrl+Space, Ctrl+A on blank AND populated sheet', async () => {
    test.setTimeout(90_000)
    const s = await openNewBlankSheets('fix-item7', 'zh')
    const out: Record<string, unknown> = { steps: [] }
    const steps = out.steps as Array<Record<string, unknown>>
    const logStep = async (name: string, fn: () => Promise<void>) => {
      const t0 = Date.now()
      await fn()
      const ms = Date.now() - t0
      const sel = await getSelectionInfo(s.sheets)
      const grid = await uv(s.sheets, `return { rows: ws.getMaxRows(), cols: ws.getMaxColumns() }`)
      const statsText = await s.sheets.evaluate(
        () => document.querySelector('.status-bar')?.textContent?.trim() ?? '',
      )
      steps.push({ name, ms, selA1: sel.a1, activeA1: sel.activeA1, grid, statsText })
      await saveResult('fix-item7.json', out)
    }
    try {
      await focusGrid(s.sheets)

      // 1) Blank sheet jumps
      await logStep('select C2', () => selectRange(s.sheets, 'C2'))
      await logStep('Ctrl+ArrowDown (blank -> C1048576)', async () => {
        await s.sheets.keyboard.press('Control+ArrowDown')
        await s.sheets.waitForTimeout(200)
      })
      await logStep('Ctrl+ArrowUp (-> C1)', async () => {
        await s.sheets.keyboard.press('Control+ArrowUp')
        await s.sheets.waitForTimeout(200)
      })
      await logStep('Ctrl+ArrowRight (-> XFD1)', async () => {
        await s.sheets.keyboard.press('Control+ArrowRight')
        await s.sheets.waitForTimeout(200)
      })

      // 2) Shift+Space, Ctrl+Space, Ctrl+A on blank sheet
      await logStep('Shift+Space on B2 (-> A2:XFD2)', async () => {
        await selectRange(s.sheets, 'B2')
        await s.sheets.keyboard.press('Shift+Space')
        await s.sheets.waitForTimeout(200)
      })
      await logStep('Ctrl+Space on B2 (-> B1:B1048576)', async () => {
        await selectRange(s.sheets, 'B2')
        await s.sheets.keyboard.press('Control+Space')
        await s.sheets.waitForTimeout(200)
      })
      await logStep('Ctrl+A on blank sheet C5 (-> A1:XFD1048576)', async () => {
        await selectRange(s.sheets, 'C5')
        await s.sheets.keyboard.press('Control+a')
        await s.sheets.waitForTimeout(250)
      })

      // 3) Populated sheet: 2x2 contiguous block A1:B2 = [[10,20],[30,40]]
      await logStep('populate A1:B2', async () => {
        await selectRange(s.sheets, 'A1')
        await uv(
          s.sheets,
          `
          await ws.getRange('A1:B2').setValues([
            [10, 20],
            [30, 40],
          ])
          `,
        )
        await settle(s.sheets, 250)
      })
      await logStep('1st Ctrl+A on populated A1 (-> A1:B2)', async () => {
        await selectRange(s.sheets, 'A1')
        await s.sheets.keyboard.press('Control+a')
        await s.sheets.waitForTimeout(250)
      })
      await logStep('2nd Ctrl+A on populated sheet (-> A1:XFD1048576)', async () => {
        await s.sheets.keyboard.press('Control+a')
        await s.sheets.waitForTimeout(300)
      })
    } finally {
      await saveResult('fix-item7.json', out)
      await closeSession(s, 'fix-item7')
    }
  })

  test('Item 11 (I-M12 & I-M13): F8 Extend Selection (B2->B2:C2->B2:C3) & Shift+F8 Add to Selection (B2+D4)', async () => {
    test.setTimeout(90_000)
    const s = await openNewBlankSheets('fix-item11', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await selectRange(s.sheets, 'B2')

      // --- I-M12: F8 Extend Selection ---
      await s.sheets.keyboard.press('F8')
      await s.sheets.waitForTimeout(200)
      out.f8_statusOn = await getStatusBarInfo(s.sheets)

      await s.sheets.keyboard.press('ArrowRight')
      await s.sheets.waitForTimeout(200)
      out.f8_afterRight = await getSelectionInfo(s.sheets)

      await s.sheets.keyboard.press('ArrowDown')
      await s.sheets.waitForTimeout(200)
      out.f8_afterDown = await getSelectionInfo(s.sheets)

      await s.sheets.keyboard.press('ArrowLeft')
      await s.sheets.waitForTimeout(200)
      out.f8_afterLeft = await getSelectionInfo(s.sheets)

      await s.sheets.keyboard.press('ArrowRight')
      await s.sheets.waitForTimeout(200)
      out.f8_afterRightAgain = await getSelectionInfo(s.sheets)

      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(200)
      out.f8_statusAfterEsc = await getStatusBarInfo(s.sheets)

      // Confirm arrow moves normally (collapses & moves) after exiting F8
      await s.sheets.keyboard.press('ArrowRight')
      await s.sheets.waitForTimeout(200)
      out.f8_afterEscArrowRight = await getSelectionInfo(s.sheets)

      // --- I-M13: Shift+F8 Add to Selection ---
      await uv(
        s.sheets,
        `
        await ws.getRange('B2').setValue('keepB2')
        await ws.getRange('D4').setValue('keepD4')
        await ws.getRange('E5').setValue('stayE5')
        `,
      )
      await settle(s.sheets, 250)

      await selectRange(s.sheets, 'B2')
      await s.sheets.keyboard.press('Shift+F8')
      await s.sheets.waitForTimeout(200)
      out.sf8_statusOn = await getStatusBarInfo(s.sheets)

      const d4 = await getCellScreenRect(s.sheets, 3, 3)
      await s.sheets.mouse.click(d4.x + d4.width / 2, d4.y + d4.height / 2)
      await s.sheets.waitForTimeout(300)

      await s.sheets.keyboard.press('Delete')
      await settle(s.sheets, 300)
      out.sf8_afterDelete = {
        B2: await inspectCell(s.sheets, 'B2'),
        D4: await inspectCell(s.sheets, 'D4'),
        E5: await inspectCell(s.sheets, 'E5'),
      }

      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(200)
      out.sf8_statusAfterEsc = await getStatusBarInfo(s.sheets)

      await saveResult('fix-item11.json', out)
    } finally {
      await saveResult('fix-item11.json', out)
      await closeSession(s, 'fix-item11')
    }
  })
})
