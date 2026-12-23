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
  typeIntoCell,
  uv,
} from './helpers'

test.describe('Phase 2A Sheets Recheck (Items 7, 8, 11, 14-menu, 16-ctrlN-ctx)', () => {
  test('Recheck Item 7 (I-M4 & I-M5): Step-by-step timings for Ctrl+Arrow, Shift+Space, Ctrl+Space, Ctrl+A', async () => {
    test.setTimeout(90_000)
    const s = await openNewBlankSheets('recheck-item7', 'zh')
    const out: Record<string, unknown> = { steps: [] }
    const steps = out.steps as Array<Record<string, unknown>>
    const logStep = async (name: string, fn: () => Promise<void>) => {
      const t0 = Date.now()
      await fn()
      const ms = Date.now() - t0
      const sel = await getSelectionInfo(s.sheets)
      const grid = await uv(s.sheets, `return { rows: ws.getMaxRows(), cols: ws.getMaxColumns() }`)
      steps.push({ name, ms, selA1: sel.a1, activeA1: sel.activeA1, grid })
      await saveResult('recheck-item7.json', out)
    }
    try {
      await focusGrid(s.sheets)
      await logStep('select C2', () => selectRange(s.sheets, 'C2'))
      await logStep('Ctrl+ArrowDown', async () => {
        await s.sheets.keyboard.press('Control+ArrowDown')
        await s.sheets.waitForTimeout(250)
      })
      await logStep('Ctrl+ArrowUp', async () => {
        await s.sheets.keyboard.press('Control+ArrowUp')
        await s.sheets.waitForTimeout(250)
      })
      await logStep('Ctrl+ArrowRight', async () => {
        await s.sheets.keyboard.press('Control+ArrowRight')
        await s.sheets.waitForTimeout(250)
      })
      await logStep('select B2 + Shift+Space', async () => {
        await selectRange(s.sheets, 'B2')
        await s.sheets.keyboard.press('Shift+Space')
        await s.sheets.waitForTimeout(250)
      })
      await logStep('select B2 + Ctrl+Space', async () => {
        await selectRange(s.sheets, 'B2')
        await s.sheets.keyboard.press('Control+Space')
        await s.sheets.waitForTimeout(250)
      })
      await logStep('select A1 (clear whole-col selection)', () => selectRange(s.sheets, 'A1'))
      await logStep('setValue A1=1, B2=2', async () => {
        await uv(
          s.sheets,
          `
          await ws.getRange('A1').setValue(1)
          await ws.getRange('B2').setValue(2)
          `,
        )
        await s.sheets.waitForTimeout(300)
      })
      await logStep('1st Ctrl+A on A1', async () => {
        await selectRange(s.sheets, 'A1')
        await s.sheets.keyboard.press('Control+a')
        await s.sheets.waitForTimeout(300)
      })
      await logStep('2nd Ctrl+A', async () => {
        await s.sheets.keyboard.press('Control+a')
        await s.sheets.waitForTimeout(300)
      })
    } finally {
      await saveResult('recheck-item7.json', out)
      await closeSession(s, 'recheck-item7')
    }
  })

  test('Recheck Item 8 (I-M7): Verify formula bar text directly when cell selected (without F2)', async () => {
    test.setTimeout(90_000)
    const s = await openNewBlankSheets('recheck-item8', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'A1', '1/2')
      await typeIntoCell(s.sheets, 'A2', '12:30')
      await typeIntoCell(s.sheets, 'A3', '1:2:3 PM')
      await typeIntoCell(s.sheets, 'A4', '2024/3/5 14:30')

      const readFormulaBar = async (a1: string) => {
        await selectRange(s.sheets, a1)
        await s.sheets.waitForTimeout(300)
        // Read Univer's formula bar document stream via Univer internals (if exposed via univerAPI._injector or getFormula)
        const internal = await uv(
          s.sheets,
          `
          const out = {}
          try {
            const inj = api._injector
            if (inj) {
              const allServices = []
              // Find IUniverInstanceService via wb._univerInstanceService or api._univerInstanceService
              const uis = api._univerInstanceService
              if (uis) {
                const doc = uis.getUnit('UNIVER_FORMULA_BAR_EDITOR_UNIT_ID_KEY')
                  ?? uis.getUnit('FORMULA_BAR_EDITOR_UNIT_ID_KEY')
                  ?? uis.getAllUnitsForType?.(1)?.map((d) => ({
                    id: d.getUnitId(),
                    text: d.getBody?.()?.dataStream?.replace(/[\\r\\n]+$/g, '') ?? '',
                  }))
                out.docs = doc
              }
            }
          } catch (e) {
            out.err = String(e)
          }
          return out
          `,
        )
        // Also click inside formula bar canvas/box, Ctrl+A, Ctrl+C to read EXACT displayed formula bar text!
        const fbBox = await s.sheets.evaluate(() => {
          const el = document.querySelector('[data-u-comp="formula-bar"]')
          if (!el) return null
          const r = el.getBoundingClientRect()
          return { x: r.x, y: r.y, width: r.width, height: r.height }
        })
        let fbCopied = ''
        if (fbBox) {
          await s.sheets.mouse.click(fbBox.x + Math.min(200, fbBox.width / 2), fbBox.y + fbBox.height / 2)
          await s.sheets.waitForTimeout(200)
          await s.sheets.keyboard.press('Control+a')
          await s.sheets.waitForTimeout(100)
          await s.sheets.keyboard.press('Control+c')
          await s.sheets.waitForTimeout(150)
          fbCopied = await s.sheets.evaluate(() => navigator.clipboard.readText().catch(() => ''))
          await s.sheets.keyboard.press('Escape')
          await s.sheets.waitForTimeout(200)
        }
        return { internal, fbCopied }
      }

      out.A1 = await readFormulaBar('A1')
      out.A2 = await readFormulaBar('A2')
      out.A3 = await readFormulaBar('A3')
      out.A4 = await readFormulaBar('A4')
      await saveResult('recheck-item8.json', out)
    } finally {
      await saveResult('recheck-item8.json', out)
      await closeSession(s, 'recheck-item8')
    }
  })

  test('Recheck Item 11 (I-M12 & I-M13): Step-by-step trace of F8 arrows & Shift+F8 click', async () => {
    test.setTimeout(90_000)
    const s = await openNewBlankSheets('recheck-item11', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await selectRange(s.sheets, 'B2')

      // Trace every SetSelectionsOperation command!
      await uv(
        s.sheets,
        `
        window.__selLog = []
        api.onCommandExecuted((cmd) => {
          if (cmd.id === 'sheet.operation.set-selections' || cmd.id === 'sheet.command.expand-selection') {
            window.__selLog.push({ id: cmd.id, params: JSON.parse(JSON.stringify(cmd.params ?? null)) })
          }
        })
        `,
      )

      // Test F8: B2 -> ArrowRight -> ArrowDown -> Esc
      await s.sheets.keyboard.press('F8')
      await s.sheets.waitForTimeout(250)
      out.f8_status = await getStatusBarInfo(s.sheets)
      out.f8_selBeforeArrows = await getSelectionInfo(s.sheets)

      await s.sheets.keyboard.press('ArrowRight')
      await s.sheets.waitForTimeout(250)
      out.f8_selAfterRight = await getSelectionInfo(s.sheets)

      await s.sheets.keyboard.press('ArrowDown')
      await s.sheets.waitForTimeout(250)
      out.f8_selAfterDown = await getSelectionInfo(s.sheets)
      out.f8_cmdLog = await s.sheets.evaluate(() => (window as any).__selLog)

      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(250)
      out.f8_statusAfterEsc = await getStatusBarInfo(s.sheets)

      // Reset log and test Shift+F8: B2 -> Shift+F8 -> click D4
      await selectRange(s.sheets, 'B2')
      await s.sheets.evaluate(() => {
        ;(window as any).__selLog = []
      })
      await s.sheets.keyboard.press('Shift+F8')
      await s.sheets.waitForTimeout(250)
      out.sf8_status = await getStatusBarInfo(s.sheets)

      const d4 = await getCellScreenRect(s.sheets, 3, 3)
      await s.sheets.mouse.click(d4.x + d4.width / 2, d4.y + d4.height / 2)
      await s.sheets.waitForTimeout(400)
      out.sf8_selAfterClickD4 = await getSelectionInfo(s.sheets)
      // Also inspect Univer's actual SheetsSelectionsService selections directly!
      out.sf8_rawUniverSelections = await uv(
        s.sheets,
        `
        const sel = ws.getSelection()
        const ranges = sel?.getActiveRangeList?.()?.getRanges?.()?.map((r) => r.getRange()) ?? []
        return {
          ranges,
          cmdLog: window.__selLog,
        }
        `,
      )

      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(250)
      out.sf8_statusAfterEsc = await getStatusBarInfo(s.sheets)

      await saveResult('recheck-item11.json', out)
    } finally {
      await saveResult('recheck-item11.json', out)
      await closeSession(s, 'recheck-item11')
    }
  })

  test('Recheck Item 14 (D-M7): Single date AutoFill Options menu (Days/Weekdays/Months/Years)', async () => {
    test.setTimeout(90_000)
    const s = await openNewBlankSheets('recheck-item14', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'B1', '2024/1/5') // Friday
      await selectRange(s.sheets, 'B1')
      await s.sheets.waitForTimeout(200)

      const brCell = await getCellScreenRect(s.sheets, 0, 1)
      const b5Cell = await getCellScreenRect(s.sheets, 4, 1)
      await s.sheets.mouse.move(brCell.x + brCell.width - 1, brCell.y + brCell.height - 1)
      await s.sheets.waitForTimeout(100)
      await s.sheets.mouse.down()
      await s.sheets.mouse.move(b5Cell.x + b5Cell.width / 2, b5Cell.y + b5Cell.height / 2, { steps: 10 })
      await s.sheets.waitForTimeout(150)
      await s.sheets.mouse.up()
      await settle(s.sheets, 500)

      out.initialFill = await uv(
        s.sheets,
        `return [0,1,2,3,4].map((i) => ws.getRange(i, 1).getDisplayValue())`,
      )

      // Locate the AutoFillPopupMenu trigger icon: inside `.univer-absolute.univer-inset-0.univer-z-10.univer-size-0`
      const iconRect = await s.sheets.evaluate(() => {
        const wrapper = document.querySelector('.univer-absolute.univer-inset-0.univer-z-10.univer-size-0')
        if (!wrapper) return null
        const svg = wrapper.querySelector('svg')
        const target = (svg?.parentElement ?? wrapper.firstElementChild) as HTMLElement | null
        if (!target) return null
        const r = target.getBoundingClientRect()
        return { x: r.x, y: r.y, width: r.width, height: r.height, cls: target.className }
      })
      out.iconRect = iconRect

      if (iconRect && iconRect.width > 0) {
        await s.sheets.mouse.click(iconRect.x + iconRect.width / 2, iconRect.y + iconRect.height / 2)
        await s.sheets.waitForTimeout(400)

        out.menuItems = await s.sheets.evaluate(() => {
          return [...document.querySelectorAll('[role="menuitemradio"], [role="menuitem"], [data-radix-collection-item]')]
            .filter((el) => {
              const r = el.getBoundingClientRect()
              return r.width > 10 && r.height > 10
            })
            .map((el) => (el as HTMLElement).innerText.trim())
        })

        // Switch to Fill Months (以月填充)
        const clickMenuLabel = async (label: string) => {
          const rect = await s.sheets.evaluate((lbl) => {
            const el = [...document.querySelectorAll('[role="menuitemradio"], [role="menuitem"], [data-radix-collection-item]')]
              .find((n) => (n as HTMLElement).innerText.trim() === lbl) as HTMLElement | undefined
            if (!el) return null
            const r = el.getBoundingClientRect()
            return { x: r.x + r.width / 2, y: r.y + r.height / 2 }
          }, label)
          if (!rect) return false
          await s.sheets.mouse.click(rect.x, rect.y)
          await settle(s.sheets, 400)
          return true
        }

        out.clickedMonths = await clickMenuLabel('以月填充')
        out.afterFillMonths = await uv(
          s.sheets,
          `return [0,1,2,3,4].map((i) => ws.getRange(i, 1).getDisplayValue())`,
        )

        // Re-open popup and switch to Fill Weekdays (以工作日填充)
        await s.sheets.mouse.click(iconRect.x + iconRect.width / 2, iconRect.y + iconRect.height / 2)
        await s.sheets.waitForTimeout(350)
        out.clickedWeekdays = await clickMenuLabel('以工作日填充')
        out.afterFillWeekdays = await uv(
          s.sheets,
          `return [0,1,2,3,4].map((i) => ws.getRange(i, 1).getDisplayValue())`,
        )

        // Re-open popup and switch to Fill Years (以年填充)
        await s.sheets.mouse.click(iconRect.x + iconRect.width / 2, iconRect.y + iconRect.height / 2)
        await s.sheets.waitForTimeout(350)
        out.clickedYears = await clickMenuLabel('以年填充')
        out.afterFillYears = await uv(
          s.sheets,
          `return [0,1,2,3,4].map((i) => ws.getRange(i, 1).getDisplayValue())`,
        )
      }

      await saveResult('recheck-item14.json', out)
    } finally {
      await saveResult('recheck-item14.json', out)
      await closeSession(s, 'recheck-item14')
    }
  })

  test('Recheck Item 16 (C-M3 Ctrl+N & C-M13 Cell Context Menu)', async () => {
    test.setTimeout(90_000)
    const s = await openNewBlankSheets('recheck-item16', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'A1', 'BeforeCtrlN')
      await settle(s.sheets, 300)

      // 1) Right-click C3 cleanly and inspect Univer context menu DOM!
      await selectRange(s.sheets, 'C3')
      const c3 = await getCellScreenRect(s.sheets, 2, 2)
      await s.sheets.mouse.click(c3.x + c3.width / 2, c3.y + c3.height / 2, { button: 'right' })
      await s.sheets.waitForTimeout(500)

      out.contextMenu = await s.sheets.evaluate(() => {
        const menus = [...document.querySelectorAll('[role="menu"], ul, [data-u-comp*="menu"], [class*="context-menu"], [class*="dropdown"]')]
          .filter((el) => {
            const r = el.getBoundingClientRect()
            return r.width > 80 && r.height > 100 && r.y > 60
          })
          .map((el) => ({
            tag: el.tagName,
            role: el.getAttribute('role'),
            cls: String(el.className),
            items: [...el.querySelectorAll('li, [role="menuitem"], button')]
              .filter((i) => {
                const ir = i.getBoundingClientRect()
                return ir.width > 30 && ir.height > 12
              })
              .map((i) => (i as HTMLElement).innerText.trim().replace(/\s+/g, ' '))
              .filter(Boolean),
          }))
        return menus
      })
      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(250)

      // 2) Ctrl+N -> creates fresh blank workbook in current tab/session!
      out.A1BeforeCtrlN = await inspectCell(s.sheets, 'A1')
      await focusGrid(s.sheets)
      await s.sheets.keyboard.press('Control+n')
      await s.sheets.waitForTimeout(2_000)
      out.A1AfterCtrlN = await inspectCell(s.sheets, 'A1')
      out.statusAfterCtrlN = await getStatusBarInfo(s.sheets)
      out.titleAfterCtrlN = await s.sheets.title()

      await saveResult('recheck-item16.json', out)
    } finally {
      await saveResult('recheck-item16.json', out)
      await closeSession(s, 'recheck-item16')
    }
  })
})
