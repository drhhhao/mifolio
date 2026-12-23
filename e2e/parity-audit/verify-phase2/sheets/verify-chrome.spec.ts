import { test } from '@playwright/test'
import { existsSync, readFileSync, statSync } from 'node:fs'
import { join } from 'node:path'
import {
  TEMP_DIR,
  clearCapturedDialogs,
  closeSession,
  focusGrid,
  getCellScreenRect,
  inspectCell,
  openNewBlankSheets,
  readCapturedDialogs,
  saveResult,
  selectRange,
  sendKeyTips,
  settle,
  typeIntoCell,
  updateDialogConfig,
  uv,
  waitForFileWritten,
} from './helpers'

test.describe('Phase 2A Sheets Verify: Chrome, KeyTips, Dialogs & Localization (Items 3, 4, 16)', () => {
  test('Item 3 (C-H2, C-M6, C-M7, C-M8): Multi-level KeyTips, zero leaked chars, Esc step-back, Alt N T Create Table, KeyTipBadge across tabs', async () => {
    test.setTimeout(150_000)
    const s = await openNewBlankSheets('item3-keytips', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'A1', 'KeepMe')
      await typeIntoCell(s.sheets, 'B1', 'Header2')
      await typeIntoCell(s.sheets, 'A2', 'VeryLongTextForAutoFitColumnWidthTest12345')
      await typeIntoCell(s.sheets, 'B2', '200')
      await typeIntoCell(s.sheets, 'A3', 'Row3')
      await typeIntoCell(s.sheets, 'B3', '300')

      // 1) Alt -> H -> B -> A (All Borders) + zero leaked 'a' in A1
      await selectRange(s.sheets, 'A1')
      await sendKeyTips(s.sheets, ['h', 'b', 'a'])
      await settle(s.sheets, 400)
      out.afterAltHBA = {
        A1: await inspectCell(s.sheets, 'A1'),
        border: await uv(
          s.sheets,
          `
          const sheet = ws.getSheet()
          const cell = sheet.getCellRaw(0, 0)
          const style = typeof cell?.s === 'string' ? wb.getWorkbook().getStyles().get(cell.s) : cell?.s
          return style?.bd ?? null
          `,
        ),
      }

      // 2) Alt -> P -> O -> L (Landscape) + zero leaked 'l'
      await selectRange(s.sheets, 'A1')
      await sendKeyTips(s.sheets, ['p', 'o', 'l'])
      await settle(s.sheets, 400)
      out.afterAltPOL = {
        A1: await inspectCell(s.sheets, 'A1'),
        statusMsg: await s.sheets.evaluate(() => document.querySelector('.status-msg')?.textContent?.trim() ?? ''),
        landscapePressed: await s.sheets.evaluate(() => {
          // Check Page Layout orientation state via aria or active menu or toast
          return [...document.querySelectorAll('.status-msg, [role="status"]')].map((e) => e.textContent?.trim())
        }),
      }

      // 3) Alt -> W -> F -> F (Freeze panes at C3) + zero leaked 'f'
      await selectRange(s.sheets, 'C3')
      await sendKeyTips(s.sheets, ['w', 'f', 'f'])
      await settle(s.sheets, 400)
      out.afterAltWFF = {
        C3: await inspectCell(s.sheets, 'C3'),
        freeze: await uv(s.sheets, `return ws.getFreeze?.() ?? ws.getSheet().getConfig().freeze ?? null`),
      }

      // 4) Alt -> H -> O -> I (AutoFit column width on A1) + zero leaked 'i'
      await selectRange(s.sheets, 'A1')
      const colWidthBefore = await uv<number>(s.sheets, `return ws.getColumnWidth(0)`)
      await sendKeyTips(s.sheets, ['h', 'o', 'i'])
      await settle(s.sheets, 400)
      const colWidthAfter = await uv<number>(s.sheets, `return ws.getColumnWidth(0)`)
      out.afterAltHOI = {
        A1: await inspectCell(s.sheets, 'A1'),
        colWidthBefore,
        colWidthAfter,
      }

      // 5) Alt -> H -> B -> Esc closes Borders submenu and steps back to Home level 1
      await selectRange(s.sheets, 'A1')
      await s.sheets.keyboard.press('Alt')
      await s.sheets.waitForTimeout(250)
      await s.sheets.keyboard.press('h')
      await s.sheets.waitForTimeout(250)
      await s.sheets.keyboard.press('b')
      await s.sheets.waitForTimeout(300)
      const level2Badges = await s.sheets.evaluate(() =>
        [...document.querySelectorAll('[data-keytip]')].map((el) => el.getAttribute('data-keytip')),
      )
      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(300)
      const afterEscBadges = await s.sheets.evaluate(() =>
        [...document.querySelectorAll('[data-keytip]')].map((el) => el.getAttribute('data-keytip')),
      )
      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(150)
      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(150)
      out.altHBEsc = { level2Badges, afterEscBadges }

      // 6) Select A1:B3, Alt -> N -> T opens Create Table dialog (with range & headers checkbox)
      await selectRange(s.sheets, 'A1:B3')
      await sendKeyTips(s.sheets, ['n', 't'])
      await s.sheets.waitForTimeout(400)
      out.createTableDialog = await s.sheets.evaluate(() => {
        const dlg = document.querySelector('[role="dialog"], .modal-dialog, .dialog') as HTMLElement | null
        if (!dlg) return { open: false }
        const inputs = [...dlg.querySelectorAll('input')].map((i) => ({
          type: i.type,
          value: i.value,
          checked: i.checked,
        }))
        return {
          open: true,
          text: dlg.innerText.trim(),
          inputs,
        }
      })
      // Close dialog via Escape
      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(250)

      // 7) KeyTipBadge visible across all ribbon tabs (Alt -> tab key)
      const tabKeys: Record<string, string> = {
        Home: 'h',
        Insert: 'n',
        PageLayout: 'p',
        Formulas: 'm',
        Data: 'a',
        Review: 'r',
        View: 'w',
      }
      const tabBadgeCounts: Record<string, { count: number; sample: string[] }> = {}
      for (const [name, key] of Object.entries(tabKeys)) {
        await s.sheets.keyboard.press('Alt')
        await s.sheets.waitForTimeout(200)
        await s.sheets.keyboard.press(key)
        await s.sheets.waitForTimeout(250)
        const badges = await s.sheets.evaluate(() =>
          [...document.querySelectorAll('[data-keytip]')]
            .filter((el) => {
              const r = el.getBoundingClientRect()
              return r.width > 0 && r.height > 0
            })
            .map((el) => el.getAttribute('data-keytip') ?? ''),
        )
        tabBadgeCounts[name] = { count: badges.length, sample: badges.slice(0, 12) }
        // Dismiss KeyTips
        await s.sheets.keyboard.press('Escape')
        await s.sheets.waitForTimeout(120)
        await s.sheets.keyboard.press('Escape')
        await s.sheets.waitForTimeout(120)
      }
      out.tabBadgeCounts = tabBadgeCounts

      await saveResult('item3-keytips.json', out)
    } finally {
      await saveResult('item3-keytips.json', out)
      await closeSession(s, 'item3-keytips')
    }
  })

  test('Item 4 (C-H5): F12 Save As filters include .xlsx/.xlsm/.csv/.pdf & picking .pdf exports real PDF', async () => {
    test.setTimeout(150_000)
    const pdfPath = join(TEMP_DIR, 'c-h5-save-as-export.pdf')
    const s = await openNewBlankSheets('item4-ch5', 'zh', { savePath: pdfPath })
    const out: Record<string, unknown> = { pdfPath }
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'A1', 'PDF Export Parity Test')
      await typeIntoCell(s.sheets, 'B1', '12345')
      await settle(s.sheets, 400)

      await clearCapturedDialogs(s.app)
      await updateDialogConfig(s.app, { savePath: pdfPath })
      await s.sheets.keyboard.press('F12')

      const written = await waitForFileWritten(pdfPath, 0, 35_000)
      const dialogs = await readCapturedDialogs(s.app)
      out.dialogs = dialogs
      out.pdfWritten = written
      out.pdfExists = existsSync(pdfPath)
      if (existsSync(pdfPath)) {
        const st = statSync(pdfPath)
        const head = readFileSync(pdfPath).subarray(0, 8).toString('ascii')
        out.pdfSize = st.size
        out.pdfHeader = head
      }

      await saveResult('item4-ch5.json', out)
    } finally {
      await saveResult('item4-ch5.json', out)
      await closeSession(s, 'item4-ch5')
    }
  })

  test('Item 16 (C-M1, C-M3, C-M11, C-M13, C-M16): F12 suite, Ctrl+N, close dirty prompt, context menu order/comments, zh UI labels', async () => {
    test.setTimeout(180_000)
    const s = await openNewBlankSheets('item16-chrome', 'zh', {
      savePath: null,
      openPaths: [],
      messageResponse: 2, // Cancel close prompt
    })
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'A1', 'DirtyContent')
      await settle(s.sheets, 300)

      // --- Part A: C-M16 zh UI checks (File menu, Formulas tab, Search box, QAT, PrintDialog) ---
      // 1) File menu
      const openedFileMenu = await s.sheets.evaluate(() => {
        const btn = document.querySelector('.file-tab, button[aria-haspopup="menu"]') as HTMLElement | null
        const byText = [...document.querySelectorAll('.ribbon-tabs button, button')].find(
          (b) => (b.textContent ?? '').trim() === '文件' || (b.textContent ?? '').trim().startsWith('文件'),
        ) as HTMLElement | undefined
        const target = byText ?? btn
        if (!target) return false
        target.click()
        return true
      })
      await s.sheets.waitForTimeout(300)
      const fileMenuItems = await s.sheets.evaluate(() =>
        [...document.querySelectorAll('.file-menu button, .file-menu [role="menuitem"]')].map((el) =>
          (el as HTMLElement).innerText.trim(),
        ),
      )
      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(200)

      // 2) Formulas tab labels
      await s.sheets.evaluate(() => {
        const btn = [...document.querySelectorAll('.ribbon-tabs button')].find((b) =>
          /公式/.test(b.textContent ?? ''),
        ) as HTMLElement | undefined
        btn?.click()
      })
      await s.sheets.waitForTimeout(350)
      const formulasTabTexts = await s.sheets.evaluate(() =>
        [...document.querySelectorAll('[data-ribbon-body] button, [data-ribbon-body] .group-label, [data-ribbon-body] label')]
          .map((el) => (el as HTMLElement).innerText?.trim())
          .filter(Boolean),
      )

      // 3) Search box placeholder & QAT aria-labels/titles
      const searchAndQat = await s.sheets.evaluate(() => {
        const searchInputs = [...document.querySelectorAll('input[type="search"], input[class*="search"], [class*="command-search"] input')].map(
          (el) => ({
            placeholder: (el as HTMLInputElement).placeholder,
            ariaLabel: el.getAttribute('aria-label'),
          }),
        )
        const qatButtons = [...document.querySelectorAll('[class*="qat"] button')].map((el) => ({
          text: (el as HTMLElement).innerText?.trim(),
          title: el.getAttribute('title'),
          ariaLabel: el.getAttribute('aria-label'),
          dataTip: el.getAttribute('data-tip'),
        }))
        return { searchInputs, qatButtons }
      })

      // 4) PrintDialog via Ctrl+Shift+F12 (tests both C-M1 Ctrl+Shift+F12 AND C-M16 PrintDialog zh labels!)
      await focusGrid(s.sheets)
      await s.sheets.keyboard.press('Control+Shift+F12')
      await s.sheets.waitForTimeout(500)
      const printDialogInfo = await s.sheets.evaluate(() => {
        const dlg = document.querySelector('[role="dialog"], .print-dialog, .modal-dialog') as HTMLElement | null
        if (!dlg) return { open: false, text: '' }
        return {
          open: true,
          text: dlg.innerText.trim(),
        }
      })
      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(300)

      out.zhUi = {
        openedFileMenu,
        fileMenuItems,
        formulasTabTexts,
        searchAndQat,
        printDialogInfo,
      }

      // --- Part B: C-M13 Cell context menu order & hidden comment actions on normal cell ---
      await selectRange(s.sheets, 'C3')
      const c3 = await getCellScreenRect(s.sheets, 2, 2)
      await s.sheets.mouse.click(c3.x + c3.width / 2, c3.y + c3.height / 2, { button: 'right' })
      await s.sheets.waitForTimeout(500)
      const contextMenuItems = await s.sheets.evaluate(() => {
        const menu = document.querySelector('[data-u-comp="menu"], [role="menu"], .univer-menu') as HTMLElement | null
        const items = [...(menu ?? document).querySelectorAll('[role="menuitem"], li, [data-u-comp="menu-item"]')]
          .filter((el) => {
            const r = el.getBoundingClientRect()
            return r.width > 40 && r.height > 12 && r.y > 60
          })
          .map((el) => (el as HTMLElement).innerText?.trim().replace(/\s+/g, ' '))
          .filter(Boolean)
        return { hasMenu: Boolean(menu), items }
      })
      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(250)
      out.contextMenu = contextMenuItems

      // --- Part C: C-M1 / C-M3 F12 / Shift+F12 / Ctrl+F12 / Ctrl+N ---
      await focusGrid(s.sheets)

      // F12 -> Save As dialog
      await clearCapturedDialogs(s.app)
      await s.sheets.keyboard.press('F12')
      await s.sheets.waitForTimeout(600)
      out.F12_dialogs = await readCapturedDialogs(s.app)

      // Shift+F12 -> Save (new untitled workbook saves directly or triggers Save As/auto-save)
      await clearCapturedDialogs(s.app)
      const savedPath = join(TEMP_DIR, 'shift-f12-saved.xlsx')
      await updateDialogConfig(s.app, { savePath: savedPath })
      await s.sheets.keyboard.press('Shift+F12')
      await s.sheets.waitForTimeout(1_000)
      out.ShiftF12_dialogs = await readCapturedDialogs(s.app)
      out.ShiftF12_status = await s.sheets.evaluate(
        () => document.querySelector('.status-msg')?.textContent?.trim() ?? '',
      )

      // Ctrl+F12 -> Open dialog
      await clearCapturedDialogs(s.app)
      await updateDialogConfig(s.app, { openPaths: [] })
      await s.sheets.keyboard.press('Control+F12')
      await s.sheets.waitForTimeout(600)
      out.CtrlF12_dialogs = await readCapturedDialogs(s.app)

      // Ctrl+N -> New blank workbook
      const pagesBeforeCtrlN = s.app.windows().length
      const tabsBeforeCtrlN = await s.page
        .evaluate(() => document.querySelectorAll('.tab-item, [role="tab"]').length)
        .catch(() => -1)
      await s.sheets.keyboard.press('Control+n')
      await s.sheets.waitForTimeout(1_500)
      const pagesAfterCtrlN = s.app.windows().length
      const tabsAfterCtrlN = await s.page
        .evaluate(() => document.querySelectorAll('.tab-item, [role="tab"]').length)
        .catch(() => -1)
      const allUrlsAfterCtrlN = s.app.windows().map((w) => w.url())
      out.CtrlN = {
        pagesBeforeCtrlN,
        pagesAfterCtrlN,
        tabsBeforeCtrlN,
        tabsAfterCtrlN,
        allUrlsAfterCtrlN,
      }

      // --- Part D: C-M11 Close dirty workbook prompts with filename ---
      // Make sure active sheet is dirty and trigger close (Ctrl+W)
      const latestSheets =
        s.app
          .windows()
          .reverse()
          .find((w) => w.url().includes('://sheets/')) ?? s.sheets
      await focusGrid(latestSheets)
      await typeIntoCell(latestSheets, 'A5', 'UnsavedEditForClosePrompt')
      await settle(latestSheets, 400)

      await clearCapturedDialogs(s.app)
      // Return response: 2 (Cancel) so window stays alive cleanly
      await updateDialogConfig(s.app, { messageResponse: 2 })
      await latestSheets.keyboard.press('Control+w')
      await latestSheets.waitForTimeout(800)
      let closeDialogs = await readCapturedDialogs(s.app)
      if (closeDialogs.length === 0) {
        // Also try shell tab close button if Ctrl+W is handled by shell
        await s.page
          .evaluate(() => {
            const closeBtn = document.querySelector('.tab-item.active .tab-close, .tab-close') as HTMLElement | null
            closeBtn?.click()
          })
          .catch(() => {})
        await latestSheets.waitForTimeout(800)
        closeDialogs = await readCapturedDialogs(s.app)
      }
      out.closeDirtyDialogs = closeDialogs

      await saveResult('item16-chrome.json', out)
    } finally {
      await saveResult('item16-chrome.json', out)
      await closeSession(s, 'item16-chrome')
    }
  })
})
