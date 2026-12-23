import { test } from '@playwright/test'
import JSZip from 'jszip'
import { readdir, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import {
  TEMP_DIR,
  closeSession,
  focusGrid,
  getStatusText,
  inspectCell,
  openNewBlankSheets,
  openSheetsFile,
  saveExistingWorkbook,
  saveResult,
  selectRange,
  settle,
  typeIntoCell,
  uv,
} from './helpers'

test.describe('Phase 1 Verify: fix-sheets-file (Items 8-14)', () => {
  test('Item 8: Formulas & safety (LET, REDUCE/LAMBDA, auto-balanced =2*(3+4, rejected RANK.AVG array)', async () => {
    test.setTimeout(180_000)
    const file = join(TEMP_DIR, 'saved-item8-formulas.xlsx')
    const s = await openSheetsFile('item8', file, 'zh')
    const out: Record<string, unknown> = { file }
    try {
      await focusGrid(s.sheets)
      await uv(
        s.sheets,
        `
        await ws.getRange('A1').setValue(10)
        await ws.getRange('A2').setValue(20)
        await ws.getRange('A3').setValue(30)
        `,
      )
      await settle(s.sheets, 400)

      await typeIntoCell(s.sheets, 'B1', '=LET(a,2,a*3)')
      out.B1 = await inspectCell(s.sheets, 'B1')

      await typeIntoCell(s.sheets, 'B2', '=REDUCE(0,A1:A3,LAMBDA(a,v,a+v))')
      out.B2 = await inspectCell(s.sheets, 'B2')

      await typeIntoCell(s.sheets, 'B3', '=2*(3+4')
      out.B3 = await inspectCell(s.sheets, 'B3')

      // Rejected formula: =RANK.AVG(2.5,{1,2.5,2.5,4})
      await selectRange(s.sheets, 'B4')
      await s.sheets.keyboard.type('=RANK.AVG(2.5,{1,2.5,2.5,4})', { delay: 25 })
      await s.sheets.waitForTimeout(150)
      await s.sheets.keyboard.press('Enter')
      await settle(s.sheets, 700)
      out.B4_statusAfterEnter = await getStatusText(s.sheets)
      out.B4_modeAfterEnter = await s.sheets.evaluate(() => document.querySelector('.status-mode')?.textContent?.trim() ?? '')
      out.B4_notices = await s.sheets.evaluate(() =>
        [...document.querySelectorAll('.workbook-status, .status-msg, [role="status"], [role="alert"], [class*="toast"]')]
          .map((e) => (e as HTMLElement).innerText?.trim())
          .filter(Boolean),
      )
      // Escape if still editing so save is clean
      await s.sheets.keyboard.press('Escape')
      await settle(s.sheets, 400)
      out.B4_afterEscape = await inspectCell(s.sheets, 'B4')

      out.saved = await saveExistingWorkbook(s)
      await saveResult('item8-formulas.json', out)
    } finally {
      await saveResult('item8-formulas.json', out)
      await closeSession(s, 'item8')
    }
  })

  test('Item 9: Ctrl+Enter relative formula fill (D1:D4 = =A1*10) + single Ctrl+Z undo', async () => {
    test.setTimeout(150_000)
    const file = join(TEMP_DIR, 'work-item9-ctrl-enter.xlsx')
    const s = await openSheetsFile('item9', file, 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await uv(
        s.sheets,
        `
        await ws.getRange('A1:D6').clear()
        await ws.getRange('A1').setValue(1)
        await ws.getRange('A2').setValue(2)
        await ws.getRange('A3').setValue(3)
        await ws.getRange('A4').setValue(4)
        `,
      )
      await settle(s.sheets, 400)

      await selectRange(s.sheets, 'D1:D4')
      await s.sheets.keyboard.type('=A1*10', { delay: 30 })
      await s.sheets.waitForTimeout(150)
      await s.sheets.keyboard.press('Control+Enter')
      await settle(s.sheets, 800)

      out.afterCtrlEnter = await uv(
        s.sheets,
        `
        const r = ws.getRange('D1:D4')
        return {
          formulas: r.getFormulas().map((x) => x[0]),
          values: r.getRawValues().map((x) => x[0]),
        }
        `,
      )

      await s.sheets.keyboard.press('Control+z')
      await settle(s.sheets, 800)
      out.afterUndo = await uv(
        s.sheets,
        `
        const r = ws.getRange('D1:D4')
        return {
          formulas: r.getFormulas().map((x) => x[0]),
          values: r.getRawValues().map((x) => x[0]),
        }
        `,
      )

      await saveResult('item9-ctrl-enter.json', out)
    } finally {
      await saveResult('item9-ctrl-enter.json', out)
      await closeSession(s, 'item9')
    }
  })

  test('Item 10: Data validation dropdown list open,done,hold via UI -> save for Excel COM', async () => {
    test.setTimeout(180_000)
    const file = join(TEMP_DIR, 'saved-item10-dv.xlsx')
    const s = await openSheetsFile('item10', file, 'zh')
    const out: Record<string, unknown> = { file }
    try {
      await focusGrid(s.sheets)
      await selectRange(s.sheets, 'A1:A5')

      // Click Data tab in Ribbon
      const clickedData = await s.sheets.evaluate(() => {
        const btn = [...document.querySelectorAll('.ribbon-tabs > button')].find((el) =>
          /数据|Data/.test(el.textContent ?? ''),
        ) as HTMLElement | undefined
        if (!btn) return false
        btn.click()
        return true
      })
      out.clickedDataTab = clickedData
      await s.sheets.waitForTimeout(400)

      // Click Data Validation ribbon button
      const clickedDv = await s.sheets.evaluate(() => {
        const btn = [...document.querySelectorAll('[data-ribbon-body] button')].find((el) =>
          /数据验证|Data Validation/.test(el.textContent ?? ''),
        ) as HTMLElement | undefined
        if (!btn) return false
        btn.click()
        return true
      })
      out.clickedDvButton = clickedDv
      await s.sheets.waitForTimeout(700)

      // Inspect sidebar panel and click "新建规则" / "Add rule"
      const addBtn = s.sheets.locator('button').filter({ hasText: /新建规则|添加规则|Add Rule|Add rule/ }).first()
      out.addRuleBtnCount = await addBtn.count()
      if (await addBtn.count()) {
        await addBtn.click()
        out.addRuleClicked = true
        await s.sheets.waitForTimeout(700)
      } else {
        out.addRuleClicked = false
      }

      // Switch "条件类型" from default "数字" to Dropdown List ("单选" / "下拉菜单" / "Dropdown")
      if (out.addRuleClicked) {
        const typeSelect = s.sheets.locator('button, [role="combobox"], div').filter({ hasText: /^数字$/ }).last()
        out.typeSelectFound = await typeSelect.count()
        if (await typeSelect.count()) {
          await typeSelect.click()
          await s.sheets.waitForTimeout(350)
          const listOpt = s.sheets.locator('[role="option"], [role="menuitem"], div, li').filter({ hasText: /^(单选|下拉菜单|下拉列表|Dropdown|List)$/ }).first()
          out.listOptionFound = await listOpt.count()
          if (await listOpt.count()) {
            await listOpt.click()
            await s.sheets.waitForTimeout(450)
          }
        }
      }

      // Locate Univer's right-side DV panel after switching to List/Dropdown
      const panelInfo = await s.sheets.evaluate(() => {
        const confirm = [...document.querySelectorAll('button')].find((b) =>
          /^(确认|确定|Done|Confirm|OK)$/.test(b.textContent?.trim() ?? ''),
        )
        let container: HTMLElement | null = confirm?.parentElement ?? null
        while (container && container.parentElement && container.getBoundingClientRect().height < 350) {
          container = container.parentElement
        }
        const root = container ?? document.body
        return {
          foundContainer: Boolean(container),
          text: (root.innerText ?? '').slice(0, 800),
          inputs: [...root.querySelectorAll('input, textarea')].map((el, idx) => {
            const inp = el as HTMLInputElement
            const r = inp.getBoundingClientRect()
            return {
              idx,
              tag: el.tagName,
              type: inp.type,
              value: inp.value,
              placeholder: inp.placeholder,
              x: Math.round(r.x),
              y: Math.round(r.y),
              visible: r.width > 0 && r.height > 0,
            }
          }),
          buttons: [...root.querySelectorAll('button')].map((b) => b.textContent?.trim()).filter(Boolean),
        }
      })
      out.panelSnapshotBefore = panelInfo

      // Fill the 3 dropdown options (exclude top search box y < 100 and range input)
      if (out.addRuleClicked) {
        const getDvOptionInputs = () =>
          s.sheets.evaluate(() => {
            const all = [...document.querySelectorAll('input')]
            return all
              .map((el, globalIdx) => {
                const r = el.getBoundingClientRect()
                return {
                  globalIdx,
                  type: el.type,
                  value: el.value,
                  placeholder: el.placeholder,
                  x: Math.round(r.x),
                  y: Math.round(r.y),
                  w: Math.round(r.width),
                  h: Math.round(r.height),
                }
              })
              .filter(
                (m) =>
                  m.w > 40 &&
                  m.h > 14 &&
                  m.x > 600 &&
                  m.y > 120 &&
                  (m.type === 'text' || m.type === '') &&
                  !/A1|Sheet/i.test(m.value),
              )
          })

        let optInputs = await getDvOptionInputs()
        out.initialDvInputs = optInputs

        if (optInputs.length > 0 && /逗号|comma/i.test(optInputs[0]!.placeholder)) {
          const inp = s.sheets.locator('input').nth(optInputs[0]!.globalIdx)
          await inp.click()
          await inp.fill('open,done,hold')
        } else {
          const items = ['open', 'done', 'hold']
          for (let i = 0; i < items.length; i++) {
            optInputs = await getDvOptionInputs()
            if (i >= optInputs.length) {
              const addOptBtn = s.sheets
                .locator('button, a, div, span')
                .filter({ hasText: /^(添加选项|添加|Add option|Add)$/ })
                .last()
              if (await addOptBtn.count()) {
                await addOptBtn.click()
                await s.sheets.waitForTimeout(250)
              }
              optInputs = await getDvOptionInputs()
            }
            if (optInputs[i]) {
              const inp = s.sheets.locator('input').nth(optInputs[i]!.globalIdx)
              await inp.click()
              await inp.fill(items[i]!)
              await s.sheets.waitForTimeout(150)
            }
          }
        }
        out.finalDvInputs = await getDvOptionInputs()

        const confirmBtn = s.sheets.locator('button').filter({ hasText: /^(确认|确定|完成|Done|Confirm|OK)$/ }).last()
        out.confirmBtnCount = await confirmBtn.count()
        if (await confirmBtn.count()) {
          await confirmBtn.click()
          await settle(s.sheets, 800)
        }
      }

      // Read back DV rules from Univer API
      out.univerDvRules = await uv(
        s.sheets,
        `
        try {
          const rules = ws.getDataValidations?.() ?? []
          return rules.map((r) => ({
            type: r.getCriteriaType?.(),
            values: r.getCriteriaValues?.(),
            ranges: r.getRanges?.().map((rg) => rg.getA1Notation?.()),
          }))
        } catch (e) { return { err: String(e) } }
        `,
      )

      out.saved = await saveExistingWorkbook(s)

      // Also inspect saved sheet1.xml dataValidation tag
      const buf = await readFile(file)
      const zip = await JSZip.loadAsync(buf)
      const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      const dvMatch = xml.match(/<dataValidations[\s\S]*?<\/dataValidations>/)
      out.savedXmlDv = dvMatch ? dvMatch[0] : null

      await saveResult('item10-dv.json', out)
    } finally {
      await saveResult('item10-dv.json', out)
      await closeSession(s, 'item10')
    }
  })

  test('Item 11: Input & save fidelity (TRUE, false, 18-digit, apostrophe, #N/A, #n/a, Alt+Enter)', async () => {
    test.setTimeout(180_000)
    const file = join(TEMP_DIR, 'saved-item11-input.xlsx')
    const s = await openSheetsFile('item11', file, 'zh')
    const out: Record<string, unknown> = { file }
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'A1', 'TRUE')
      await typeIntoCell(s.sheets, 'A2', 'false')
      await typeIntoCell(s.sheets, 'A3', '123456789012345678')
      await typeIntoCell(s.sheets, 'A4', "'123456789012345678")
      await typeIntoCell(s.sheets, 'A5', '#N/A')
      await typeIntoCell(s.sheets, 'A6', '#n/a')
      await typeIntoCell(s.sheets, 'A7', "'#N/A")

      // A8: line1 + Alt+Enter + line2
      await selectRange(s.sheets, 'A8')
      await s.sheets.keyboard.type('line1', { delay: 30 })
      await s.sheets.waitForTimeout(100)
      await s.sheets.keyboard.press('Alt+Enter')
      await s.sheets.waitForTimeout(150)
      await s.sheets.keyboard.type('line2', { delay: 30 })
      await s.sheets.waitForTimeout(100)
      await s.sheets.keyboard.press('Enter')
      await settle(s.sheets, 700)

      const cells: Record<string, unknown> = {}
      for (let i = 1; i <= 8; i++) {
        cells[`A${i}`] = await inspectCell(s.sheets, `A${i}`)
      }
      out.mifolioCells = cells
      out.saved = await saveExistingWorkbook(s)
      await saveResult('item11-input.json', out)
    } finally {
      await saveResult('item11-input.json', out)
      await closeSession(s, 'item11')
    }
  })

  test('Item 12: Locale data types (zh UI + en UI)', async () => {
    test.setTimeout(240_000)
    const out: Record<string, unknown> = {}

    // Part A: zh UI
    const fileZh = join(TEMP_DIR, 'work-item12-zh.xlsx')
    const sZh = await openSheetsFile('item12-zh', fileZh, 'zh')
    try {
      await focusGrid(sZh.sheets)
      const casesZh: [string, string][] = [
        ['A1', '2024年3月5日'],
        ['A2', '3月5日'],
        ['A3', '1 1/2'],
        ['A4', '0 1/2'],
        ['A5', '3/5/2024'],
        ['A6', '1/2/3'],
        ['A7', 'Mar-24'],
        ['A8', '24:00'],
        ['A9', '25:00'],
        ['A10', '$1,234.5'],
        ['A11', '$-5'],
        ['A12', '¥100'],
      ]
      for (const [ref, text] of casesZh) {
        await typeIntoCell(sZh.sheets, ref, text)
      }
      // Put 99999999999 in a narrow column (B1, width 64px / ~8 chars)
      await uv(sZh.sheets, `ws.setColumnWidths(1, 1, 64)`)
      await typeIntoCell(sZh.sheets, 'B1', '99999999999')
      await settle(sZh.sheets, 700)

      const zhResults: Record<string, unknown> = {}
      for (const [ref, text] of casesZh) {
        zhResults[`${ref}_${text}`] = await inspectCell(sZh.sheets, ref)
      }
      zhResults['B1_99999999999_narrow64px'] = await inspectCell(sZh.sheets, 'B1')
      // Also test at default column width in C1
      const defaultColW = await uv<number>(sZh.sheets, `return ws.getColumnWidth(2)`)
      await typeIntoCell(sZh.sheets, 'C1', '99999999999')
      zhResults[`C1_99999999999_defaultW${defaultColW}`] = await inspectCell(sZh.sheets, 'C1')
      out.zh = zhResults
    } finally {
      await closeSession(sZh, 'item12-zh')
    }

    // Part B: en-US region + en UI (OS region drives date order, matching Excel)
    const fileEn = join(TEMP_DIR, 'work-item12-en.xlsx')
    const sEn = await openSheetsFile('item12-en', fileEn, 'en', { MIFOLIO_NUMBER_LOCALE: 'en-US' })
    try {
      await focusGrid(sEn.sheets)
      await typeIntoCell(sEn.sheets, 'A1', '3/5/2024')
      await settle(sEn.sheets, 600)
      out.enUsRegion = { 'A1_3/5/2024': await inspectCell(sEn.sheets, 'A1') }
    } finally {
      await saveResult('item12-locale.json', out)
      await closeSession(sEn, 'item12-en')
    }
  })

  test('Item 13: =HYPERLINK("https://example.com","link") raw value & saved cache (no \\r\\n)', async () => {
    test.setTimeout(150_000)
    const file = join(TEMP_DIR, 'saved-item13-hyperlink.xlsx')
    const s = await openSheetsFile('item13', file, 'zh')
    const out: Record<string, unknown> = { file }
    try {
      await focusGrid(s.sheets)
      await typeIntoCell(s.sheets, 'A1', '=HYPERLINK("https://example.com","link")')
      await settle(s.sheets, 800)
      out.A1 = await inspectCell(s.sheets, 'A1')
      out.getRawValue = await uv(s.sheets, `return ws.getRange('A1').getRawValue?.() ?? ws.getRange('A1').getRawValues?.()?.[0]?.[0] ?? null`)
      out.saved = await saveExistingWorkbook(s)

      const buf = await readFile(file)
      const zip = await JSZip.loadAsync(buf)
      const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      const a1Match = xml.match(/<c r="A1"[^>]*>[\s\S]*?<\/c>/)
      out.savedXmlA1 = a1Match ? a1Match[0] : null

      await saveResult('item13-hyperlink.json', out)
    } finally {
      await saveResult('item13-hyperlink.json', out)
      await closeSession(s, 'item13')
    }
  })

  test('Item 14: New blank workbook in zh UI (toolbar 等线 11, default row height ~14pt, save for Excel COM)', async () => {
    test.setTimeout(180_000)
    const saveDir = join(TEMP_DIR, 'item14-save')
    const targetSavePath = join(saveDir, 'saved-item14-blank-zh.xlsx')
    const s = await openNewBlankSheets('item14', 'zh', saveDir, targetSavePath)
    const out: Record<string, unknown> = { saveDir, targetSavePath }
    try {
      await focusGrid(s.sheets)
      await settle(s.sheets, 800)

      // Read toolbar font family & font size
      out.toolbarFont = await s.sheets.evaluate(() => {
        const famInput = document.querySelector('.font-name input, .select-like.font-name input, [aria-label="Font family"] input') as HTMLInputElement | null
        const sizeInput = document.querySelector('.font-size input, .select-like.font-size input, [aria-label="Font size"] input') as HTMLInputElement | null
        const famEl = document.querySelector('.select-like.font-name') as HTMLElement | null
        const sizeEl = document.querySelector('.select-like.font-size') as HTMLElement | null
        return {
          familyInput: famInput?.value ?? null,
          familyText: famEl?.innerText?.trim() ?? null,
          sizeInput: sizeInput?.value ?? null,
          sizeText: sizeEl?.innerText?.trim() ?? null,
        }
      })

      // Read default row height from Univer
      out.gridMetrics = await uv(
        s.sheets,
        `
        const snap = wb.getSnapshot?.()
        const shId = ws.getSheetId()
        const shSnap = snap?.sheets?.[shId]
        return {
          row0Height: ws.getRowHeight?.(0) ?? null,
          row1Height: ws.getRowHeight?.(1) ?? null,
          defaultRowHeight: shSnap?.defaultRowHeight ?? null,
          defaultStyle: snap?.styles ? Object.keys(snap.styles).length : null,
          workbookDefaultStyle: snap?.defaultStyle ?? null,
          a1Style: ws.getRange('A1').getCellStyleData?.() ?? null,
        }
        `,
      )

      // Trigger Save As (menu:action save-as -> intercepted dialog returns targetSavePath)
      // Fallback: if still unsaved after 4s, type into C5 (leaving A1 untouched) and Save
      await s.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save-as')
      })

      let savedFile: string | null = null
      const checkDir = async (ms: number): Promise<string | null> => {
        const deadline = Date.now() + ms
        while (Date.now() < deadline) {
          await new Promise((r) => setTimeout(r, 400))
          const files = (await readdir(saveDir)).filter((f) => f.endsWith('.xlsx'))
          if (files.length > 0) {
            await new Promise((r) => setTimeout(r, 1_500))
            return join(saveDir, files[0]!)
          }
        }
        return null
      }
      savedFile = await checkDir(6_000)
      if (!savedFile) {
        await typeIntoCell(s.sheets, 'C5', 'x')
        await s.app.evaluate(({ webContents }) => {
          const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
          wc?.send('menu:action', 'save')
        })
        savedFile = await checkDir(15_000)
      }
      out.savedFile = savedFile
      out.statusAfterSave = await getStatusText(s.sheets)

      await saveResult('item14-blank-zh.json', out)
    } finally {
      await saveResult('item14-blank-zh.json', out)
      await closeSession(s, 'item14')
    }
  })
})
