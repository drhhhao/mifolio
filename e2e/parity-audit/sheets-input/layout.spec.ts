import { test } from '@playwright/test'
import JSZip from 'jszip'
import { existsSync } from 'node:fs'
import { mkdtemp, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Recorder, attempt, cell, cellPoint, clickSelect, closeSession, onSheet, openBlankWorkbook, overlays, press, snap, state, typeText } from './harness'
import type { Session } from './harness'

test.describe('sheets-input: sizes, status bar, formula bar, saved defaults', () => {
  test('default sizes, autofit, wrap, status bar', async () => {
    test.setTimeout(180_000)
    const rec = new Recorder('layout.json')
    let s: Session | undefined
    try {
      s = await openBlankWorkbook('layout')
      const k = s
      await attempt(rec, 'defaults', async () => ({
        excel: 'zh-CN Excel 2024 COM: StandardFont 等线 11, ColumnWidth 8.08 chars = 52pt (69.3px@96dpi), RowHeight 14pt (18.67px)',
        mifolio: await onSheet(k, `const ws = sheet.getSheet(); const st = sheet.getRange('A1').getCellStyle?.(); return { colWidthPx: sheet.getColumnWidth(0), rowHeightPx: sheet.getRowHeight(0), defaultStyle: sheet.getDefaultStyle?.(), fontFamily: sheet.getRange('A1').getFontFamily?.(), fontSize: sheet.getRange('A1').getFontSize?.(), maxRows: sheet.getMaxRows(), maxCols: sheet.getMaxColumns(), sheetName: sheet.getSheetName() }`),
      }))
      await attempt(rec, 'TRUE display', async () => {
        await clickSelect(k, 'A1')
        await typeText(k, 'true')
        await press(k, 'Enter')
        await snap(k, 'layout-true')
        return { excel: 'TRUE centered (bool)', A1: await cell(k, 'A1') }
      })
      await attempt(rec, 'double-click column boundary autofit', async () => {
        await onSheet(k, `await sheet.getRange('B3').setValue('a fairly long piece of text here'); return 1`)
        const w0 = await onSheet<number>(k, `return sheet.getColumnWidth(1)`)
        const p = await cellPoint(k, 'B1')
        const x = k.grid.x + 46 + (await onSheet<number>(k, `return sheet.getColumnWidth(0) + sheet.getColumnWidth(1)`))
        await k.sheets.mouse.dblclick(x, k.grid.y + 12)
        await k.sheets.waitForTimeout(500)
        const w1 = await onSheet<number>(k, `return sheet.getColumnWidth(1)`)
        return { excel: 'COM AutoFit on same text: 24.92 chars (~179pt?) column widens to fit', widthBefore: w0, widthAfter: w1, p }
      })
      await attempt(rec, 'wrap text then type long text: row height grows', async () => {
        await onSheet(k, `sheet.getRange('D5').setWrap(true); return 1`)
        const h0 = await onSheet<number>(k, `return sheet.getRowHeight(4)`)
        await clickSelect(k, 'D5')
        await typeText(k, 'line one is long enough to wrap around several times in a narrow column')
        await press(k, 'Enter')
        await k.sheets.waitForTimeout(400)
        const h1 = await onSheet<number>(k, `return sheet.getRowHeight(4)`)
        return { excel: 'COM: 14pt -> 126pt (9 lines) at default width', rowHeightBefore: h0, rowHeightAfter: h1 }
      })
      await attempt(rec, 'font size up grows row height', async () => {
        await onSheet(k, `await sheet.getRange('F7').setValue('Big'); return 1`)
        const h0 = await onSheet<number>(k, `return sheet.getRowHeight(6)`)
        await clickSelect(k, 'F7')
        await press(k, 'Control+Shift+Period', 'Control+Shift+Period', 'Control+Shift+Period', 'Control+Shift+Period')
        await k.sheets.waitForTimeout(400)
        const h1 = await onSheet<number>(k, `return sheet.getRowHeight(6)`)
        return { excel: 'Ctrl+Shift+> steps 11->12->14->16->18, row auto-grows', fontSize: (await cell(k, 'F7')).style, rowHeightBefore: h0, rowHeightAfter: h1 }
      })
      await attempt(rec, 'typing a long number into default-width column', async () => {
        await clickSelect(k, 'H2')
        await typeText(k, '2026/12/25')
        await press(k, 'Enter')
        await clickSelect(k, 'I2')
        await typeText(k, '$1,234,567.89')
        await press(k, 'Enter')
        await k.sheets.waitForTimeout(300)
        const w = await onSheet<unknown>(k, `return [sheet.getColumnWidth(7), sheet.getColumnWidth(8)]`)
        await snap(k, 'layout-long-number')
        return { excel: 'see excel-probe3: Excel auto-widens the column for formatted numbers/dates typed in', widths: w, H2: await cell(k, 'H2'), I2: await cell(k, 'I2') }
      })
      // status bar
      await onSheet(k, `await sheet.getRange('K2').setValue(1); await sheet.getRange('K3').setValue(2); await sheet.getRange('K4').setValue('x'); await sheet.getRange('K6').setValue('y'); await sheet.getRange('K7').setValue('z'); return 1`)
      const stats = async (ref: string) => {
        await clickSelect(k, ref)
        await k.sheets.waitForTimeout(400)
        const full = await k.sheets.evaluate(() => (document.querySelector('.status-bar') as HTMLElement | null)?.innerText?.replace(/\s+/g, ' ') ?? null)
        const any = await k.sheets.evaluate(() => {
          const hits: string[] = []
          for (const el of document.querySelectorAll('footer *, [class*="statistic"], [class*="status"] *')) {
            const t = (el as HTMLElement).innerText
            if (t && /求和|平均|计数|最小|最大|Sum|Average|Count/.test(t) && t.length < 120) hits.push(t.replace(/\s+/g, ' '))
          }
          return [...new Set(hits)].slice(0, 8)
        })
        return { statusBar: full, statsNodes: any }
      }
      await attempt(rec, 'status bar: K2:K4 (1,2,x)', async () => ({ excel: '平均值: 1.5  计数: 3  求和: 3', ...(await stats('K2:K4')) }))
      await attempt(rec, 'status bar: single number K2', async () => ({ excel: 'no aggregates for a single cell', ...(await stats('K2')) }))
      await attempt(rec, 'status bar: text only K6:K7', async () => ({ excel: '计数: 2 only', ...(await stats('K6:K7')) }))
      await attempt(rec, 'status bar: K2:K3 + empty K5 span K2:K5', async () => ({ excel: '平均值: 1.5  计数: 3  求和: 3', ...(await stats('K2:K5')) }))
      await attempt(rec, 'formula bar display for typed values', async () => {
        const out: Record<string, unknown> = {}
        for (const [ref, text] of [['M2', '1/2'], ['M3', '12:30'], ['M4', '9:05'], ['M5', '1 1/2'], ['M6', '10%'], ['M7', '1:2:3 PM'], ['M8', '2024/3/5 14:30']] as const) {
          await clickSelect(k, ref)
          await typeText(k, text)
          await press(k, 'Enter')
          await clickSelect(k, ref)
          const c = await cell(k, ref)
          out[text] = { formulaBar: (await state(k)).formulaBar, display: c.display, numFmt: c.numFmt, raw: c.raw }
        }
        return { excel: { '1/2': 'bar 2026/1/2', '12:30': 'bar 12:30:00', '9:05': 'h:mm -> 9:05, bar 9:05:00', '10%': 'bar 10%', '1:2:3 PM': 'bar 13:02:03', '2024/3/5 14:30': 'yyyy/m/d h:mm, bar 2024/3/5 14:30:00' }, out }
      })
      await attempt(rec, 'name box during range selection', async () => {
        await clickSelect(k, 'B2:D4')
        return { excel: 'name box shows active cell B2 (not B2:D4)', nameBox: (await state(k)).nameBox }
      })
      await attempt(rec, 'status mode labels', async () => {
        await clickSelect(k, 'P2')
        const ready = (await state(k)).mode
        await typeText(k, '=')
        const enter = (await state(k)).mode
        await press(k, 'ArrowDown')
        const point = (await state(k)).mode
        await press(k, 'F2')
        const edit = (await state(k)).mode
        await press(k, 'Escape')
        return { excel: '就绪 / 输入 / 点 / 编辑', ready, enter, point, edit }
      })
      await attempt(rec, 'overlays sanity', async () => ({ ov: (await overlays(k)).slice(0, 3) }))
    } finally {
      await rec.flush()
      await closeSession(s, 'layout')
    }
  })

  test('saved defaults of a blank workbook (sheetFormatPr, fonts)', async () => {
    const rec = new Recorder('layout-save.json')
    let s: Session | undefined
    try {
      s = await openBlankWorkbook('layout-save')
      const k = s
      const dir = await mkdtemp(join(tmpdir(), 'mifolio-parity-input-save-'))
      const target = join(dir, 'blank-saved.xlsx')
      await k.app.evaluate(({ dialog }, t) => {
        dialog.showSaveDialog = (async () => ({ canceled: false, filePath: t })) as typeof dialog.showSaveDialog
      }, target)
      await clickSelect(k, 'A1')
      await typeText(k, 'x')
      await press(k, 'Enter')
      await clickSelect(k, 'B2')
      await typeText(k, 'a')
      await press(k, 'Alt+Enter')
      await typeText(k, 'b')
      await press(k, 'Enter')
      await clickSelect(k, 'C3')
      await typeText(k, '=1/0')
      await press(k, 'Enter')
      await clickSelect(k, 'C4')
      await typeText(k, 'TRUE')
      await press(k, 'Enter')
      await k.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      for (let i = 0; i < 40 && !existsSync(target); i++) await k.sheets.waitForTimeout(250)
      await k.sheets.waitForTimeout(800)
      await attempt(rec, 'saved xml', async () => {
        const zip = await JSZip.loadAsync(await readFile(target))
        const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
        const styles = (await zip.file('xl/styles.xml')?.async('string')) ?? ''
        return {
          excel: 'Excel zh-CN blank: <sheetFormatPr defaultRowHeight="14"/>, font 等线 11; Alt+Enter cell gets wrapText; error/bool cells carry no alignment',
          sheetFormatPr: sheet.match(/<sheetFormatPr[^>]*>/)?.[0] ?? null,
          cols: sheet.match(/<cols>.*?<\/cols>/)?.[0] ?? null,
          rows: [...sheet.matchAll(/<row [^>]*>/g)].map((m) => m[0]).slice(0, 5),
          cells: [...sheet.matchAll(/<c [^>]*>(?:.*?)<\/c>|<c [^/]*\/>/g)].map((m) => m[0]).slice(0, 8),
          fonts: styles.match(/<fonts[^>]*>.*?<\/fonts>/)?.[0]?.slice(0, 400) ?? null,
          cellXfs: styles.match(/<cellXfs[^>]*>.*?<\/cellXfs>/)?.[0]?.slice(0, 800) ?? null,
        }
      })
    } finally {
      await rec.flush()
      await closeSession(s, 'layout-save')
    }
  })
})
