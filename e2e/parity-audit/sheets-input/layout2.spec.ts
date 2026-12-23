import { test } from '@playwright/test'
import JSZip from 'jszip'
import { existsSync } from 'node:fs'
import { copyFile, mkdir, mkdtemp, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Recorder, attempt, cell, closeSession, onSheet, openBlankWorkbook, press, select, state, typeText } from './harness'
import type { Session } from './harness'

const OFFICE_DIR = 'C:/Users/Administrator/AppData/Local/Temp/parity/sheets-input'

test('formula bar text, mode labels, name box, note keys', async () => {
  const rec = new Recorder('layout2.json')
  let s: Session | undefined
  try {
    s = await openBlankWorkbook('layout2')
    const k = s
    await attempt(rec, 'formula bar display for typed values', async () => {
      const out: Record<string, unknown> = {}
      let row = 2
      for (const text of ['1/2', '12:30', '9:05', '1 1/2', '10%', '1:2:3 PM', '2024/3/5 14:30', '$1,234.5', '1e3', '3月5日', '2024年3月5日', 'TRUE']) {
        const ref = `M${row++}`
        await select(k, ref)
        await typeText(k, text)
        await press(k, 'Enter')
        await select(k, ref)
        const c = await cell(k, ref)
        out[text] = { formulaBar: (await state(k)).formulaBar, display: c.display, numFmt: c.numFmt, raw: c.raw, t: c.t }
      }
      return {
        excel: {
          '1/2': 'bar 2026/1/2', '12:30': 'bar 12:30:00', '9:05': 'display 9:05 (h:mm), bar 9:05:00', '1 1/2': 'bar 1.5', '10%': 'bar 10%',
          '1:2:3 PM': 'bar 13:02:03', '2024/3/5 14:30': 'display 2024/3/5 14:30, bar 2024/3/5 14:30:00', '$1,234.5': 'bar 1234.5', '1e3': 'bar 1000',
          '3月5日': 'date, bar 2026/3/5', '2024年3月5日': 'date, bar 2024/3/5', TRUE: 'bar TRUE',
        },
        out,
      }
    })
    await attempt(rec, 'status mode labels', async () => {
      await select(k, 'P2')
      const ready = (await state(k)).mode
      await typeText(k, '=')
      const enter = (await state(k)).mode
      await press(k, 'ArrowDown')
      const point = (await state(k)).mode
      await press(k, 'F2')
      const edit = (await state(k)).mode
      await press(k, 'Escape')
      await select(k, 'P4')
      await typeText(k, 'abc')
      const typing = (await state(k)).mode
      await press(k, 'Escape')
      return { excel: '就绪 / 输入(=) / 点 / 编辑 ; typing text 输入', ready, enterAfterEquals: enter, point, editAfterF2: edit, typing }
    })
    await attempt(rec, 'name box shows for a range selection', async () => {
      await select(k, 'B2:D4')
      return { excel: 'B2 (active cell only)', nameBox: (await state(k)).nameBox }
    })
    const editors = () =>
      k.sheets.evaluate(() =>
        [...document.querySelectorAll('textarea, [contenteditable="true"], [class*="note"], [class*="comment"]')]
          .filter((e) => {
            const r = (e as HTMLElement).getBoundingClientRect()
            return r.width > 20 && r.height > 10 && getComputedStyle(e as HTMLElement).visibility !== 'hidden'
          })
          .map((e) => `${e.tagName}.${String((e as HTMLElement).className).slice(0, 50)}`),
      )
    await attempt(rec, 'Shift+F2 note', async () => {
      await select(k, 'A2')
      const before = await editors()
      await press(k, 'Shift+F2')
      await k.sheets.waitForTimeout(600)
      const after = await editors()
      await typeText(k, 'note text')
      await press(k, 'Escape')
      await k.sheets.waitForTimeout(300)
      const note = await onSheet<unknown>(k, `try { const n = sheet.getRange('A2').getNote?.(); return n ?? null } catch (e) { return String(e).slice(0, 80) }`)
      const a2 = await cell(k, 'A2')
      return { excel: 'note box opens on A2 with caret; typed text becomes the note', before, after, note, A2raw: a2.raw }
    })
    await attempt(rec, 'Ctrl+Shift+F2 threaded comment', async () => {
      await select(k, 'A4')
      const before = await editors()
      await press(k, 'Control+Shift+F2')
      await k.sheets.waitForTimeout(600)
      const after = await editors()
      await press(k, 'Escape')
      return { excel: 'new threaded comment card for A4', before, after }
    })
  } finally {
    await rec.flush()
    await closeSession(s, 'layout2')
  }
})

test('typed content saved and reopened by Excel', async () => {
  const rec = new Recorder('save-roundtrip.json')
  let s: Session | undefined
  try {
    s = await openBlankWorkbook('save-roundtrip')
    const k = s
    const dir = await mkdtemp(join(tmpdir(), 'mifolio-parity-input-rt-'))
    const target = join(dir, 'typed.xlsx')
    await k.app.evaluate(({ dialog }, t) => {
      dialog.showSaveDialog = (async () => ({ canceled: false, filePath: t })) as typeof dialog.showSaveDialog
    }, target)
    const entries: [string, string][] = [
      ['A1', 'TRUE'], ['A2', 'false'], ['A3', '=1>0'], ['A4', '1/2'], ['A5', '12:30'], ['A6', '10%'], ['A7', '$1,234.5'],
      ['A8', '123456789012345678'], ['A9', "'00123"], ['A10', '#N/A'], ['A11', '1e3'], ['A12', '24:00'],
    ]
    for (const [ref, text] of entries) {
      await select(k, ref)
      await typeText(k, text)
      await press(k, 'Enter')
    }
    await select(k, 'B1')
    await typeText(k, 'line1')
    await press(k, 'Alt+Enter')
    await typeText(k, 'line2')
    await press(k, 'Enter')
    await select(k, 'C1:D2')
    await press(k, 'Control+Shift+Digit7')
    await k.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })
    for (let i = 0; i < 40 && !existsSync(target); i++) await k.sheets.waitForTimeout(250)
    await k.sheets.waitForTimeout(1000)
    await attempt(rec, 'saved', async () => {
      await mkdir(OFFICE_DIR, { recursive: true })
      await copyFile(target, join(OFFICE_DIR, 'mifolio-typed.xlsx'))
      const zip = await JSZip.loadAsync(await readFile(target))
      const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      const styles = (await zip.file('xl/styles.xml')?.async('string')) ?? ''
      return {
        copiedTo: join(OFFICE_DIR, 'mifolio-typed.xlsx'),
        sheetData: sheet.match(/<sheetData>[\s\S]*<\/sheetData>/)?.[0]?.slice(0, 3000) ?? null,
        sheetFormatPr: sheet.match(/<sheetFormatPr[^>]*>/)?.[0] ?? null,
        numFmts: styles.match(/<numFmts[\s\S]*?<\/numFmts>/)?.[0] ?? null,
        cellXfs: styles.match(/<cellXfs[\s\S]*?<\/cellXfs>/)?.[0]?.slice(0, 1500) ?? null,
      }
    })
  } finally {
    await rec.flush()
    await closeSession(s, 'save-roundtrip')
  }
})
