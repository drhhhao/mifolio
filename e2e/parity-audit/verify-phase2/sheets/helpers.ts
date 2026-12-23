import type { ElectronApplication, Page } from '@playwright/test'
import { statSync } from 'node:fs'
import { mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from '../../../helpers'

export const TEMP_DIR = 'C:/Users/Administrator/AppData/Local/Temp/parity/verify-phase2/sheets'
export const RESULTS_DIR = join(TEMP_DIR, 'results')

export interface DialogRecord {
  method: string
  options: Record<string, unknown> | null
  ts: number
}

export interface DialogStubConfig {
  savePath?: string | null
  openPaths?: string[]
  messageResponse?: number
}

export interface Session {
  launched: LaunchedApp
  app: ElectronApplication
  page: Page
  sheets: Page
  file?: string
}

export async function installDialogCapture(
  app: ElectronApplication,
  config: DialogStubConfig = {},
): Promise<void> {
  await app.evaluate(({ dialog }, cfg) => {
    const g = globalThis as Record<string, unknown>
    g.__capturedDialogs = []
    g.__dialogStubConfig = {
      savePath: cfg.savePath ?? null,
      openPaths: cfg.openPaths ?? [],
      messageResponse: cfg.messageResponse ?? 0,
    }

    const record = (method: string, args: unknown[]) => {
      const opts = args.find(
        (a) => a && typeof a === 'object' && !('webContents' in (a as Record<string, unknown>)),
      )
      let cloned: Record<string, unknown> | null = null
      if (opts && typeof opts === 'object') {
        try {
          cloned = JSON.parse(JSON.stringify(opts))
        } catch {
          cloned = { raw: String(opts) }
        }
      }
      ;(g.__capturedDialogs as unknown[]).push({ method, options: cloned, ts: Date.now() })
    }

    dialog.showSaveDialog = (async (...args: unknown[]) => {
      record('showSaveDialog', args)
      const c = g.__dialogStubConfig as { savePath: string | null }
      return {
        canceled: !c.savePath,
        filePath: c.savePath ?? undefined,
      }
    }) as typeof dialog.showSaveDialog

    dialog.showSaveDialogSync = ((...args: unknown[]) => {
      record('showSaveDialogSync', args)
      const c = g.__dialogStubConfig as { savePath: string | null }
      return c.savePath ?? undefined
    }) as typeof dialog.showSaveDialogSync

    dialog.showOpenDialog = (async (...args: unknown[]) => {
      record('showOpenDialog', args)
      const c = g.__dialogStubConfig as { openPaths: string[] }
      return {
        canceled: c.openPaths.length === 0,
        filePaths: c.openPaths,
      }
    }) as typeof dialog.showOpenDialog

    dialog.showOpenDialogSync = ((...args: unknown[]) => {
      record('showOpenDialogSync', args)
      const c = g.__dialogStubConfig as { openPaths: string[] }
      return c.openPaths.length > 0 ? c.openPaths : undefined
    }) as typeof dialog.showOpenDialogSync

    dialog.showMessageBox = (async (...args: unknown[]) => {
      record('showMessageBox', args)
      const c = g.__dialogStubConfig as { messageResponse: number }
      return {
        response: c.messageResponse,
        checkboxChecked: false,
      }
    }) as typeof dialog.showMessageBox

    dialog.showMessageBoxSync = ((...args: unknown[]) => {
      record('showMessageBoxSync', args)
      const c = g.__dialogStubConfig as { messageResponse: number }
      return c.messageResponse
    }) as typeof dialog.showMessageBoxSync

    dialog.showErrorBox = ((title: string, content: string) => {
      record('showErrorBox', [{ title, content }])
    }) as typeof dialog.showErrorBox
  }, config)
}

export async function updateDialogConfig(
  app: ElectronApplication,
  config: DialogStubConfig,
): Promise<void> {
  await app.evaluate((_, cfg) => {
    const g = globalThis as Record<string, unknown>
    const prev = (g.__dialogStubConfig as Record<string, unknown>) ?? {}
    g.__dialogStubConfig = {
      ...prev,
      ...(cfg.savePath !== undefined ? { savePath: cfg.savePath } : {}),
      ...(cfg.openPaths !== undefined ? { openPaths: cfg.openPaths } : {}),
      ...(cfg.messageResponse !== undefined ? { messageResponse: cfg.messageResponse } : {}),
    }
  }, config)
}

export async function readCapturedDialogs(app: ElectronApplication): Promise<DialogRecord[]> {
  return app.evaluate(() => {
    const g = globalThis as Record<string, unknown>
    return (g.__capturedDialogs as DialogRecord[]) ?? []
  })
}

export async function clearCapturedDialogs(app: ElectronApplication): Promise<void> {
  await app.evaluate(() => {
    ;(globalThis as Record<string, unknown>).__capturedDialogs = []
  })
}

export async function openNewBlankSheets(
  tag: string,
  lang = 'zh',
  dialogConfig: DialogStubConfig = {},
  extraEnv?: Record<string, string>,
): Promise<Session> {
  await mkdir(TEMP_DIR, { recursive: true })
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    settings: { lang, defaultSaveDir: TEMP_DIR },
    videoDir: `verify-p2-sheets-${tag}`,
    env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1', ...(extraEnv ?? {}) },
  })
  await installDialogCapture(launched.app, dialogConfig)
  await launched.page.waitForTimeout(800)
  await launched.page.evaluate(() => {
    const api = (window as any).aiOffice
    if (api?.newSheet) return api.newSheet()
    const card = document.querySelectorAll('.quick-card')[1] as HTMLElement | undefined
    if (card) card.click()
  })
  const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
  await sheets.waitForSelector('[data-ribbon-body]', { timeout: 30_000 })
  await sheets.waitForFunction(
    () => Boolean((window as any).__mifolioDebug?.univerAPI?.getActiveWorkbook?.()),
    null,
    { timeout: 30_000 },
  )
  await sheets.waitForTimeout(1_200)
  return { launched, app: launched.app, page: launched.page, sheets }
}

export async function openSheetsFile(
  tag: string,
  filePath: string,
  lang = 'zh',
  dialogConfig: DialogStubConfig = {},
  extraEnv?: Record<string, string>,
): Promise<Session> {
  await mkdir(TEMP_DIR, { recursive: true })
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    settings: { lang, defaultSaveDir: TEMP_DIR },
    videoDir: `verify-p2-sheets-${tag}`,
    openFile: filePath,
    env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1', ...(extraEnv ?? {}) },
  })
  await installDialogCapture(launched.app, dialogConfig)
  const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
  await sheets.waitForSelector('[data-ribbon-body]', { timeout: 30_000 })
  await sheets.waitForFunction(
    () => Boolean((window as any).__mifolioDebug?.univerAPI?.getActiveWorkbook?.()),
    null,
    { timeout: 30_000 },
  )
  await sheets.waitForTimeout(1_200)
  return { launched, app: launched.app, page: launched.page, sheets, file: filePath }
}

export async function closeSession(s: Session | undefined, tag: string): Promise<void> {
  if (!s) return
  await closeAndSaveVideo(s.launched, `verify-p2-sheets-${tag}`).catch(() => {})
}

export async function uv<T>(page: Page, body: string, arg?: unknown): Promise<T> {
  return page.evaluate(
    async ({ body, arg }) => {
      const api = (window as any).__mifolioDebug.univerAPI
      const wb = api.getActiveWorkbook()
      const ws = wb.getActiveSheet()
      // eslint-disable-next-line no-new-func
      const fn = new Function('api', 'wb', 'ws', 'arg', `return (async () => { ${body} })()`)
      return fn(api, wb, ws, arg)
    },
    { body, arg },
  ) as Promise<T>
}

export async function settle(page: Page, ms = 500): Promise<void> {
  await page
    .evaluate(async () => {
      const api = (window as any).__mifolioDebug?.univerAPI
      try {
        await api?.getFormula?.()?.whenComputingCompleteAsync?.(15_000)
      } catch {
        /* ignore */
      }
    })
    .catch(() => {})
  await page.waitForTimeout(ms)
}

export async function getCanvasBox(page: Page): Promise<{ x: number; y: number; width: number; height: number }> {
  const box = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('#univer-container canvas, canvas')) {
      const r = canvas.getBoundingClientRect()
      if (r.width > 400 && r.height > 200) {
        return { x: r.x, y: r.y, width: r.width, height: r.height }
      }
    }
    return null
  })
  if (!box) throw new Error('Worksheet canvas not found')
  return box
}

export async function focusGrid(page: Page): Promise<void> {
  const box = await getCanvasBox(page)
  await page.mouse.click(box.x + 46 + 40, box.y + 24 + 12)
  await page.waitForTimeout(200)
}

export async function selectRange(page: Page, a1: string): Promise<void> {
  await uv(page, `ws.getRange(arg).activate()`, a1)
  await page.waitForTimeout(150)
}

export async function typeIntoCell(page: Page, a1: string, text: string): Promise<void> {
  await selectRange(page, a1)
  await page.keyboard.type(text, { delay: 20 })
  await page.waitForTimeout(100)
  await page.keyboard.press('Enter')
  await settle(page, 400)
}

export interface CellSnapshot {
  raw: unknown
  value: unknown
  t: unknown
  formula: string
  display: string
  numFmt: string
}

export async function inspectCell(page: Page, a1: string): Promise<CellSnapshot> {
  return uv<CellSnapshot>(
    page,
    `
    const r = ws.getRange(arg)
    const g = r.getRange()
    const sheet = ws.getSheet()
    const rawCell = sheet.getCellRaw(g.startRow, g.startColumn)
    const cellData = r.getCellData?.() ?? null
    let display = ''
    try { display = String(r.getDisplayValue?.() ?? '') } catch (e) { display = 'ERR:' + String(e) }
    let formula = ''
    try { formula = r.getFormula?.() || rawCell?.f || '' } catch { formula = rawCell?.f || '' }
    let numFmt = ''
    try { numFmt = String(r.getNumberFormat?.() ?? '') } catch { numFmt = '' }
    return {
      raw: rawCell?.v ?? null,
      value: r.getValue?.() ?? null,
      t: rawCell?.t ?? cellData?.t ?? null,
      formula,
      display,
      numFmt,
    }
    `,
    a1,
  )
}

export interface SelectionSnapshot {
  a1: string
  activeA1: string
  ranges: Array<{
    a1: string
    startRow: number
    endRow: number
    startColumn: number
    endColumn: number
  }>
  primary: {
    actualRow: number
    actualColumn: number
  } | null
}

export async function getSelectionInfo(page: Page): Promise<SelectionSnapshot> {
  return uv<SelectionSnapshot>(
    page,
    `
    const colLetter = (c) => {
      let s = ''
      let n = c + 1
      while (n > 0) {
        const rem = (n - 1) % 26
        s = String.fromCharCode(65 + rem) + s
        n = Math.floor((n - 1) / 26)
      }
      return s
    }
    const fmtRange = (r) => {
      const a = colLetter(r.startColumn) + (r.startRow + 1)
      const b = colLetter(r.endColumn) + (r.endRow + 1)
      return a === b ? a : a + ':' + b
    }
    const sel = ws.getSelection()
    const activeRange = sel?.getActiveRange()
    const activeCell = sel?.getCurrentCell()
    const rawSelections = ws._worksheet
      ? null
      : null
    const ranges = []
    try {
      const all = sel?.getActiveRangeList?.()?.getRanges?.() ?? []
      for (const r of all) {
        const g = r.getRange()
        ranges.push({
          a1: fmtRange(g),
          startRow: g.startRow,
          endRow: g.endRow,
          startColumn: g.startColumn,
          endColumn: g.endColumn,
        })
      }
    } catch {}
    if (ranges.length === 0 && activeRange) {
      const g = activeRange.getRange()
      ranges.push({
        a1: fmtRange(g),
        startRow: g.startRow,
        endRow: g.endRow,
        startColumn: g.startColumn,
        endColumn: g.endColumn,
      })
    }
    const g = activeRange ? activeRange.getRange() : { startRow: -1, endRow: -1, startColumn: -1, endColumn: -1 }
    const p = activeCell
      ? { actualRow: activeCell.actualRow, actualColumn: activeCell.actualColumn }
      : (g.startRow >= 0 ? { actualRow: g.startRow, actualColumn: g.startColumn } : null)
    return {
      a1: g.startRow >= 0 ? fmtRange(g) : '',
      activeA1: p ? colLetter(p.actualColumn) + (p.actualRow + 1) : '',
      ranges,
      primary: p,
    }
    `,
  )
}

export async function getStatusBarInfo(page: Page): Promise<{
  mode: string
  selectionFlag: string
  statusMsg: string
}> {
  return page.evaluate(() => ({
    mode: document.querySelector('.status-mode')?.textContent?.trim() ?? '',
    selectionFlag:
      document.querySelector('[data-testid="status-selection-mode"]')?.textContent?.trim() ?? '',
    statusMsg: document.querySelector('.status-msg')?.textContent?.trim() ?? '',
  }))
}

export async function getFormulaBarText(page: Page): Promise<string> {
  return page.evaluate(() => {
    const fb = document.querySelector('[data-u-comp="formula-bar"]')
    if (!fb) return ''
    // Prefer Univer's editor document stream via facade if accessible, or visible text
    const texts = [...fb.querySelectorAll('[contenteditable="true"], textarea, input')]
      .map((el) => (el as HTMLInputElement).value ?? el.textContent ?? '')
      .filter((s) => s.length > 0)
    if (texts.length > 0) return texts.join('').trim()
    return (fb.textContent ?? '').trim()
  })
}

export async function getCellScreenRect(
  page: Page,
  row: number,
  col: number,
): Promise<{ x: number; y: number; width: number; height: number }> {
  const rect = await uv<{ left: number; top: number; right: number; bottom: number } | null>(
    page,
    `
    try {
      const r = ws.getRange(arg.row, arg.col, 1, 1)
      if (typeof r.getCellRect === 'function') {
        const cr = r.getCellRect()
        if (cr) return { left: cr.x ?? cr.left, top: cr.y ?? cr.top, right: (cr.x ?? cr.left) + (cr.width ?? 0), bottom: (cr.y ?? cr.top) + (cr.height ?? 0) }
      }
    } catch {}
    return null
    `,
    { row, col },
  )
  const canvas = await getCanvasBox(page)
  if (rect && rect.right > rect.left && rect.bottom > rect.top) {
    // Check if coordinates are already viewport-relative or canvas-relative
    const isViewport = rect.top >= canvas.y - 2
    const x = isViewport ? rect.left : canvas.x + rect.left
    const y = isViewport ? rect.top : canvas.y + rect.top
    return { x, y, width: rect.right - rect.left, height: rect.bottom - rect.top }
  }
  // Fallback using standard Univer default header/cell metrics (46px row header, 20px col header, 73px col width, 24px row height)
  const colWidths = await uv<number[]>(
    page,
    `
    const out = []
    for (let c = 0; c <= arg.col; c++) {
      out.push(ws.getColumnWidth?.(c) ?? 73)
    }
    return out
    `,
    { col },
  )
  const rowHeights = await uv<number[]>(
    page,
    `
    const out = []
    for (let r = 0; r <= arg.row; r++) {
      out.push(ws.getRowHeight?.(r) ?? 24)
    }
    return out
    `,
    { row },
  )
  let dx = 46
  for (let c = 0; c < col; c++) dx += colWidths[c] ?? 73
  let dy = 20
  for (let r = 0; r < row; r++) dy += rowHeights[r] ?? 24
  return {
    x: canvas.x + dx,
    y: canvas.y + dy,
    width: colWidths[col] ?? 73,
    height: rowHeights[row] ?? 24,
  }
}

export async function waitForFileWritten(filePath: string, prevMtime = 0, timeoutMs = 30_000): Promise<boolean> {
  const deadline = Date.now() + timeoutMs
  let lastSize = -1
  let stableSince = 0
  while (Date.now() < deadline) {
    await new Promise((r) => setTimeout(r, 250))
    try {
      const st = statSync(filePath)
      if (st.mtimeMs <= prevMtime || st.size === 0) continue
      if (st.size !== lastSize) {
        lastSize = st.size
        stableSince = Date.now()
        continue
      }
      if (Date.now() - stableSince > 1_000) return true
    } catch {
      /* not yet created */
    }
  }
  return false
}

export async function saveResult(name: string, data: unknown): Promise<void> {
  await mkdir(RESULTS_DIR, { recursive: true })
  await writeFile(join(RESULTS_DIR, name), JSON.stringify(data, null, 2), 'utf8')
}

export async function sendKeyTips(page: Page, keys: string[], delayMs = 250): Promise<void> {
  await page.keyboard.press('Alt')
  await page.waitForTimeout(delayMs)
  for (const k of keys) {
    await page.keyboard.press(k)
    await page.waitForTimeout(delayMs)
  }
  await page.waitForTimeout(350)
}
