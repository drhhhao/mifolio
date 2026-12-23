import type { ElectronApplication, Page } from '@playwright/test'
import { statSync } from 'node:fs'
import { mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from '../../../helpers'

export const TEMP_DIR = 'C:/Users/Administrator/AppData/Local/Temp/parity/verify-phase1/sheets'
export const RESULTS_DIR = join(TEMP_DIR, 'results')

export interface Session {
  launched: LaunchedApp
  app: ElectronApplication
  page: Page
  sheets: Page
  file?: string
}

export async function stubNativeDialogs(
  app: ElectronApplication,
  saveDialogPath?: string,
): Promise<void> {
  await app.evaluate(
    ({ dialog }, targetPath) => {
      dialog.showSaveDialog = (async () => ({
        canceled: !targetPath,
        filePath: targetPath ?? undefined,
      })) as typeof dialog.showSaveDialog
      dialog.showSaveDialogSync = (() => targetPath ?? undefined) as typeof dialog.showSaveDialogSync
      dialog.showOpenDialog = (async () => ({
        canceled: true,
        filePaths: [],
      })) as typeof dialog.showOpenDialog
      dialog.showOpenDialogSync = (() => undefined) as typeof dialog.showOpenDialogSync
      dialog.showMessageBox = (async () => ({
        response: 0,
        checkboxChecked: false,
      })) as typeof dialog.showMessageBox
      dialog.showMessageBoxSync = (() => 0) as typeof dialog.showMessageBoxSync
      dialog.showErrorBox = (() => {}) as typeof dialog.showErrorBox
    },
    saveDialogPath ?? null,
  )
}

export async function openSheetsFile(
  tag: string,
  filePath: string,
  lang = 'zh',
  extraEnv?: Record<string, string>,
): Promise<Session> {
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    settings: { lang, defaultSaveDir: TEMP_DIR },
    videoDir: `verify-phase1-sheets-${tag}`,
    openFile: filePath,
    env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1', ...(extraEnv ?? {}) },
  })
  await stubNativeDialogs(launched.app)
  const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
  await sheets.waitForSelector('[data-ribbon-body]', { timeout: 30_000 })
  await sheets.waitForFunction(
    () => Boolean((window as any).__mifolioDebug?.univerAPI?.getActiveWorkbook?.()),
    null,
    { timeout: 30_000 },
  )
  await sheets.waitForTimeout(1_500)
  return { launched, app: launched.app, page: launched.page, sheets, file: filePath }
}

export async function openNewBlankSheets(
  tag: string,
  lang = 'zh',
  saveDir = TEMP_DIR,
  saveDialogPath?: string,
): Promise<Session> {
  await mkdir(saveDir, { recursive: true })
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    settings: { lang, defaultSaveDir: saveDir },
    videoDir: `verify-phase1-sheets-${tag}`,
    env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1' },
  })
  await stubNativeDialogs(launched.app, saveDialogPath)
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
  await sheets.waitForTimeout(1_500)
  return { launched, app: launched.app, page: launched.page, sheets }
}

export async function closeSession(s: Session | undefined, tag: string): Promise<void> {
  if (!s) return
  await closeAndSaveVideo(s.launched, `verify-phase1-sheets-${tag}`).catch(() => {})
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

export async function settle(page: Page, ms = 700): Promise<void> {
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

export async function focusGrid(page: Page): Promise<void> {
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
  await page.mouse.click(box.x + 46 + 40, box.y + 24 + 12)
  await page.waitForTimeout(250)
}

export async function selectRange(page: Page, a1: string): Promise<void> {
  await uv(page, `ws.getRange(arg).activate()`, a1)
  await page.waitForTimeout(150)
}

export async function typeIntoCell(page: Page, a1: string, text: string): Promise<void> {
  await selectRange(page, a1)
  await page.keyboard.type(text, { delay: 25 })
  await page.waitForTimeout(100)
  await page.keyboard.press('Enter')
  await settle(page, 450)
}

export async function getStatusText(page: Page): Promise<string> {
  return page.evaluate(() => {
    const a = (document.querySelector('.workbook-status') as HTMLElement | null)?.innerText?.trim() ?? ''
    const b = (document.querySelector('.status-msg') as HTMLElement | null)?.innerText?.trim() ?? ''
    return a || b
  })
}

export interface CellSnapshot {
  raw: unknown
  value: unknown
  t: unknown
  formula: string
  display: string
  numFmt: string
  wrap: unknown
  pDataStream: string | null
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
    let wrap = null
    try { wrap = r.getWrap?.() ?? null } catch { wrap = null }
    return {
      raw: rawCell?.v ?? null,
      value: r.getValue?.() ?? null,
      t: rawCell?.t ?? cellData?.t ?? null,
      formula,
      display,
      numFmt,
      wrap,
      pDataStream: rawCell?.p?.body?.dataStream ?? cellData?.p?.body?.dataStream ?? null,
    }
    `,
    a1,
  )
}

export async function saveExistingWorkbook(s: Session): Promise<boolean> {
  if (!s.file) throw new Error('Session has no file path')
  const before = statSync(s.file).mtimeMs
  await s.app.evaluate(({ webContents }) => {
    const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
    wc?.send('menu:action', 'save')
  })
  const deadline = Date.now() + 45_000
  let changed = false
  let lastSize = -1
  let stableSince = 0
  while (Date.now() < deadline) {
    await new Promise((r) => setTimeout(r, 300))
    try {
      const st = statSync(s.file)
      if (st.mtimeMs !== before) changed = true
      if (!changed) continue
      if (st.size !== lastSize) {
        lastSize = st.size
        stableSince = Date.now()
        continue
      }
      if (Date.now() - stableSince > 2_000) return true
    } catch {
      /* mid-write */
    }
  }
  return changed
}

export async function saveResult(name: string, data: unknown): Promise<void> {
  await mkdir(RESULTS_DIR, { recursive: true })
  await writeFile(join(RESULTS_DIR, name), JSON.stringify(data, null, 2), 'utf8')
}

export async function sendKeyTips(page: Page, keys: string[]): Promise<void> {
  await page.keyboard.press('Alt')
  await page.waitForTimeout(250)
  for (const k of keys) {
    await page.keyboard.press(k)
    await page.waitForTimeout(250)
  }
  await page.waitForTimeout(500)
}
