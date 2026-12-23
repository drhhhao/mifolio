/**
 * Shared helpers for the sheets-data parity audit (Excel <-> Mifolio Sheets).
 * Silent E2E only: MIFOLIO_E2E_SILENT=1, CDP input, capturePage() screenshots.
 * Records actual behavior to e2e/parity-audit/results/sheets-data/*.json.
 */
import type { ElectronApplication, Page } from '@playwright/test'
import { copyFile, mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from '../../helpers'

process.env.MIFOLIO_DEBUG_HOOKS = '1'
process.env.MIFOLIO_E2E_SILENT = '1'

export const RESULTS = resolve(__dirname, '../results/sheets-data')
export const CASES = resolve(__dirname, 'cases')
export const TMP = 'C:/Users/Administrator/AppData/Local/Temp/parity/sheets-data'
export const SHOTS = join(RESULTS, 'shots')

export interface Tsv {
  cat: string
  f: string
  flag: string
}

export async function readTsv(name: string): Promise<Tsv[]> {
  const text = await readFile(join(CASES, name), 'utf8')
  return text
    .split(/\r?\n/)
    .filter((l) => l.trim())
    .map((l) => {
      const [cat, f, flag] = l.split('\t')
      return { cat: cat!, f: f!, flag: flag ?? '' }
    })
}

export async function saveJson(name: string, data: unknown): Promise<void> {
  await mkdir(RESULTS, { recursive: true })
  await writeFile(join(RESULTS, name), JSON.stringify(data, null, 2), 'utf8')
}

export interface Session {
  launched: LaunchedApp
  app: ElectronApplication
  sheets: Page
  file: string
}

/** copy `source` (default blank.xlsx made by Excel) to a scratch path and open it silently */
export async function openWorkbook(
  tag: string,
  source = join(TMP, 'blank.xlsx'),
  lang = 'zh-CN',
): Promise<Session> {
  const scratch = await mkdtemp(join(tmpdir(), `parity-sd-${tag}-`))
  const file = join(scratch, `${tag}.xlsx`)
  await copyFile(source, file)
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    // never let a Ctrl+S on a new document land in the user's real Documents folder
    settings: { lang, defaultSaveDir: scratch },
    videoDir: `parity-sheets-data-${tag}`,
    openFile: file,
    env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1' },
  })
  const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
  await sheets.waitForSelector('[data-ribbon-body]', { timeout: 30_000 })
  await sheets.waitForFunction(() => Boolean((window as any).__mifolioDebug?.univerAPI?.getActiveWorkbook?.()), null, {
    timeout: 30_000,
  })
  await sheets.waitForTimeout(1_500)
  return { launched, app: launched.app, sheets, file }
}

export async function closeSession(s: Session, tag: string): Promise<void> {
  await closeAndSaveVideo(s.launched, `parity-sheets-data-${tag}`)
}

export async function snap(app: ElectronApplication, filename: string): Promise<void> {
  await mkdir(SHOTS, { recursive: true })
  const base64 = await Promise.race([
    app
      .evaluate(async ({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        if (!wc) return null
        const img = await wc.capturePage()
        if (img.isEmpty()) return null
        return img.toPNG().toString('base64')
      })
      .catch(() => null),
    new Promise<null>((r) => setTimeout(() => r(null), 6_000)),
  ])
  if (typeof base64 === 'string' && base64.length > 0) {
    await writeFile(join(SHOTS, filename), Buffer.from(base64, 'base64'))
  }
}

/** File > Save routed like the app menu; waits until the file changed and its size is stable for 3 s */
export async function saveWorkbook(s: Session): Promise<boolean> {
  const { statSync } = await import('node:fs')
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
      if (st.size !== lastSize) { lastSize = st.size; stableSince = Date.now(); continue }
      if (Date.now() - stableSince > 3_000) return true
    } catch {
      /* mid-write */
    }
  }
  return changed
}

/** run a function in the page with `api` = univerAPI, `wb` = active workbook, `ws` = active sheet */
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

/** wait until the formula engine is idle (polls a stable snapshot) */
export async function settle(page: Page, ms = 800): Promise<void> {
  await page
    .evaluate(async () => {
      const api = (window as any).__mifolioDebug.univerAPI
      try {
        await api.getFormula?.().whenComputingCompleteAsync?.(15_000)
      } catch {
        /* older facade */
      }
    })
    .catch(() => {})
  await page.waitForTimeout(ms)
}

/** seed the shared data block (same as common.ps1 Seed) */
export async function seed(page: Page): Promise<void> {
  await uv(
    page,
    `
    const S = (v) => ({ v, t: 1 })
    const N = (v) => ({ v, t: 2 })
    const B = (v) => ({ v: v ? 1 : 0, t: 3 })
    const names = ['Apple','banana','Cherry','apple','Date','苹果','香蕉','橙子',null,'Egg']
    const qty = [10,20,30,40,50,60,70,80,null,100]
    const price = [1.5,2.25,3,-4,0,2.5,-2.5,0.1,0.2,1234.5678]
    const dates = [45306,45338,45367,45398,45428,45459,45489,45520,45551,45581]
    const cat = ['x','y','x','z','y','x','x*','?y','x','y']
    const mixed = [S('1'), N(2), S('abc'), B(true), B(false), null, S(' 3 '), S('1e3'), S('2024-01-01'), S('ABC')]
    const rows = [['Name','Qty','Price','Date','Mixed','Cat','Score','Grade'].map(S)]
    const g = [0,50,100,200,500], h = ['F','D','C','B','A']
    for (let i = 0; i < 10; i++) {
      rows.push([
        names[i] == null ? null : S(names[i]),
        qty[i] == null ? null : N(qty[i]),
        N(price[i]),
        N(dates[i]),
        mixed[i],
        S(cat[i]),
        i < 5 ? N(g[i]) : null,
        i < 5 ? S(h[i]) : null,
      ])
    }
    const cells = rows.map((r) => r.map((c) => c ?? { v: null }))
    await ws.getRange(0, 0, 11, 8).setValues(cells)
    await ws.getRange(1, 3, 10, 1).setNumberFormat?.('yyyy-mm-dd')
    `,
  )
}

export const ERRORS = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#GETTING_DATA', '#CONNECT!', '#BLOCKED!', '#UNKNOWN!', '#FIELD!', '#BUSY!']

/** normalize a cell value for comparison */
export function norm(v: unknown): unknown {
  if (v === undefined || v === '') return null
  return v
}

export function sameValue(a: unknown, b: unknown): 'exact' | 'close' | 'diff' {
  a = norm(a)
  b = norm(b)
  if (a === b) return 'exact'
  if (typeof a === 'number' && typeof b === 'number') {
    if (Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b))) return 'close'
  }
  if (typeof a === 'boolean' && (b === 'TRUE' || b === 'FALSE')) return a === (b === 'TRUE') ? 'close' : 'diff'
  if (typeof b === 'boolean' && (a === 'TRUE' || a === 'FALSE')) return b === (a === 'TRUE') ? 'close' : 'diff'
  if (typeof a === 'string' && typeof b === 'string' && a.trim() === b.trim()) return 'close'
  return 'diff'
}

export function colLetter(c: number): string {
  let s = ''
  c += 1
  while (c > 0) {
    const m = (c - 1) % 26
    s = String.fromCharCode(65 + m) + s
    c = Math.floor((c - 1) / 26)
  }
  return s
}

/** grid canvas box for mouse ops */
export async function gridBox(page: Page): Promise<{ x: number; y: number; width: number; height: number }> {
  const box = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('#univer-container canvas, canvas')) {
      const r = canvas.getBoundingClientRect()
      if (r.width > 400 && r.height > 200) return { x: r.x, y: r.y, width: r.width, height: r.height }
    }
    return null
  })
  if (!box) throw new Error('grid canvas not found')
  return box
}

export async function focusGrid(page: Page): Promise<void> {
  const b = await gridBox(page)
  await page.mouse.click(b.x + 46 + 40, b.y + 24 + 12)
  await page.waitForTimeout(250)
}

export async function activate(page: Page, a1: string): Promise<void> {
  await uv(page, `ws.getRange(arg).activate()`, a1)
  await page.waitForTimeout(120)
}

export async function cellRect(page: Page, a1: string): Promise<{ x: number; y: number; width: number; height: number }> {
  return uv(page, `return ws.getRange(arg).getCellRect()`, a1)
}

export async function readBlock(page: Page, a1: string): Promise<{ v: unknown[][]; d: string[][]; f: string[][] }> {
  return uv(
    page,
    `const r = ws.getRange(arg); return { v: r.getValues(), d: r.getDisplayValues ? r.getDisplayValues() : [], f: r.getFormulas() }`,
    a1,
  )
}
