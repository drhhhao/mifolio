/**
 * Shared silent harness for the sheets-input parity audit.
 * Records actual Mifolio behaviour (never asserts Excel expectations).
 */
import type { ElectronApplication, Page } from '@playwright/test'
import { mkdir, mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from '../../helpers'

export const RESULTS_DIR = resolve(__dirname, '..', 'results', 'sheets-input')

export interface Session {
  launched: LaunchedApp
  app: ElectronApplication
  sheets: Page
  grid: { x: number; y: number; width: number; height: number }
}

export async function openBlankWorkbook(tag: string, lang = 'zh-CN'): Promise<Session> {
  const scratch = await mkdtemp(join(tmpdir(), 'mifolio-parity-input-'))
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    settings: { lang },
    videoDir: `parity-sheets-input-${tag}`,
    env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1' },
  })
  const { app, page } = launched
  await app.evaluate(({ app: electronApp }, dir) => {
    electronApp.setPath('documents', dir)
  }, scratch)
  await page.locator('.quick-card').nth(1).click()
  const sheets = await waitForPageWithUrl(app, '://sheets/')
  await sheets.waitForFunction(
    () =>
      Boolean(
        (window as unknown as { __mifolioDebug?: { univerAPI?: unknown } }).__mifolioDebug
          ?.univerAPI,
      ),
    null,
    { timeout: 30_000 },
  )
  await sheets.waitForSelector('[data-u-comp="defined-name"] input', { timeout: 30_000 })
  await sheets.waitForTimeout(1_500)
  const grid = await sheets.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300)
        return { x: rect.x, y: rect.y, width: rect.width, height: rect.height }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  await sheets.evaluate(installProbe)
  await sheets.mouse.click(grid.x + 46 + 40, grid.y + 24 + 10)
  await sheets.waitForTimeout(300)
  return { launched, app, sheets, grid }
}

export async function openFileWorkbook(
  tag: string,
  file: string,
  lang = 'zh-CN',
): Promise<Session> {
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    settings: { lang },
    videoDir: `parity-sheets-input-${tag}`,
    openFile: file,
    env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1' },
  })
  const { app } = launched
  const sheets = await waitForPageWithUrl(app, '://sheets/')
  await sheets.waitForFunction(
    () =>
      Boolean(
        (window as unknown as { __mifolioDebug?: { univerAPI?: unknown } }).__mifolioDebug
          ?.univerAPI,
      ),
    null,
    { timeout: 30_000 },
  )
  await sheets.waitForSelector('[data-u-comp="defined-name"] input', { timeout: 30_000 })
  await sheets.waitForTimeout(1_500)
  const grid = await sheets.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300)
        return { x: rect.x, y: rect.y, width: rect.width, height: rect.height }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  await sheets.evaluate(installProbe)
  await sheets.mouse.click(grid.x + 46 + 40, grid.y + 24 + 10)
  await sheets.waitForTimeout(300)
  return { launched, app, sheets, grid }
}

export async function closeSession(s: Session | undefined, tag: string): Promise<void> {
  if (!s) return
  await closeAndSaveVideo(s.launched, `parity-sheets-input-${tag}`).catch(() => undefined)
}

/** Installed in the page: window.__p exposes read helpers. */
function installProbe(): void {
  const w = window as unknown as Record<string, unknown>
  const api = () => (w.__mifolioDebug as { univerAPI: any }).univerAPI // eslint-disable-line @typescript-eslint/no-explicit-any
  const colName = (c: number): string => {
    let s = ''
    let n = c + 1
    while (n > 0) {
      const m = (n - 1) % 26
      s = String.fromCharCode(65 + m) + s
      n = Math.floor((n - 1) / 26)
    }
    return s
  }
  const a1 = (r: { startRow: number; endRow: number; startColumn: number; endColumn: number }) => {
    const tl = `${colName(r.startColumn)}${r.startRow + 1}`
    const br = `${colName(r.endColumn)}${r.endRow + 1}`
    return tl === br ? tl : `${tl}:${br}`
  }
  w.__p = {
    a1,
    state() {
      const wb = api().getActiveWorkbook()
      const sheet = wb.getActiveSheet()
      const sel = sheet.getSelection()
      const list = sel?.getActiveRangeList?.() ?? []
      const cur = sel?.getCurrentCell?.()
      const docText = (id: string): string | null => {
        try {
          const d = api().getUniverDoc(id)
          const ds = d?.getSnapshot?.()?.body?.dataStream as string | undefined
          return ds === undefined ? null : ds.replace(/\r\n$/, '')
        } catch {
          return null
        }
      }
      const statsEl = [
        ...document.querySelectorAll('footer, [class*="statistic"], [class*="status"]'),
      ]
        .map((e) => (e as HTMLElement).innerText)
        .filter((t) => /求和|平均|计数|Sum|Average|Count/.test(t))
      return {
        sheet: sheet.getSheetName(),
        ranges: list.map((r: { getRange(): never }) => a1(r.getRange())),
        active: cur ? `${colName(cur.actualColumn)}${cur.actualRow + 1}` : null,
        nameBox:
          (document.querySelector('[data-u-comp="defined-name"] input') as HTMLInputElement | null)
            ?.value ?? null,
        mode: document.querySelector('.status-mode')?.textContent ?? null,
        formulaBar: docText('__INTERNAL_EDITOR__DOCS_FORMULA_BAR'),
        editorText: docText('__INTERNAL_EDITOR__DOCS_NORMAL'),
        stats: statsEl.length
          ? statsEl[statsEl.length - 1].replace(/\s+/g, ' ').slice(0, 300)
          : null,
      }
    },
    cell(ref: string) {
      const sheet = api().getActiveWorkbook().getActiveSheet()
      const r = sheet.getRange(ref)
      const data = r.getCellData?.() ?? null
      let display: unknown
      try {
        display = r.getDisplayValue()
      } catch (e) {
        display = `ERR ${String(e)}`
      }
      let nf: unknown
      try {
        nf = r.getNumberFormat?.()
      } catch {
        nf = null
      }
      let raw: unknown
      let formula: unknown = null
      try {
        const g = r.getRange()
        const rc = sheet.getSheet().getCellRaw(g.startRow, g.startColumn)
        raw = rc?.v ?? null
        formula = rc?.f ?? (rc?.si ? `si:${rc.si}` : null)
      } catch {
        raw = null
      }
      try {
        formula = r.getFormula() || formula
      } catch {
        /* keep */
      }
      return {
        raw,
        formula,
        v: data?.v ?? null,
        t: data?.t ?? null,
        f: data?.f ?? null,
        si: data?.si ?? null,
        p: data?.p ? JSON.stringify(data.p.body?.dataStream ?? '') : null,
        display,
        numFmt: nf,
        style: r.getCellStyleData?.() ?? null,
      }
    },
    set(ref: string, value: string | number) {
      return api().getActiveWorkbook().getActiveSheet().getRange(ref).setValue(value)
    },
    overlays() {
      const out: string[] = []
      const sel =
        '[role="dialog"], [role="menu"], [role="listbox"], .dialog-backdrop, [class*="dialog"], [class*="popup"], [class*="panel"], [class*="dropdown"], [class*="keytip"], [class*="key-tip"]'
      for (const el of document.querySelectorAll(sel)) {
        const h = el as HTMLElement
        const r = h.getBoundingClientRect()
        if (r.width < 2 || r.height < 2) continue
        const cs = getComputedStyle(h)
        if (cs.visibility === 'hidden' || cs.display === 'none' || cs.opacity === '0') continue
        const txt = (h.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 80)
        out.push(
          `${h.tagName.toLowerCase()}.${String(h.className).slice(0, 40)}[${h.getAttribute('role') ?? ''}]:${txt}`,
        )
      }
      return out
    },
    point(ref: string) {
      const sheet = api().getActiveWorkbook().getActiveSheet()
      const rg = sheet.getRange(ref).getRange()
      let x = 46
      for (let c = 0; c < rg.startColumn; c++) x += sheet.getColumnWidth(c)
      let y = 24
      for (let r = 0; r < rg.startRow; r++) y += sheet.getRowHeight(r)
      return {
        x: x + Math.min(20, sheet.getColumnWidth(rg.startColumn) / 2),
        y: y + sheet.getRowHeight(rg.startRow) / 2,
      }
    },
    select(ref: string) {
      const wb = api().getActiveWorkbook()
      wb.setActiveRange(wb.getActiveSheet().getRange(ref))
    },
  }
}

export interface Probe {
  state(): {
    sheet: string
    ranges: string[]
    active: string | null
    nameBox: string | null
    mode: string | null
    formulaBar: string | null
    editorText: string | null
    stats: string | null
  }
  cell(ref: string): {
    raw: unknown
    formula: unknown
    v: unknown
    t: unknown
    f: unknown
    si: unknown
    p: string | null
    display: unknown
    numFmt: unknown
    style: Record<string, unknown> | null
  }
}

export async function state(s: Session) {
  return s.sheets.evaluate(() => (window as unknown as { __p: Probe }).__p.state())
}

export async function cell(s: Session, ref: string) {
  return s.sheets.evaluate((r) => (window as unknown as { __p: Probe }).__p.cell(r), ref)
}

export async function setCell(s: Session, ref: string, value: string | number): Promise<void> {
  await s.sheets.evaluate(
    async ([r, v]) => {
      await (
        window as unknown as { __p: { set(r: string, v: unknown): Promise<unknown> } }
      ).__p.set(r, v)
    },
    [ref, value] as const,
  )
}

export async function select(s: Session, ref: string): Promise<void> {
  await s.sheets.evaluate(
    (r) => (window as unknown as { __p: { select(r: string): void } }).__p.select(r),
    ref,
  )
  await s.sheets.waitForTimeout(120)
}

export async function press(s: Session, ...keys: string[]): Promise<void> {
  for (const k of keys) {
    await s.sheets.keyboard.press(k)
    await s.sheets.waitForTimeout(140)
  }
}

export async function typeText(s: Session, text: string): Promise<void> {
  await s.sheets.keyboard.type(text, { delay: 30 })
  await s.sheets.waitForTimeout(120)
}

/** Keeps the grid focused: click a header-free point of the canvas at the given cell. */
export async function clickCellPoint(
  s: Session,
  colIndex: number,
  rowIndex: number,
): Promise<void> {
  // default geometry assumption only for A1-ish cells; most tests select through the Facade
  await s.sheets.mouse.click(s.grid.x + 46 + 40 + colIndex * 70, s.grid.y + 24 + 10 + rowIndex * 20)
  await s.sheets.waitForTimeout(150)
}

export class Recorder {
  readonly rows: Record<string, unknown>[] = []
  constructor(readonly file: string) {}
  add(row: Record<string, unknown>): void {
    this.rows.push(row)
    console.log(`[sheets-input] ${JSON.stringify(row)}`)
  }
  async flush(): Promise<void> {
    await mkdir(RESULTS_DIR, { recursive: true })
    await writeFile(join(RESULTS_DIR, this.file), JSON.stringify(this.rows, null, 2))
  }
}

export async function snap(s: Session, name: string): Promise<void> {
  const b64 = await Promise.race([
    s.app
      .evaluate(async ({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        if (!wc) return null
        const img = await wc.capturePage()
        return img.isEmpty() ? null : img.toPNG().toString('base64')
      })
      .catch(() => null),
    new Promise<null>((r) => setTimeout(() => r(null), 5_000)),
  ])
  if (typeof b64 === 'string') {
    await mkdir(RESULTS_DIR, { recursive: true })
    await writeFile(join(RESULTS_DIR, `${name}.png`), Buffer.from(b64, 'base64'))
  }
}

/** Run a probe; never throws (records the error instead). */
export async function attempt(
  rec: Recorder,
  id: string,
  fn: () => Promise<Record<string, unknown>>,
): Promise<void> {
  try {
    rec.add({ id, ...(await fn()) })
  } catch (e) {
    rec.add({ id, error: String(e).slice(0, 500) })
  }
}

export async function overlays(s: Session): Promise<string[]> {
  return s.sheets.evaluate(() =>
    (window as unknown as { __p: { overlays(): string[] } }).__p.overlays(),
  )
}

/** Page coordinates of a cell (assumes no scroll, no freeze). */
export async function cellPoint(s: Session, ref: string): Promise<{ x: number; y: number }> {
  const p = await s.sheets.evaluate(
    (r) =>
      (window as unknown as { __p: { point(r: string): { x: number; y: number } } }).__p.point(r),
    ref,
  )
  return { x: s.grid.x + p.x, y: s.grid.y + p.y }
}

/** Evaluate against the active worksheet facade (string expression: CSP-safe). */
export async function onSheet<T>(s: Session, body: string): Promise<T> {
  const src = `(async () => { const api = window.__mifolioDebug.univerAPI; const wb = api.getActiveWorkbook(); const sheet = wb.getActiveSheet(); ${body} })()`
  return s.sheets.evaluate(src) as Promise<T>
}

/** Select by real mouse clicks (sets Univer's primary cell like a user would). */
export async function clickSelect(s: Session, ref: string): Promise<void> {
  const [a, b] = ref.split(':')
  await s.sheets.evaluate(() => {
    const w = window as unknown as { __mifolioDebug: { univerAPI: any } } // eslint-disable-line @typescript-eslint/no-explicit-any
    const wb = w.__mifolioDebug.univerAPI.getActiveWorkbook()
    wb.setActiveRange(wb.getActiveSheet().getRange('A1'))
  })
  await s.sheets.waitForTimeout(150)
  const p = await cellPoint(s, a)
  await s.sheets.mouse.click(p.x, p.y)
  if (b) {
    const q = await cellPoint(s, b)
    await s.sheets.keyboard.down('Shift')
    await s.sheets.mouse.click(q.x, q.y)
    await s.sheets.keyboard.up('Shift')
  }
  await s.sheets.waitForTimeout(150)
}
