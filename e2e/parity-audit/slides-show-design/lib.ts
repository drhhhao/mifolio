/**
 * Shared helpers for the slides-show-design parity audit (silent E2E: records behavior, asserts little).
 * Opens a copy of a fixture deck in the shell with MIFOLIO_E2E_SILENT=1, drives it through CDP
 * input, and writes JSON results under e2e/parity-audit/results/slides-show-design/.
 *
 * Slide shows: Mifolio asks for HTML full screen and a main-side "bleed" when a show starts. Both
 * are stubbed before any show starts (renderer requestFullscreen resolves without going full
 * screen; the main handler is a no-op; window show/focus/fullscreen methods are no-ops), so the
 * hidden window never becomes visible.
 */
import type { ElectronApplication, Page } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { mkdirSync, writeFileSync, readFileSync, existsSync } from 'node:fs'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from '../../helpers'

export const OUT = resolve(__dirname, '../results/slides-show-design')
export const SHOTS = join(OUT, 'shots')
export const FIX = resolve(__dirname, 'fixtures')

export interface Deck {
  launched: LaunchedApp
  app: ElectronApplication
  page: Page
  path: string
}

export async function scratchCopy(name: string, fixture?: string): Promise<string> {
  const dir = await mkdtemp(join(tmpdir(), 'pa-ssd-'))
  const p = join(dir, name)
  await writeFile(p, fixture ? await readFile(join(FIX, fixture)) : Buffer.alloc(0))
  return p
}

export async function openDeck(path: string, tag: string): Promise<Deck> {
  mkdirSync(SHOTS, { recursive: true })
  // never let a save land in the user's real documents folder
  const saveDir = await mkdtemp(join(tmpdir(), 'pa-ssd-save-'))
  const launched = await launchShell({
    onboardingSeen: true,
    settings: { lang: 'en', defaultSaveDir: saveDir },
    openFile: path,
    videoDir: `pa-ssd-${tag}`,
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  // safety net: nothing in this run may show, focus or full-screen a window
  await launched.app.evaluate(({ BrowserWindow, ipcMain }) => {
    const P = BrowserWindow.prototype as any
    const base = Object.getPrototypeOf(P)
    for (const proto of [P, base]) {
      for (const m of [
        'show',
        'showInactive',
        'focus',
        'setFullScreen',
        'setSimpleFullScreen',
        'maximize',
        'moveTop',
        'setKiosk',
      ]) {
        if (proto && typeof proto[m] === 'function') proto[m] = function () {}
      }
    }
    try {
      ipcMain.removeHandler('slides:show-fullscreen')
      ipcMain.handle('slides:show-fullscreen', () => undefined)
    } catch {}
  })
  const page = await waitForPageWithUrl(launched.app, '://slides/')
  await page.waitForSelector('.ribbon-body', { timeout: 30_000 })
  await page.waitForSelector('.stage-wrap canvas', { timeout: 30_000 })
  await stubFullscreen(page)
  // the IPC handler may be registered after launch: replace it again now that the editor is up
  await launched.app.evaluate(({ ipcMain }) => {
    try {
      ipcMain.removeHandler('slides:show-fullscreen')
      ipcMain.handle('slides:show-fullscreen', () => undefined)
    } catch {}
  })
  await page.waitForTimeout(800)
  return { launched, app: launched.app, page, path }
}

export async function stubFullscreen(page: Page): Promise<void> {
  await page.evaluate(() => {
    ;(Element.prototype as any).requestFullscreen = function () {
      return Promise.resolve()
    }
    ;(document as any).exitFullscreen = () => Promise.resolve()
  })
}

export async function closeDeck(d: Deck, tag: string): Promise<void> {
  await closeAndSaveVideo(d.launched, `pa-ssd-${tag}`).catch(() => {})
}

/** Send a menu command id (+payload) the way the native menu does. */
export async function cmd(d: Deck, id: string, payload?: unknown): Promise<void> {
  const url = await d.page.evaluate(() => window.location.href)
  await d.app.evaluate(
    ({ webContents }, a) => {
      const wc = webContents
        .getAllWebContents()
        .find((w) => !w.isDestroyed() && w.getURL() === a.url)
      wc?.send('slides:menu', a.id, a.payload)
    },
    { url, id, payload },
  )
  await d.page.waitForTimeout(400)
}

export async function api<T = any>(d: Deck, fn: string, ...args: unknown[]): Promise<T> {
  return d.page.evaluate(
    async ([f, a]) => {
      const s = (window as any).slidesApi
      return await s[f as string](...(a as unknown[]))
    },
    [fn, args] as [string, unknown[]],
  )
}

export async function renderSlides(d: Deck): Promise<any[]> {
  return (await d.page.evaluate(() => (window as any).slidesApi.getRenderSlides())) ?? []
}

export async function key(d: Deck, k: string, wait = 350): Promise<void> {
  await d.page.keyboard.press(k)
  await d.page.waitForTimeout(wait)
}

export async function blur(d: Deck): Promise<void> {
  await d.page.evaluate(() => {
    const a = document.activeElement as HTMLElement | null
    if (a && a !== document.body) a.blur()
  })
}

export async function save(d: Deck): Promise<any> {
  const r = await d.page.evaluate(() => (window as any).slidesApi.save())
  await d.page.waitForTimeout(400)
  return r
}

export async function zipEntry(path: string, entry: string): Promise<string> {
  const zip = await JSZip.loadAsync(await readFile(path))
  return (await zip.file(entry)?.async('string')) ?? ''
}

export async function shot(d: Deck, name: string): Promise<void> {
  const url = await d.page.evaluate(() => window.location.href)
  const b64 = await d.app
    .evaluate(async ({ webContents }, u) => {
      const wc = webContents.getAllWebContents().find((w) => !w.isDestroyed() && w.getURL() === u)
      if (!wc) return null
      return (await wc.capturePage()).toPNG().toString('base64')
    }, url)
    .catch(() => null)
  if (b64) writeFileSync(join(SHOTS, `${name}.png`), Buffer.from(b64, 'base64'))
}

/** Merge `data` under `key` into results/<file>.json */
export function record(file: string, key: string, data: unknown): void {
  mkdirSync(OUT, { recursive: true })
  const p = join(OUT, `${file}.json`)
  const cur = existsSync(p) ? JSON.parse(readFileSync(p, 'utf8')) : {}
  cur[key] = data
  writeFileSync(p, JSON.stringify(cur, null, 1))
}

export async function railSelect(d: Deck, i: number): Promise<void> {
  await d.page.locator(`.slide-list .thumb[data-index="${i}"]`).click()
  await d.page.waitForTimeout(250)
}

export async function clickRibbonTab(d: Deck, name: string): Promise<void> {
  await d.page
    .locator('.ribbon-tab')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .first()
    .click({ timeout: 10_000 })
  await d.page.waitForTimeout(300)
}

/** Snapshot of the running show (null when no show is up). */
export async function showState(d: Deck): Promise<any> {
  return d.page.evaluate(() => {
    const root = document.querySelector('.slideshow') as HTMLElement | null
    if (!root) return null
    const ink = root.querySelector('[class*="ss-ink-input"]') as HTMLElement | null
    return {
      counter: root.querySelector('.ss-counter')?.textContent?.replace(/\s+/g, ' ').trim() ?? null,
      ended: root.querySelector('.ss-end')?.textContent ?? null,
      black: !!root.querySelector('.ss-black'),
      white: !!root.querySelector('.ss-white'),
      grid: !!root.querySelector('.ss-grid-overlay'),
      pointerHidden: root.classList.contains('ss-pointer-hidden'),
      ink: ink?.className ?? null,
      menu: !!document.querySelector('.ctx-menu'),
      transition:
        (root.querySelector('.ss-frame') as HTMLElement | null)?.dataset.transition ?? null,
      presenter: !!document.querySelector('.presenter-view, .pv-root, [class*="presenter"]'),
    }
  })
}

export async function showUp(d: Deck): Promise<boolean> {
  return d.page.evaluate(() => !!document.querySelector('.slideshow'))
}

/** Read a saved deck back through PowerPoint COM (windowless, read-only, never quits PowerPoint). */
export function pptDump(pptx: string, tag: string, pngDir?: string): any {
  mkdirSync(OUT, { recursive: true })
  const out = join(OUT, `ppt-${tag}.json`)
  if (pngDir) mkdirSync(pngDir, { recursive: true })
  execFileSync(
    'powershell',
    [
      '-NoProfile',
      '-ExecutionPolicy',
      'Bypass',
      '-File',
      join(__dirname, 'ps', 'dump.ps1'),
      pptx,
      out,
      ...(pngDir ? [pngDir] : []),
    ],
    { timeout: 240_000, stdio: 'pipe' },
  )
  const txt = readFileSync(out, 'utf8').replace(/^\uFEFF/, '')
  return JSON.parse(txt)
}

/** Click the middle of the nth top-level node of the current slide. */
export async function clickNode(d: Deck, slide: number, index: number): Promise<void> {
  const at = await d.page.evaluate(
    async ([s, i]) => {
      const sl = (await (window as any).slidesApi.getRenderSlides())?.[s]
      const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
        .map((el) => el.getBoundingClientRect())
        .sort((a, b) => b.width - a.width)[0]
      const node = sl?.nodes.filter((n: any) => !n.decoration)[i]
      if (!sl || !stage || !node) return null
      const scale = (stage.width - stage.height) / (sl.widthPx - sl.heightPx)
      const margin = (stage.width - scale * sl.widthPx) / 2
      return {
        x: stage.x + margin + (node.box.x + node.box.w / 2) * scale,
        y: stage.y + margin + (node.box.y + node.box.h / 2) * scale,
      }
    },
    [slide, index] as [number, number],
  )
  if (at) await d.page.mouse.click(at.x, at.y)
  await d.page.waitForTimeout(400)
}
