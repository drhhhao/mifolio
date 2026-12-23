/**
 * Shared helpers for the suite-chrome parity audit (silent E2E; records behaviour, never asserts Office).
 */
import type { ElectronApplication, Page } from '@playwright/test'
import { mkdirSync, writeFileSync, readFileSync, existsSync } from 'node:fs'
import { mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from '../../helpers'

export const OUT = resolve(__dirname, '../results/suite-chrome')
export const SHOTS = join(OUT, 'shots')

export type Kind = 'docs' | 'sheets' | 'slides'
export const KIND_INDEX: Record<Kind, number> = { docs: 0, sheets: 1, slides: 2 }

export interface Session {
  launched: LaunchedApp
  app: ElectronApplication
  shell: Page
  scratch: string
}

export async function launch(tag: string, lang = 'zh-CN', extraEnv: Record<string, string> = {}): Promise<Session> {
  mkdirSync(SHOTS, { recursive: true })
  const scratch = await mkdtemp(join(tmpdir(), 'pa-chrome-'))
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    // never let a first Ctrl+S land in the user's real documents folder
    settings: { lang, defaultSaveDir: scratch },
    videoDir: `pa-chrome-${tag}`,
    env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1', ...extraEnv },
  })
  await launched.app.evaluate(({ app, BrowserWindow }, dir) => {
    app.setPath('documents', dir)
    BrowserWindow.getAllWindows()[0]?.setSize(1600, 960)
  }, scratch)
  await installDialogStubs(launched.app)
  return { launched, app: launched.app, shell: launched.page, scratch }
}

export async function close(s: Session, tag: string): Promise<void> {
  await closeAndSaveVideo(s.launched, `pa-chrome-${tag}`).catch(() => {})
}

/** Replace every native dialog with a recorder so nothing ever pops up. */
export async function installDialogStubs(app: ElectronApplication, responses: { messageBox?: number; save?: string | null; open?: string[] | null } = {}): Promise<void> {
  await app.evaluate(({ dialog }, r) => {
    const g = globalThis as any
    g.__dlgLog = g.__dlgLog ?? []
    const strip = (o: any) => {
      try {
        return JSON.parse(JSON.stringify(o))
      } catch {
        return String(o)
      }
    }
    const pick = (args: any[]) => (args.length > 1 && args[0] && typeof args[0] === 'object' && 'webContents' in args[0] ? args[1] : args.find((a) => a && typeof a === 'object' && !('webContents' in a)))
    dialog.showMessageBox = (async (...args: any[]) => {
      g.__dlgLog.push({ kind: 'showMessageBox', opts: strip(pick(args)) })
      return { response: g.__dlgResp?.messageBox ?? r.messageBox ?? 2, checkboxChecked: false }
    }) as any
    dialog.showMessageBoxSync = ((...args: any[]) => {
      g.__dlgLog.push({ kind: 'showMessageBoxSync', opts: strip(pick(args)) })
      return g.__dlgResp?.messageBox ?? r.messageBox ?? 2
    }) as any
    dialog.showSaveDialog = (async (...args: any[]) => {
      g.__dlgLog.push({ kind: 'showSaveDialog', opts: strip(pick(args)) })
      const p = g.__dlgResp?.save !== undefined ? g.__dlgResp.save : r.save
      return p ? { canceled: false, filePath: p } : { canceled: true, filePath: '' }
    }) as any
    dialog.showSaveDialogSync = ((...args: any[]) => {
      g.__dlgLog.push({ kind: 'showSaveDialogSync', opts: strip(pick(args)) })
      return undefined
    }) as any
    dialog.showOpenDialog = (async (...args: any[]) => {
      g.__dlgLog.push({ kind: 'showOpenDialog', opts: strip(pick(args)) })
      const p = g.__dlgResp?.open !== undefined ? g.__dlgResp.open : r.open
      return p ? { canceled: false, filePaths: p } : { canceled: true, filePaths: [] }
    }) as any
    dialog.showOpenDialogSync = ((...args: any[]) => {
      g.__dlgLog.push({ kind: 'showOpenDialogSync', opts: strip(pick(args)) })
      return undefined
    }) as any
    dialog.showErrorBox = ((title: string, content: string) => {
      g.__dlgLog.push({ kind: 'showErrorBox', opts: { title, content } })
    }) as any
  }, responses)
}

export async function setDialogResponses(app: ElectronApplication, r: { messageBox?: number; save?: string | null; open?: string[] | null }): Promise<void> {
  await app.evaluate((_e, rr) => {
    ;(globalThis as any).__dlgResp = rr
  }, r)
}

export async function takeDialogLog(app: ElectronApplication): Promise<any[]> {
  return app.evaluate(() => {
    const g = globalThis as any
    const l = g.__dlgLog ?? []
    g.__dlgLog = []
    return l
  })
}

export async function newDoc(s: Session, kind: Kind): Promise<Page> {
  const before = new Set(
    await s.app.evaluate(({ webContents }) => webContents.getAllWebContents().map((w) => w.id)),
  )
  void before
  const fn = kind === 'docs' ? 'newDoc' : kind === 'sheets' ? 'newSheet' : 'newSlide'
  const n0 = await countViews(s.app, kind)
  await s.shell.evaluate((f) => (window as any).aiOffice[f]({}), fn)
  const page = await waitForNthView(s.app, kind, n0)
  await waitReady(page, kind)
  return page
}

export async function countViews(app: ElectronApplication, kind: Kind): Promise<number> {
  return app.evaluate(({ webContents }, k) => webContents.getAllWebContents().filter((w) => w.getURL().includes(`://${k}/`)).length, kind)
}

/** Wait until a new editor view of `kind` appears (after n0 existing ones) and return its Page. */
export async function waitForNthView(app: ElectronApplication, kind: Kind, n0: number): Promise<Page> {
  const deadline = Date.now() + 40_000
  while (Date.now() < deadline) {
    const pages: Page[] = []
    for (const w of app.windows()) {
      const href = w.url() || (await w.evaluate(() => window.location.href).catch(() => ''))
      if (href.includes(`://${kind}/`)) pages.push(w)
    }
    if (pages.length > n0) return pages[pages.length - 1]!
    await app.waitForEvent('window', { timeout: 1000 }).catch(() => {})
  }
  return waitForPageWithUrl(app, `://${kind}/`)
}

export async function waitReady(page: Page, kind: Kind): Promise<void> {
  if (kind === 'docs') await page.waitForSelector('.ProseMirror', { timeout: 30_000 })
  if (kind === 'sheets')
    await page.waitForFunction(() => Boolean((window as any).__mifolioDebug?.univerAPI), null, { timeout: 30_000 })
  if (kind === 'slides') await page.waitForSelector('.stage-wrap canvas', { timeout: 30_000 })
  await page.waitForTimeout(1500)
}

export async function shot(app: ElectronApplication, page: Page, name: string): Promise<void> {
  const url = await page.evaluate(() => window.location.href).catch(() => '')
  const b64 = await app
    .evaluate(async ({ webContents }, u) => {
      const wc = webContents.getAllWebContents().find((w) => !w.isDestroyed() && w.getURL() === u)
      if (!wc) return null
      return (await wc.capturePage()).toPNG().toString('base64')
    }, url)
    .catch(() => null)
  if (b64) writeFileSync(join(SHOTS, `${name}.png`), Buffer.from(b64, 'base64'))
}

export async function shellShot(app: ElectronApplication, name: string): Promise<void> {
  const b64 = await app
    .evaluate(async ({ BrowserWindow }) => {
      const w = BrowserWindow.getAllWindows()[0]
      return w ? (await w.webContents.capturePage()).toPNG().toString('base64') : null
    })
    .catch(() => null)
  if (b64) writeFileSync(join(SHOTS, `${name}.png`), Buffer.from(b64, 'base64'))
}

export function record(file: string, key: string, data: unknown): void {
  mkdirSync(OUT, { recursive: true })
  const p = join(OUT, `${file}.json`)
  const cur = existsSync(p) ? JSON.parse(readFileSync(p, 'utf8')) : {}
  cur[key] = data
  writeFileSync(p, JSON.stringify(cur, null, 1))
}

/** Visible-text outline of elements inside a rect (for probing unknown DOM). */
export async function outline(page: Page, sel = 'body', maxDepth = 9): Promise<string> {
  return page.evaluate(
    ([s, md]) => {
      const lines: string[] = []
      const walk = (el: Element, d: number) => {
        if (d > md || lines.length > 1500) return
        const h = el as HTMLElement
        const r = h.getBoundingClientRect()
        if (r.width === 0 && r.height === 0) return
        const cls = (typeof h.className === 'string' ? h.className : '').trim().split(/\s+/).slice(0, 3).join('.')
        const own = Array.from(el.childNodes)
          .filter((n) => n.nodeType === 3)
          .map((n) => n.textContent?.trim())
          .filter(Boolean)
          .join(' ')
        const role = h.getAttribute('role')
        const aria = h.getAttribute('aria-label') || h.getAttribute('title')
        lines.push(
          `${'  '.repeat(d)}${el.tagName.toLowerCase()}${cls ? '.' + cls : ''}${role ? `[${role}]` : ''}${aria ? ` {${aria}}` : ''}${own ? ` "${own.slice(0, 40)}"` : ''} @${Math.round(r.x)},${Math.round(r.y)} ${Math.round(r.width)}x${Math.round(r.height)}`,
        )
        for (const c of Array.from(el.children)) walk(c, d + 1)
      }
      const root = document.querySelector(s)
      if (root) walk(root, 0)
      return lines.join('\n')
    },
    [sel, maxDepth] as [string, number],
  )
}

/** Send a native-menu command into an editor (docs:menu / slides:menu / sheets:menu). */
export async function menuCmd(app: ElectronApplication, page: Page, channel: string, id: string, payload?: unknown): Promise<void> {
  const url = await page.evaluate(() => window.location.href)
  await app.evaluate(
    ({ webContents }, a) => {
      const wc = webContents.getAllWebContents().find((w) => !w.isDestroyed() && w.getURL() === a.url)
      wc?.send(a.channel, a.id, a.payload)
    },
    { url, id, payload, channel },
  )
  await page.waitForTimeout(400)
}

export async function scrapeTabs(page: Page): Promise<string[]> {
  return page.evaluate(() => {
    const sel = '.ribbon-tabs-track > button, nav.ribbon-tabs > button, .ribbon-seg-track > button, .ribbon-ctx-tabs > button, .ribbon-ctx-track > button'
    return Array.from(document.querySelectorAll<HTMLElement>(sel))
      .filter((b) => b.getBoundingClientRect().width > 0)
      .map((b) => (b.innerText || b.getAttribute('aria-label') || '').trim())
  })
}

export async function scrapeBody(page: Page): Promise<any[]> {
  return page.evaluate(() => {
    const root =
      document.querySelector('.ribbon-body') || document.querySelector('header .ribbon') || document.querySelector('.ribbon')
    if (!root) return []
    const groups = Array.from(root.querySelectorAll<HTMLElement>('.ribbon-group')).filter(
      (g) => !g.parentElement?.closest('.ribbon-group'),
    )
    const lab = (el: HTMLElement) =>
      (el.getAttribute('aria-label') || el.getAttribute('title') || el.innerText || el.getAttribute('placeholder') || '')
        .replace(/\s+/g, ' ')
        .trim()
    return groups.map((g) => {
      const hidden = g.querySelector<HTMLElement>('.ribbon-group-label')?.textContent?.trim()
      const launcher = g.querySelector<HTMLElement>('.ribbon-dialog-launcher, .ribbon-group-launcher')
      const ctrls: string[] = []
      for (const el of Array.from(g.querySelectorAll<HTMLElement>('button, input, select, [role="button"]'))) {
        if (el.getBoundingClientRect().width === 0) continue
        const cls = typeof el.className === 'string' ? el.className : ''
        if (/caret|launcher/.test(cls)) continue
        const l = lab(el)
        if (l && ctrls[ctrls.length - 1] !== l) ctrls.push(l)
      }
      return {
        name: g.getAttribute('aria-label') || hidden || null,
        launcher: launcher ? lab(launcher) : null,
        collapsed: g.getBoundingClientRect().width < 70 && ctrls.length <= 1,
        controls: ctrls,
      }
    })
  })
}

export async function clickTab(page: Page, label: string): Promise<void> {
  await page.evaluate((l) => {
    const sel = '.ribbon-tabs-track > button, nav.ribbon-tabs > button, .ribbon-seg-track > button, .ribbon-ctx-tabs > button, .ribbon-ctx-track > button'
    const b = Array.from(document.querySelectorAll<HTMLElement>(sel)).find(
      (x) => (x.innerText || x.getAttribute('aria-label') || '').trim() === l,
    )
    b?.click()
  }, label)
  await page.waitForTimeout(500)
}


/** Dump the native application menu (labels + accelerators) as built for the active tab. */
export async function menuDump(app: ElectronApplication): Promise<any[]> {
  return app.evaluate(({ Menu }) => {
    const walk = (m: any): any[] =>
      (m?.items ?? []).map((i: any) => ({
        label: i.label,
        role: i.role,
        type: i.type,
        accel: i.accelerator,
        enabled: i.enabled,
        visible: i.visible,
        sub: i.submenu ? walk(i.submenu) : undefined,
      }))
    return walk(Menu.getApplicationMenu())
  })
}

/** Click the first native-menu item bound to `accel` (e.g. 'CmdOrCtrl+S'), the way the key would. */
export async function menuAccel(app: ElectronApplication, accel: string): Promise<string | null> {
  return app.evaluate(({ Menu, BrowserWindow }, a) => {
    const norm = (x: string) => x.toLowerCase().replace(/cmdorctrl|commandorcontrol|ctrl|control/g, 'ctrl').split('+').sort().join('+')
    const want = norm(a)
    let hit: any = null
    const walk = (m: any) => {
      for (const i of m?.items ?? []) {
        if (hit) return
        if (i.accelerator && norm(i.accelerator) === want && i.visible !== false) hit = i
        else if (i.submenu) walk(i.submenu)
      }
    }
    walk(Menu.getApplicationMenu())
    if (!hit) return null
    const win = BrowserWindow.getAllWindows()[0]
    if (hit.role && !hit.click) return `role:${hit.role} (not clicked)`
    hit.click({ triggeredByAccelerator: true }, win, win?.webContents)
    return `${hit.label}${hit.role ? ` role:${hit.role}` : ''}`
  }, accel)
}
