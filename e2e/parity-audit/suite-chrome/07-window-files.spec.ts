/**
 * Multi-document switching (Ctrl+Tab / Ctrl+F6 / Alt+F6), Docs window commands, opening locked / read-only /
 * stale-owner-file documents, AutoSave toggle default, recent list after save.
 * Writes results/suite-chrome/window-files.json
 */
import { test } from '@playwright/test'
import type { Page } from '@playwright/test'
import { spawn } from 'node:child_process'
import { copyFileSync, existsSync, mkdtempSync, readdirSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { clickTab, close, countViews, launch, menuAccel, newDoc, record, setDialogResponses, shellShot, shot, takeDialogLog, waitForNthView, waitReady, type Session } from './lib'

test.setTimeout(240_000)
const SIMPLE = resolve(__dirname, '../../../fixtures/generated/simple.docx')

async function activeTab(s: Session): Promise<string | null> {
  return s.shell.evaluate(() => document.querySelector('.tab-strip .tab-item.active .tab-title')?.textContent ?? null)
}

async function clickByLabel(page: Page, label: string): Promise<boolean> {
  return page.evaluate((l) => {
    const b = Array.from(document.querySelectorAll<HTMLElement>('button')).find(
      (x) => (x.getAttribute('aria-label') || x.getAttribute('title') || x.innerText || '').trim() === l && x.getBoundingClientRect().width > 0,
    )
    b?.click()
    return !!b
  }, label)
}

async function banners(page: Page): Promise<string[]> {
  return page.evaluate(() =>
    Array.from(document.querySelectorAll<HTMLElement>('[class*="banner"], [class*="readonly"], [class*="read-only"], [role="alert"], [class*="infobar"], [class*="toast"]'))
      .filter((e) => e.getBoundingClientRect().width > 0)
      .map((e) => `${String(e.className).slice(0, 50)}: ${(e.innerText || '').replace(/\s+/g, ' ').slice(0, 200)}`),
  )
}

test('window switching + docs window commands', async () => {
  const s = await launch('win')
  const out: any = {}
  try {
    const a = await newDoc(s, 'docs')
    const b = await newDoc(s, 'docs')
    const c = await newDoc(s, 'sheets')
    out.start = await activeTab(s)
    const seq: any[] = []
    const pageOfIdx = [a, b, c]
    for (const [idx, key] of [
      [2, 'Control+Tab'],
      [0, 'Control+Tab'],
      [1, 'Control+Shift+Tab'],
      [0, 'Control+F6'],
      [0, 'Control+Shift+F6'],
      [0, 'Alt+F6'],
      [0, 'Control+F4'],
    ] as Array<[number, string]>) {
      await s.shell.locator('.tab-strip .tab-item').nth(idx + 1).click()
      await s.shell.waitForTimeout(600)
      const pg = pageOfIdx[idx]!
      if (idx < 2) await pg.locator('.ProseMirror').click().catch(() => {})
      const before = await activeTab(s)
      await pg.keyboard.press(key)
      await pg.waitForTimeout(800)
      seq.push({ key, before, after: await activeTab(s), tabCount: await s.shell.evaluate(() => document.querySelectorAll('.tab-strip .tab-item').length) })
    }
    out.switching = seq
    // Docs View > Window commands
    await s.shell.locator('.tab-strip .tab-item').nth(1).click()
    await a.waitForTimeout(600)
    out.activeForWindowCmds = await activeTab(s)
    await clickTab(a, '视图')
    out.windowGroupButtons = await a.evaluate(() =>
      Array.from(document.querySelectorAll<HTMLElement>('.ribbon-body button')).map((b) => `${b.getAttribute('aria-label') || ''}|${b.getAttribute('title') || ''}|${b.innerText.trim()}|${Math.round(b.getBoundingClientRect().width)}`).slice(-30),
    )
    for (const label of ['新建标签', '拆分', '全部重排', '合并所有窗口']) {
      const n0 = await s.shell.evaluate(() => document.querySelectorAll('.tab-strip .tab-item').length)
      const ok = await clickByLabel(a, label)
      await a.waitForTimeout(1200)
      out[`view-window-${label}`] = {
        clicked: ok,
        tabsBefore: n0,
        tabsAfter: await s.shell.evaluate(() => document.querySelectorAll('.tab-strip .tab-item').length),
        windows: await s.app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows().length),
        views: await s.app.evaluate(({ BrowserWindow }) =>
          (BrowserWindow.getAllWindows()[0]?.contentView.children as any[]).filter((v) => v.getVisible?.()).map((v) => v.getBounds?.()),
        ),
        split: await a.evaluate(() => !!document.querySelector('[class*="split"] .ProseMirror, .split-pane, .doc-split')).catch(() => null),
        dialogs: await takeDialogLog(s.app),
      }
      await shellShot(s.app, `win-${label}`)
    }
    // autosave toggle default
    out.autosave = await a.evaluate(() => {
      const l = document.querySelector('label.autosave-toggle') as HTMLElement | null
      const i = l?.querySelector('input') as HTMLInputElement | null
      return { checked: i?.checked ?? null, aria: l?.getAttribute('aria-checked') ?? null, cls: l?.className, title: l?.getAttribute('title') }
    })
  } finally {
    record('window-files', 'switching', out)
    await close(s, 'win')
  }
})

async function openPathAndWait(s: Session, p: string): Promise<Page> {
  const n0 = await countViews(s.app, 'docs')
  await s.shell.evaluate((f) => (window as any).aiOffice.openPath(f), p)
  const page = await waitForNthView(s.app, 'docs', n0)
  await waitReady(page, 'docs')
  await page.waitForTimeout(1500)
  return page
}

test('open locked / read-only / stale owner file (docs)', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'pa-chrome-lock-'))
  const out: any = {}
  // 1. stale ~$ owner file only
  const stale = join(dir, 'memo.docx')
  copyFileSync(SIMPLE, stale)
  const owner = Buffer.alloc(162)
  owner.write('\u0005OtherUser', 0, 'latin1')
  writeFileSync(join(dir, '~$memo.docx'), owner)
  // 2. file held open with no sharing by another process
  const locked = join(dir, 'locked.docx')
  copyFileSync(SIMPLE, locked)
  const holder = spawn('powershell', ['-NoProfile', '-Command', `$f=[IO.File]::Open('${locked}', 'Open', 'ReadWrite', 'None'); Start-Sleep -Seconds 60; $f.Close()`], { stdio: 'ignore' })
  // 3. read-only attribute
  const ro = join(dir, 'readonly.docx')
  copyFileSync(SIMPLE, ro)
  spawn('attrib', ['+R', ro]).on('exit', () => {})
  await new Promise((r) => setTimeout(r, 2500))
  const s = await launch('lock')
  try {
    for (const [name, p] of [['staleOwner', stale], ['lockedByProcess', locked], ['readOnlyAttr', ro]] as const) {
      await takeDialogLog(s.app)
      let page: Page | null = null
      try {
        page = await openPathAndWait(s, p)
      } catch (e) {
        out[name] = { error: String(e).slice(0, 200), dialogs: await takeDialogLog(s.app) }
        continue
      }
      const editable = await page.evaluate(() => (document.querySelector('.ProseMirror') as HTMLElement | null)?.contentEditable)
      out[name] = {
        dialogs: await takeDialogLog(s.app),
        banners: await banners(page),
        editable,
        tab: await activeTab(s),
        title: await page.title(),
        dirFiles: readdirSync(dir),
        text: await page.evaluate(() => (document.querySelector('.ProseMirror') as HTMLElement | null)?.innerText.slice(0, 120)),
        mtime: statSync(p).mtimeMs,
      }
      await shot(s.app, page, `lock-${name}`)
      // try to type + save (menu Ctrl+S) and see what happens
      await page.locator('.ProseMirror').click().catch(() => {})
      await page.keyboard.type('Z')
      await setDialogResponses(s.app, { save: null, messageBox: 2 })
      out[name].saveItem = await menuAccel(s.app, 'CmdOrCtrl+S')
      await page.waitForTimeout(1500)
      out[name].afterSave = { dialogs: await takeDialogLog(s.app), banners: await banners(page), mtimeChanged: statSync(p).mtimeMs !== out[name].mtime, scratch: readdirSync(s.scratch), dirFiles: readdirSync(dir) }
    }
  } finally {
    record('window-files', 'locks', out)
    holder.kill()
    spawn('attrib', ['-R', ro])
    await close(s, 'lock')
  }
})

test('recent list after save', async () => {
  const s = await launch('recent')
  const out: any = {}
  try {
    const d = await newDoc(s, 'docs')
    await d.locator('.ProseMirror').click()
    await d.keyboard.type('recent')
    await menuAccel(s.app, 'CmdOrCtrl+S')
    await d.waitForTimeout(1500)
    out.saved = readdirSync(s.scratch)
    out.docsRecentMenu = await s.app.evaluate(({ Menu }) => {
      const find = (m: any): any => {
        for (const i of m?.items ?? []) {
          if (i.label === '打开最近的文档') return i.submenu.items.map((x: any) => x.label)
          const r = i.submenu ? find(i.submenu) : null
          if (r) return r
        }
        return null
      }
      return find(Menu.getApplicationMenu())
    })
    await s.shell.locator('.tab-strip .tab-home').click()
    await s.shell.waitForTimeout(1000)
    out.homeRecent = await s.shell.evaluate(() =>
      Array.from(document.querySelectorAll<HTMLElement>('.home-global-nav-pill')).map((e) => e.innerText.replace(/\s+/g, ' ')),
    )
    out.existsInScratch = existsSync(join(s.scratch, '未命名文档.docx'))
  } finally {
    record('window-files', 'recent', out)
    await close(s, 'recent')
  }
})
