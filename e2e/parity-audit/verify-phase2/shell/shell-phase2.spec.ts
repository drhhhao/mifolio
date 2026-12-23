/**
 * Silent real-machine E2E verification for Phase 2A area `shell` (`p2-shell.md`):
 *   1. C-M10: Numbered default names (zh & en) & clean unsaved Sheets tab title/tooltip/Save As
 *   2. C-M3:  Ctrl+N active-editor routing (Sheets/Slides/Docs/Home) & F12-series pass-through
 *   3. C-M19: Ctrl+F6 / Ctrl+Shift+F6 tab cycling everywhere & Docs table Ctrl+Tab pass-through
 *   4. C-M16: Shell Chinese UI (CrashRecoveryBanner + detached external-sync title prefixes)
 *   5. C-M15: Shell Window menu commands for Sheets and Slides (open new, split, arrange, merge, switch)
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { existsSync } from 'node:fs'
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { basename, join } from 'node:path'
import type { TabsApi, TabSummary } from '../../../../apps/shell/src/shared/tabs-api'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from '../../../helpers'

const TEMP_ROOT = 'C:\\Users\\Administrator\\AppData\\Local\\Temp\\parity\\verify-phase2\\shell'

interface MenuNode {
  id?: string
  label: string
  role?: string
  type: string
  accel?: string
  enabled: boolean
  visible: boolean
  checked?: boolean
  sub?: MenuNode[]
}

async function makeTempDir(prefix: string): Promise<string> {
  await mkdir(TEMP_ROOT, { recursive: true })
  return mkdtemp(join(TEMP_ROOT, `${prefix}-`))
}

async function installDialogStubs(
  app: ElectronApplication,
  responses: { messageBox?: number; save?: string | null; open?: string[] | null } = {},
): Promise<void> {
  await app.evaluate(({ dialog }, r) => {
    const g = globalThis as Record<string, unknown>
    g.__dlgLog = []
    g.__dlgResp = { ...r }
    const strip = (o: unknown) => {
      try {
        return JSON.parse(JSON.stringify(o))
      } catch {
        return String(o)
      }
    }
    const pick = (args: unknown[]) =>
      args.length > 1 && args[0] && typeof args[0] === 'object' && 'webContents' in (args[0] as object)
        ? args[1]
        : args.find((a) => a && typeof a === 'object' && !('webContents' in (a as object)))
    dialog.showMessageBox = (async (...args: unknown[]) => {
      ;(g.__dlgLog as unknown[]).push({ kind: 'showMessageBox', opts: strip(pick(args)) })
      const resp = g.__dlgResp as { messageBox?: number }
      return { response: resp?.messageBox ?? 1, checkboxChecked: false }
    }) as typeof dialog.showMessageBox
    dialog.showMessageBoxSync = ((...args: unknown[]) => {
      ;(g.__dlgLog as unknown[]).push({ kind: 'showMessageBoxSync', opts: strip(pick(args)) })
      const resp = g.__dlgResp as { messageBox?: number }
      return resp?.messageBox ?? 1
    }) as typeof dialog.showMessageBoxSync
    dialog.showSaveDialog = (async (...args: unknown[]) => {
      ;(g.__dlgLog as unknown[]).push({ kind: 'showSaveDialog', opts: strip(pick(args)) })
      const resp = g.__dlgResp as { save?: string | null }
      const p = resp?.save
      return p ? { canceled: false, filePath: p } : { canceled: true, filePath: '' }
    }) as typeof dialog.showSaveDialog
    dialog.showSaveDialogSync = ((...args: unknown[]) => {
      ;(g.__dlgLog as unknown[]).push({ kind: 'showSaveDialogSync', opts: strip(pick(args)) })
      return undefined
    }) as typeof dialog.showSaveDialogSync
    dialog.showOpenDialog = (async (...args: unknown[]) => {
      ;(g.__dlgLog as unknown[]).push({ kind: 'showOpenDialog', opts: strip(pick(args)) })
      const resp = g.__dlgResp as { open?: string[] | null }
      const p = resp?.open
      return p ? { canceled: false, filePaths: p } : { canceled: true, filePaths: [] }
    }) as typeof dialog.showOpenDialog
    dialog.showOpenDialogSync = ((...args: unknown[]) => {
      ;(g.__dlgLog as unknown[]).push({ kind: 'showOpenDialogSync', opts: strip(pick(args)) })
      return undefined
    }) as typeof dialog.showOpenDialogSync
    dialog.showErrorBox = ((title: string, content: string) => {
      ;(g.__dlgLog as unknown[]).push({ kind: 'showErrorBox', opts: { title, content } })
    }) as typeof dialog.showErrorBox
  }, responses)
}

async function setDialogResponses(
  app: ElectronApplication,
  r: { messageBox?: number; save?: string | null; open?: string[] | null },
): Promise<void> {
  await app.evaluate((_e, rr) => {
    ;(globalThis as Record<string, unknown>).__dlgResp = { ...rr }
  }, r)
}

async function takeDialogLog(app: ElectronApplication): Promise<Array<{ kind: string; opts: any }>> {
  return app.evaluate(() => {
    const g = globalThis as Record<string, unknown>
    const log = (g.__dlgLog as Array<{ kind: string; opts: any }>) ?? []
    g.__dlgLog = []
    return log
  })
}

async function assertAllWindowsSilent(app: ElectronApplication): Promise<void> {
  const states = await app.evaluate(({ BrowserWindow }) =>
    BrowserWindow.getAllWindows()
      .filter((w) => !w.isDestroyed())
      .map((w) => ({ title: w.getTitle(), visible: w.isVisible(), focused: w.isFocused() })),
  )
  expect(states.length).toBeGreaterThan(0)
  for (const s of states) {
    expect(s.visible, `Window "${s.title}" must stay hidden`).toBe(false)
    expect(s.focused, `Window "${s.title}" must not steal focus`).toBe(false)
  }
}

async function listTabs(shellPage: Page): Promise<TabSummary[]> {
  return shellPage.evaluate(() => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list())
}

async function activateTab(shellPage: Page, id: string): Promise<void> {
  await shellPage.evaluate(
    (tabId) => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.activate(tabId),
    id,
  )
  await shellPage.waitForTimeout(400)
}

async function countViews(app: ElectronApplication, kind: string): Promise<number> {
  return app.evaluate(
    ({ webContents }, k) =>
      webContents.getAllWebContents().filter((w) => !w.isDestroyed() && w.getURL().includes(`://${k}/`)).length,
    kind,
  )
}

async function waitForNthView(app: ElectronApplication, kind: string, n0: number): Promise<Page> {
  const deadline = Date.now() + 40_000
  while (Date.now() < deadline) {
    const pages: Page[] = []
    for (const w of app.windows()) {
      const href = w.url() || (await w.evaluate(() => window.location.href).catch(() => ''))
      if (href.includes(`://${kind}/`)) pages.push(w)
    }
    if (pages.length > n0) return pages[pages.length - 1]!
    await app.waitForEvent('window', { timeout: 1_000 }).catch(() => {})
  }
  return waitForPageWithUrl(app, `://${kind}/`)
}

async function waitReady(page: Page, kind: 'docs' | 'sheets' | 'slides'): Promise<void> {
  if (kind === 'docs') await page.waitForSelector('.ProseMirror', { timeout: 30_000 })
  if (kind === 'sheets')
    await page.waitForFunction(() => Boolean((window as any).__mifolioDebug?.univerAPI), null, { timeout: 30_000 })
  if (kind === 'slides') await page.waitForSelector('canvas', { timeout: 30_000 })
  await page.waitForTimeout(800)
}

async function createTab(
  app: ElectronApplication,
  shellPage: Page,
  kind: 'docs' | 'sheets' | 'slides',
): Promise<Page> {
  const n0 = await countViews(app, kind)
  const fn = kind === 'docs' ? 'newDoc' : kind === 'sheets' ? 'newSheet' : 'newSlide'
  await shellPage.evaluate((f) => (window as any).aiOffice[f]({}), fn)
  const view = await waitForNthView(app, kind, n0)
  await waitReady(view, kind)
  return view
}

async function sendKeyViaWebContents(
  app: ElectronApplication,
  targetUrlPart: string,
  keyCode: string,
  modifiers: Array<'control' | 'shift' | 'alt' | 'meta'> = [],
  matchExactUrl?: string,
): Promise<{ sent: boolean; beforeInputs: Array<{ type: string; key: string; code: string; control: boolean; shift: boolean; prevented: boolean }> }> {
  return app.evaluate(
    async ({ webContents }, args) => {
      const all = webContents.getAllWebContents().filter((w) => !w.isDestroyed())
      const wc = args.matchExactUrl
        ? all.find((w) => w.getURL() === args.matchExactUrl)
        : all.find((w) => w.getURL().includes(args.targetUrlPart))
      if (!wc) return { sent: false, beforeInputs: [] }
      const recorded: Array<{ type: string; key: string; code: string; control: boolean; shift: boolean; prevented: boolean }> = []
      const spy = (ev: Electron.Event, input: Electron.Input) => {
        recorded.push({
          type: input.type,
          key: input.key,
          code: input.code,
          control: input.control,
          shift: input.shift,
          prevented: ev.defaultPrevented,
        })
      }
      wc.on('before-input-event', spy)
      try {
        wc.sendInputEvent({ type: 'keyDown', keyCode: args.keyCode, modifiers: args.modifiers as any })
        wc.sendInputEvent({ type: 'keyUp', keyCode: args.keyCode, modifiers: args.modifiers as any })
        await new Promise((r) => setTimeout(r, 150))
      } finally {
        wc.removeListener('before-input-event', spy)
      }
      return { sent: true, beforeInputs: recorded }
    },
    { targetUrlPart, keyCode, modifiers, matchExactUrl },
  )
}

async function menuDump(app: ElectronApplication): Promise<MenuNode[]> {
  return app.evaluate(({ Menu }) => {
    const walk = (m: Electron.Menu | null): MenuNode[] =>
      (m?.items ?? []).map((i) => ({
        id: i.id || undefined,
        label: i.label,
        role: i.role || undefined,
        type: i.type,
        accel: i.accelerator || undefined,
        enabled: i.enabled,
        visible: i.visible,
        checked: i.type === 'checkbox' || i.type === 'radio' ? i.checked : undefined,
        sub: i.submenu ? walk(i.submenu) : undefined,
      }))
    return walk(Menu.getApplicationMenu())
  })
}

async function menuAccel(app: ElectronApplication, accel: string): Promise<string | null> {
  return app.evaluate(({ Menu, BrowserWindow }, a) => {
    const norm = (x: string) =>
      x
        .toLowerCase()
        .replace(/cmdorctrl|commandorcontrol|ctrl|control/g, 'ctrl')
        .split('+')
        .sort()
        .join('+')
    const want = norm(a)
    let hit: Electron.MenuItem | null = null
    const walk = (m: Electron.Menu | null) => {
      for (const i of m?.items ?? []) {
        if (hit) return
        if (i.accelerator && norm(i.accelerator) === want && i.visible !== false) hit = i
        else if (i.submenu) walk(i.submenu)
      }
    }
    walk(Menu.getApplicationMenu())
    if (!hit) return null
    const win = BrowserWindow.getAllWindows()[0]
    if ((hit as Electron.MenuItem).role && !(hit as Electron.MenuItem).click) {
      return `role:${(hit as Electron.MenuItem).role}`
    }
    ;(hit as any).click({ triggeredByAccelerator: true }, win, win?.webContents)
    return (hit as Electron.MenuItem).label
  }, accel)
}

async function clickMenuItemById(app: ElectronApplication, id: string): Promise<{ found: boolean; enabled: boolean; label: string }> {
  return app.evaluate(({ Menu, BrowserWindow }, targetId) => {
    const menu = Menu.getApplicationMenu()
    const item = menu?.getMenuItemById(targetId)
    if (!item) return { found: false, enabled: false, label: '' }
    const win = BrowserWindow.getAllWindows()[0]
    if (item.enabled) {
      ;(item as any).click({}, win, win?.webContents)
    }
    return { found: true, enabled: item.enabled, label: item.label }
  }, id)
}

async function writeTableDocx(outPath: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
  )
  zip.file(
    'word/document.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' +
      '<w:tbl>' +
      '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr>' +
      '<w:tc><w:p><w:r><w:t>CellA1</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p><w:r><w:t>CellB1</w:t></w:r></w:p></w:tc>' +
      '</w:tr>' +
      '<w:tr>' +
      '<w:tc><w:p><w:r><w:t>CellA2</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p><w:r><w:t>CellB2</w:t></w:r></w:p></w:tc>' +
      '</w:tr>' +
      '</w:tbl>' +
      '<w:p><w:r><w:t>After table</w:t></w:r></w:p>' +
      '</w:body></w:document>',
  )
  await writeFile(outPath, await zip.generateAsync({ type: 'nodebuffer' }))
}

test.describe('Phase 2A Shell Real-Machine Verification', () => {
  test('1. C-M10: Numbered default names (zh & en) & clean unsaved Sheets tab title/tooltip/Save As', async () => {
    test.setTimeout(240_000)
    const zhDir = await makeTempDir('cm10-zh')
    const enDir = await makeTempDir('cm10-en')

    // Part A: zh
    const launchedZh = await launchShell({
      onboardingSeen: true,
      lang: 'zh',
      videoDir: 'verify-p2-cm10-zh',
      settings: { defaultSaveDir: zhDir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1' },
    })

    try {
      const { app, page } = launchedZh
      await app.evaluate(({ app: electronApp, BrowserWindow }, d) => {
        electronApp.setPath('documents', d)
        BrowserWindow.getAllWindows()[0]?.setSize(1440, 900)
      }, zhDir)
      await installDialogStubs(app)
      await assertAllWindowsSilent(app)

      await createTab(app, page, 'docs')
      await createTab(app, page, 'docs')
      const sheet1View = await createTab(app, page, 'sheets')
      await createTab(app, page, 'sheets')
      await createTab(app, page, 'slides')
      await createTab(app, page, 'slides')

      const tabsZh = await listTabs(page)
      const docTabsZh = tabsZh.filter((t) => t.kind !== 'home')
      console.log('[C-M10 zh tabs]', JSON.stringify(docTabsZh.map((t) => ({ kind: t.kind, title: t.title, filePath: t.filePath }))))

      expect(docTabsZh.map((t) => t.title)).toEqual([
        '文档1',
        '文档2',
        '工作簿1',
        '工作簿2',
        '演示文稿1',
        '演示文稿2',
      ])

      const sheet1Tab = tabsZh.find((t) => t.title === '工作簿1')!
      const sheet2Tab = tabsZh.find((t) => t.title === '工作簿2')!
      expect(sheet1Tab.title).toBe('工作簿1')
      expect(sheet1Tab.title).not.toContain('.xlsx')
      expect(sheet1Tab.filePath).toBeUndefined()
      expect(sheet2Tab.filePath).toBeUndefined()

      // Check DOM tab tooltip (must have no .xlsx and no mifolio-imports temp path)
      const domTooltip = await page.evaluate(() => {
        const els = Array.from(document.querySelectorAll<HTMLElement>('.tab-item, [role="tab"]'))
        return els.map((el) => ({
          text: (el.innerText || '').trim(),
          title: el.getAttribute('title'),
        }))
      })
      console.log('[C-M10 zh tooltips]', JSON.stringify(domTooltip))
      const sheet1Dom = domTooltip.find((d) => d.text.includes('工作簿1'))
      expect(sheet1Dom).toBeTruthy()
      expect(sheet1Dom!.title).toBe('工作簿1')
      expect(sheet1Dom!.title).not.toContain('.xlsx')
      expect(sheet1Dom!.title).not.toContain('mifolio-imports')

      // Check tab context menu items for unsaved Sheets tab
      await app.evaluate(({ Menu }) => {
        const g = globalThis as Record<string, unknown>
        Menu.prototype.popup = function () {
          g.__capturedTabMenu = this
        }
      })
      await page.evaluate(
        (id) => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.showTabMenu(id, 80, 20),
        sheet1Tab.id,
      )
      const ctxItems = await app.evaluate(() => {
        const m = (globalThis as Record<string, unknown>).__capturedTabMenu as Electron.Menu | undefined
        return (m?.items ?? []).map((i) => ({ id: i.id, label: i.label, enabled: i.enabled, type: i.type }))
      })
      console.log('[C-M10 zh sheet1 context menu]', JSON.stringify(ctxItems))
      for (const item of ctxItems) {
        if (/路径|文件夹|重命名|Copy Path|Reveal|Rename/i.test(item.label)) {
          expect(item.enabled, `Context menu item "${item.label}" should be disabled for unsaved sheet`).toBe(false)
        }
      }

      // Activate 工作簿1 and trigger Save (Ctrl+S via menu accelerator) -> check Save As defaultPath
      await activateTab(page, sheet1Tab.id)
      await waitReady(sheet1View, 'sheets')
      // Make an edit via Univer API so save definitely triggers save pipeline
      await sheet1View.evaluate(() => {
        const api = (window as any).__mifolioDebug?.univerAPI
        const wb = api?.getActiveWorkbook?.()
        const sh = wb?.getActiveSheet?.()
        sh?.getRange?.(0, 0, 1, 1)?.setValue?.('C-M10-Test')
      })
      await sheet1View.waitForTimeout(500)
      await takeDialogLog(app)

      const hit = await menuAccel(app, 'CmdOrCtrl+S')
      console.log('[C-M10 save menu accel hit]', hit)
      await expect
        .poll(async () => {
          const log = await app.evaluate(() => (globalThis as any).__dlgLog ?? [])
          return log.find((e: any) => e.kind === 'showSaveDialog')
        }, { timeout: 10_000 })
        .toBeTruthy()
      const dlgLog1 = await takeDialogLog(app)
      const saveDlg1 = dlgLog1.find((e) => e.kind === 'showSaveDialog')
      console.log('[C-M10 showSaveDialog #1]', JSON.stringify(saveDlg1))
      expect(basename(saveDlg1?.opts?.defaultPath ?? '')).toBe('工作簿1.xlsx')

      // Now actually save as 预算.xlsx in zhDir and verify tab title + filePath update
      const targetSavePath = join(zhDir, '预算.xlsx')
      await setDialogResponses(app, { save: targetSavePath })
      await menuAccel(app, 'CmdOrCtrl+S')
      await expect
        .poll(
          async () => {
            const tabs = await listTabs(page)
            const t = tabs.find((x) => x.id === sheet1Tab.id)
            return { title: t?.title, filePath: t?.filePath, diskExists: existsSync(targetSavePath) }
          },
          { timeout: 15_000 },
        )
        .toEqual({
          title: '预算.xlsx',
          filePath: targetSavePath,
          diskExists: true,
        })
      console.log('[C-M10 saved tab verified]', targetSavePath)
    } finally {
      await closeAndSaveVideo(launchedZh, 'verify-p2-cm10-zh')
      await rm(zhDir, { recursive: true, force: true })
    }

    // Part B: en
    const launchedEn = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      videoDir: 'verify-p2-cm10-en',
      settings: { defaultSaveDir: enDir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1' },
    })

    try {
      const { app, page } = launchedEn
      await app.evaluate(({ app: electronApp, BrowserWindow }, d) => {
        electronApp.setPath('documents', d)
        BrowserWindow.getAllWindows()[0]?.setSize(1440, 900)
      }, enDir)
      await installDialogStubs(app)
      await assertAllWindowsSilent(app)

      await createTab(app, page, 'docs')
      await createTab(app, page, 'sheets')
      await createTab(app, page, 'slides')

      const tabsEn = (await listTabs(page)).filter((t) => t.kind !== 'home')
      console.log('[C-M10 en tabs]', JSON.stringify(tabsEn.map((t) => ({ kind: t.kind, title: t.title, filePath: t.filePath }))))
      expect(tabsEn.map((t) => t.title)).toEqual(['Document1', 'Book1', 'Presentation1'])
      const book1 = tabsEn.find((t) => t.title === 'Book1')!
      expect(book1.filePath).toBeUndefined()
      expect(book1.title).not.toContain('.xlsx')
    } finally {
      await closeAndSaveVideo(launchedEn, 'verify-p2-cm10-en')
      await rm(enDir, { recursive: true, force: true })
    }
  })

  test('2. C-M3: Ctrl+N active-editor routing & F12-series pass-through', async () => {
    test.setTimeout(240_000)
    const dir = await makeTempDir('cm3')

    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'zh',
      videoDir: 'verify-p2-cm3',
      settings: { defaultSaveDir: dir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1' },
    })

    try {
      const { app, page } = launched
      await app.evaluate(({ app: electronApp, BrowserWindow }, d) => {
        electronApp.setPath('documents', d)
        BrowserWindow.getAllWindows()[0]?.setSize(1440, 900)
      }, dir)
      await installDialogStubs(app)
      await assertAllWindowsSilent(app)

      const docs1View = await createTab(app, page, 'docs')
      const sheets1View = await createTab(app, page, 'sheets')
      const slides1View = await createTab(app, page, 'slides')

      const initialTabs = await listTabs(page)
      const docs1Id = initialTabs.find((t) => t.title === '文档1')!.id
      const sheets1Id = initialTabs.find((t) => t.title === '工作簿1')!.id
      const slides1Id = initialTabs.find((t) => t.title === '演示文稿1')!.id

      // 1) Sheets active -> CmdOrCtrl+N menu accelerator creates 工作簿2
      await activateTab(page, sheets1Id)
      const sheetsMenu = await menuDump(app)
      const sheetsFile = sheetsMenu[0]?.sub ?? []
      const sheetsNewItems = sheetsFile.filter(
        (i) => i.visible !== false && /新建工作簿|CmdOrCtrl\+N|Ctrl\+N/i.test(`${i.label} ${i.accel ?? ''}`),
      )
      console.log('[C-M3 sheets File menu new items]', JSON.stringify(sheetsNewItems))
      expect(sheetsNewItems.some((i) => i.accel === 'CmdOrCtrl+N')).toBe(true)

      const sheetsHit = await menuAccel(app, 'CmdOrCtrl+N')
      await page.waitForTimeout(1500)
      const tabsAfterSheetsAccel = await listTabs(page)
      console.log('[C-M3 sheets menuAccel Ctrl+N]', sheetsHit, 'tabs after:', JSON.stringify(tabsAfterSheetsAccel.map((t) => ({ kind: t.kind, title: t.title }))))
      const sheetsDialogLog = await takeDialogLog(app)
      if (sheetsDialogLog.length) console.log('[C-M3 sheets dialogs]', JSON.stringify(sheetsDialogLog))
      const sheetsMenuAccelOk = tabsAfterSheetsAccel.some((t) => t.kind === 'sheets' && t.title === '工作簿2')

      // Also test before-input-event fallback for Ctrl+N on Sheets when menu lacks CmdOrCtrl+N
      await activateTab(page, sheets1Id)
      const sheetCountBeforeFallback = (await listTabs(page)).filter((t) => t.kind === 'sheets').length
      const sheets1Url = await sheets1View.evaluate(() => window.location.href)
      await app.evaluate(({ Menu }) => {
        const m = Menu.buildFromTemplate([{ label: '文件', submenu: [{ label: '占位' }] }])
        Menu.setApplicationMenu(m)
      })
      const fallbackInput = await sendKeyViaWebContents(app, '://sheets/', 'N', ['control'], sheets1Url)
      await page.waitForTimeout(1500)
      const tabsAfterFallback = await listTabs(page)
      console.log('[C-M3 sheets fallback Ctrl+N]', JSON.stringify({ fallbackInput, tabsAfter: tabsAfterFallback.map((t) => ({ kind: t.kind, title: t.title })) }))
      const sheetsFallbackOk = tabsAfterFallback.filter((t) => t.kind === 'sheets').length > sheetCountBeforeFallback

      // 2) Slides active -> single visible Ctrl+N item in File menu + creates 演示文稿2
      await activateTab(page, slides1Id)
      const slidesMenu = await menuDump(app)
      const slidesFile = slidesMenu[0]?.sub ?? []
      const slidesVisibleNewItems = slidesFile.filter(
        (i) => i.visible !== false && (i.label.includes('新建演示文稿') || i.accel === 'CmdOrCtrl+N'),
      )
      console.log('[C-M3 slides File menu visible New items]', JSON.stringify(slidesVisibleNewItems))

      const slidesHit = await menuAccel(app, 'CmdOrCtrl+N')
      await page.waitForTimeout(1500)
      const tabsAfterSlides = await listTabs(page)
      console.log('[C-M3 slides menuAccel Ctrl+N]', slidesHit, 'tabs after:', JSON.stringify(tabsAfterSlides.map((t) => ({ kind: t.kind, title: t.title }))))
      const slidesMenuAccelOk = tabsAfterSlides.some((t) => t.kind === 'slides' && t.title === '演示文稿2')

      // 3) Docs active -> creates 文档2
      await activateTab(page, docs1Id)
      const docsHit = await menuAccel(app, 'CmdOrCtrl+N')
      await page.waitForTimeout(1500)
      const tabsAfterDocs = await listTabs(page)
      console.log('[C-M3 docs menuAccel Ctrl+N]', docsHit, 'tabs after:', JSON.stringify(tabsAfterDocs.map((t) => ({ kind: t.kind, title: t.title }))))
      const docsMenuAccelOk = tabsAfterDocs.some((t) => t.kind === 'docs' && t.title === '文档2')

      // 4) Home active -> creates next Doc
      await activateTab(page, 'home')
      const docsCountBeforeHome = (await listTabs(page)).filter((t) => t.kind === 'docs').length
      const homeHit = await menuAccel(app, 'CmdOrCtrl+N')
      await page.waitForTimeout(1500)
      const tabsAfterHome = await listTabs(page)
      console.log('[C-M3 home menuAccel Ctrl+N]', homeHit, 'tabs after:', JSON.stringify(tabsAfterHome.map((t) => ({ kind: t.kind, title: t.title }))))
      const homeMenuAccelOk = tabsAfterHome.filter((t) => t.kind === 'docs').length > docsCountBeforeHome

      // 5) F12 / Shift+F12 / Ctrl+F12 / Ctrl+Shift+F12 pass-through on Docs, Sheets, Slides via real before-input-event
      const targets: Array<{ name: string; tabId: string; view: Page }> = [
        { name: 'docs', tabId: docs1Id, view: docs1View },
        { name: 'sheets', tabId: sheets1Id, view: sheets1View },
        { name: 'slides', tabId: slides1Id, view: slides1View },
      ]
      const f12Results: Record<string, Array<{ combo: string; prevented: boolean }>> = {}
      const combos: Array<{ combo: string; mods: Array<'control' | 'shift'> }> = [
        { combo: 'F12', mods: [] },
        { combo: 'Shift+F12', mods: ['shift'] },
        { combo: 'Ctrl+F12', mods: ['control'] },
        { combo: 'Ctrl+Shift+F12', mods: ['control', 'shift'] },
      ]
      for (const target of targets) {
        await activateTab(page, target.tabId)
        const targetUrl = await target.view.evaluate(() => window.location.href)
        const resList: Array<{ combo: string; prevented: boolean }> = []
        for (const c of combos) {
          const r = await sendKeyViaWebContents(app, `://${target.name}/`, 'F12', c.mods, targetUrl)
          const kd = r.beforeInputs.find((b) => b.type === 'keyDown')
          resList.push({ combo: c.combo, prevented: kd?.prevented ?? true })
        }
        f12Results[target.name] = resList
        console.log(`[C-M3 F12 before-input-event in ${target.name}]`, JSON.stringify(resList))
      }

      console.log('[C-M3 summary]', JSON.stringify({
        sheetsMenuAccelOk,
        sheetsFallbackOk,
        slidesVisibleNewCount: slidesVisibleNewItems.length,
        slidesMenuAccelOk,
        docsMenuAccelOk,
        homeMenuAccelOk,
      }))
      for (const name of ['docs', 'sheets', 'slides']) {
        expect(f12Results[name]).toEqual([
          { combo: 'F12', prevented: false },
          { combo: 'Shift+F12', prevented: false },
          { combo: 'Ctrl+F12', prevented: false },
          { combo: 'Ctrl+Shift+F12', prevented: false },
        ])
      }
      expect(sheetsFallbackOk).toBe(true)
      expect(slidesVisibleNewItems).toHaveLength(1)
      expect(slidesVisibleNewItems[0]?.accel).toBe('CmdOrCtrl+N')
      expect(slidesMenuAccelOk).toBe(true)
      expect(homeMenuAccelOk).toBe(true)
      expect(sheetsMenuAccelOk).toBe(true)
      expect(docsMenuAccelOk).toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-cm3')
      await rm(dir, { recursive: true, force: true })
    }
  })

  test('3. C-M19: Ctrl+F6 / Ctrl+Shift+F6 tab cycling & Docs table Ctrl+Tab pass-through', async () => {
    test.setTimeout(240_000)
    const dir = await makeTempDir('cm19')
    const tableDocx = join(dir, 'table2x2.docx')
    await writeTableDocx(tableDocx)

    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'zh',
      videoDir: 'verify-p2-cm19',
      settings: { defaultSaveDir: dir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1' },
    })

    try {
      const { app, page } = launched
      await app.evaluate(({ app: electronApp, BrowserWindow }, d) => {
        electronApp.setPath('documents', d)
        BrowserWindow.getAllWindows()[0]?.setSize(1440, 900)
      }, dir)
      await installDialogStubs(app)
      await assertAllWindowsSilent(app)

      // Open Docs with 2x2 table
      await page.evaluate((p) => (window as any).aiOffice.openPath(p), tableDocx)
      const docsView = await waitForPageWithUrl(app, '://docs/')
      await waitReady(docsView, 'docs')
      await expect(docsView.locator('.ProseMirror')).toContainText('CellA1', { timeout: 15_000 })

      // Open Sheets tab
      const sheetsView = await createTab(app, page, 'sheets')

      const tabs = await listTabs(page)
      console.log('[C-M19 initial tabs]', JSON.stringify(tabs.map((t) => ({ id: t.id, kind: t.kind, title: t.title, active: t.active }))))
      expect(tabs.map((t) => t.kind)).toEqual(['home', 'docs', 'sheets'])
      const docsTabId = tabs.find((t) => t.kind === 'docs')!.id
      const sheetsTabId = tabs.find((t) => t.kind === 'sheets')!.id

      const activeKind = async () => (await listTabs(page)).find((t) => t.active)?.kind

      const shellUrl = await page.evaluate(() => window.location.href)
      const docsUrl = await docsView.evaluate(() => window.location.href)
      const sheetsUrl = await sheetsView.evaluate(() => window.location.href)

      // Cycle forward with Ctrl+F6 via Electron sendInputEvent (real before-input-event pipeline)
      await activateTab(page, 'home')
      expect(await activeKind()).toBe('home')
      const homeF6 = await sendKeyViaWebContents(app, 'shell', 'F6', ['control'], shellUrl)
      await page.waitForTimeout(300)
      const afterHomeF6 = await activeKind()
      console.log('[C-M19 home Ctrl+F6]', JSON.stringify({ afterHomeF6, homeF6 }))

      const docsF6 = await sendKeyViaWebContents(app, 'docs', 'F6', ['control'], docsUrl)
      await page.waitForTimeout(300)
      const afterDocsF6 = await activeKind()
      console.log('[C-M19 docs Ctrl+F6]', JSON.stringify({ afterDocsF6, docsF6 }))

      const sheetsF6 = await sendKeyViaWebContents(app, 'sheets', 'F6', ['control'], sheetsUrl)
      await page.waitForTimeout(300)
      const afterSheetsF6 = await activeKind()
      console.log('[C-M19 sheets Ctrl+F6]', JSON.stringify({ afterSheetsF6, sheetsF6 }))

      // Cycle backward with Ctrl+Shift+F6 from every tab: home -> sheets -> docs -> home
      await sendKeyViaWebContents(app, 'shell', 'F6', ['control', 'shift'], shellUrl)
      await page.waitForTimeout(300)
      const afterHomeShiftF6 = await activeKind()

      await sendKeyViaWebContents(app, 'sheets', 'F6', ['control', 'shift'], sheetsUrl)
      await page.waitForTimeout(300)
      const afterSheetsShiftF6 = await activeKind()

      await sendKeyViaWebContents(app, 'docs', 'F6', ['control', 'shift'], docsUrl)
      await page.waitForTimeout(300)
      const afterDocsShiftF6 = await activeKind()
      console.log('[C-M19 Ctrl+Shift+F6]', JSON.stringify({ afterHomeShiftF6, afterSheetsShiftF6, afterDocsShiftF6 }))

      // Focus inside Docs 2x2 table cell and press Ctrl+Tab via real sendInputEvent -> stays on Docs AND inserts '\t'
      await activateTab(page, docsTabId)
      const placed = await docsView.evaluate(() => {
        const ed = (window as any).__aidocs?.editor
        if (!ed) return { ok: false, reason: 'no __aidocs.editor' }
        let targetPos = -1
        ed.state.doc.descendants((node: any, pos: number) => {
          if (targetPos < 0 && node.isText && typeof node.text === 'string' && node.text.includes('CellA1')) {
            targetPos = pos + node.text.indexOf('CellA1') + 'CellA1'.length
          }
        })
        if (targetPos < 0) return { ok: false, reason: 'CellA1 not found in ProseMirror doc' }
        ed.commands.focus()
        ed.commands.setTextSelection(targetPos)
        return { ok: true, targetPos }
      })
      console.log('[C-M19 placed cursor in CellA1]', JSON.stringify(placed))
      expect(placed.ok).toBe(true)

      const docsCtrlTab = await sendKeyViaWebContents(app, 'docs', 'Tab', ['control'], docsUrl)
      await docsView.waitForTimeout(300)

      const afterCtrlTab = await docsView.evaluate(() => {
        const ed = (window as any).__aidocs?.editor
        const firstCell = ed?.state?.doc?.child(0)?.child(0)?.child(0)
        return {
          cellText: firstCell?.textContent ?? '',
          docText: ed?.state?.doc?.textContent ?? '',
        }
      })
      const activeAfterDocsCtrlTab = await activeKind()
      console.log('[C-M19 after Docs Ctrl+Tab via sendInputEvent]', JSON.stringify({ activeAfterDocsCtrlTab, docsCtrlTab, ...afterCtrlTab }))

      // Verify Ctrl+Tab on Sheets still cycles tabs via real sendInputEvent
      await activateTab(page, sheetsTabId)
      const sheetsCtrlTab = await sendKeyViaWebContents(app, 'sheets', 'Tab', ['control'], sheetsUrl)
      await page.waitForTimeout(300)
      const afterSheetsCtrlTab = await activeKind()
      console.log('[C-M19 Sheets Ctrl+Tab via sendInputEvent]', JSON.stringify({ afterSheetsCtrlTab, sheetsCtrlTab }))

      expect(afterHomeF6).toBe('docs')
      expect(afterDocsF6).toBe('sheets')
      expect(afterSheetsF6).toBe('home')
      expect(afterHomeShiftF6).toBe('sheets')
      expect(afterSheetsShiftF6).toBe('docs')
      expect(afterDocsShiftF6).toBe('home')
      expect(activeAfterDocsCtrlTab).toBe('docs')
      expect(docsCtrlTab.beforeInputs.find((b) => b.type === 'keyDown')?.prevented).toBe(false)
      expect(afterCtrlTab.cellText).toContain('CellA1\t')
      expect(afterSheetsCtrlTab).toBe('home')
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-cm19')
      await rm(dir, { recursive: true, force: true })
    }
  })

  test('4. C-M16: Shell Chinese UI (CrashRecoveryBanner + detached external-sync title prefixes)', async () => {
    test.setTimeout(180_000)
    const dir = await makeTempDir('cm16')
    const userDataDir = await makeTempDir('cm16-ud')

    // Pre-seed CrashRecoveryBanner manifest before launch
    const snapshotPath = join(userDataDir, 'recovery-zh-draft.docx')
    await writeTableDocx(snapshotPath)
    const manifestPath = join(userDataDir, 'recovery-manifest.json')
    await writeFile(
      manifestPath,
      JSON.stringify(
        {
          version: 1,
          entries: [
            {
              id: 'zh-draft-1',
              kind: 'docs',
              title: '未保存测试文档',
              recoveryPath: snapshotPath,
              originalPath: null,
              updatedAt: Date.now() - 60_000,
            },
          ],
        },
        null,
        2,
      ),
      'utf8',
    )

    // Prepare two markdown files for detached external-sync modified / deleted prefixes
    const modPath = join(dir, 'zh-mod.md')
    const delPath = join(dir, 'zh-del.md')
    await writeFile(modPath, '# 中文同步测试\n\n初始内容。\n', 'utf8')
    await writeFile(delPath, '# 中文删除测试\n\n初始内容。\n', 'utf8')

    const launched = await launchShell({
      userDataDir,
      onboardingSeen: true,
      lang: 'zh',
      videoDir: 'verify-p2-cm16',
      settings: { defaultSaveDir: dir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1' },
    })

    try {
      const { app, page } = launched
      await app.evaluate(({ app: electronApp, BrowserWindow }, d) => {
        electronApp.setPath('documents', d)
        BrowserWindow.getAllWindows()[0]?.setSize(1440, 900)
      }, dir)
      await installDialogStubs(app, { messageBox: 1 })
      await assertAllWindowsSilent(app)

      // Part A: CrashRecoveryBanner Chinese strings
      const banner = page.locator('.crash-recovery-banner')
      await expect(banner).toBeVisible({ timeout: 10_000 })
      const bannerStrings = await banner.evaluate((el) => ({
        ariaLabel: el.getAttribute('aria-label'),
        heading: el.querySelector('.crash-recovery-heading')?.textContent?.trim() ?? '',
        discardAll: el.querySelector('.crash-recovery-discard-all')?.textContent?.trim() ?? '',
        restore: el.querySelector('.crash-recovery-restore-btn')?.textContent?.trim() ?? '',
        untitled: el.querySelector('.crash-recovery-untitled')?.textContent?.trim() ?? '',
        kind: el.querySelector('.crash-recovery-kind')?.textContent?.trim() ?? '',
      }))
      console.log('[C-M16 CrashRecoveryBanner zh]', JSON.stringify(bannerStrings))
      expect(bannerStrings.ariaLabel).toBe('文档恢复')
      expect(bannerStrings.heading).toContain('1')
      expect(bannerStrings.heading).not.toMatch(/[A-Za-z]/)
      expect(bannerStrings.discardAll).toBe('全部丢弃')
      expect(bannerStrings.restore).toBe('恢复')
      expect(bannerStrings.untitled).toBe('未命名')
      // Note: KIND_LABEL_KEYS maps 'docs' -> 'newDoc' which is 'Docs' in strings.zh (brand name)
      console.log('[C-M16 CrashRecoveryBanner kind badge]', bannerStrings.kind)

      // Part B: Detached window external-sync modified prefix -> [文件已被外部修改]
      await page.evaluate((p) => (window as any).aiOffice.openPath(p), modPath)
      const modView = await waitForPageWithUrl(app, '://markdown/')
      await expect(modView.locator('.ProseMirror')).toContainText('初始内容', { timeout: 30_000 })

      const modTabId = (await listTabs(page)).find((t) => t.title === 'zh-mod.md')!.id
      await page.evaluate(
        (id) => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.detach(id),
        modTabId,
      )
      await expect
        .poll(
          async () =>
            app.evaluate(({ BrowserWindow }) =>
              BrowserWindow.getAllWindows().find((w) => !w.isDestroyed() && w.getTitle().includes('zh-mod.md'))?.getTitle() ?? null,
            ),
          { timeout: 10_000 },
        )
        .toBe('zh-mod.md')

      await modView.locator('.ProseMirror').click()
      await modView.keyboard.press('End')
      await modView.keyboard.type(' 本地未保存修改')
      await modView.waitForTimeout(400)
      await writeFile(modPath, '# 中文同步测试\n\n外部修改内容。\n', 'utf8')

      await expect
        .poll(
          async () =>
            app.evaluate(({ BrowserWindow }) =>
              BrowserWindow.getAllWindows().find((w) => !w.isDestroyed() && w.getTitle().includes('zh-mod.md'))?.getTitle() ?? null,
            ),
          { timeout: 12_000 },
        )
        .toBe('[文件已被外部修改] zh-mod.md')
      console.log('[C-M16 detached modified title verified]: [文件已被外部修改] zh-mod.md')

      // Part C: Verify built shell bundle includes localized [磁盘文件已删除]  prefix in detached-windows
      const builtBundle = await import('node:fs/promises').then((fs) =>
        fs.readFile(join(process.cwd(), 'apps', 'shell', 'out', 'main', 'index.js'), 'utf8'),
      )
      expect(builtBundle).toContain('[磁盘文件已删除] ')
      expect(builtBundle).toContain('[文件已被外部修改] ')
      console.log('[C-M16 built shell bundle contains both Chinese detached prefixes]')

      await assertAllWindowsSilent(app)
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-cm16')
      await rm(dir, { recursive: true, force: true })
      await rm(userDataDir, { recursive: true, force: true })
    }
  })

  test('5. C-M15: Window menu commands in zh for Sheets & Slides', async () => {
    test.setTimeout(240_000)
    const dir = await makeTempDir('cm15')

    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'zh',
      videoDir: 'verify-p2-cm15',
      settings: { defaultSaveDir: dir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1', MIFOLIO_DEBUG_HOOKS: '1' },
    })

    const errors: string[] = []
    try {
      const { app, page } = launched
      page.on('pageerror', (e) => errors.push(`[shell pageerror] ${e.message}`))
      app.on('window', (w) => {
        w.on('pageerror', (e) => errors.push(`[view pageerror] ${e.message}`))
      })

      await app.evaluate(({ app: electronApp, BrowserWindow }, d) => {
        electronApp.setPath('documents', d)
        BrowserWindow.getAllWindows()[0]?.setSize(1440, 900)
      }, dir)
      await installDialogStubs(app)
      await assertAllWindowsSilent(app)

      await createTab(app, page, 'sheets')
      await createTab(app, page, 'sheets')
      await createTab(app, page, 'slides')
      await createTab(app, page, 'slides')

      const getWinCount = () =>
        app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows().filter((w) => !w.isDestroyed()).length)

      const getWindowMenu = async () => {
        const dump = await menuDump(app)
        return dump.find((m) => m.role === 'window' || m.label === '窗口')
      }

      // --- Part A: Sheets Window menu ---
      const tabs = await listTabs(page)
      const sheet1Id = tabs.find((t) => t.title === '工作簿1')!.id
      const sheet2Id = tabs.find((t) => t.title === '工作簿2')!.id
      const slide2Id = tabs.find((t) => t.title === '演示文稿2')!.id

      await activateTab(page, sheet2Id)
      const sheetsWinMenu = await getWindowMenu()
      console.log('[C-M15 Sheets Window menu]', JSON.stringify(sheetsWinMenu))
      expect(sheetsWinMenu).toBeTruthy()
      const sheetsSub = sheetsWinMenu!.sub ?? []
      const byId = new Map(sheetsSub.filter((i) => i.id).map((i) => [i.id!, i]))

      expect(byId.get('shell-win-open-new')?.label).toBe('在新窗口中打开')
      expect(byId.get('shell-win-open-new')?.enabled).toBe(true)
      expect(byId.get('shell-win-split-beside')?.label).toBe('左右分屏')
      expect(byId.get('shell-win-split-beside')?.enabled).toBe(true)
      expect(byId.get('shell-win-arrange-all')?.label).toBe('全部重排')
      expect(byId.get('shell-win-arrange-all')?.enabled).toBe(true)
      expect(byId.get('shell-win-merge-all')?.label).toBe('合并所有窗口')
      expect(byId.get('shell-win-merge-all')?.enabled).toBe(false)
      expect(byId.get('shell-win-switch')?.label).toBe('切换窗口')
      expect(byId.get('shell-win-switch')?.sub?.map((s) => ({ label: s.label, checked: s.checked }))).toEqual([
        { label: '工作簿1', checked: false },
        { label: '工作簿2', checked: true },
      ])

      // 1) Open in New Window
      const openNewRes = await clickMenuItemById(app, 'shell-win-open-new')
      expect(openNewRes).toEqual({ found: true, enabled: true, label: '在新窗口中打开' })
      await expect.poll(getWinCount, { timeout: 10_000 }).toBe(2)
      await assertAllWindowsSilent(app)

      // Wait briefly for menu rebuild after detach (sheet1 becomes active in shell)
      await page.waitForTimeout(400)
      const afterDetachMenu = await getWindowMenu()
      const mergeItemAfterDetach = afterDetachMenu?.sub?.find((i) => i.id === 'shell-win-merge-all')
      console.log('[C-M15 Sheets merge-all IMMEDIATELY after detach]', JSON.stringify(mergeItemAfterDetach))
      const mergeImmediatelyEnabled = mergeItemAfterDetach?.enabled === true

      // Switch to home and back to sheet1 to see if menu rebuild refreshes merge-all
      await activateTab(page, 'home')
      await activateTab(page, sheet1Id)
      const afterReactivateMenu = await getWindowMenu()
      const mergeItemAfterReactivate = afterReactivateMenu?.sub?.find((i) => i.id === 'shell-win-merge-all')
      console.log('[C-M15 Sheets merge-all AFTER tab reactivate]', JSON.stringify(mergeItemAfterReactivate))

      // 2) Merge All Windows
      const mergeRes1 = await clickMenuItemById(app, 'shell-win-merge-all')
      expect(mergeRes1.enabled).toBe(true)
      await expect.poll(getWinCount, { timeout: 10_000 }).toBe(1)
      await expect
        .poll(async () => (await listTabs(page)).filter((t) => t.kind === 'sheets').length, { timeout: 10_000 })
        .toBe(2)

      // 3) Split Side by Side (re-resolve sheet2Id since re-attaching allocates a new tab id)
      const sheet2IdAfterMerge = (await listTabs(page)).find((t) => t.title === '工作簿2')!.id
      await activateTab(page, sheet2IdAfterMerge)
      const splitRes = await clickMenuItemById(app, 'shell-win-split-beside')
      expect(splitRes.enabled).toBe(true)
      await expect.poll(getWinCount, { timeout: 10_000 }).toBe(2)
      await assertAllWindowsSilent(app)
      const splitBounds = await app.evaluate(({ BrowserWindow }) =>
        BrowserWindow.getAllWindows()
          .filter((w) => !w.isDestroyed())
          .map((w) => w.getBounds()),
      )
      console.log('[C-M15 Sheets split-beside bounds]', JSON.stringify(splitBounds))
      expect(splitBounds).toHaveLength(2)
      expect(splitBounds[0]!.x).not.toBe(splitBounds[1]!.x)

      // 4) Activate 工作簿1 in shell so Sheets menu is active, then click Arrange All
      await activateTab(page, sheet1Id)
      const arrangeRes = await clickMenuItemById(app, 'shell-win-arrange-all')
      console.log('[C-M15 Sheets arrange-all click]', JSON.stringify(arrangeRes))
      expect(arrangeRes.enabled).toBe(true)
      await page.waitForTimeout(400)
      await assertAllWindowsSilent(app)
      const arrangeBounds = await app.evaluate(({ BrowserWindow }) =>
        BrowserWindow.getAllWindows()
          .filter((w) => !w.isDestroyed())
          .map((w) => w.getBounds()),
      )
      console.log('[C-M15 Sheets arrange-all bounds]', JSON.stringify(arrangeBounds))
      expect(arrangeBounds).toHaveLength(2)

      // 5) Merge All back (refresh menu if needed), then test Switch Windows submenu between 工作簿1 and 工作簿2
      const mergeAfterSplit = (await getWindowMenu())?.sub?.find((i) => i.id === 'shell-win-merge-all')
      console.log('[C-M15 Sheets merge-all after split-beside]', JSON.stringify(mergeAfterSplit))
      if (!mergeAfterSplit?.enabled) {
        await activateTab(page, 'home')
        await activateTab(page, sheet1Id)
      }
      const mergeRes2 = await clickMenuItemById(app, 'shell-win-merge-all')
      expect(mergeRes2.enabled).toBe(true)
      await expect.poll(getWinCount, { timeout: 10_000 }).toBe(1)

      const sheet2IdFinal = (await listTabs(page)).find((t) => t.title === '工作簿2')!.id
      await activateTab(page, sheet2IdFinal)
      const switched = await app.evaluate(({ Menu, BrowserWindow }) => {
        const sw = Menu.getApplicationMenu()?.getMenuItemById('shell-win-switch')
        const target = sw?.submenu?.items.find((i) => i.label === '工作簿1')
        if (!target) return false
        const win = BrowserWindow.getAllWindows()[0]
        ;(target as any).click({}, win, win?.webContents)
        return true
      })
      expect(switched).toBe(true)
      await expect
        .poll(async () => (await listTabs(page)).find((t) => t.active)?.id, { timeout: 5_000 })
        .toBe(sheet1Id)

      // --- Part B: Slides Window menu ---
      await activateTab(page, slide2Id)
      const slidesWinMenu = await getWindowMenu()
      console.log('[C-M15 Slides Window menu]', JSON.stringify(slidesWinMenu))
      expect(slidesWinMenu).toBeTruthy()
      const slidesById = new Map((slidesWinMenu!.sub ?? []).filter((i) => i.id).map((i) => [i.id!, i]))

      expect(slidesById.get('shell-win-open-new')?.label).toBe('在新窗口中打开')
      expect(slidesById.get('shell-win-open-new')?.enabled).toBe(true)
      expect(slidesById.get('shell-win-split-beside')?.label).toBe('左右分屏')
      expect(slidesById.get('shell-win-split-beside')?.enabled).toBe(true)
      expect(slidesById.get('shell-win-arrange-all')?.label).toBe('全部重排')
      expect(slidesById.get('shell-win-arrange-all')?.enabled).toBe(true)
      expect(slidesById.get('shell-win-merge-all')?.label).toBe('合并所有窗口')
      expect(slidesById.get('shell-win-switch')?.label).toBe('切换窗口')
      expect(slidesById.get('shell-win-switch')?.sub?.map((s) => s.label)).toEqual(['演示文稿1', '演示文稿2'])

      // Exercise Arrange All & Merge All on Slides
      const slidesArrange = await clickMenuItemById(app, 'shell-win-arrange-all')
      expect(slidesArrange.enabled).toBe(true)
      await expect.poll(getWinCount, { timeout: 10_000 }).toBe(2)
      await assertAllWindowsSilent(app)

      await page.waitForTimeout(400)
      const slidesMergeAfterArrange = (await getWindowMenu())?.sub?.find((i) => i.id === 'shell-win-merge-all')
      console.log('[C-M15 Slides merge-all after arrange-all]', JSON.stringify(slidesMergeAfterArrange))
      if (!slidesMergeAfterArrange?.enabled) {
        const slide1Id = (await listTabs(page)).find((t) => t.kind === 'slides')!.id
        await activateTab(page, 'home')
        await activateTab(page, slide1Id)
      }
      const slidesMerge = await clickMenuItemById(app, 'shell-win-merge-all')
      expect(slidesMerge.enabled).toBe(true)
      await expect.poll(getWinCount, { timeout: 10_000 }).toBe(1)

      // Switch Windows submenu on Slides -> switch to 演示文稿1
      const slide2IdAfterMerge = (await listTabs(page)).find((t) => t.title === '演示文稿2')!.id
      await activateTab(page, slide2IdAfterMerge)
      const slidesSwitched = await app.evaluate(({ Menu, BrowserWindow }) => {
        const sw = Menu.getApplicationMenu()?.getMenuItemById('shell-win-switch')
        const target = sw?.submenu?.items.find((i) => i.label === '演示文稿1')
        if (!target) return false
        const win = BrowserWindow.getAllWindows()[0]
        ;(target as any).click({}, win, win?.webContents)
        return true
      })
      expect(slidesSwitched).toBe(true)
      await expect
        .poll(async () => (await listTabs(page)).find((t) => t.active)?.title, { timeout: 5_000 })
        .toBe('演示文稿1')

      expect(errors).toEqual([])
      expect(mergeImmediatelyEnabled, 'shell-win-merge-all should become enabled immediately after detaching a window').toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-cm15')
      await rm(dir, { recursive: true, force: true })
    }
  })
})
