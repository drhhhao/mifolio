/**
 * Real-runtime verification for silky-smooth, zero-flicker workspace sidebar toggle
 * (Fade-in/Fade-out Sidebar + Synchronized Gliding Main Content):
 *   - Home (Light): GPU fade on `.ws-panel` + GPU transform glide on `.app-frame-content`,
 *     single layout margin commit, monotonic transform progression, scroll preservation.
 *   - Document tabs (Docs & Sheets, Light & Dark): pure native VSync-driven
 *     WebContentsView motion (zero extra BaseWindow / renderer process / bitmaps),
 *     strictly monotonic intermediate bounds progression, constant-width glide on
 *     Sheets (zero grid canvas realloc mid-motion), frame-interval & end-step
 *     smoothness assertions, single live document/toolbar (no ghosting), rapid
 *     double-click & mid-flight reverse stability, immediate Search focus, Ctrl+\
 *     shortcut, drag-resize 1:1 tracking, and runtime Light <-> Dark theme sync.
 */
import { test, expect, type ElectronApplication } from '@playwright/test'
import JSZip from 'jszip'
import { copyFile, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'sidebar-smooth-toggle'
const SIMPLE_DOCX = resolve(__dirname, '../fixtures/generated/simple.docx')

interface BoundsSample {
  t: number
  x: number
  width: number
}

async function writeMinimalXlsx(path: string, cellValue: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
      `<row r="1"><c r="A1" t="inlineStr"><is><t>${cellValue}</t></is></c></row>` +
      '</sheetData></worksheet>',
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

/** Test-only spy recording each native `setBounds` call on document views (zero production instrumentation). */
async function resetBoundsLog(app: ElectronApplication): Promise<void> {
  await app.evaluate(({ BrowserWindow }) => {
    const win = BrowserWindow.getAllWindows()[0]
    const g = globalThis as { __e2eBoundsLog?: Array<{ t: number; x: number; width: number }> }
    g.__e2eBoundsLog = []
    if (!win) return
    const children = win.contentView.children as Array<{
      webContents?: unknown
      getVisible?: () => boolean
      setBounds?: (rect: { x: number; width: number }) => void
      __e2eSpied?: boolean
    }>
    for (const v of children) {
      if (v.webContents && typeof v.setBounds === 'function' && !v.__e2eSpied) {
        const orig = v.setBounds.bind(v)
        v.setBounds = (rect: { x: number; width: number }) => {
          g.__e2eBoundsLog?.push({ t: performance.now(), x: rect.x, width: rect.width })
          return orig(rect)
        }
        v.__e2eSpied = true
      }
    }
  })
}

async function readBoundsLog(app: ElectronApplication): Promise<BoundsSample[]> {
  return app.evaluate(() => {
    const g = globalThis as { __e2eBoundsLog?: Array<{ t: number; x: number; width: number }> }
    return g.__e2eBoundsLog ?? []
  })
}

function assertMonotonicMotion(
  log: BoundsSample[],
  direction: 'collapse' | 'expand',
  opts: { expectConstantWidthDuringGlide?: boolean; closedWidth?: number },
): void {
  // Expect genuine multi-frame VSync glide (not a single abrupt snap)
  expect(log.length).toBeGreaterThanOrEqual(4)
  const xs = log.map((s) => s.x)
  for (let i = 1; i < xs.length; i++) {
    if (direction === 'collapse') {
      expect(xs[i]!).toBeLessThanOrEqual(xs[i - 1]!)
    } else {
      expect(xs[i]!).toBeGreaterThanOrEqual(xs[i - 1]!)
    }
  }
  // Total duration should stay snappy (<= 260ms even under Playwright load)
  const spanMs = log[log.length - 1]!.t - log[0]!.t
  expect(spanMs).toBeLessThanOrEqual(260)
  // No giant jump at the tail (> 45% of total 260px travel in the final step)
  const lastStepPx = Math.abs(xs[xs.length - 1]! - xs[xs.length - 2]!)
  expect(lastStepPx).toBeLessThan(115)

  if (opts.expectConstantWidthDuringGlide && typeof opts.closedWidth === 'number') {
    // All glide frames (before final settled commit on expand) keep constant closedWidth
    const glideFrames = direction === 'expand' ? log.slice(0, -1) : log
    for (const f of glideFrames) {
      expect(f.width).toBe(opts.closedWidth)
    }
  }
}

interface PixelSample {
  /** Midpoint screen-space DIP estimate. */
  x: number
  /** Exact half-interval uncertainty from async `capturePage()` while bounds move (`|bx2 - bx1| / 2`). */
  err: number
}

/**
 * Sample the real rendered screen-space left edge (in DIP) of the brightest
 * centered page/slide region inside the active document WebContentsView using
 * `capturePage()` plus the view's native `getBounds().x` interval `[bx1, bx2]`.
 * Strictly test-only — zero production hooks.
 */
async function sampleBrightRegionScreenLeftDip(
  app: ElectronApplication,
  rowFrac: number = 0.65,
  lumaThreshold: number = 250,
): Promise<PixelSample | null> {
  return app.evaluate(
    async ({ BrowserWindow, screen }, [rf, thr]) => {
      const win = BrowserWindow.getAllWindows()[0]
      if (!win) return null
      const sf = screen.getDisplayMatching(win.getBounds()).scaleFactor || 1
      const children = win.contentView.children as Array<{
        webContents?: { capturePage: () => Promise<Electron.NativeImage> }
        getVisible?: () => boolean
        getBounds?: () => { x: number; y: number; width: number; height: number }
      }>
      const view = children.find((v) => Boolean(v.webContents) && v.getVisible?.())
      if (!view?.webContents || !view.getBounds) return null
      const bx1 = view.getBounds().x
      const img = await view.webContents.capturePage()
      const bx2 = view.getBounds().x
      const bx = (bx1 + bx2) / 2
      const err = Math.ceil(Math.abs(bx2 - bx1) / 2) + 2
      const { width, height } = img.getSize()
      if (width <= 0 || height <= 0) return null
      const buf = img.toBitmap()
      const row = Math.floor(height * rf)
      let bestLen = 0
      let bestStart = -1
      let runStart = -1
      for (let x = 0; x <= width; x++) {
        let bright = false
        if (x < width) {
          const off = (row * width + x) * 4
          const b = buf[off]!
          const g = buf[off + 1]!
          const r = buf[off + 2]!
          bright = (r + g + b) / 3 > thr
        }
        if (bright && runStart < 0) runStart = x
        else if (!bright && runStart >= 0) {
          if (x - runStart > bestLen) {
            bestLen = x - runStart
            bestStart = runStart
          }
          runStart = -1
        }
      }
      if (bestStart < 0 || bestLen < 100) return null
      return { x: Math.round(bx + bestStart / sf), err }
    },
    [rowFrac, lumaThreshold] as const,
  )
}

/**
 * Sample the leftmost dark-text column (in screen DIP) inside the active
 * document WebContentsView (e.g. Markdown `.doc-page` body text).
 */
async function sampleDarkTextScreenLeftDip(app: ElectronApplication): Promise<PixelSample | null> {
  return app.evaluate(async ({ BrowserWindow, screen }) => {
    const win = BrowserWindow.getAllWindows()[0]
    if (!win) return null
    const sf = screen.getDisplayMatching(win.getBounds()).scaleFactor || 1
    const children = win.contentView.children as Array<{
      webContents?: { capturePage: () => Promise<Electron.NativeImage> }
      getVisible?: () => boolean
      getBounds?: () => { x: number; y: number; width: number; height: number }
    }>
    const view = children.find((v) => Boolean(v.webContents) && v.getVisible?.())
    if (!view?.webContents || !view.getBounds) return null
    const bx1 = view.getBounds().x
    const img = await view.webContents.capturePage()
    const bx2 = view.getBounds().x
    const bx = (bx1 + bx2) / 2
    const err = Math.ceil(Math.abs(bx2 - bx1) / 2) + 2
    const { width, height } = img.getSize()
    if (width <= 0 || height <= 0) return null
    const buf = img.toBitmap()
    const y0 = Math.floor(height * 0.3)
    const y1 = Math.floor(height * 0.78)
    const xStart = Math.floor(width * 0.08)
    for (let x = xStart; x < width; x++) {
      let darkCount = 0
      for (let y = y0; y < y1; y += 2) {
        const off = (y * width + x) * 4
        const b = buf[off]!
        const g = buf[off + 1]!
        const r = buf[off + 2]!
        if ((r + g + b) / 3 < 110) {
          darkCount++
          if (darkCount >= 3) return { x: Math.round(bx + x / sf), err }
        }
      }
    }
    return null
  })
}

async function sampleDocsPaperScreenLeftDip(app: ElectronApplication): Promise<PixelSample | null> {
  return sampleBrightRegionScreenLeftDip(app, 0.65, 250)
}

function assertMonotonicPixels(samples: PixelSample[], direction: 'collapse' | 'expand'): void {
  expect(samples.length).toBeGreaterThanOrEqual(3)
  const first = samples[0]!
  const last = samples[samples.length - 1]!
  if (direction === 'collapse') {
    expect(first.x - last.x).toBeGreaterThan(80)
  } else {
    expect(last.x - first.x).toBeGreaterThan(80)
  }
  for (let i = 1; i < samples.length; i++) {
    const prev = samples[i - 1]!
    const cur = samples[i]!
    const slack = prev.err + cur.err
    if (direction === 'collapse') {
      expect(cur.x).toBeLessThanOrEqual(prev.x + slack)
    } else {
      expect(cur.x).toBeGreaterThanOrEqual(prev.x - slack)
    }
  }
}

async function getViewSummary(app: ElectronApplication): Promise<{
  activeBounds: { x: number; y: number; width: number; height: number } | null
  windowCount: number
  baseWindowCount: number
}> {
  return app.evaluate(({ BaseWindow, BrowserWindow }) => {
    const browserWins = BrowserWindow.getAllWindows()
    const baseWins = BaseWindow.getAllWindows()
    const win = browserWins[0]
    if (!win) {
      return {
        activeBounds: null,
        windowCount: browserWins.length,
        baseWindowCount: baseWins.length,
      }
    }
    const children = win.contentView.children as Array<{
      webContents?: unknown
      getVisible?: () => boolean
      getBounds?: () => { x: number; y: number; width: number; height: number }
    }>
    const visibleDoc = children.find((v) => Boolean(v.webContents) && v.getVisible?.())
    return {
      activeBounds: visibleDoc?.getBounds?.() ?? null,
      windowCount: browserWins.length,
      baseWindowCount: baseWins.length,
    }
  })
}

test('Silky-smooth, zero-flicker sidebar toggle on Home, Docs, Slides, Markdown, HTML, and Sheets (Light & Dark)', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'mifolio-smooth-sidebar-'))
  const docxPath = join(dir, 'design-brief.docx')
  const xlsxPath = join(dir, 'quarterly-metrics.xlsx')
  const mdPath = join(dir, 'long-note.md')
  const htmlPath = join(dir, 'centered-card.html')
  await copyFile(SIMPLE_DOCX, docxPath)
  await writeMinimalXlsx(xlsxPath, 'Q4 Revenue 128000')
  await writeFile(
    mdPath,
    '# Markdown Heading\n\n' +
      Array.from(
        { length: 18 },
        (_, i) =>
          `Paragraph ${i + 1}: The quick brown fox jumps over the lazy dog again and again.`,
      ).join('\n\n') +
      '\n',
  )
  await writeFile(
    htmlPath,
    '<!doctype html><html><head><style>body{margin:0;padding:24px;background:#ecebe6;font-family:sans-serif;color:#111}.card{width:700px;margin:0 auto;padding:32px 48px;background:#fff;border:1px solid #222;min-height:680px}</style></head><body><div class="card" style="transform: rotate(4deg); transition: opacity 0.2s"><h1>HTML Centered Card</h1>' +
      Array.from(
        { length: 14 },
        (_, i) => `<p>HTML line ${i + 1} quick brown fox jumps over the lazy dog</p>`,
      ).join('') +
      '</div></body></html>',
  )
  for (let i = 1; i <= 36; i++) {
    await writeFile(
      join(dir, `note-${String(i).padStart(2, '0')}.md`),
      `# Note ${i}\n\nSample workspace note.\n`,
    )
  }

  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'zh',
    videoDir: VIDEO_DIR,
    recordVideo: false,
    settings: { defaultSaveDir: dir, theme: 'light' },
  })

  try {
    const { app, page } = launched
    await app.evaluate(({ BrowserWindow }) => {
      const w = BrowserWindow.getAllWindows()[0]
      if (!w) return
      w.setSize(1360, 840)
      w.show()
      w.focus()
    })
    await page.waitForTimeout(300)

    // Verify no production globalThis sampling hooks exist.
    const prodHooks = await app.evaluate(() => ({
      metrics: '__mifolioSidebarMetrics' in globalThis,
      latched: '__mifolioSidebarCurtainLatched' in globalThis,
    }))
    expect(prodHooks).toEqual({ metrics: false, latched: false })

    // 1. HOME (Light): verify fade sidebar + GPU transform glide on content, single layout commit, scroll preservation
    await expect(page.locator('.ws-panel')).toBeVisible()
    await expect(page.locator('.tab-sidebar-toggle-btn.is-open')).toBeVisible()
    await page.locator('.ws-panel .ws-scroll').evaluate((el) => {
      el.scrollTop = 90
    })

    const homeCollapse = await page.evaluate(async () => {
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)))
      const content = document.querySelector<HTMLElement>('.app-frame-content')!
      const btn = document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')!
      const margins = new Set<string>()
      const transforms = new Set<string>()
      margins.add(getComputedStyle(content).marginInlineStart)
      btn.click()
      const start = performance.now()
      while (performance.now() - start < 300) {
        margins.add(getComputedStyle(content).marginInlineStart)
        transforms.add(getComputedStyle(content).transform)
        await new Promise((r) => requestAnimationFrame(r))
      }
      margins.add(getComputedStyle(content).marginInlineStart)
      transforms.add(getComputedStyle(content).transform)
      return {
        margins: [...margins],
        uniqueTransforms: transforms.size,
        hadAnimatedTransform: [...transforms].some((t) => t !== 'none'),
      }
    })
    expect(homeCollapse.margins).toEqual(['304px', '44px'])
    expect(homeCollapse.uniqueTransforms).toBeGreaterThanOrEqual(2)
    expect(homeCollapse.hadAnimatedTransform).toBe(true)
    await expect(page.locator('.ws-panel')).toBeHidden()

    const homeExpand = await page.evaluate(async () => {
      const content = document.querySelector<HTMLElement>('.app-frame-content')!
      const btn = document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')!
      const margins = new Set<string>()
      const transforms = new Set<string>()
      margins.add(getComputedStyle(content).marginInlineStart)
      btn.click()
      const start = performance.now()
      while (performance.now() - start < 300) {
        margins.add(getComputedStyle(content).marginInlineStart)
        transforms.add(getComputedStyle(content).transform)
        await new Promise((r) => requestAnimationFrame(r))
      }
      margins.add(getComputedStyle(content).marginInlineStart)
      transforms.add(getComputedStyle(content).transform)
      return {
        uniqueMargins: [...margins],
        uniqueTransforms: transforms.size,
        hadAnimatedTransform: [...transforms].some((t) => t !== 'none'),
      }
    })
    expect(homeExpand.uniqueMargins).toEqual(['44px', '304px'])
    expect(homeExpand.uniqueTransforms).toBeGreaterThanOrEqual(2)
    expect(homeExpand.hadAnimatedTransform).toBe(true)
    await expect(page.locator('.ws-panel')).toBeVisible()
    const preservedScroll = await page
      .locator('.ws-panel .ws-scroll')
      .evaluate((el) => el.scrollTop)
    expect(preservedScroll).toBeGreaterThan(50)

    // 2. DOCS (Light): open Docs tab, verify ZERO extra BaseWindow, constant-width monotonic glide,
    //    AND real rendered pixel paper-edge monotonicity (zero reverse jump or end overshoot!)
    await page.evaluate((p) => window.aiOffice.openPath(p), docxPath)
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toBeVisible({ timeout: 30_000 })
    await page.waitForTimeout(900)
    const initialDocs = await getViewSummary(app)
    expect(initialDocs.activeBounds?.x).toBe(304)
    expect(initialDocs.windowCount).toBe(1)
    expect(initialDocs.baseWindowCount).toBe(1)
    const docsWinW = await app.evaluate(
      ({ BrowserWindow }) => BrowserWindow.getAllWindows()[0]!.getContentBounds().width,
    )
    const docsClosedW = docsWinW - 44

    await resetBoundsLog(app)
    const collapsePaperSamples: PixelSample[] = []
    const openPaperX = await sampleDocsPaperScreenLeftDip(app)
    expect(openPaperX).not.toBeNull()
    collapsePaperSamples.push(openPaperX!)
    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    const cStart = Date.now()
    while (Date.now() - cStart < 260) {
      const px = await sampleDocsPaperScreenLeftDip(app)
      if (px !== null) collapsePaperSamples.push(px)
    }
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(44)
    await page.waitForTimeout(160)
    const closedPaperX = await sampleDocsPaperScreenLeftDip(app)
    expect(closedPaperX).not.toBeNull()
    collapsePaperSamples.push(closedPaperX!)
    assertMonotonicMotion(await readBoundsLog(app), 'collapse', {
      expectConstantWidthDuringGlide: true,
      closedWidth: docsClosedW,
    })
    assertMonotonicPixels(collapsePaperSamples, 'collapse')
    // Single live editor surface — never duplicated/ghosted
    expect(await docsView.locator('.ProseMirror').count()).toBe(1)
    expect((await getViewSummary(app)).baseWindowCount).toBe(1)

    await resetBoundsLog(app)
    const expandPaperSamples: PixelSample[] = [closedPaperX!]
    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    const eStart = Date.now()
    while (Date.now() - eStart < 260) {
      const px = await sampleDocsPaperScreenLeftDip(app)
      if (px !== null) expandPaperSamples.push(px)
    }
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(304)
    await page.waitForTimeout(160)
    const reopenedPaperX = await sampleDocsPaperScreenLeftDip(app)
    expect(reopenedPaperX).not.toBeNull()
    expandPaperSamples.push(reopenedPaperX!)
    assertMonotonicMotion(await readBoundsLog(app), 'expand', {
      expectConstantWidthDuringGlide: true,
      closedWidth: docsClosedW,
    })
    expect(Math.abs(reopenedPaperX!.x - openPaperX!.x)).toBeLessThanOrEqual(2)
    assertMonotonicPixels(expandPaperSamples, 'expand')
    expect(await docsView.locator('.ProseMirror').count()).toBe(1)
    expect((await getViewSummary(app)).baseWindowCount).toBe(1)

    // 3. Rapid double-click & mid-flight interruption -> cleanly settles back to open at x=304
    await page.locator('.tab-sidebar-toggle-btn').dblclick()
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(304)
    await page.waitForTimeout(200)
    expect((await getViewSummary(app)).activeBounds?.x).toBe(304)

    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    await page.waitForTimeout(65)
    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(304)
    await page.waitForTimeout(200)
    expect((await getViewSummary(app)).activeBounds?.x).toBe(304)

    // 4. Panel switch to Search -> focus must land on search input immediately
    const ribbonButtons = page.locator('.ws-ribbon-btn')
    await ribbonButtons.nth(1).click()
    const searchFocused = await page.evaluate(
      () => document.activeElement?.classList.contains('ws-text-input') === true,
    )
    expect(searchFocused).toBe(true)
    await ribbonButtons.nth(0).click()

    // 5. Runtime Light -> Dark theme switch via real IPC, verify Docs & Ctrl+\ in Dark theme
    await page.evaluate(() => window.aiOffice.setTheme('dark'))
    await page.waitForTimeout(300)

    await resetBoundsLog(app)
    await page.locator('.tab-sidebar-toggle-btn').click()
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(44)
    await page.waitForTimeout(160)
    assertMonotonicMotion(await readBoundsLog(app), 'collapse', {})

    await resetBoundsLog(app)
    await app.evaluate(({ BrowserWindow }) => {
      const win = BrowserWindow.getAllWindows()[0]
      win?.webContents.sendInputEvent({ type: 'keyDown', keyCode: '\\', modifiers: ['control'] })
      win?.webContents.sendInputEvent({ type: 'keyUp', keyCode: '\\', modifiers: ['control'] })
    })
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(304)
    await page.waitForTimeout(160)
    assertMonotonicMotion(await readBoundsLog(app), 'expand', {})

    // 6. SHEETS (Dark): verify constant-width monotonic glide (zero grid canvas realloc mid-motion) + drag-resize
    await page.evaluate((p) => window.aiOffice.openPath(p), xlsxPath)
    const sheetsView = await waitForPageWithUrl(app, '://sheets/')
    await expect(sheetsView.locator('canvas').first()).toBeVisible({ timeout: 30_000 })
    await page.waitForTimeout(450)
    const winW = await app.evaluate(
      ({ BrowserWindow }) => BrowserWindow.getAllWindows()[0]!.getContentBounds().width,
    )
    const closedWidth = winW - 44

    await resetBoundsLog(app)
    await page.locator('.tab-sidebar-toggle-btn').click()
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(44)
    await page.waitForTimeout(160)
    assertMonotonicMotion(await readBoundsLog(app), 'collapse', {
      expectConstantWidthDuringGlide: true,
      closedWidth,
    })

    await resetBoundsLog(app)
    await page.locator('.tab-sidebar-toggle-btn').click()
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(304)
    await page.waitForTimeout(160)
    assertMonotonicMotion(await readBoundsLog(app), 'expand', {
      expectConstantWidthDuringGlide: true,
      closedWidth,
    })
    expect((await getViewSummary(app)).baseWindowCount).toBe(1)

    const resizerBox = await page.locator('.ws-resizer').boundingBox()
    expect(resizerBox).toBeTruthy()
    await page.mouse.move(resizerBox!.x + resizerBox!.width / 2, resizerBox!.y + 120)
    await page.mouse.down()
    await page.mouse.move(resizerBox!.x + resizerBox!.width / 2 + 60, resizerBox!.y + 120, {
      steps: 6,
    })
    await page.mouse.up()
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x ?? 0, { timeout: 3_000 })
      .toBeGreaterThanOrEqual(360)

    // Restore sidebar width to 260px for Slides & Markdown pixel-level monotonicity checks
    await page.evaluate(() => window.aiOfficeSidebar.updateState({ width: 260 }))
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(304)

    // 7. SLIDES (Dark): verify pixel-level slide left-edge monotonicity on Collapse & Expand
    //    (guards against Expand start kickback & Konva mid-glide jumps)
    await page.evaluate(() => window.aiOffice.newSlide())
    const slidesView = await waitForPageWithUrl(app, '://slides/')
    await expect(slidesView.locator('.stage-zoom-box')).toBeVisible({ timeout: 30_000 })
    await page.waitForTimeout(700)

    const slideOpenX = await sampleBrightRegionScreenLeftDip(app, 0.55, 200)
    expect(slideOpenX).not.toBeNull()
    const slideCollapseSamples: PixelSample[] = [slideOpenX!]
    await resetBoundsLog(app)
    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    const scStart = Date.now()
    while (Date.now() - scStart < 260) {
      const px = await sampleBrightRegionScreenLeftDip(app, 0.55, 200)
      if (px !== null) slideCollapseSamples.push(px)
    }
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(44)
    await page.waitForTimeout(160)
    const slideClosedX = await sampleBrightRegionScreenLeftDip(app, 0.55, 200)
    expect(slideClosedX).not.toBeNull()
    slideCollapseSamples.push(slideClosedX!)
    assertMonotonicPixels(slideCollapseSamples, 'collapse')

    const slideExpandSamples: PixelSample[] = [slideClosedX!]
    await resetBoundsLog(app)
    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    const seStart = Date.now()
    while (Date.now() - seStart < 260) {
      const px = await sampleBrightRegionScreenLeftDip(app, 0.55, 200)
      if (px !== null) slideExpandSamples.push(px)
    }
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(304)
    await page.waitForTimeout(160)
    const slideReopenX = await sampleBrightRegionScreenLeftDip(app, 0.55, 200)
    expect(slideReopenX).not.toBeNull()
    slideExpandSamples.push(slideReopenX!)
    expect(Math.abs(slideReopenX!.x - slideOpenX!.x)).toBeLessThanOrEqual(3)
    assertMonotonicPixels(slideExpandSamples, 'expand')

    // 8. MARKDOWN (Light): verify pixel-level centered text left-edge monotonicity on Collapse & Expand
    //    (guards against uncompensated const-width +101/-129 DIP jumps)
    await page.evaluate(() => window.aiOffice.setTheme('light'))
    await page.waitForTimeout(300)
    await page.evaluate((p) => window.aiOffice.openPath(p), mdPath)
    const mdView = await waitForPageWithUrl(app, '://markdown/')
    await expect(mdView.locator('.doc-page')).toBeVisible({ timeout: 30_000 })
    await page.waitForTimeout(600)

    const mdOpenX = await sampleDarkTextScreenLeftDip(app)
    expect(mdOpenX).not.toBeNull()
    const mdCollapseSamples: PixelSample[] = [mdOpenX!]
    await resetBoundsLog(app)
    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    const mcStart = Date.now()
    while (Date.now() - mcStart < 260) {
      const px = await sampleDarkTextScreenLeftDip(app)
      if (px !== null) mdCollapseSamples.push(px)
    }
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(44)
    await page.waitForTimeout(160)
    const mdClosedX = await sampleDarkTextScreenLeftDip(app)
    expect(mdClosedX).not.toBeNull()
    mdCollapseSamples.push(mdClosedX!)
    assertMonotonicPixels(mdCollapseSamples, 'collapse')

    const mdExpandSamples: PixelSample[] = [mdClosedX!]
    await resetBoundsLog(app)
    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    const meStart = Date.now()
    while (Date.now() - meStart < 260) {
      const px = await sampleDarkTextScreenLeftDip(app)
      if (px !== null) mdExpandSamples.push(px)
    }
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(304)
    await page.waitForTimeout(160)
    const mdReopenX = await sampleDarkTextScreenLeftDip(app)
    expect(mdReopenX).not.toBeNull()
    mdExpandSamples.push(mdReopenX!)
    expect(Math.abs(mdReopenX!.x - mdOpenX!.x)).toBeLessThanOrEqual(3)
    assertMonotonicPixels(mdExpandSamples, 'expand')

    // 9. HTML (Light, centered margin:0 auto 700px desktop card): verify pixel-level
    //    monotonicity on Collapse & Expand (guards against +101/-129 DIP desktop HTML jump)
    await page.evaluate((p) => window.aiOffice.openPath(p), htmlPath)
    const htmlView = await waitForPageWithUrl(app, '://html/')
    await expect(htmlView.locator('.preview-frame')).toBeVisible({ timeout: 30_000 })
    await page.waitForTimeout(800)

    const htmlOpenX = await sampleDarkTextScreenLeftDip(app)
    expect(htmlOpenX).not.toBeNull()
    const htmlCollapseSamples: PixelSample[] = [htmlOpenX!]
    await resetBoundsLog(app)
    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    const hcStart = Date.now()
    while (Date.now() - hcStart < 260) {
      const px = await sampleDarkTextScreenLeftDip(app)
      if (px !== null) htmlCollapseSamples.push(px)
    }
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(44)
    await page.waitForTimeout(160)
    const htmlClosedX = await sampleDarkTextScreenLeftDip(app)
    expect(htmlClosedX).not.toBeNull()
    htmlCollapseSamples.push(htmlClosedX!)
    assertMonotonicPixels(htmlCollapseSamples, 'collapse')

    const htmlExpandSamples: PixelSample[] = [htmlClosedX!]
    await resetBoundsLog(app)
    await page.evaluate(() =>
      document.querySelector<HTMLButtonElement>('.tab-sidebar-toggle-btn')?.click(),
    )
    const heStart = Date.now()
    while (Date.now() - heStart < 260) {
      const px = await sampleDarkTextScreenLeftDip(app)
      if (px !== null) htmlExpandSamples.push(px)
    }
    await expect
      .poll(async () => (await getViewSummary(app)).activeBounds?.x, { timeout: 3_000 })
      .toBe(304)
    await page.waitForTimeout(160)
    const htmlReopenX = await sampleDarkTextScreenLeftDip(app)
    expect(htmlReopenX).not.toBeNull()
    htmlExpandSamples.push(htmlReopenX!)
    expect(Math.abs(htmlReopenX!.x - htmlOpenX!.x)).toBeLessThanOrEqual(3)
    assertMonotonicPixels(htmlExpandSamples, 'expand')
    // Verify user inline transform (rotate(4deg)) & transition survived Collapse + Expand intact!
    const preservedHtmlStyles = await htmlView
      .frameLocator('.preview-frame')
      .locator('.card')
      .evaluate((el) => {
        const h = el as HTMLElement
        return {
          inlineTransform: h.style.transform,
          inlineTransition: h.style.transition,
          inlineTranslate: h.style.translate,
          inlineWillChange: h.style.willChange,
          computedTransform: getComputedStyle(h).transform,
        }
      })
    expect(preservedHtmlStyles.inlineTransform).toBe('rotate(4deg)')
    expect(preservedHtmlStyles.inlineTransition).toBe('opacity 0.2s')
    expect(preservedHtmlStyles.inlineTranslate).toBe('')
    expect(preservedHtmlStyles.inlineWillChange).toBe('')
    expect(preservedHtmlStyles.computedTransform).toMatch(
      /^matrix\(0\.99\d*, 0\.06\d*, -0\.06\d*, 0\.99\d*,/,
    )
    expect((await getViewSummary(app)).baseWindowCount).toBe(1)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir, { recursive: true, force: true })
  }
})
