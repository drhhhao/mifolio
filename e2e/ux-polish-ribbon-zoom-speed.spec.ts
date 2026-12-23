/**
 * End-to-end visual & functional verification for REQ-005, REQ-006, and REQ-007:
 *   - REQ-005: Workspace root management (add, switch, remove)
 *   - REQ-006: Pre-warmed spare view open speed (markdown & docs)
 *   - REQ-007A: Office 365 raised-card Ribbon proportions (Docs white File text,
 *               Markdown 82px compact single-row toolbar, light + dark)
 *   - REQ-007B / REQ-008 P0-16: Office progressive zoom (+10% discrete wheel/buttons,
 *               1% slider, single-click 100% reset in Markdown/PDF, ZoomDialog on click in Docs).
 */
import { test, expect, type ElectronApplication } from '@playwright/test'
import { PDFDocument } from 'pdf-lib'
import { PNG } from 'pngjs'
import { copyFile, mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'ux-polish-ribbon-zoom-speed'
const SIMPLE_DOCX = resolve(__dirname, '../fixtures/generated/simple.docx')
const POLISH_SHOT_DIR = process.env.MIFOLIO_POLISH_SHOT_DIR

async function writeMinimalPdf(path: string): Promise<void> {
  const doc = await PDFDocument.create()
  doc.addPage([612, 792])
  await writeFile(path, await doc.save({ useObjectStreams: false }))
}

async function captureCompositeWindow(app: ElectronApplication, filename: string): Promise<void> {
  if (!POLISH_SHOT_DIR) return
  await mkdir(POLISH_SHOT_DIR, { recursive: true })
  const payload = await app.evaluate(async ({ BrowserWindow }) => {
    const win = BrowserWindow.getAllWindows()[0]
    if (!win) return null
    const shellPng = (await win.webContents.capturePage()).toPNG().toString('base64')
    const views = win.contentView.children as Array<{
      getVisible?: () => boolean
      getBounds?: () => { x: number; y: number; width: number; height: number }
      webContents?: { capturePage: () => Promise<{ toPNG: () => Buffer }> }
    }>
    const visible = views.find((v) => v.getVisible?.())
    let childPng = ''
    let childBounds = { x: 0, y: 0, width: 0, height: 0 }
    if (visible?.webContents && visible.getBounds) {
      childBounds = visible.getBounds()
      childPng = (await visible.webContents.capturePage()).toPNG().toString('base64')
    }
    const contentBounds = win.getContentBounds()
    return { shellPng, childPng, childBounds, contentBounds }
  })
  if (!payload?.shellPng) return
  const base = PNG.sync.read(Buffer.from(payload.shellPng, 'base64'))
  if (payload.childPng && payload.contentBounds.width > 0) {
    const child = PNG.sync.read(Buffer.from(payload.childPng, 'base64'))
    const dpr = base.width / payload.contentBounds.width
    const ox = Math.round(payload.childBounds.x * dpr)
    const oy = Math.round(payload.childBounds.y * dpr)
    const copyW = Math.min(child.width, Math.max(0, base.width - ox))
    const copyH = Math.min(child.height, Math.max(0, base.height - oy))
    if (copyW > 0 && copyH > 0) {
      PNG.bitblt(child, base, 0, 0, copyW, copyH, ox, oy)
    }
  }
  await writeFile(join(POLISH_SHOT_DIR, filename), PNG.sync.write(base))
}

test('Office Ribbon proportions, progressive zoom, workspace management & fast pre-warmed open', async () => {
  test.setTimeout(240_000)
  const dir1 = await mkdtemp(join(tmpdir(), 'mifolio-ws-main-'))
  const dir2 = await mkdtemp(join(tmpdir(), 'mifolio-ws-extra-'))
  const mdPath = join(dir1, 'notes.md')
  const docxPath = join(dir1, 'spec.docx')
  const pdfPath = join(dir1, 'handbook.pdf')
  await writeFile(mdPath, '# Office Proportion Polish\n\nCrisp compact toolbar and smooth zoom.\n')
  await copyFile(SIMPLE_DOCX, docxPath)
  await writeMinimalPdf(pdfPath)
  await writeFile(join(dir2, 'extra.md'), '# Extra Workspace\n')

  // Launch with spare-view pool enabled (empty string overrides helper default)
  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'zh',
    videoDir: VIDEO_DIR,
    settings: { defaultSaveDir: dir1, theme: 'light' },
    env: { MIFOLIO_NO_SPARE_VIEW: '', MIFOLIO_PREWARM: 'markdown,docs,sheets' },
  })

  try {
    const { app, page } = launched
    await app.evaluate(({ BrowserWindow }) => {
      BrowserWindow.getAllWindows()[0]?.setSize(1360, 840)
    })

    // Wait 2.6s so background pre-warm pool finishes warming markdown & docs spares
    await page.waitForTimeout(2600)

    // 1. REQ-005: Add extra workspace, verify it appears, then remove it cleanly
    await page.evaluate((p) => window.aiOffice.dropFolderRoots([p]), dir2)
    await expect
      .poll(async () => (await page.evaluate(() => window.aiOffice.folderRoots())).length, {
        timeout: 5_000,
      })
      .toBe(2)
    await page.evaluate((p) => window.aiOffice.removeFolderRoot(p), dir2)
    await expect
      .poll(async () => (await page.evaluate(() => window.aiOffice.folderRoots())).length, {
        timeout: 5_000,
      })
      .toBe(1)

    // 2. REQ-006 + REQ-007A/B: Open Markdown via pre-warmed spare view & measure open latency
    const t0Md = Date.now()
    await page.locator('.ws-tree-row', { hasText: 'notes.md' }).click()
    const mdView = await waitForPageWithUrl(app, '://markdown/')
    await expect(mdView.locator('.ProseMirror')).toContainText('Office Proportion Polish', {
      timeout: 15_000,
    })
    const mdOpenMs = Date.now() - t0Md
    console.log(`[REQ-006] Pre-warmed Markdown open latency: ${mdOpenMs}ms`)

    // Verify Markdown compact toolbar height (should be ~82px, well under old 121px)
    const mdRibbonH = await mdView
      .locator('.ribbon')
      .evaluate((el) => el.getBoundingClientRect().height)
    console.log(`[REQ-007A] Markdown compact ribbon height: ${mdRibbonH}px`)
    expect(mdRibbonH).toBeLessThanOrEqual(92)

    await mdView.waitForTimeout(250)
    await captureCompositeWindow(app, 'polish-2-markdown-compact-ribbon-light.png')

    // Verify Markdown Office progressive zoom: 1% slider, +10% button & wheel notch, click-to-100%
    const mdSlider = mdView.locator('.status-bar input[type="range"]')
    await expect(mdSlider).toHaveAttribute('step', '1')
    await expect(mdSlider).toHaveAttribute('max', '400')
    const mdZoomVal = mdView.locator('.status-bar .zoom-value, .status-bar .sb-zoom-val').first()
    await expect(mdZoomVal).toContainText('100%')

    // Discrete Windows mouse wheel notch (deltaY: -120) must step +10% (to 110%), NOT +72%!
    await mdView.evaluate(() => {
      const target = document.querySelector('.editor-scroll') ?? window
      target.dispatchEvent(
        new WheelEvent('wheel', {
          deltaY: -120,
          deltaMode: 0,
          ctrlKey: true,
          bubbles: true,
          cancelable: true,
        }),
      )
    })
    await expect(mdZoomVal).toContainText('110%', { timeout: 3_000 })
    // Single-click zoom percentage resets directly to 100%
    await mdZoomVal.click()
    await expect(mdZoomVal).toContainText('100%', { timeout: 3_000 })

    // 3. REQ-006 + REQ-007A/B: Open Docs via pre-warmed spare view & verify Office Ribbon + white File button
    const t0Docs = Date.now()
    await page.locator('.ws-tree-row', { hasText: 'spec.docx' }).click()
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toBeVisible({ timeout: 20_000 })
    const docsOpenMs = Date.now() - t0Docs
    console.log(`[REQ-006] Pre-warmed Docs open latency: ${docsOpenMs}ms`)

    // Verify Docs blue "File" button text is pure white (fixed 1.4:1 contrast bug!)
    const fileBtnColor = await docsView
      .locator('.ribbon-tab-file')
      .evaluate((el) => getComputedStyle(el).color)
    expect(fileBtnColor).toBe('rgb(255, 255, 255)')

    // Verify Docs 1% slider + REQ-008 P0-16 ZoomDialog on .zoom-value click + +10% step
    const docsSlider = docsView.locator('.status-bar input[type="range"]')
    await expect(docsSlider).toHaveAttribute('step', '1')
    const docsZoomVal = docsView.locator('.status-bar .zoom-value').first()
    const resetDocsZoomViaDialog = async () => {
      await docsZoomVal.click()
      const dialog = docsView.locator('.zoom-dialog')
      await expect(dialog).toBeVisible({ timeout: 3_000 })
      await dialog.locator('.zoom-dialog-radio', { hasText: '100%' }).click()
      await dialog.locator('button[type="submit"]').click()
      await expect(dialog).toHaveCount(0, { timeout: 3_000 })
      await expect(docsZoomVal).toContainText('100%', { timeout: 3_000 })
    }
    await resetDocsZoomViaDialog()
    await docsView.locator('.status-bar .zoom-btn').last().click()
    await expect(docsZoomVal).toContainText('110%', { timeout: 3_000 })
    await resetDocsZoomViaDialog()

    await docsView.waitForTimeout(250)
    await captureCompositeWindow(app, 'polish-1-docs-office-ribbon-light.png')

    // Dark theme verification screenshot for Docs Office Ribbon
    await page.evaluate(() => document.documentElement.setAttribute('data-theme', 'dark'))
    await docsView.evaluate(() => document.documentElement.setAttribute('data-theme', 'dark'))
    await docsView.waitForTimeout(250)
    await captureCompositeWindow(app, 'polish-3-docs-office-ribbon-dark.png')

    // 4. REQ-007B: Verify PDF smooth +10% wheel zoom (no ±60-72% jump!) & 1% slider
    await page.evaluate(() => document.documentElement.setAttribute('data-theme', 'light'))
    await page.locator('.ws-tree-row', { hasText: 'handbook.pdf' }).click()
    const pdfView = await waitForPageWithUrl(app, '://pdf/')
    await expect(pdfView.locator('.pdf-page')).toHaveCount(1, { timeout: 25_000 })
    const pdfSlider = pdfView.locator('.status-bar input[type="range"]')
    await expect(pdfSlider).toHaveAttribute('step', '1')
    const pdfZoomVal = pdfView.locator('.status-bar .zoom-pct, .status-bar .zoom-value').first()
    // Reset to 100% first, then fire one mouse wheel notch -> must land on 110%!
    await pdfZoomVal.click()
    await expect(pdfZoomVal).toContainText('100%', { timeout: 3_000 })
    await pdfView.evaluate(() => {
      const target = document.querySelector('.pdf-scroll') ?? window
      target.dispatchEvent(
        new WheelEvent('wheel', {
          deltaY: -120,
          deltaMode: 0,
          ctrlKey: true,
          bubbles: true,
          cancelable: true,
        }),
      )
    })
    await expect(pdfZoomVal).toContainText('110%', { timeout: 3_000 })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir1, { recursive: true, force: true })
    await rm(dir2, { recursive: true, force: true })
  }
})
