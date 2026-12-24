/**
 * Real Electron Playwright E2E suite for REQ-008 Shell & Suite-Wide features:
 *   1. P0-16: Silent launch verification, full 7-editor boot, zero pageerror/console errors
 *   2. P0-16: ExternalReloadToast 23-locale rendering (zh-TW Traditional Chinese)
 *   3. P2-01: Detached window silent parity, external-sync conflict banner, and splitBeside sync-scroll
 *   4. P2-02: Central CrashRecoveryBanner (pre-seeded recovery-manifest.json), MS Office ~$ lockfiles,
 *             and expanded openable format routing (.rtf, .docm, .pptm, .ppsx, .potx, .xlsb, .xltx)
 *   5. P2-08: 175% & 200% UI scale ceiling persistence + RTL (ar) Workspace Sidebar mirroring
 *   6. P1-16: Headless CLI --all-sheets multi-sheet PDF export verified with pdf-lib
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import { PNG } from 'pngjs'
import { spawn } from 'node:child_process'
import { existsSync } from 'node:fs'
import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { blankBoard } from '../apps/whiteboard/src/shared/board'
import type { TabsApi } from '../apps/shell/src/shared/tabs-api'
import {
  SHELL_DIR,
  closeAndSaveVideo,
  launchShell,
  screenshotPath,
  waitForPageWithUrl,
} from './helpers'

const SIMPLE_DOCX = resolve(__dirname, '../fixtures/generated/simple.docx')
const KITCHEN_DOCX = resolve(__dirname, '../fixtures/generated/kitchen-sink.docx')

async function writeMinimalPptx(path: string, slideText: string): Promise<void> {
  const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
  const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
  const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const escaped = slideText.replace(/[<>&]/g, '')
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800">' +
    '<a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr>' +
    `<a:t>${escaped}</a:t></a:r></a:p></p:txBody></p:sp>` +
    '</p:spTree></p:cSld></p:sld>'
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/officeDocument" Target="ppt/presentation.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file('ppt/slides/slide1.xml', slide)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function writeTwoSheetXlsx(path: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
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
      '<sheets>' +
      '<sheet name="Summary" sheetId="1" r:id="rId1"/>' +
      '<sheet name="Details" sheetId="2" r:id="rId2"/>' +
      '</sheets>' +
      '</workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<dimension ref="A1:B3"/>' +
      '<sheetData>' +
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Quarter</t></is></c><c r="B1" t="inlineStr"><is><t>Revenue</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>Q1 Summary</t></is></c><c r="B2"><v>1200</v></c></row>' +
      '<row r="3"><c r="A3" t="inlineStr"><is><t>Q2 Summary</t></is></c><c r="B3"><v>1850</v></c></row>' +
      '</sheetData>' +
      '</worksheet>',
  )
  zip.file(
    'xl/worksheets/sheet2.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<dimension ref="A1:B3"/>' +
      '<sheetData>' +
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Region</t></is></c><c r="B1" t="inlineStr"><is><t>Units</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>North Details</t></is></c><c r="B2"><v>42</v></c></row>' +
      '<row r="3"><c r="A3" t="inlineStr"><is><t>South Details</t></is></c><c r="B3"><v>67</v></c></row>' +
      '</sheetData>' +
      '</worksheet>',
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
}

async function writeMinimalPdf(path: string): Promise<void> {
  const doc = await PDFDocument.create()
  doc.addPage([612, 792])
  await writeFile(path, await doc.save({ useObjectStreams: false }))
}

async function saveCompositeScreenshot(app: ElectronApplication, name: string): Promise<string> {
  const outPath = screenshotPath(name)
  await mkdir(dirname(outPath), { recursive: true })
  const payload = await app.evaluate(async ({ BrowserWindow }) => {
    const win = BrowserWindow.getAllWindows()[0]
    if (!win || win.isDestroyed()) return null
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
  if (!payload?.shellPng) return outPath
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
  await writeFile(outPath, PNG.sync.write(base))
  return outPath
}

async function getActiveViewBounds(app: ElectronApplication): Promise<{
  winContentWidth: number
  winContentHeight: number
  viewBounds: { x: number; y: number; width: number; height: number } | null
} | null> {
  return app.evaluate(({ BrowserWindow }) => {
    const win = BrowserWindow.getAllWindows()[0]
    if (!win || win.isDestroyed()) return null
    const content = win.getContentBounds()
    const views = win.contentView.children as Array<{
      getVisible?: () => boolean
      getBounds?: () => { x: number; y: number; width: number; height: number }
    }>
    const visible = views.find((v) => v.getVisible?.())
    return {
      winContentWidth: content.width,
      winContentHeight: content.height,
      viewBounds: visible?.getBounds?.() ?? null,
    }
  })
}

async function assertAllWindowsSilent(app: ElectronApplication): Promise<void> {
  const states = await app.evaluate(({ BrowserWindow }) =>
    BrowserWindow.getAllWindows()
      .filter((w) => !w.isDestroyed())
      .map((w) => ({
        title: w.getTitle(),
        visible: w.isVisible(),
        focused: w.isFocused(),
      })),
  )
  expect(states.length).toBeGreaterThan(0)
  for (const s of states) {
    expect(s.visible, `Window "${s.title}" must stay hidden in silent E2E`).toBe(false)
    expect(s.focused, `Window "${s.title}" must never steal focus in silent E2E`).toBe(false)
  }
}

function attachErrorCollector(page: Page, label: string, errors: string[]): void {
  page.on('pageerror', (err) => {
    errors.push(`[${label} pageerror] ${err.message}`)
  })
  page.on('console', (msg) => {
    if (msg.type() === 'error') {
      errors.push(`[${label} console.error] ${msg.text()}`)
    }
  })
}

test.describe('REQ-008 Shell & Suite-Wide Real Electron E2E', () => {
  test('1. P0-16: Silent boot, all 7 editors open cleanly with zero pageerror/console errors', async () => {
    test.setTimeout(240_000)
    const dir = await mkdtemp(join(tmpdir(), 'mifolio-req008-boot-'))
    const mdPath = join(dir, 'notes.md')
    const docxPath = join(dir, 'spec.docx')
    const xlsxPath = join(dir, 'sheet.xlsx')
    const pptxPath = join(dir, 'deck.pptx')
    const pdfPath = join(dir, 'guide.pdf')
    const htmlPath = join(dir, 'page.html')
    const wbPath = join(dir, 'board.whiteboard')

    await writeFile(mdPath, '# Boot Verification\n\nZero console errors expected.\n', 'utf8')
    await copyFile(SIMPLE_DOCX, docxPath)
    await writeTwoSheetXlsx(xlsxPath)
    await writeMinimalPptx(pptxPath, 'Boot Slides OK')
    await writeMinimalPdf(pdfPath)
    await writeFile(
      htmlPath,
      '<!doctype html><html><body><h1>HTML Boot OK</h1></body></html>',
      'utf8',
    )
    await writeFile(wbPath, JSON.stringify(blankBoard('Boot Board')), 'utf8')

    const errors: string[] = []
    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      videoDir: 'req008-boot',
      settings: { defaultSaveDir: dir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1' },
    })

    try {
      const { app, page } = launched
      attachErrorCollector(page, 'shell', errors)
      app.on('window', (winPage) => {
        const label = winPage.url() || 'child-view'
        attachErrorCollector(winPage, label, errors)
      })

      // Silent window assertion immediately after launch.
      await assertAllWindowsSilent(app)

      await app.evaluate(({ BrowserWindow }) => {
        BrowserWindow.getAllWindows()[0]?.setSize(1360, 840)
      })
      await expect(page.locator('.ws-sidebar')).toBeVisible()

      // Open Docs
      await page.evaluate((p) => window.aiOffice.openPath(p), docxPath)
      const docsView = await waitForPageWithUrl(app, '://docs/')
      await expect(docsView.locator('.ProseMirror')).toBeVisible({ timeout: 30_000 })

      // Open Sheets
      await page.evaluate((p) => window.aiOffice.openPath(p), xlsxPath)
      const sheetsView = await waitForPageWithUrl(app, '://sheets/')
      await expect(sheetsView.locator('canvas').first()).toBeVisible({ timeout: 30_000 })

      // Open Slides
      await page.evaluate((p) => window.aiOffice.openPath(p), pptxPath)
      const slidesView = await waitForPageWithUrl(app, '://slides/')
      await expect(slidesView.locator('canvas').first()).toBeVisible({ timeout: 30_000 })

      // Open Markdown
      await page.evaluate((p) => window.aiOffice.openPath(p), mdPath)
      const mdView = await waitForPageWithUrl(app, '://markdown/')
      await expect(mdView.locator('.ProseMirror')).toContainText('Boot Verification', {
        timeout: 30_000,
      })

      // Open PDF
      await page.evaluate((p) => window.aiOffice.openPath(p), pdfPath)
      const pdfView = await waitForPageWithUrl(app, '://pdf/')
      await expect(pdfView.locator('.pdf-page')).toHaveCount(1, { timeout: 30_000 })

      // Open HTML
      await page.evaluate((p) => window.aiOffice.openPath(p), htmlPath)
      const htmlView = await waitForPageWithUrl(app, '://html/')
      await expect(htmlView.locator('iframe').first()).toBeVisible({ timeout: 20_000 })

      // Open Whiteboard
      await page.evaluate((p) => window.aiOffice.openPath(p), wbPath)
      const wbView = await waitForPageWithUrl(app, '://whiteboard/')
      await expect(wbView.locator('svg').first()).toBeVisible({ timeout: 20_000 })

      // Window must still be invisible and unfocused after opening all 7 editors.
      await assertAllWindowsSilent(app)
      await saveCompositeScreenshot(app, 'req008-1-boot-7-editors')

      expect(errors, `Unexpected runtime console/page errors:\n${errors.join('\n')}`).toEqual([])
    } finally {
      await closeAndSaveVideo(launched, 'req008-boot')
      await rm(dir, { recursive: true, force: true })
    }
  })

  test('2. P0-16: ExternalReloadToast renders Traditional Chinese (zh-TW) label', async () => {
    test.setTimeout(180_000)
    const dir = await mkdtemp(join(tmpdir(), 'mifolio-req008-zhtw-'))
    const mdPath = join(dir, 'zhtw-notes.md')
    const docxPath = join(dir, 'zhtw-doc.docx')
    await writeFile(mdPath, '# Traditional Chinese Toast\n\nInitial version.\n', 'utf8')
    await copyFile(SIMPLE_DOCX, docxPath)

    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'zh-TW',
      videoDir: 'req008-zhtw-toast',
      settings: { defaultSaveDir: dir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1' },
    })

    try {
      const { app, page } = launched
      await assertAllWindowsSilent(app)

      // Open Markdown file and trigger external clean hot-reload.
      await page.evaluate((p) => window.aiOffice.openPath(p), mdPath)
      const mdView = await waitForPageWithUrl(app, '://markdown/')
      await expect(mdView.locator('.ProseMirror')).toContainText('Traditional Chinese Toast', {
        timeout: 30_000,
      })

      await writeFile(
        mdPath,
        '# Traditional Chinese Toast\n\nUpdated externally on disk.\n',
        'utf8',
      )
      const mdToast = mdView.locator('.external-reload-toast')
      await expect(mdToast).toBeVisible({ timeout: 10_000 })
      const mdToastText = (await mdToast.innerText()).trim()
      expect(mdToastText).toContain('AI 有過改動')
      expect(mdToastText).not.toContain('AI 有过改动')
      expect(mdToastText).not.toContain('AI made changes')
      await saveCompositeScreenshot(app, 'req008-2-zhtw-toast-md')

      // Also verify Docs (.docx) renders the exact Traditional Chinese label on reload.
      await page.evaluate((p) => window.aiOffice.openPath(p), docxPath)
      const docsView = await waitForPageWithUrl(app, '://docs/')
      await expect(docsView.locator('.ProseMirror')).toBeVisible({ timeout: 30_000 })
      const beforeDocsText = await docsView.locator('.ProseMirror').innerText()
      await copyFile(KITCHEN_DOCX, docxPath)
      await expect
        .poll(async () => docsView.locator('.ProseMirror').innerText(), { timeout: 15_000 })
        .not.toBe(beforeDocsText)
      const docsToast = docsView.locator('.external-reload-toast')
      await expect(docsToast).toBeVisible({ timeout: 5_000 })
      const docsToastText = (await docsToast.innerText()).trim()
      expect(docsToastText).toContain('AI 有過改動')
      expect(docsToastText).not.toContain('AI 有过改动')
      expect(docsToastText).not.toContain('AI made changes')
    } finally {
      await closeAndSaveVideo(launched, 'req008-zhtw-toast')
      await rm(dir, { recursive: true, force: true })
    }
  })

  test('3. P2-01: Detached window silent parity, external-sync conflict banner & splitBeside sync-scroll', async () => {
    test.setTimeout(180_000)
    const dir = await mkdtemp(join(tmpdir(), 'mifolio-req008-detached-'))
    const leftPath = join(dir, 'left.md')
    const rightPath = join(dir, 'right.md')
    const splitLeftPath = join(dir, 'split-left.md')
    const splitRightPath = join(dir, 'split-right.md')

    await writeFile(leftPath, '# Left Document\n\nPrimary tab content.\n', 'utf8')
    await writeFile(rightPath, '# Right Document\n\nDetached tab content.\n', 'utf8')
    await writeFile(splitLeftPath, '# Split Left\n\nSide by side left pane.\n', 'utf8')
    await writeFile(splitRightPath, '# Split Right\n\nSide by side right pane.\n', 'utf8')

    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      videoDir: 'req008-detached-sync',
      settings: { defaultSaveDir: dir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1' },
    })

    try {
      const { app, page } = launched
      await assertAllWindowsSilent(app)

      // Open right.md and detach it into its own window.
      await page.evaluate((p) => window.aiOffice.openPath(p), rightPath)
      const rightView = await waitForPageWithUrl(app, '://markdown/')
      await expect(rightView.locator('.ProseMirror')).toContainText('Detached tab content.', {
        timeout: 30_000,
      })

      const rightTabId = await page.evaluate(async () => {
        const tabs = await (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list()
        return tabs.find((t) => t.title === 'right.md')?.id
      })
      expect(rightTabId).toBeTruthy()

      await page.evaluate(
        (id) => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.detach(id),
        rightTabId!,
      )

      // Verify detached window exists and stays completely silent (hidden + unfocused).
      await expect
        .poll(
          async () =>
            app.evaluate(({ BrowserWindow }) =>
              BrowserWindow.getAllWindows()
                .filter((w) => !w.isDestroyed())
                .map((w) => ({
                  title: w.getTitle(),
                  visible: w.isVisible(),
                  focused: w.isFocused(),
                })),
            ),
          { timeout: 10_000 },
        )
        .toEqual(
          expect.arrayContaining([
            expect.objectContaining({ title: 'right.md', visible: false, focused: false }),
          ]),
        )
      await assertAllWindowsSilent(app)

      // Make detached document dirty, then modify its backing file on disk.
      await rightView.locator('.ProseMirror').click()
      await rightView.keyboard.press('End')
      await rightView.keyboard.type(' LOCAL_DETACHED_UNSAVED_EDIT')
      await expect(rightView.locator('.ProseMirror')).toContainText('LOCAL_DETACHED_UNSAVED_EDIT')
      await rightView.waitForTimeout(300)

      await writeFile(
        rightPath,
        '# Right Document\n\nEXTERNAL_CONFLICT_ON_DETACHED_WINDOW\n',
        'utf8',
      )

      // Detached window must receive external-sync conflict banner state:
      // title prefixed with "[Modified externally] ", view shifted down, and conflict tracked in snapshot.
      await expect
        .poll(
          async () =>
            app.evaluate(({ BrowserWindow }) => {
              const detached = BrowserWindow.getAllWindows().find(
                (w) => !w.isDestroyed() && w.getTitle().includes('right.md'),
              )
              if (!detached) return null
              const child = detached.contentView.children[0] as
                | { getBounds?: () => { x: number; y: number; width: number; height: number } }
                | undefined
              return {
                title: detached.getTitle(),
                childY: child?.getBounds?.().y ?? 0,
              }
            }),
          { timeout: 10_000 },
        )
        .toEqual(
          expect.objectContaining({
            title: '[Modified externally] right.md',
            childY: expect.any(Number),
          }),
        )

      const detachedLayout = await app.evaluate(({ BrowserWindow }) => {
        const detached = BrowserWindow.getAllWindows().find(
          (w) => !w.isDestroyed() && w.getTitle().includes('right.md'),
        )
        const child = detached?.contentView.children[0] as
          { getBounds?: () => { x: number; y: number; width: number; height: number } } | undefined
        return child?.getBounds?.() ?? null
      })
      expect(detachedLayout?.y ?? 0).toBeGreaterThan(0)

      // External sync snapshot should track the detached tab id as conflicted.
      const syncSnapshot = await page.evaluate(() => window.aiOfficeExternalSync?.getSnapshot())
      expect(syncSnapshot?.conflictTabIds.some((id) => id.startsWith('detached:'))).toBe(true)
      // User's unsaved edit in detached window must still be intact.
      await expect(rightView.locator('.ProseMirror')).toContainText('LOCAL_DETACHED_UNSAVED_EDIT')

      // Close the detached dirty window cleanly without blocking.
      await app.evaluate(({ BrowserWindow, dialog }) => {
        dialog.showMessageBox = (async () => ({
          response: 1,
          checkboxChecked: false,
        })) as typeof dialog.showMessageBox
        const detached = BrowserWindow.getAllWindows().find(
          (w) => !w.isDestroyed() && w.getTitle().includes('right.md'),
        )
        detached?.close()
      })
      await expect
        .poll(
          async () =>
            app.evaluate(
              ({ BrowserWindow }) =>
                BrowserWindow.getAllWindows().filter((w) => !w.isDestroyed()).length,
            ),
          { timeout: 10_000 },
        )
        .toBe(1)

      // Part 3B: Open two docs and invoke real `splitBeside` from the tab context menu.
      await page.evaluate((p) => window.aiOffice.openPath(p), splitLeftPath)
      await expect(page.locator('.tab-item', { hasText: 'split-left.md' })).toBeVisible({
        timeout: 15_000,
      })
      await page.evaluate((p) => window.aiOffice.openPath(p), splitRightPath)
      await expect(page.locator('.tab-item', { hasText: 'split-right.md' })).toBeVisible({
        timeout: 15_000,
      })
      await page.waitForTimeout(500)

      const splitRightTabId = await page.evaluate(async () => {
        const tabs = await (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list()
        return tabs.find((t) => t.title === 'split-right.md')?.id
      })
      expect(splitRightTabId).toBeTruthy()

      // Capture the native tab context menu without blocking and invoke `splitBeside`.
      await app.evaluate(({ Menu }) => {
        const g = globalThis as typeof globalThis & { __req008TabMenu?: Electron.Menu }
        Menu.prototype.popup = function () {
          g.__req008TabMenu = this
        }
      })
      await page.evaluate(
        (id) =>
          (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.showTabMenu(id, 40, 20),
        splitRightTabId!,
      )
      await app.evaluate(({ BrowserWindow }) => {
        const g = globalThis as typeof globalThis & { __req008TabMenu?: Electron.Menu }
        const item = g.__req008TabMenu?.getMenuItemById('splitBeside')
        if (!item) throw new Error('splitBeside menu item not found')
        item.click(undefined as never, BrowserWindow.getAllWindows()[0]!, undefined as never)
      })

      // Verify 2 tiled windows exist and remain completely silent.
      await expect
        .poll(
          async () =>
            app.evaluate(
              ({ BrowserWindow }) =>
                BrowserWindow.getAllWindows().filter((w) => !w.isDestroyed()).length,
            ),
          { timeout: 10_000 },
        )
        .toBe(2)
      await assertAllWindowsSilent(app)

      // Exercise the live main-process `shell:sync-scroll-state`, `shell:sync-scroll-toggle`,
      // and `shell:sync-scroll-delta` IPC handlers between the two paired editor WebContents.
      const syncResult = await app.evaluate(async ({ BrowserWindow, ipcMain }) => {
        const windows = BrowserWindow.getAllWindows().filter((w) => !w.isDestroyed())
        const shellWin = windows.find((w) => w.webContents.getURL().includes('shell/out'))
        const detachedWin = windows.find((w) => w !== shellWin)
        if (!shellWin || !detachedWin) {
          return { ok: false, reason: 'missing shell or detached window' }
        }
        const shellViews = shellWin.contentView.children as Array<{
          getVisible?: () => boolean
          webContents?: Electron.WebContents
        }>
        const leftWc = shellViews.find((v) => v.getVisible?.())?.webContents
        const detachedViews = detachedWin.contentView.children as Array<{
          webContents?: Electron.WebContents
        }>
        const rightWc = detachedViews[0]?.webContents
        if (!leftWc || !rightWc) {
          return { ok: false, reason: 'missing paired editor webContents' }
        }

        const handlers = (
          ipcMain as unknown as {
            _invokeHandlers?: Map<
              string,
              (ev: { sender: Electron.WebContents }, ...a: unknown[]) => unknown
            >
          }
        )._invokeHandlers
        const stateHandler = handlers?.get('shell:sync-scroll-state')
        const toggleHandler = handlers?.get('shell:sync-scroll-toggle')
        if (!stateHandler || !toggleHandler) {
          return { ok: false, reason: 'sync-scroll IPC handlers not registered' }
        }

        const initialState = await stateHandler({ sender: leftWc })
        const disabledState = await toggleHandler({ sender: leftWc }, false)
        const reenabledState = await toggleHandler({ sender: leftWc }, true)

        // Intercept forwarded sync-scroll-delta messages on both WebContents to verify
        // forwarding A -> B and echo suppression B -> A within the 120ms window.
        const receivedByRight: unknown[] = []
        const receivedByLeft: unknown[] = []
        const origRightSend = rightWc.send.bind(rightWc)
        const origLeftSend = leftWc.send.bind(leftWc)
        rightWc.send = ((ch: string, ...args: unknown[]) => {
          if (ch === 'shell:sync-scroll-delta') receivedByRight.push(args[0])
          return origRightSend(ch, ...args)
        }) as typeof rightWc.send
        leftWc.send = ((ch: string, ...args: unknown[]) => {
          if (ch === 'shell:sync-scroll-delta') receivedByLeft.push(args[0])
          return origLeftSend(ch, ...args)
        }) as typeof leftWc.send

        try {
          ipcMain.emit('shell:sync-scroll-delta', { sender: leftWc }, { scrollRatio: 0.42 })
          // Immediate echo from rightWc within 120ms must be suppressed (zero echo loop!).
          ipcMain.emit('shell:sync-scroll-delta', { sender: rightWc }, { scrollRatio: 0.42 })

          // After echo suppression expires (>140ms), rightWc -> leftWc should forward cleanly.
          await new Promise((r) => setTimeout(r, 150))
          ipcMain.emit('shell:sync-scroll-delta', { sender: rightWc }, { scrollRatio: 0.65 })
        } finally {
          rightWc.send = origRightSend
          leftWc.send = origLeftSend
        }

        return {
          ok: true,
          leftWcId: leftWc.id,
          rightWcId: rightWc.id,
          initialState,
          disabledState,
          reenabledState,
          receivedByRight,
          receivedByLeft,
        }
      })

      expect(syncResult.ok, JSON.stringify(syncResult)).toBe(true)
      if (syncResult.ok) {
        expect(syncResult.initialState).toEqual({
          paired: true,
          enabled: true,
          peerWcId: syncResult.rightWcId,
        })
        expect(syncResult.disabledState).toEqual({
          paired: true,
          enabled: false,
          peerWcId: syncResult.rightWcId,
        })
        expect(syncResult.reenabledState).toEqual({
          paired: true,
          enabled: true,
          peerWcId: syncResult.rightWcId,
        })
        expect(syncResult.receivedByRight).toHaveLength(1)
        expect(syncResult.receivedByRight[0]).toMatchObject({ scrollRatio: 0.42 })
        // Only the post-window scroll (0.65) should reach leftWc; the immediate 0.42 echo was suppressed.
        expect(syncResult.receivedByLeft).toHaveLength(1)
        expect(syncResult.receivedByLeft[0]).toMatchObject({ scrollRatio: 0.65 })
      }
    } finally {
      await closeAndSaveVideo(launched, 'req008-detached-sync')
      await rm(dir, { recursive: true, force: true })
    }
  })

  test('4a. P2-02: CrashRecoveryBanner renders pre-seeded untitled recovery entry on Home and Discard All clears it', async () => {
    test.setTimeout(120_000)
    const userDataDir = await mkdtemp(join(tmpdir(), 'mifolio-req008-recovery-ud-'))

    // Pre-seed a never-saved untitled recovery snapshot + recovery-manifest.json before launch.
    const snapshotPath = join(userDataDir, 'recovery-untitled-draft.md')
    await writeFile(
      snapshotPath,
      '# Recovered Untitled Draft\n\nNever saved before crash.\n',
      'utf8',
    )
    const manifestPath = join(userDataDir, 'recovery-manifest.json')
    await writeFile(
      manifestPath,
      JSON.stringify(
        {
          version: 1,
          entries: [
            {
              id: 'untitled-draft-1',
              kind: 'markdown',
              title: 'Untitled Recovery Draft',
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

    const launched = await launchShell({
      userDataDir,
      onboardingSeen: true,
      lang: 'en',
      videoDir: 'req008-crash-recovery',
      settings: { theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1' },
    })

    try {
      const { app, page } = launched
      await assertAllWindowsSilent(app)

      await app.evaluate(({ BrowserWindow }) => {
        BrowserWindow.getAllWindows()[0]?.setSize(1360, 840)
      })

      // Verify CrashRecoveryBanner renders on Home with the untitled recovery entry,
      // Restore button, and Discard All button.
      const banner = page.locator('.crash-recovery-banner')
      await expect(banner).toBeVisible({ timeout: 10_000 })
      await expect(banner).toContainText('Untitled Recovery Draft')
      await expect(banner.locator('.crash-recovery-untitled')).toBeVisible()
      await expect(banner.locator('.crash-recovery-restore-btn')).toBeVisible()
      const discardAllBtn = banner.locator('.crash-recovery-discard-all')
      await expect(discardAllBtn).toBeVisible()
      await saveCompositeScreenshot(app, 'req008-4a-crash-recovery-banner')

      // Click Discard All -> banner clears AND recovery-manifest.json is emptied on disk.
      await discardAllBtn.click()
      await expect(banner).toHaveCount(0, { timeout: 5_000 })
      await expect
        .poll(
          async () => {
            const parsed = JSON.parse(await readFile(manifestPath, 'utf8')) as {
              entries: unknown[]
            }
            return parsed.entries.length
          },
          { timeout: 5_000 },
        )
        .toBe(0)
      expect(existsSync(snapshotPath)).toBe(false)
    } finally {
      await closeAndSaveVideo(launched, 'req008-crash-recovery')
      await rm(userDataDir, { recursive: true, force: true })
    }
  })

  test('4b. P2-02: MS Office ~$ lockfile detection & expanded openable format routing', async () => {
    test.setTimeout(180_000)
    const docDir = await mkdtemp(join(tmpdir(), 'mifolio-req008-formats-'))

    // Prepare MS Office lockfile fixtures + expanded format fixtures.
    const cleanDocx = join(docDir, 'clean-lock-test.docx')
    await copyFile(SIMPLE_DOCX, cleanDocx)

    const lockedPptx = join(docDir, 'shared-deck.pptx')
    await writeMinimalPptx(lockedPptx, 'Shared Deck With External Lock')
    // Simulate an external MS Office ~$ lockfile beside shared-deck.pptx (Word/PPT drops first 2 chars when stem > 6).
    const externalPptxLock = join(docDir, '~$ared-deck.pptx')
    const externalLockPayload = Buffer.alloc(162, 0)
    externalLockPayload[0] = 5
    externalLockPayload.write('Alice', 1, 'latin1')
    await writeFile(externalPptxLock, externalLockPayload)

    // Create minimal files for all 7 newly expanded openable formats.
    const rtfPath = join(docDir, 'sample.rtf')
    const docmPath = join(docDir, 'macro.docm')
    const pptmPath = join(docDir, 'macro.pptm')
    const ppsxPath = join(docDir, 'show.ppsx')
    const potxPath = join(docDir, 'template.potx')
    const xlsbPath = join(docDir, 'binary.xlsb')
    const xltxPath = join(docDir, 'template.xltx')

    await writeFile(rtfPath, '{\\rtf1\\ansi\\deff0 Hello RTF World}', 'utf8')
    await copyFile(SIMPLE_DOCX, docmPath)
    await writeMinimalPptx(pptmPath, 'PPTM Format')
    await writeMinimalPptx(ppsxPath, 'PPSX Format')
    await writeMinimalPptx(potxPath, 'POTX Format')
    await writeTwoSheetXlsx(xltxPath)
    await writeFile(xlsbPath, Buffer.from('PK\x03\x04dummy-xlsb'))

    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      videoDir: 'req008-lockfile-formats',
      settings: {
        defaultSaveDir: docDir,
        theme: 'light',
        stayOnHomeWhenOpening: true,
        legacyImportPrompt: false,
      },
      env: { MIFOLIO_E2E_SILENT: '1' },
    })

    try {
      const { app, page } = launched
      await assertAllWindowsSilent(app)

      await app.evaluate(({ BrowserWindow }) => {
        BrowserWindow.getAllWindows()[0]?.setSize(1360, 840)
      })

      // Verify all 7 expanded Office formats route to the right editor family through openPath.
      const formatExpectations: Array<{ path: string; title: string; kind: string }> = [
        { path: rtfPath, title: 'sample.rtf', kind: 'docs' },
        { path: docmPath, title: 'macro.docm', kind: 'docs' },
        { path: pptmPath, title: 'macro.pptm', kind: 'slides' },
        { path: ppsxPath, title: 'show.ppsx', kind: 'slides' },
        { path: potxPath, title: 'template.potx', kind: 'slides' },
        { path: xlsbPath, title: 'binary.xlsb', kind: 'sheets' },
        { path: xltxPath, title: 'template.xltx', kind: 'sheets' },
      ]

      for (const item of formatExpectations) {
        await page.evaluate((p) => window.aiOffice.openPath(p), item.path)
      }

      const routedTabs = await page.evaluate(() =>
        (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list(),
      )
      for (const item of formatExpectations) {
        const matched = routedTabs.find((t) => t.title === item.title)
        expect(
          matched,
          `Expected "${item.title}" to be routed into a "${item.kind}" tab`,
        ).toBeTruthy()
        expect(matched?.kind).toBe(item.kind)
      }

      // Verify MS Office ~$ lockfile acquisition & non-clobbering of external lockfile.
      // Open clean-lock-test.docx and activate its tab so Docs opens it and acquires its ~$ lockfile.
      await page.evaluate((p) => window.aiOffice.openPath(p), cleanDocx)
      const cleanTabId = await page.evaluate(async () => {
        const tabs = await (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list()
        return tabs.find((t) => t.title === 'clean-lock-test.docx')?.id
      })
      expect(cleanTabId).toBeTruthy()
      await page.evaluate(
        (id) => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.activate(id),
        cleanTabId!,
      )
      const docsView = await waitForPageWithUrl(app, '://docs/')
      await expect(docsView.locator('.ProseMirror')).toBeVisible({ timeout: 30_000 })

      // Word-compatible ~$ lockfile should be created beside clean-lock-test.docx.
      // Stem is "clean-lock-test" (>6 chars) -> primary lockfile is "~$ean-lock-test.docx".
      const expectedDocxLock = join(docDir, '~$ean-lock-test.docx')
      await expect.poll(() => existsSync(expectedDocxLock), { timeout: 10_000 }).toBe(true)

      // Open shared-deck.pptx (which already has an external MS Office ~$ lockfile) and verify
      // Mifolio opens it without overwriting the external MS Office lockfile bytes.
      await page.evaluate((p) => window.aiOffice.openPath(p), lockedPptx)
      const lockedPptxTabId = await page.evaluate(async () => {
        const tabs = await (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list()
        return tabs.find((t) => t.title === 'shared-deck.pptx')?.id
      })
      expect(lockedPptxTabId).toBeTruthy()
      await page.evaluate(
        (id) => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.activate(id),
        lockedPptxTabId!,
      )
      const slidesView = await waitForPageWithUrl(app, '://slides/')
      await expect(slidesView.locator('canvas').first()).toBeVisible({ timeout: 30_000 })
      const preservedLock = await readFile(externalPptxLock)
      expect(preservedLock.equals(externalLockPayload)).toBe(true)
      await saveCompositeScreenshot(app, 'req008-4b-lockfile-formats')
    } finally {
      await closeAndSaveVideo(launched, 'req008-lockfile-formats')
      await rm(docDir, { recursive: true, force: true })
    }
  })

  test('5. P2-08: 175% & 200% UI scale ceiling persistence + RTL (ar) Workspace Sidebar mirroring', async () => {
    test.setTimeout(240_000)
    const dir = await mkdtemp(join(tmpdir(), 'mifolio-req008-scale-rtl-'))
    const scaleUserData = await mkdtemp(join(tmpdir(), 'mifolio-req008-scale-ud-'))
    const mdPath = join(dir, 'layout-check.md')
    await writeFile(
      mdPath,
      '# Layout & Scale Check\n\nTesting 175%/200% scale and RTL mirroring.\n',
      'utf8',
    )

    // Part 5A: 175% and 200% UI scale ceiling via real View menu actions + persistence across relaunch.
    const launchedScale = await launchShell({
      userDataDir: scaleUserData,
      onboardingSeen: true,
      lang: 'en',
      videoDir: 'req008-uiscale',
      settings: { defaultSaveDir: dir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1' },
    })

    try {
      const { app, page } = launchedScale
      await assertAllWindowsSilent(app)

      await app.evaluate(({ BrowserWindow }) => {
        BrowserWindow.getAllWindows()[0]?.setSize(1360, 840)
      })
      await page.evaluate((p) => window.aiOffice.openPath(p), mdPath)
      const mdView = await waitForPageWithUrl(app, '://markdown/')
      await expect(mdView.locator('.ProseMirror')).toContainText('Layout & Scale Check', {
        timeout: 30_000,
      })

      const clickUiZoomIn = async () => {
        await app.evaluate(({ Menu, BrowserWindow }) => {
          const menu = Menu.getApplicationMenu()
          const view = menu?.items.find((item) => item.label === 'View')
          const zoomIn = view?.submenu?.items.find((item) => item.label === 'Interface Zoom In')
          if (!zoomIn) throw new Error('View -> Interface Zoom In menu item not found')
          zoomIn.click(undefined as never, BrowserWindow.getAllWindows()[0]!, undefined as never)
        })
      }

      const settingsFile = join(scaleUserData, 'app-settings.json')
      // Step from 1.0 -> 1.1 -> 1.25 -> 1.5 -> 1.75 (4 clicks).
      for (let i = 0; i < 4; i++) {
        await clickUiZoomIn()
      }
      await expect
        .poll(async () => {
          const data = JSON.parse(await readFile(settingsFile, 'utf8')) as { uiScale?: number }
          return data.uiScale
        })
        .toBe(1.75)

      await expect
        .poll(() =>
          page.evaluate(() =>
            getComputedStyle(document.documentElement).getPropertyValue('--ui-scale').trim(),
          ),
        )
        .toBe('1.75')

      // the editor page itself is zoomed, not only the shell around it
      await expect
        .poll(() =>
          app.evaluate(({ webContents }) =>
            webContents
              .getAllWebContents()
              .filter((c) => c.getURL().includes('://markdown/'))
              .map((c) => Number(c.getZoomFactor().toFixed(3))),
          ),
        )
        .toEqual([1.75])

      const bounds175 = await getActiveViewBounds(app)
      expect(bounds175?.viewBounds).toBeTruthy()
      expect(bounds175!.viewBounds!.y).toBe(70)
      expect(bounds175!.viewBounds!.width).toBeGreaterThanOrEqual(240)
      expect(bounds175!.viewBounds!.height).toBeGreaterThanOrEqual(120)

      // Step once more: 1.75 -> 2.0 (must NOT clamp at 1.5!).
      await clickUiZoomIn()
      await expect
        .poll(async () => {
          const data = JSON.parse(await readFile(settingsFile, 'utf8')) as { uiScale?: number }
          return data.uiScale
        })
        .toBe(2)

      // One extra click stays clamped at ceiling 2.0.
      await clickUiZoomIn()
      const persistedAfterExtra = JSON.parse(await readFile(settingsFile, 'utf8')) as {
        uiScale?: number
      }
      expect(persistedAfterExtra.uiScale).toBe(2)

      await expect
        .poll(() =>
          page.evaluate(() =>
            getComputedStyle(document.documentElement).getPropertyValue('--ui-scale').trim(),
          ),
        )
        .toBe('2')

      const bounds200 = await getActiveViewBounds(app)
      expect(bounds200?.viewBounds).toBeTruthy()
      expect(bounds200!.viewBounds!.y).toBe(80)
      expect(bounds200!.viewBounds!.width).toBeGreaterThanOrEqual(240)
      expect(bounds200!.viewBounds!.height).toBeGreaterThanOrEqual(120)
      expect(bounds200!.viewBounds!.x + bounds200!.viewBounds!.width).toBeLessThanOrEqual(
        bounds200!.winContentWidth,
      )
      expect(bounds200!.viewBounds!.y + bounds200!.viewBounds!.height).toBeLessThanOrEqual(
        bounds200!.winContentHeight,
      )

      await saveCompositeScreenshot(app, 'req008-5a-uiscale-200')
    } finally {
      await closeAndSaveVideo(launchedScale, 'req008-uiscale')
    }

    // Verify uiScale=2 persists across a real second launch with the same userDataDir.
    const relaunchedScale = await launchShell({
      userDataDir: scaleUserData,
      lang: 'en',
      videoDir: 'req008-uiscale-relaunch',
      env: { MIFOLIO_E2E_SILENT: '1' },
    })
    try {
      const { app, page } = relaunchedScale
      await assertAllWindowsSilent(app)
      await expect
        .poll(() =>
          page.evaluate(() =>
            getComputedStyle(document.documentElement).getPropertyValue('--ui-scale').trim(),
          ),
        )
        .toBe('2')
    } finally {
      await closeAndSaveVideo(relaunchedScale, 'req008-uiscale-relaunch')
      await rm(scaleUserData, { recursive: true, force: true })
    }

    // Part 5B: RTL (ar) Workspace Sidebar mirroring & WebContentsView anchored at x = 0.
    const launchedRtl = await launchShell({
      onboardingSeen: true,
      lang: 'ar',
      videoDir: 'req008-rtl-ar',
      settings: { defaultSaveDir: dir, theme: 'light' },
      env: { MIFOLIO_E2E_SILENT: '1' },
    })

    try {
      const { app, page } = launchedRtl
      await assertAllWindowsSilent(app)
      await app.evaluate(({ BrowserWindow }) => {
        BrowserWindow.getAllWindows()[0]?.setSize(1360, 840)
      })
      await page.waitForTimeout(300)

      // Verify <html dir="rtl"> and Workspace Sidebar docked on the physical right edge.
      const rtlDom = await page.evaluate(() => {
        const sidebar = document.querySelector('.ws-sidebar')
        const rect = sidebar?.getBoundingClientRect()
        return {
          htmlDir: document.documentElement.dir,
          htmlLang: document.documentElement.lang,
          innerWidth: window.innerWidth,
          sidebarRect: rect ? { left: rect.left, right: rect.right, width: rect.width } : null,
        }
      })
      expect(rtlDom.htmlDir).toBe('rtl')
      expect(rtlDom.sidebarRect).toBeTruthy()
      expect(Math.abs(rtlDom.sidebarRect!.right - rtlDom.innerWidth)).toBeLessThanOrEqual(2)
      expect(rtlDom.sidebarRect!.left).toBeGreaterThan(rtlDom.innerWidth / 2)

      // Open Markdown document and assert WebContentsView sits at x === 0 with width < winWidth.
      await page.evaluate((p) => window.aiOffice.openPath(p), mdPath)
      const mdView = await waitForPageWithUrl(app, '://markdown/')
      await expect(mdView.locator('.ProseMirror')).toContainText('Layout & Scale Check', {
        timeout: 30_000,
      })

      await expect
        .poll(
          async () => {
            const info = await getActiveViewBounds(app)
            return info?.viewBounds ?? null
          },
          { timeout: 10_000 },
        )
        .toEqual(expect.objectContaining({ x: 0 }))

      const rtlBounds = await getActiveViewBounds(app)
      expect(rtlBounds?.viewBounds).toBeTruthy()
      expect(rtlBounds!.viewBounds!.x).toBe(0)
      expect(rtlBounds!.viewBounds!.width).toBeGreaterThan(0)
      expect(rtlBounds!.viewBounds!.width).toBeLessThan(rtlBounds!.winContentWidth)
      // Reserved space on the physical right edge should match the sidebar width (~304px).
      expect(rtlBounds!.winContentWidth - rtlBounds!.viewBounds!.width).toBeGreaterThanOrEqual(300)

      await saveCompositeScreenshot(app, 'req008-5b-rtl-ar')
    } finally {
      await closeAndSaveVideo(launchedRtl, 'req008-rtl-ar')
      await rm(dir, { recursive: true, force: true })
    }
  })

  test('6. P1-16: Headless CLI --all-sheets multi-sheet PDF export produces >= 2 pages', async () => {
    test.setTimeout(180_000)
    const dir = await mkdtemp(join(tmpdir(), 'mifolio-req008-headless-'))
    const userDataDir = await mkdtemp(join(tmpdir(), 'mifolio-req008-headless-ud-'))
    const xlsxPath = join(dir, 'two-sheets.xlsx')
    const pdfPath = join(dir, 'two-sheets.pdf')

    await writeTwoSheetXlsx(xlsxPath)

    try {
      const require = createRequire(join(SHELL_DIR, 'package.json'))
      const electronExe = require('electron') as unknown as string
      const { ELECTRON_RUN_AS_NODE: _strip, ...hostEnv } = process.env

      const args: string[] = []
      if (process.platform === 'linux') args.push('--no-sandbox', '--disable-gpu')
      args.push(
        SHELL_DIR,
        '--headless-export',
        xlsxPath,
        '--to',
        'pdf',
        '--out',
        pdfPath,
        '--all-sheets',
        '--json',
      )

      const result = await new Promise<{ code: number | null; stdout: string; stderr: string }>(
        (resolvePromise, rejectPromise) => {
          const child = spawn(electronExe, args, {
            env: {
              ...hostEnv,
              MIFOLIO_USER_DATA: userDataDir,
              MIFOLIO_E2E: '1',
              MIFOLIO_E2E_SILENT: '1',
              MIFOLIO_LANG: 'en',
            },
            stdio: ['ignore', 'pipe', 'pipe'],
            windowsHide: true,
          })
          let stdout = ''
          let stderr = ''
          child.stdout.on('data', (chunk) => {
            stdout += String(chunk)
          })
          child.stderr.on('data', (chunk) => {
            stderr += String(chunk)
          })
          child.on('error', rejectPromise)
          child.on('close', (code) => resolvePromise({ code, stdout, stderr }))
        },
      )

      expect(
        result.code,
        `Headless CLI exited ${result.code}\nstdout: ${result.stdout}\nstderr: ${result.stderr}`,
      ).toBe(0)
      expect(existsSync(pdfPath), `Expected exported PDF at ${pdfPath}`).toBe(true)

      const pdfBytes = await readFile(pdfPath)
      const pdfDoc = await PDFDocument.load(pdfBytes)
      expect(
        pdfDoc.getPageCount(),
        `Expected >= 2 pages from 2-sheet workbook with --all-sheets, got ${pdfDoc.getPageCount()}`,
      ).toBeGreaterThanOrEqual(2)
    } finally {
      await rm(dir, { recursive: true, force: true })
      await rm(userDataDir, { recursive: true, force: true })
    }
  })
})
