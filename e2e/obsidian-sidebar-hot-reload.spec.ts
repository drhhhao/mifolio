/**
 * End-to-end visual & functional verification for:
 *   REQ-001: Persistent Obsidian-style workspace sidebar (Ribbon, Files tree,
 *            Global full-text search, Bookmarks, Quick Switcher, collapse/resize)
 *   REQ-003: Real-time external AI file hot-reload across all 7 formats
 *            (markdown, html, docs, sheets, slides, pdf, whiteboard) +
 *            clean silent reload vs dirty 36px conflict banner + CLI open-documents.json.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import { PNG } from 'pngjs'
import { copyFile, mkdir, mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { blankBoard, type Board } from '../apps/whiteboard/src/shared/board'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'obsidian-sidebar-hot-reload'
const SIMPLE_DOCX = resolve(__dirname, '../fixtures/generated/simple.docx')
const KITCHEN_DOCX = resolve(__dirname, '../fixtures/generated/kitchen-sink.docx')
const LIVE_SHOT_DIR = process.env.MIFOLIO_LIVE_SHOT_DIR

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

async function writeMinimalPdf(path: string, pageCount: number): Promise<void> {
  const doc = await PDFDocument.create()
  for (let i = 0; i < pageCount; i++) {
    doc.addPage([612, 792])
  }
  await writeFile(path, await doc.save({ useObjectStreams: false }))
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

async function captureCompositeWindow(app: ElectronApplication, filename: string): Promise<void> {
  if (!LIVE_SHOT_DIR) return
  await mkdir(LIVE_SHOT_DIR, { recursive: true })
  const payload = await app.evaluate(async ({ BrowserWindow }) => {
    const win = BrowserWindow.getAllWindows()[0]
    if (!win) return null
    const scale = win.webContents.getZoomFactor() || 1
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
    return { shellPng, childPng, childBounds, contentBounds, scale }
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
  await writeFile(join(LIVE_SHOT_DIR, filename), PNG.sync.write(base))
}

async function activeViewBounds(
  app: ElectronApplication,
): Promise<{ x: number; y: number; width: number; height: number } | null> {
  return app.evaluate(({ BrowserWindow }) => {
    const win = BrowserWindow.getAllWindows()[0]
    if (!win) return null
    const views = win.contentView.children as Array<{
      getVisible?: () => boolean
      getBounds?: () => { x: number; y: number; width: number; height: number }
    }>
    const visible = views.find((v) => v.getVisible?.())
    return visible?.getBounds?.() ?? null
  })
}

async function openFileFromShell(page: Page, filePath: string): Promise<void> {
  await page.evaluate((p) => window.aiOffice.openPath(p), filePath)
}

test('Obsidian sidebar UI, alignment, collapse, search, bookmarks & markdown hot-reload', async () => {
  test.setTimeout(240_000)
  const workspaceDir = await mkdtemp(join(tmpdir(), 'mifolio-obsidian-ws-'))
  const archDir = join(workspaceDir, '01-architecture')
  const specDir = join(workspaceDir, '02-specs')
  await mkdir(archDir, { recursive: true })
  await mkdir(specDir, { recursive: true })

  const mdFile = join(archDir, 'architecture.md')
  const apiMd = join(archDir, 'api-design.md')
  const htmlFile = join(archDir, 'preview.html')
  const wbFile = join(archDir, 'topology.whiteboard')
  const docxFile = join(specDir, 'requirements.docx')
  const csvFile = join(specDir, 'budget.csv')
  const pptxFile = join(specDir, 'roadmap.pptx')
  const pdfFile = join(specDir, 'handbook.pdf')

  await writeFile(
    mdFile,
    '# Workspace Architecture\n\nInitial version drafted before external AI edits.\n\n## Section One\n\nKeep layout aligned across all document views.\n',
    'utf8',
  )
  await writeFile(
    apiMd,
    '# API Design\n\nExternal hot-reload synchronization protocol specification.\n',
    'utf8',
  )
  await writeFile(
    htmlFile,
    '<!doctype html><html><body><h1>Prototype Preview</h1><p>Version 1</p></body></html>',
    'utf8',
  )
  await writeFile(wbFile, JSON.stringify(blankBoard('System Topology')), 'utf8')
  await copyFile(SIMPLE_DOCX, docxFile)
  await writeFile(csvFile, 'Item,Q1,Q2\nSidebar,100,200\nHotReload,150,300\n', 'utf8')
  await writeMinimalPptx(pptxFile, 'Roadmap Slide V1')
  await writeMinimalPdf(pdfFile, 1)

  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'zh',
    videoDir: VIDEO_DIR,
    settings: {
      defaultSaveDir: workspaceDir,
      theme: 'light',
    },
  })

  try {
    const { app, page, userDataDir } = launched

    // Resize window to a crisp 1360x840 desktop viewport for visual verification.
    await app.evaluate(({ BrowserWindow }) => {
      const win = BrowserWindow.getAllWindows()[0]
      win?.setSize(1360, 840)
    })
    await page.waitForTimeout(300)

    // 1. Verify persistent sidebar is mounted & Home does NOT render a duplicate sidebar.
    await expect(page.locator('.ws-sidebar')).toBeVisible()
    await expect(page.locator('.ws-ribbon')).toBeVisible()
    await expect(page.locator('.ws-panel')).toBeVisible()
    await expect(page.locator('.home .sidebar')).toHaveCount(0)

    // Expand 01-architecture & 02-specs in the sidebar tree and click architecture.md.
    const archRow = page.locator('.ws-tree-row', { hasText: '01-architecture' })
    await expect(archRow).toBeVisible({ timeout: 15_000 })
    await archRow.click()
    const specRow = page.locator('.ws-tree-row', { hasText: '02-specs' })
    await specRow.click()

    const mdRow = page.locator('.ws-tree-row', { hasText: 'architecture.md' })
    await expect(mdRow).toBeVisible()
    await mdRow.click()

    // Wait for Markdown editor WebContentsView to load initial content.
    const mdEditor = await waitForPageWithUrl(app, '://markdown/')
    await expect(mdEditor.locator('.ProseMirror')).toContainText('Workspace Architecture', {
      timeout: 30_000,
    })

    // Verify WebContentsView bounds respect 44px Ribbon + 260px Panel = 304px left inset and 40px top bar.
    await expect
      .poll(async () => (await activeViewBounds(app))?.x ?? 0, { timeout: 10_000 })
      .toBeGreaterThanOrEqual(300)
    const expandedBounds = await activeViewBounds(app)
    expect(expandedBounds?.x).toBe(304)
    expect(expandedBounds?.y).toBe(40)

    await page.waitForTimeout(400)
    await captureCompositeWindow(app, 'live-1-light-files-markdown.png')

    // Verify open-documents.json advertises hotReloadSupported: true and empty dirtyPaths when clean.
    const openDocsRaw = JSON.parse(
      await readFile(join(userDataDir, 'open-documents.json'), 'utf8'),
    ) as { hotReloadSupported?: boolean; dirtyPaths?: string[]; paths: string[] }
    expect(openDocsRaw.hotReloadSupported).toBe(true)
    expect(openDocsRaw.dirtyPaths).toEqual([])

    // 2. Clean external AI modification -> silent hot-reload + floating toast + sidebar AI badge.
    await writeFile(
      mdFile,
      '# Workspace Architecture\n\nUpdated live by external AI agent without touching the editor!\n\n## Live Sync Verified\n\nZero layout jump and automatic content refresh.\n',
      'utf8',
    )
    await expect(mdEditor.locator('.ProseMirror')).toContainText(
      'Updated live by external AI agent',
      { timeout: 10_000 },
    )
    await expect(mdEditor.locator('.external-reload-toast')).toBeVisible({ timeout: 5_000 })
    await expect(mdRow.locator('.ws-badge-ai')).toBeVisible({ timeout: 5_000 })
    await captureCompositeWindow(app, 'live-2-light-clean-hot-reload.png')

    // 3. Dirty external AI modification -> user edit preserved + 36px Shell conflict banner!
    await mdEditor.locator('.ProseMirror').click()
    await mdEditor.keyboard.press('End')
    await mdEditor.keyboard.type(' LOCAL_UNSAVED_USER_EDIT')
    await expect(mdEditor.locator('.ProseMirror')).toContainText('LOCAL_UNSAVED_USER_EDIT')

    // Wait for dirtyPaths to reflect the unsaved file in open-documents.json.
    await expect
      .poll(
        async () => {
          const data = JSON.parse(
            await readFile(join(userDataDir, 'open-documents.json'), 'utf8'),
          ) as { dirtyPaths?: string[] }
          return (data.dirtyPaths ?? []).length
        },
        { timeout: 5_000 },
      )
      .toBeGreaterThanOrEqual(1)

    await writeFile(
      mdFile,
      '# Workspace Architecture\n\nEXTERNAL_AI_CONFLICT_VERSION_V3\n\nThis version arrived while the user had unsaved edits.\n',
      'utf8',
    )

    // Conflict banner must appear in Shell DOM and shift WebContentsView down by 36px (y = 76).
    const conflictBanner = page.locator('.ext-sync-banner')
    await expect(conflictBanner).toBeVisible({ timeout: 10_000 })
    await expect
      .poll(async () => (await activeViewBounds(app))?.y ?? 0, { timeout: 5_000 })
      .toBe(76)
    // User's unsaved edit MUST still be intact!
    await expect(mdEditor.locator('.ProseMirror')).toContainText('LOCAL_UNSAVED_USER_EDIT')
    await expect(mdRow.locator('.ws-badge-conflict')).toBeVisible()
    await captureCompositeWindow(app, 'live-3-light-dirty-conflict-banner.png')

    // Click "Reload external version" -> loads V3, hides banner, restores y = 40.
    await conflictBanner.locator('.ext-sync-btn-primary').click()
    await expect(conflictBanner).toBeHidden({ timeout: 10_000 })
    await expect(mdEditor.locator('.ProseMirror')).toContainText(
      'EXTERNAL_AI_CONFLICT_VERSION_V3',
      { timeout: 10_000 },
    )
    await expect
      .poll(async () => (await activeViewBounds(app))?.y ?? 0, { timeout: 5_000 })
      .toBe(40)

    // 4. Switch to Dark theme, open Search panel, verify full-text search results & capture screenshot.
    await page.evaluate(() => {
      document.documentElement.setAttribute('data-theme', 'dark')
    })
    await mdEditor.evaluate(() => {
      document.documentElement.setAttribute('data-theme', 'dark')
    })
    const ribbonButtons = page.locator('.ws-ribbon-btn')
    // Top ribbon buttons: [0]=Files, [1]=Search, [2]=Bookmarks, [3]=Quick Switcher
    await ribbonButtons.nth(1).click()
    const searchInput = page.locator('.ws-panel .ws-text-input')
    await expect(searchInput).toBeVisible()
    await searchInput.fill('protocol')
    await expect(page.locator('.ws-search-group')).toHaveCount(1, { timeout: 15_000 })
    await page.waitForTimeout(300)
    await captureCompositeWindow(app, 'live-4-dark-search-panel.png')

    // 5. Bookmarks panel: star active file & verify bookmark row renders.
    await ribbonButtons.nth(2).click()
    const starActiveBtn = page.locator('.ws-panel-actions .ws-icon-btn').first()
    await starActiveBtn.click()
    await expect(
      page.locator('.ws-panel .ws-tree-row', { hasText: 'architecture.md' }),
    ).toBeVisible({
      timeout: 5_000,
    })
    await page.waitForTimeout(250)
    await captureCompositeWindow(app, 'live-5-dark-bookmarks.png')

    // 6. Collapse sidebar via TabBar toggle -> WebContentsView x shrinks to 44px (Ribbon only).
    await page.locator('.tab-sidebar-toggle-btn').click()
    await expect(page.locator('.ws-panel')).toHaveCount(0)
    await expect
      .poll(async () => (await activeViewBounds(app))?.x ?? 0, { timeout: 5_000 })
      .toBe(44)
    await page.waitForTimeout(250)
    await captureCompositeWindow(app, 'live-6-dark-collapsed-ribbon.png')

    // 7. Quick Switcher via Ribbon icon -> filter & open preview.html.
    await ribbonButtons.nth(3).click()
    const quickInput = page.locator('.ws-panel .ws-text-input')
    await expect(quickInput).toBeVisible()
    await quickInput.fill('preview')
    await page.waitForTimeout(250)
    await quickInput.press('Enter')
    const htmlEditor = await waitForPageWithUrl(app, '://html/')
    await expect(page.locator('.tab-item.active', { hasText: 'preview.html' })).toBeVisible({
      timeout: 15_000,
    })
    // Wait for HTML editor initial load to settle before triggering external AI edit.
    await expect(htmlEditor.locator('iframe').first()).toBeVisible({ timeout: 20_000 })
    await expect
      .poll(
        async () =>
          htmlEditor
            .frameLocator('iframe')
            .first()
            .locator('body')
            .innerText()
            .catch(() => ''),
        { timeout: 15_000 },
      )
      .toContain('Version 1')
    // Verify HTML live hot-reload works too!
    await writeFile(
      htmlFile,
      '<!doctype html><html><body><h1>HTML_EXTERNAL_RELOAD_OK</h1></body></html>',
      'utf8',
    )
    await expect
      .poll(
        async () =>
          htmlEditor
            .frameLocator('iframe')
            .first()
            .locator('body')
            .innerText()
            .catch(() => ''),
        { timeout: 15_000 },
      )
      .toContain('HTML_EXTERNAL_RELOAD_OK')
    await expect(htmlEditor.locator('.external-reload-toast')).toBeVisible({ timeout: 5_000 })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(workspaceDir, { recursive: true, force: true })
  }
})

test('Real external hot-reload across Docs, Sheets, Slides, Whiteboard, and PDF', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'mifolio-hot-reload-all-'))
  const docxPath = join(dir, 'report.docx')
  const xlsxPath = join(dir, 'metrics.xlsx')
  const pptxPath = join(dir, 'deck.pptx')
  const wbPath = join(dir, 'canvas.whiteboard')
  const pdfPath = join(dir, 'manual.pdf')

  await copyFile(SIMPLE_DOCX, docxPath)
  await writeMinimalXlsx(xlsxPath, 'INITIAL_SHEET_V1')
  await writeMinimalPptx(pptxPath, 'Deck Version One')
  const initialBoard = blankBoard('Canvas V1')
  await writeFile(wbPath, JSON.stringify(initialBoard), 'utf8')
  await writeMinimalPdf(pdfPath, 1)

  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: `${VIDEO_DIR}-formats`,
    settings: { defaultSaveDir: dir, theme: 'light' },
  })

  try {
    const { app, page } = launched

    // 1. Whiteboard live hot-reload
    await openFileFromShell(page, wbPath)
    const wbView = await waitForPageWithUrl(app, '://whiteboard/')
    await expect(wbView.locator('[data-shape]')).toHaveCount(0, { timeout: 20_000 })
    const updatedBoard: Board = {
      ...blankBoard('Canvas V2'),
      shapes: [
        {
          id: 'ext-rect-1',
          type: 'rectangle',
          x: 200,
          y: 180,
          width: 180,
          height: 100,
          color: '#dbeafe',
          stroke: '#1d4ed8',
          strokeWidth: 2,
          text: 'AI Added Box',
        },
      ],
    }
    await writeFile(wbPath, JSON.stringify(updatedBoard), 'utf8')
    await expect(wbView.locator('[data-shape]')).toHaveCount(1, { timeout: 10_000 })
    await expect(wbView.locator('.external-reload-toast')).toBeVisible({ timeout: 5_000 })

    // 2. Docs (.docx) live hot-reload
    await openFileFromShell(page, docxPath)
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toBeVisible({ timeout: 30_000 })
    const beforeDocsText = await docsView.locator('.ProseMirror').innerText()
    await copyFile(KITCHEN_DOCX, docxPath)
    await expect
      .poll(async () => docsView.locator('.ProseMirror').innerText(), { timeout: 15_000 })
      .not.toBe(beforeDocsText)
    await expect(docsView.locator('.external-reload-toast')).toBeVisible({ timeout: 5_000 })

    // 3. PDF live hot-reload (1 page -> 3 pages on disk)
    await openFileFromShell(page, pdfPath)
    const pdfView = await waitForPageWithUrl(app, '://pdf/')
    await expect(pdfView.locator('.pdf-page')).toHaveCount(1, { timeout: 30_000 })
    await writeMinimalPdf(pdfPath, 3)
    await expect(pdfView.locator('.pdf-page')).toHaveCount(3, { timeout: 15_000 })
    await expect(pdfView.locator('.external-reload-toast')).toBeVisible({ timeout: 5_000 })

    // 4. Sheets (.xlsx) live hot-reload without creating ~$ lockfiles or turning read-only
    await openFileFromShell(page, xlsxPath)
    const sheetsView = await waitForPageWithUrl(app, '://sheets/')
    await expect(sheetsView.locator('canvas').first()).toBeVisible({ timeout: 30_000 })
    await writeMinimalXlsx(xlsxPath, 'AI_UPDATED_SHEET_V2')
    await expect(sheetsView.locator('.external-reload-toast')).toBeVisible({ timeout: 15_000 })

    // 5. Slides (.pptx) live hot-reload
    await openFileFromShell(page, pptxPath)
    const slidesView = await waitForPageWithUrl(app, '://slides/')
    await expect(slidesView.locator('canvas').first()).toBeVisible({ timeout: 30_000 })
    await writeMinimalPptx(pptxPath, 'Deck Version Two Updated By AI')
    await expect(slidesView.locator('.external-reload-toast')).toBeVisible({ timeout: 15_000 })

    // 6. Verify Mifolio never created ~$ advisory lockfiles beside open Office documents
    const entries = await readdir(dir)
    expect(entries.filter((name) => name.startsWith('~$'))).toEqual([])
  } finally {
    await closeAndSaveVideo(launched, `${VIDEO_DIR}-formats`)
    await rm(dir, { recursive: true, force: true })
  }
})
