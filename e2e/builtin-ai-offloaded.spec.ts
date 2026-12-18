/**
 * End-to-end visual & functional verification for REQ-004:
 *   - Built-in AI panels, buttons, menus, Home Ask/Cloud/Login, and AI Settings
 *     tabs are 100% absent across Shell + all 7 document editors.
 *   - External AI bridges (Settings -> Integrations: CLI + Local MCP Server)
 *     remain intact and usable.
 */
import { test, expect, type ElectronApplication } from '@playwright/test'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import { PNG } from 'pngjs'
import { copyFile, mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { blankBoard } from '../apps/whiteboard/src/shared/board'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'builtin-ai-offloaded'
const SIMPLE_DOCX = resolve(__dirname, '../fixtures/generated/simple.docx')
const CLEAN_SHOT_DIR = process.env.GENOFFICE_CLEAN_SHOT_DIR

async function writeMinimalPptx(path: string, slideText: string): Promise<void> {
  const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
  const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
  const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800">' +
    '<a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr>' +
    `<a:t>${slideText}</a:t></a:r></a:p></p:txBody></p:sp>` +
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

async function writeMinimalPdf(path: string): Promise<void> {
  const doc = await PDFDocument.create()
  doc.addPage([612, 792])
  await writeFile(path, await doc.save({ useObjectStreams: false }))
}

async function captureCompositeWindow(app: ElectronApplication, filename: string): Promise<void> {
  if (!CLEAN_SHOT_DIR) return
  await mkdir(CLEAN_SHOT_DIR, { recursive: true })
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
  await writeFile(join(CLEAN_SHOT_DIR, filename), PNG.sync.write(base))
}

test('Built-in AI is completely absent across Shell and all 7 editors while external Integrations remain', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-no-ai-'))
  const mdPath = join(dir, 'notes.md')
  const docxPath = join(dir, 'spec.docx')
  const csvPath = join(dir, 'table.csv')
  const pptxPath = join(dir, 'deck.pptx')
  const pdfPath = join(dir, 'guide.pdf')
  const htmlPath = join(dir, 'page.html')
  const wbPath = join(dir, 'board.whiteboard')

  await writeFile(mdPath, '# Pure Local Workspace\n\nZero built-in AI clutter.\n', 'utf8')
  await copyFile(SIMPLE_DOCX, docxPath)
  await writeFile(csvPath, 'Name,Score\nAlpha,100\n', 'utf8')
  await writeMinimalPptx(pptxPath, 'Clean Local Slides')
  await writeMinimalPdf(pdfPath)
  await writeFile(htmlPath, '<!doctype html><html><body><h1>Clean HTML</h1></body></html>', 'utf8')
  await writeFile(wbPath, JSON.stringify(blankBoard('Clean Board')), 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'zh',
    videoDir: VIDEO_DIR,
    settings: { defaultSaveDir: dir, theme: 'light' },
  })

  try {
    const { app, page } = launched
    await app.evaluate(({ BrowserWindow }) => {
      BrowserWindow.getAllWindows()[0]?.setSize(1360, 840)
    })
    await page.waitForTimeout(300)

    // 1. Home: zero Ask / Cloud / Login surfaces
    await expect(page.locator('.ws-sidebar')).toBeVisible()
    await expect(page.locator('.kb-ask-panel')).toHaveCount(0)
    await expect(page.locator('.home-global-nav button')).toHaveCount(2)
    await captureCompositeWindow(app, 'clean-1-home.png')

    // 2. Settings: ONLY General, Integrations (external CLI + MCP), and About
    await page.locator('.ws-ribbon-bottom .ws-ribbon-btn').last().click()
    const settingsNavItems = page.locator('.set-nav-item')
    await expect(settingsNavItems).toHaveCount(3, { timeout: 10_000 })
    await captureCompositeWindow(app, 'clean-2-settings-general.png')

    // Switch to Integrations tab and verify external CLI + MCP server UI is intact
    await settingsNavItems.nth(1).click()
    await expect(page.locator('.set-pane[data-section="integrations"]')).toBeVisible({
      timeout: 5_000,
    })
    await page.waitForTimeout(250)
    await captureCompositeWindow(app, 'clean-3-settings-integrations.png')

    // Close Settings modal
    await page.keyboard.press('Escape')
    await expect(page.locator('.set-nav-item')).toHaveCount(0, { timeout: 5_000 })

    // 3. Markdown: clean editor without AI sidebar, Name with AI, or Genspark AI buttons
    await page.evaluate((p) => window.aiOffice.openPath(p), mdPath)
    const mdView = await waitForPageWithUrl(app, '://markdown/')
    await expect(mdView.locator('.ProseMirror')).toContainText('Pure Local Workspace', {
      timeout: 30_000,
    })
    await expect(mdView.locator('.qa-name-with-ai')).toHaveCount(0)
    await expect(mdView.locator('.gs-panel, .ai-panel, .ai-dock')).toHaveCount(0)
    await expect(mdView.getByText('Genspark')).toHaveCount(0)
    await page.waitForTimeout(300)
    await captureCompositeWindow(app, 'clean-4-markdown-no-ai.png')

    // 4. Docs: clean Word editor without AI sidebar or Genspark AI group
    await page.evaluate((p) => window.aiOffice.openPath(p), docxPath)
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toBeVisible({ timeout: 30_000 })
    await expect(docsView.locator('.qa-name-with-ai')).toHaveCount(0)
    await expect(docsView.locator('.gs-panel, .ai-panel, .ai-dock')).toHaveCount(0)
    await expect(docsView.getByText('Genspark')).toHaveCount(0)
    await page.waitForTimeout(300)
    await captureCompositeWindow(app, 'clean-5-docs-no-ai.png')

    // 5. Sheets: clean workbook without AI sidebar or Genspark AI group
    await page.evaluate((p) => window.aiOffice.openPath(p), csvPath)
    const sheetsView = await waitForPageWithUrl(app, '://sheets/')
    await expect(sheetsView.locator('canvas').first()).toBeVisible({ timeout: 30_000 })
    await expect(sheetsView.locator('.qa-name-with-ai')).toHaveCount(0)
    await expect(sheetsView.locator('.gs-panel, .ai-panel, .ai-dock')).toHaveCount(0)
    await expect(sheetsView.getByText('Genspark')).toHaveCount(0)

    // 6. Slides: clean presentation editor without AI sidebar or Genspark AI group
    await page.evaluate((p) => window.aiOffice.openPath(p), pptxPath)
    const slidesView = await waitForPageWithUrl(app, '://slides/')
    await expect(slidesView.locator('canvas').first()).toBeVisible({ timeout: 30_000 })
    await expect(slidesView.locator('.gs-panel, .ai-panel, .ai-dock')).toHaveCount(0)
    await expect(slidesView.getByText('Genspark')).toHaveCount(0)

    // 7. PDF: clean PDF viewer without AI sidebar or Genspark AI buttons
    await page.evaluate((p) => window.aiOffice.openPath(p), pdfPath)
    const pdfView = await waitForPageWithUrl(app, '://pdf/')
    await expect(pdfView.locator('.pdf-page')).toHaveCount(1, { timeout: 30_000 })
    await expect(pdfView.locator('.gs-panel, .ai-panel, .ai-dock')).toHaveCount(0)
    await expect(pdfView.getByText('Genspark')).toHaveCount(0)

    // 8. HTML: clean HTML editor without AI sidebar or Genspark AI buttons
    await page.evaluate((p) => window.aiOffice.openPath(p), htmlPath)
    const htmlView = await waitForPageWithUrl(app, '://html/')
    await expect(htmlView.locator('iframe').first()).toBeVisible({ timeout: 20_000 })
    await expect(htmlView.locator('.qa-name-with-ai')).toHaveCount(0)
    await expect(htmlView.locator('.gs-panel, .ai-panel, .ai-dock')).toHaveCount(0)
    await expect(htmlView.getByText('Genspark')).toHaveCount(0)

    // 9. Whiteboard: clean board without AI sidebar or Genspark AI button
    await page.evaluate((p) => window.aiOffice.openPath(p), wbPath)
    const wbView = await waitForPageWithUrl(app, '://whiteboard/')
    await expect(wbView.locator('svg').first()).toBeVisible({ timeout: 20_000 })
    await expect(wbView.locator('.gs-panel, .ai-panel, .ai-dock')).toHaveCount(0)
    await expect(wbView.getByText('Genspark')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir, { recursive: true, force: true })
  }
})
