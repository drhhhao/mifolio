import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import {
  ARTIFACTS_DIR,
  closeAndSaveVideo,
  launchShell,
  waitForPageWithUrl,
  type LaunchedApp,
} from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
    aiOffice?: {
      newSlide(): Promise<void>
      openPath(path: string, opts?: Record<string, unknown>): Promise<void>
    }
  }
}

const FIXTURE = resolve('packages/pptx-engine/tests/fixtures/01_standard_business.pptx')
const SHOT_DIR = join(ARTIFACTS_DIR, 'req008-slides')

/** Build a scratch copy of the business fixture with a 1:1 square, a misspelled text box, and a hidden slide 3. */
async function buildTestDeck(dir: string, name = 'req008-deck.pptx'): Promise<string> {
  const outPath = join(dir, name)
  const zip = await JSZip.loadAsync(await readFile(FIXTURE))

  const slide1Path = 'ppt/slides/slide1.xml'
  let slide1Xml = await zip.file(slide1Path)!.async('string')
  const injectedShapes =
    `<p:sp>` +
    `<p:nvSpPr><p:cNvPr id="9001" name="SquareOne"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="1828800" cy="1828800"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>` +
    `<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>` +
    `<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>Square Box</a:t></a:r></a:p></p:txBody>` +
    `</p:sp>` +
    `<p:sp>` +
    `<p:nvSpPr><p:cNvPr id="9002" name="MisspellBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="3000000" y="500000"/><a:ext cx="3600000" cy="900000"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>` +
    `<a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>Helllo wrld speling check</a:t></a:r></a:p></p:txBody>` +
    `</p:sp>`

  slide1Xml = slide1Xml.replace('</p:spTree>', `${injectedShapes}</p:spTree>`)
  zip.file(slide1Path, slide1Xml)

  const slide3Path = 'ppt/slides/slide3.xml'
  const slide3File = zip.file(slide3Path)
  if (slide3File) {
    let slide3Xml = await slide3File.async('string')
    if (!/show="0"/.test(slide3Xml)) {
      slide3Xml = slide3Xml.replace('<p:sld ', '<p:sld show="0" ')
    }
    zip.file(slide3Path, slide3Xml)
  }

  await writeFile(outPath, await zip.generateAsync({ type: 'nodebuffer' }))
  return outPath
}

async function openSlidesInSilentShell(
  deckPath: string,
  videoDir: string,
): Promise<{ launched: LaunchedApp; shellPage: Page; page: Page; errors: string[] }> {
  await mkdir(SHOT_DIR, { recursive: true })
  const launched = await launchShell({
    onboardingSeen: true,
    settings: { lang: 'en' },
    openFile: deckPath,
    videoDir,
    env: { GENOFFICE_E2E_SILENT: '1' },
  })
  const page = await waitForPageWithUrl(launched.app, '://slides/')
  let shellPage = launched.page
  for (const w of launched.app.windows()) {
    const hasAiOffice = await w
      .evaluate(
        () =>
          typeof (window as unknown as { aiOffice?: { openPath?: unknown } }).aiOffice?.openPath ===
          'function',
      )
      .catch(() => false)
    if (hasAiOffice) {
      shellPage = w
      break
    }
  }
  const errors: string[] = []
  page.on('pageerror', (err) => errors.push(`pageerror: ${err.message}`))
  page.on('console', (msg) => {
    if (msg.type() === 'error') errors.push(`console.error: ${msg.text()}`)
  })
  await page.waitForSelector('.ribbon-body', { timeout: 30_000 })
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  await page.waitForTimeout(600)
  return { launched, shellPage, page, errors }
}

async function clickRibbonTab(page: Page, name: string): Promise<void> {
  const tab = page
    .locator('.ribbon-tab')
    .filter({ hasText: new RegExp(`^${name}$`, 'i') })
    .first()
  await expect(tab).toBeVisible({ timeout: 10_000 })
  await tab.click()
  await page.waitForTimeout(250)
}

async function focusCanvas(page: Page): Promise<void> {
  await page.evaluate(() => {
    const active = document.activeElement as HTMLElement | null
    if (active && active !== document.body) active.blur()
  })
}

async function selectObjectByName(page: Page, name: string): Promise<void> {
  await focusCanvas(page)
  const selPane = page.locator('.selection-pane')
  const wasOpen = await selPane.isVisible().catch(() => false)
  if (!wasOpen) {
    await page.keyboard.press('Alt+F10')
    await expect(selPane).toBeVisible({ timeout: 10_000 })
  }
  const row = selPane.locator('.selection-pane-row').filter({ hasText: name }).first()
  await expect(row).toBeVisible({ timeout: 10_000 })
  await row.click()
  await page.waitForTimeout(200)
  if (!wasOpen) {
    await page.keyboard.press('Alt+F10')
    await expect(selPane).toBeHidden({ timeout: 10_000 })
  }
  await focusCanvas(page)
}

async function readShapeRectsFromPptx(
  pptxPath: string,
  slideNum = 1,
): Promise<Array<{ name: string; x: number; y: number; cx: number; cy: number }>> {
  const zip = await JSZip.loadAsync(await readFile(pptxPath))
  const xml = await zip.file(`ppt/slides/slide${slideNum}.xml`)!.async('string')
  const out: Array<{ name: string; x: number; y: number; cx: number; cy: number }> = []
  const spMatches = xml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)
  for (const m of spMatches) {
    const block = m[0]!
    const nameMatch = block.match(/<p:cNvPr\b[^>]*\bname="([^"]*)"/)
    const offMatch = block.match(/<a:off\b[^>]*\bx="(-?\d+)"[^>]*\by="(-?\d+)"/)
    const extMatch = block.match(/<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/)
    if (nameMatch && offMatch && extMatch) {
      out.push({
        name: nameMatch[1]!,
        x: Number(offMatch[1]),
        y: Number(offMatch[2]),
        cx: Number(extMatch[1]),
        cy: Number(extMatch[2]),
      })
    }
  }
  return out
}

/**
 * Capture a PNG screenshot of the active Slides WebContentsView via Electron's
 * native `webContents.capturePage()`, which succeeds silently even when the
 * BrowserWindow is hidden (`show: false` under GENOFFICE_E2E_SILENT=1).
 */
async function shot(app: ElectronApplication, page: Page, name: string): Promise<void> {
  const targetUrl = await page.evaluate(() => window.location.href).catch(() => page.url())
  const b64 = await app
    .evaluate(async ({ webContents }, url) => {
      const all = webContents.getAllWebContents()
      const matches = all.filter((wc) => !wc.isDestroyed() && wc.getURL() === url)
      const wc =
        matches[matches.length - 1] ??
        all.find((c) => !c.isDestroyed() && c.getURL().includes('://slides/'))
      if (!wc) return null
      const img = await wc.capturePage()
      return img.toPNG().toString('base64')
    }, targetUrl)
    .catch(() => null)
  if (b64) {
    await writeFile(join(SHOT_DIR, `${name}.png`), Buffer.from(b64, 'base64'))
  }
}

test.describe('REQ-008 Slides Real-Electron E2E', () => {
  test('Test 1: P0 Encryption, Slide Size Proportional Scaling, Offline Proofing & Print/Zoom', async () => {
    test.setTimeout(180_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-req008-slides-t1-'))
    const deckPath = await buildTestDeck(dir, 't1-deck.pptx')
    const { launched, shellPage, page } = await openSlidesInSilentShell(
      deckPath,
      'req008-slides-t1',
    )

    try {
      // 1. P0-15: Home Ribbon Paragraph controls directly visible without collapsed dropdown
      await clickRibbonTab(page, 'Home')
      for (const label of [
        'Bullets',
        'Numbering',
        'Align Left',
        'Center',
        'Align Right',
        'Justify',
        'Line Spacing',
      ]) {
        const btn = page.locator(`.ribbon-body button[aria-label="${label}"]`).first()
        await expect(
          btn,
          `Home Paragraph control "${label}" should be directly visible`,
        ).toBeVisible()
      }

      // 2. P0-16: Single-click Status Bar Zoom % opens ViewZoomDialog
      const zoomPctBtn = page.locator('.status-bar button.zoom-value')
      await expect(zoomPctBtn).toBeVisible()
      await zoomPctBtn.click()
      const zoomDlg = page.locator('.view-zoom-dlg')
      await expect(zoomDlg).toBeVisible({ timeout: 10_000 })
      await zoomDlg.getByRole('button', { name: 'Cancel' }).click()
      await expect(zoomDlg).toBeHidden()

      // 3. P0-16 & P1-15: PrintDialog Settings-Left / Preview-Right layout + Color/Grayscale/Pure B&W
      await focusCanvas(page)
      await page.keyboard.press('Control+p')
      const printDlg = page.locator('.print-dialog')
      await expect(printDlg).toBeVisible({ timeout: 15_000 })
      const optBox = await printDlg.locator('.print-options').boundingBox()
      const prevBox = await printDlg.locator('.print-preview-pane').boundingBox()
      expect(optBox).not.toBeNull()
      expect(prevBox).not.toBeNull()
      expect(
        optBox!.x + optBox!.width,
        'PrintDialog settings column must sit to the left of the preview pane',
      ).toBeLessThanOrEqual(prevBox!.x + 4)

      for (const mode of ['color', 'grayscale', 'pureBW']) {
        const radio = printDlg.locator(`input[name="print-color-mode"][value="${mode}"]`)
        await expect(radio).toBeVisible()
      }
      await printDlg.locator('input[name="print-color-mode"][value="grayscale"]').check()
      await printDlg.locator('input[name="print-color-mode"][value="pureBW"]').check()
      await shot(launched.app, page, 't1-print-dialog')
      await page.keyboard.press('Escape')
      await expect(printDlg).toBeHidden()

      // 4. P0-05: SlideSizeDialog 16:9 -> 4:3 with Maximize / Ensure Fit and 1:1 shape preservation
      await clickRibbonTab(page, 'Design')
      await page
        .locator('.ribbon-body button')
        .filter({ hasText: /^Slide Size$/i })
        .first()
        .click()
      await page
        .locator('.rb-drop button')
        .filter({ hasText: /Custom Size/i })
        .first()
        .click()

      const sizeDlg = page.locator('.modal').filter({ hasText: /Custom Slide Size/i })
      await expect(sizeDlg).toBeVisible({ timeout: 10_000 })
      // Switch units to inches so 10 x 7.5 (4:3) is exact
      await sizeDlg.locator('select').selectOption('in')
      const sizeInputs = sizeDlg.locator('input[type="text"]')
      await sizeInputs.nth(0).fill('10')
      await sizeInputs.nth(1).fill('7.5')

      const scalingGroup = sizeDlg.getByRole('radiogroup', { name: 'Content Scaling' })
      await expect(scalingGroup).toBeVisible({ timeout: 5_000 })
      const maximizeBtn = scalingGroup.getByRole('radio', { name: /Maximize/i })
      const ensureFitBtn = scalingGroup.getByRole('radio', { name: /Ensure Fit/i })
      await expect(maximizeBtn).toBeVisible()
      await expect(ensureFitBtn).toBeVisible()
      await ensureFitBtn.click()
      await expect(ensureFitBtn).toHaveAttribute('aria-checked', 'true')
      await shot(launched.app, page, 't1-slide-size-scaling')
      await sizeDlg.getByRole('button', { name: 'OK' }).click()
      await expect(sizeDlg).toBeHidden({ timeout: 15_000 })
      await page.waitForTimeout(500)

      await page.evaluate(() => window.slidesApi.save())
      const rectsAfterResize = await readShapeRectsFromPptx(deckPath, 1)
      const square = rectsAfterResize.find((r) => r.name === 'SquareOne')
      expect(square, 'SquareOne shape must remain in slide1.xml').toBeDefined()
      const aspectRatio = square!.cx / square!.cy
      expect(
        Math.abs(aspectRatio - 1),
        `Ensure Fit must keep 1:1 square proportional (got cx=${square!.cx}, cy=${square!.cy}, ratio=${aspectRatio.toFixed(4)})`,
      ).toBeLessThan(0.015)

      // 5. P0-08: Offline Proofing (F7 opens SpellingDialog; right-click has no dead Translate)
      await focusCanvas(page)
      await page.keyboard.press('F7')
      const spellDlg = page.locator('[role="dialog"][aria-label="Spelling"]')
      await expect(spellDlg, 'F7 must open local offline SpellingDialog').toBeVisible({
        timeout: 10_000,
      })
      await shot(launched.app, page, 't1-spelling-dialog')
      await spellDlg.getByRole('button', { name: 'Close' }).first().click()
      await expect(spellDlg).toBeHidden()

      // Right-click SquareOne on the canvas and assert no dead Translate menu item
      await selectObjectByName(page, 'SquareOne')
      const stageBox = (await page.locator('.stage-wrap canvas').first().boundingBox())!
      await page.mouse.click(
        stageBox.x + stageBox.width * 0.14,
        stageBox.y + stageBox.height * 0.18,
        {
          button: 'right',
        },
      )
      const ctxMenu = page.locator('.ctx-menu')
      await expect(ctxMenu).toBeVisible({ timeout: 10_000 })
      const ctxTexts = await ctxMenu.locator('button').allInnerTexts()
      expect(
        ctxTexts.some((txt) => /\bTranslate\b/i.test(txt)),
        `Context menu must not include dead Translate item when builtin AI is disabled: ${JSON.stringify(ctxTexts)}`,
      ).toBe(false)
      await page.keyboard.press('Escape')
      await expect(ctxMenu).toBeHidden()

      // 6. P0-04: Password protection round-trip in a fresh tab
      await clickRibbonTab(page, 'Review')
      const encryptBtn = page
        .locator('.ribbon-body button')
        .filter({ hasText: /Encrypt with Password/i })
        .first()
      await expect(encryptBtn).toBeVisible({ timeout: 10_000 })
      await encryptBtn.click()

      const changePwdDlg = page.locator('.modal').filter({ hasText: /Encrypt with Password/i })
      await expect(changePwdDlg).toBeVisible({ timeout: 10_000 })
      const pwdInputs = changePwdDlg.locator('input[type="password"]')
      await pwdInputs.nth(0).fill('Secret123!')
      await pwdInputs.nth(1).fill('Secret123!')
      await changePwdDlg.getByRole('button', { name: 'OK' }).click()
      await expect(changePwdDlg).toBeHidden({ timeout: 15_000 })

      const saveRes = await page.evaluate(() => window.slidesApi.save())
      expect(saveRes).toBeTruthy()

      // Copy the encrypted deck to a second path so opening opens a guaranteed fresh tab
      const reopenPath = join(dir, 't1-encrypted-reopen.pptx')
      await writeFile(reopenPath, await readFile(deckPath))

      const beforeWindows = new Set(launched.app.windows())
      await shellPage.evaluate((p) => window.aiOffice!.openPath(p), reopenPath)

      let freshPage: Page | null = null
      const deadline = Date.now() + 25_000
      while (Date.now() < deadline && !freshPage) {
        for (const w of launched.app.windows()) {
          if (beforeWindows.has(w)) continue
          const href = await w.evaluate(() => window.location.href).catch(() => '')
          if (href.includes('://slides/')) {
            freshPage = w
            break
          }
        }
        if (!freshPage) await page.waitForTimeout(200)
      }
      expect(freshPage, 'Opening encrypted copy must open a fresh Slides tab').not.toBeNull()

      const pwdPrompt = freshPage!.locator('.modal').filter({ hasText: /Password Required/i })
      await expect(pwdPrompt).toBeVisible({ timeout: 20_000 })

      // Reject wrong password with inline alert error
      const promptInput = pwdPrompt.locator('input[type="password"]')
      await promptInput.fill('WrongPassword!')
      await pwdPrompt.getByRole('button', { name: 'Open' }).click()
      await expect(pwdPrompt.locator('[role="alert"]')).toBeVisible({ timeout: 10_000 })
      await shot(launched.app, freshPage!, 't1-encrypted-wrong-password')

      // Unlock cleanly with right password
      await promptInput.fill('Secret123!')
      await pwdPrompt.getByRole('button', { name: 'Open' }).click()
      await expect(pwdPrompt).toBeHidden({ timeout: 15_000 })
      await expect(freshPage!.locator('.stage-wrap canvas').first()).toBeVisible({
        timeout: 20_000,
      })
      await shot(launched.app, freshPage!, 't1-encrypted-opened')
    } finally {
      await closeAndSaveVideo(launched, 'req008-slides-t1')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })

  test('Test 2: P0/P1 Shortcuts, Ctrl+D Step-and-Repeat, Text Undo, FormatPane, Eyedropper, Rich Notes & Editable Outline', async () => {
    test.setTimeout(180_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-req008-slides-t2-'))
    const deckPath = await buildTestDeck(dir, 't2-deck.pptx')
    const { launched, page } = await openSlidesInSilentShell(deckPath, 'req008-slides-t2')

    try {
      // 1. P0-03: Ctrl+K opens Hyperlink dialog (NOT AI Ask Popover)
      await selectObjectByName(page, 'MisspellBox')
      await page.keyboard.press('Control+k')
      const linkDlg = page.locator('.modal').filter({ hasText: /Hyperlink/i })
      await expect(linkDlg, 'Ctrl+K must open Hyperlink dialog').toBeVisible({ timeout: 10_000 })
      await expect(page.locator('.ai-ask-popover')).toHaveCount(0)
      await page.keyboard.press('Escape')
      await expect(linkDlg).toBeHidden()

      // 2. P0-03: Windows shortcuts without native menu bar: Ctrl+H, Alt+F10, Alt+F9, Shift+F9
      await focusCanvas(page)
      await page.keyboard.press('Control+h')
      const findDlg = page.locator('.find-panel, .find-replace, .find-dialog').first()
      await expect(findDlg, 'Ctrl+H must open Find/Replace panel').toBeVisible({ timeout: 10_000 })
      await page.keyboard.press('Escape')
      await expect(findDlg).toBeHidden()

      await focusCanvas(page)
      await page.keyboard.press('Alt+F10')
      await expect(page.locator('.selection-pane'), 'Alt+F10 must open Selection Pane').toBeVisible(
        { timeout: 10_000 },
      )
      await page.keyboard.press('Alt+F10')
      await expect(page.locator('.selection-pane')).toBeHidden({ timeout: 10_000 })

      await focusCanvas(page)
      const guidesBefore = await page.locator('.guide-line').count()
      await page.keyboard.press('Alt+F9')
      await page.waitForTimeout(300)
      const guidesAfter = await page.locator('.guide-line').count()
      expect(guidesAfter, 'Alt+F9 must toggle Guides visibility').not.toBe(guidesBefore)

      await focusCanvas(page)
      const gridBefore = await page.locator('.grid-overlay').count()
      await page.keyboard.press('Shift+F9')
      await page.waitForTimeout(300)
      const gridAfter = await page.locator('.grid-overlay').count()
      expect(gridAfter, 'Shift+F9 must toggle Gridlines visibility').not.toBe(gridBefore)
      // Turn gridlines back off to keep screenshots crisp
      await page.keyboard.press('Shift+F9')

      // 3. P1-13: Ctrl+D step-and-repeat remembers nudge offset
      await selectObjectByName(page, 'SquareOne')
      await page.evaluate(() => window.slidesApi.save())
      const rectsBeforeDup = await readShapeRectsFromPptx(deckPath, 1)
      const origSquare = rectsBeforeDup.find((r) => r.name === 'SquareOne')!
      expect(origSquare).toBeDefined()

      await page.keyboard.press('Control+d')
      await page.waitForTimeout(350)
      for (let i = 0; i < 6; i++) {
        await page.keyboard.press('ArrowRight')
        await page.waitForTimeout(40)
      }
      for (let i = 0; i < 4; i++) {
        await page.keyboard.press('ArrowDown')
        await page.waitForTimeout(40)
      }
      await page.waitForTimeout(300)
      await page.keyboard.press('Control+d')
      await page.waitForTimeout(400)

      await page.evaluate(() => window.slidesApi.save())
      const rectsAfterDup = await readShapeRectsFromPptx(deckPath, 1)
      const newSquares = rectsAfterDup.filter(
        (r) =>
          Math.abs(r.cx - origSquare.cx) < 5_000 &&
          Math.abs(r.cy - origSquare.cy) < 5_000 &&
          (r.x !== origSquare.x || r.y !== origSquare.y),
      )
      expect(
        newSquares.length,
        'Ctrl+D twice should produce 2 duplicated squares',
      ).toBeGreaterThanOrEqual(2)
      // Sort by x position: orig -> dup1 -> dup2
      const chain = [origSquare, ...newSquares].sort((a, b) => a.x - b.x)
      const dx1 = chain[1]!.x - chain[0]!.x
      const dy1 = chain[1]!.y - chain[0]!.y
      const dx2 = chain[2]!.x - chain[1]!.x
      const dy2 = chain[2]!.y - chain[1]!.y
      expect(dx1, 'First duplicate should have positive X offset after nudging').toBeGreaterThan(0)
      expect(
        Math.abs(dx2 - dx1),
        `Step-and-repeat dx should match remembered offset (dx1=${dx1}, dx2=${dx2})`,
      ).toBeLessThan(80_000)
      expect(
        Math.abs(dy2 - dy1),
        `Step-and-repeat dy should match remembered offset (dy1=${dy1}, dy2=${dy2})`,
      ).toBeLessThan(80_000)

      // 4. P0-10: In-edit text undo in TextEditOverlay
      await selectObjectByName(page, 'MisspellBox')
      await page.keyboard.press('F2')
      const textEditor = page.locator('.slide-text-editor')
      await expect(textEditor).toBeVisible({ timeout: 10_000 })
      const initialEditorText = (await textEditor.innerText()).trim()
      await page.keyboard.type(' EXTRA')
      await page.keyboard.press('Control+b')
      await page.keyboard.type(' BOLD')
      await page.waitForTimeout(200)
      const editedText = (await textEditor.innerText()).trim()
      expect(editedText).toContain('EXTRA')
      await page.keyboard.press('Control+z')
      await page.waitForTimeout(200)
      const afterUndoText = (await textEditor.innerText()).trim()
      expect(
        afterUndoText.length,
        'In-edit Ctrl+Z must revert cleanly without wiping the whole text box',
      ).toBeGreaterThan(0)
      expect(afterUndoText).toContain(initialEditorText.slice(0, 6))
      await page.keyboard.press('Escape')
      await expect(textEditor).toBeHidden()

      // 5. P0-15 & P1-12: FormatPane -> Text Options -> Fill & Outline + ColorWell Eyedropper
      await selectObjectByName(page, 'MisspellBox')
      await clickRibbonTab(page, 'Home')
      const drawingLauncher = page
        .locator('.rb-dialog-launcher[data-dialog-launcher="drawing"]')
        .first()
      if (await drawingLauncher.isVisible().catch(() => false)) {
        await drawingLauncher.click()
      } else {
        await page
          .locator('.ribbon-body button')
          .filter({ hasText: /Format Pane/i })
          .first()
          .click()
      }
      const formatPane = page.locator('.format-pane')
      await expect(formatPane).toBeVisible({ timeout: 10_000 })
      const textOptionsTab = formatPane
        .locator('.fp-tab')
        .filter({ hasText: /Text Options/i })
        .first()
      await expect(textOptionsTab).toBeVisible({ timeout: 10_000 })
      await textOptionsTab.click()
      await page.waitForTimeout(200)
      // Click the Fill & Outline sub-tab under Text Options
      await formatPane.locator('.fp-subtab').first().click()
      await page.waitForTimeout(250)

      // Assert real Text Fill & Text Outline controls render (not empty placeholder)
      const colorWell = formatPane.locator('.fp-color-well').first()
      await expect(
        colorWell,
        'Text Options Fill & Outline must render real ColorWell controls',
      ).toBeVisible({
        timeout: 10_000,
      })
      await colorWell.click()
      const eyedropperBtn = page.locator('.fp-eyedropper-btn')
      await expect(eyedropperBtn, 'ColorWell popover must render Eyedropper button').toBeVisible({
        timeout: 10_000,
      })
      await shot(launched.app, page, 't2-format-pane-text-eyedropper')
      await page.keyboard.press('Escape')
      await expect(eyedropperBtn).toBeHidden()

      // 6. P1-12: FormatBackgroundPane -> Gradient -> multi-stop controls & angle dial
      await clickRibbonTab(page, 'Design')
      await page
        .locator('.ribbon-body button')
        .filter({ hasText: /Format Background/i })
        .first()
        .click()
      const bgPane = page.locator('.format-pane')
      await expect(bgPane).toBeVisible({ timeout: 10_000 })
      await bgPane
        .locator('button')
        .filter({ hasText: /Gradient/i })
        .first()
        .click()
      await expect(bgPane.locator('.fp-dial'), 'Gradient angle dial must render').toBeVisible({
        timeout: 10_000,
      })
      await expect(bgPane.locator('.fp-gstops-bar'), 'Gradient stop bar must render').toBeVisible()
      const stopsBefore = await bgPane.locator('.fp-gstop').count()
      expect(stopsBefore).toBeGreaterThanOrEqual(2)
      await bgPane.locator('button[aria-label="Add gradient stop"]').click()
      await expect(bgPane.locator('.fp-gstop')).toHaveCount(stopsBefore + 1)
      await shot(launched.app, page, 't2-format-bg-gradient')

      // 7. P1-12: Rich Notes pane renders NotesText toolbar (Bold/Italic/Underline/Bullets)
      const notesBar = page.locator('.notes-rich-bar')
      if (!(await notesBar.isVisible().catch(() => false))) {
        await page.locator('.status-notes-btn').click()
      }
      await expect(notesBar, 'Notes pane must render rich formatting toolbar').toBeVisible({
        timeout: 10_000,
      })
      for (const label of ['Bold', 'Italic', 'Underline', 'Bullets']) {
        await expect(notesBar.locator(`button[aria-label="${label}"]`)).toBeVisible()
      }
      const notesEditor = page.locator('.notes-rich-editor')
      await notesEditor.click()
      await page.keyboard.type('Speaker note item')
      await notesBar.locator('button[aria-label="Bullets"]').click()
      await expect(
        notesEditor.locator('.notes-bullet'),
        'Clicking Bullets on freshly typed note must apply .notes-bullet',
      ).toHaveCount(1, { timeout: 5_000 })

      // 8. P1-12: Outline View renders EditableOutlineView and edits slide title inline
      await clickRibbonTab(page, 'View')
      await page
        .locator('.ribbon-body button')
        .filter({ hasText: /Outline View/i })
        .first()
        .click()
      const outlinePane = page.locator('.outline-pane')
      await expect(outlinePane).toBeVisible({ timeout: 10_000 })
      const firstOutlineInput = outlinePane.locator('.outline-title-input').first()
      await expect(firstOutlineInput).toBeVisible({ timeout: 10_000 })
      await firstOutlineInput.click()
      await firstOutlineInput.fill('Outline Edited Title')
      await firstOutlineInput.blur()
      await page.waitForTimeout(400)
      await expect(firstOutlineInput).toHaveValue('Outline Edited Title')
      await shot(launched.app, page, 't2-editable-outline')
      // Return to Normal view
      await page
        .locator('.ribbon-body button')
        .filter({ hasText: /^Normal$/i })
        .first()
        .click()
      await expect(page.locator('.slide-list')).toBeVisible({ timeout: 10_000 })

      // 9. P0-10: Cross-slide Undo jumps back to Slide 1 from Slide 2
      await page.locator('.slide-list .thumb').nth(0).click()
      await page.waitForTimeout(250)
      await selectObjectByName(page, 'SquareOne')
      await page.keyboard.press('ArrowRight')
      await page.waitForTimeout(300)
      // Navigate to Slide 2
      await page.locator('.slide-list .thumb').nth(1).click()
      await expect(page.locator('.status-bar .status-left')).toContainText(/Slide 2 of/i, {
        timeout: 10_000,
      })
      await focusCanvas(page)
      await page.keyboard.press('Control+z')
      await expect(
        page.locator('.status-bar .status-left'),
        'Cross-slide Ctrl+Z must automatically jump back to Slide 1',
      ).toContainText(/Slide 1 of/i, { timeout: 10_000 })
    } finally {
      await closeAndSaveVideo(launched, 'req008-slides-t2')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })

  test('Test 3: P1 Suite Chrome, ExportPdfDialog, ExportVideoDialog 4K, Slide Show G Grid & Zoom', async () => {
    test.setTimeout(180_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-req008-slides-t3-'))
    const deckPath = await buildTestDeck(dir, 't3-deck.pptx')
    const { launched, page } = await openSlidesInSilentShell(deckPath, 'req008-slides-t3')

    try {
      // 1. P1-01: MiniToolbar floats above text selection in inline text editor
      await selectObjectByName(page, 'MisspellBox')
      await page.keyboard.press('F2')
      const editor = page.locator('.slide-text-editor')
      await expect(editor).toBeVisible({ timeout: 10_000 })
      await page.keyboard.press('Control+a')
      const miniToolbar = page.locator('.gs-mini-toolbar')
      await expect(miniToolbar, 'MiniToolbar must float above selected text').toBeVisible({
        timeout: 10_000,
      })
      await shot(launched.app, page, 't3-mini-toolbar')
      // Verify Escape strictly dismisses MiniToolbar without keyup re-opening it
      await page.keyboard.press('Escape')
      await page.waitForTimeout(200)
      await expect(
        miniToolbar,
        'Pressing Escape must dismiss MiniToolbar instead of keyup re-opening it',
      ).toBeHidden({ timeout: 5_000 })
      // Collapse selection and exit text editing cleanly so remaining checks run on canvas
      await page.keyboard.press('ArrowRight')
      await page.waitForTimeout(150)
      await page.keyboard.press('Escape')
      await expect(editor).toBeHidden({ timeout: 10_000 })
      await expect(miniToolbar).toBeHidden({ timeout: 10_000 })

      // 2. P1-02: Standalone Alt shows KeyTipBadge badges on Ribbon tabs
      await focusCanvas(page)
      await page.keyboard.down('Alt')
      await page.keyboard.up('Alt')
      const keyTipBadges = page.locator('.gs-keytip-badge')
      await expect(keyTipBadges.first(), 'Standalone Alt must display KeyTip badges').toBeVisible({
        timeout: 10_000,
      })
      expect(await keyTipBadges.count()).toBeGreaterThanOrEqual(4)
      await shot(launched.app, page, 't3-keytips')
      await page.keyboard.press('Escape')
      await expect(keyTipBadges).toHaveCount(0)

      // 3. P1-02: Alt+Q opens CommandSearchBox
      await focusCanvas(page)
      await page.keyboard.press('Alt+q')
      const cmdInput = page.locator('.gs-cmd-search-input')
      await expect(cmdInput).toBeFocused({ timeout: 10_000 })
      await cmdInput.fill('Zoom')
      await expect(page.locator('.gs-cmd-search-popover .gs-cmd-search-item').first()).toBeVisible({
        timeout: 5_000,
      })
      await page.keyboard.press('Escape')

      // 4. P1-02: F6 cycles focus across landmark panes
      await focusCanvas(page)
      const visitedTags: string[] = []
      for (let i = 0; i < 4; i++) {
        await page.keyboard.press('F6')
        await page.waitForTimeout(150)
        const landmark = await page.evaluate(() => {
          const el = document.activeElement as HTMLElement | null
          if (!el) return 'none'
          for (const sel of [
            '.ribbon',
            '.slide-list',
            '.stage-wrap',
            '.notes-bar',
            '.status-bar',
          ]) {
            if (el.closest(sel)) return sel
          }
          return el.className || el.tagName
        })
        visitedTags.push(landmark)
      }
      expect(
        new Set(visitedTags).size,
        `F6 should cycle across distinct landmark regions (visited: ${JSON.stringify(visitedTags)})`,
      ).toBeGreaterThanOrEqual(2)

      // 5. P1-03: QatBar Undo dropdown, Group Dialog Launchers, and Ribbon Peek Overlay
      await expect(page.locator('.gs-qat')).toBeVisible()
      // Make an undoable edit so Undo history dropdown is active
      await selectObjectByName(page, 'SquareOne')
      await page.keyboard.press('ArrowRight')
      await page.waitForTimeout(300)
      const undoCaret = page.locator('.gs-qat .gs-qat-caret').first()
      await expect(undoCaret).toBeEnabled({ timeout: 10_000 })
      await undoCaret.click()
      await expect(page.locator('.gs-qat-history-list')).toBeVisible({ timeout: 5_000 })
      await page.keyboard.press('Escape')

      // Group Dialog Launchers exist on Home tab
      await clickRibbonTab(page, 'Home')
      expect(await page.locator('.rb-dialog-launcher').count()).toBeGreaterThanOrEqual(1)

      // Ribbon Peek Overlay: Ctrl+F1 collapses ribbon, clicking a tab opens peek overlay
      await focusCanvas(page)
      await page.keyboard.press('Control+F1')
      await page.waitForTimeout(300)
      await expect(page.locator('.ribbon.ribbon-collapsed')).toBeVisible({ timeout: 5_000 })
      await clickRibbonTab(page, 'Insert')
      await expect(page.locator('.ribbon.ribbon-peeking')).toBeVisible({ timeout: 5_000 })
      await expect(page.locator('.ribbon.ribbon-peeking .ribbon-body')).toBeVisible({
        timeout: 5_000,
      })
      // Restore ribbon
      await page.keyboard.press('Control+F1')
      await page.waitForTimeout(300)

      // 6. P1-15: ExportPdfDialog layouts, hidden slides, and slide range
      await page.locator('.ribbon-tab-file').click()
      await page
        .locator('.file-menu button')
        .filter({ hasText: /Export.*PDF/i })
        .first()
        .click()
      const pdfDlg = page.locator('.export-pdf-dialog')
      await expect(pdfDlg).toBeVisible({ timeout: 10_000 })
      const pdfLayoutValues = await pdfDlg
        .locator('select[data-pdf-field="layout"] option')
        .evaluateAll((opts) => opts.map((o) => (o as HTMLOptionElement).value))
      expect(pdfLayoutValues).toEqual(
        expect.arrayContaining([
          'full',
          'handout2',
          'handout3',
          'handout4',
          'handout6',
          'handout9',
          'notes',
          'outline',
        ]),
      )
      await expect(pdfDlg.locator('input[data-pdf-field="includeHidden"]')).toBeEnabled()
      await expect(pdfDlg.locator('input[data-pdf-field="rangeFrom"]')).toBeVisible()
      await expect(pdfDlg.locator('input[data-pdf-field="rangeTo"]')).toBeVisible()
      await shot(launched.app, page, 't3-export-pdf-dialog')
      await page.keyboard.press('Escape')
      await expect(pdfDlg).toBeHidden()

      // 7. P1-15: ExportVideoDialog 4K (2160p) option
      await page.locator('.ribbon-tab-file').click()
      await page
        .locator('.file-menu button')
        .filter({ hasText: /Export.*Video/i })
        .first()
        .click()
      const videoDlg = page.locator('.export-video-dialog')
      await expect(videoDlg).toBeVisible({ timeout: 10_000 })
      await expect(videoDlg.locator('select option[value="2160"]')).toHaveText(/4K.*2160p/i)
      await videoDlg.locator('select').selectOption('2160')
      await expect(videoDlg.locator('select')).toHaveValue('2160')
      await page.keyboard.press('Escape')
      await expect(videoDlg).toBeHidden({ timeout: 5_000 })

      // 8. P1-14: Reading View (windowed SlideShowView) -> G Grid jump + Zoom toggle
      await clickRibbonTab(page, 'View')
      await page
        .locator('.ribbon-body button')
        .filter({ hasText: /Reading View/i })
        .first()
        .click()
      const ssCounter = page.locator('.ss-counter')
      await expect(ssCounter).toBeVisible({ timeout: 15_000 })
      await expect(ssCounter).toContainText(/^1\s*\//)

      await page.keyboard.press('g')
      const gridOverlay = page.locator('.ss-grid-overlay')
      await expect(
        gridOverlay,
        'Pressing G in Slide Show must open See All Slides grid',
      ).toBeVisible({
        timeout: 10_000,
      })
      const gridCards = gridOverlay.locator('.ss-grid-card')
      expect(await gridCards.count()).toBeGreaterThanOrEqual(2)
      await shot(launched.app, page, 't3-slideshow-grid')

      // Click slide 2 in grid to jump
      await gridCards.nth(1).click()
      await expect(gridOverlay).toBeHidden()
      await expect(ssCounter).toContainText(/^2\s*\//, { timeout: 10_000 })

      // Toggle Zoom Into Slide
      const zoomBtn = page.locator('button[aria-label="Zoom Into Slide"]')
      await zoomBtn.click()
      await expect(
        page.locator('.ss-zoom-viewport.ss-zoom-armed, .ss-zoom-viewport.ss-zoom-in'),
      ).toBeVisible({
        timeout: 5_000,
      })
      await page.keyboard.press('Escape')
      // Exit Reading View if Escape only reset Zoom instead of exiting
      const readingExit = page.locator('.reading-exit')
      if (await readingExit.isVisible().catch(() => false)) {
        await readingExit.click()
      }
      await expect(page.locator('.ribbon-body')).toBeVisible({ timeout: 10_000 })
    } finally {
      await closeAndSaveVideo(launched, 'req008-slides-t3')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })

  test('Test 4: P2 MasterView Structural Management + Undo, Theme Colors/Fonts, Animation Timeline & Effect Options, Icons & Built-in Templates', async () => {
    test.setTimeout(180_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-req008-slides-t4-'))
    const deckPath = await buildTestDeck(dir, 't4-deck.pptx')
    const { launched, page } = await openSlidesInSilentShell(deckPath, 'req008-slides-t4')

    try {
      // 1. P2-02: MasterView structural management buttons + layout insert & Undo
      await clickRibbonTab(page, 'View')
      await page
        .locator('.ribbon-body button')
        .filter({ hasText: /Slide Master/i })
        .first()
        .click()
      const masterView = page.locator('.master-view')
      await expect(masterView).toBeVisible({ timeout: 15_000 })

      for (const testId of [
        'master-insert-layout',
        'master-duplicate-layout',
        'master-rename-layout',
        'master-delete-layout',
        'master-insert-placeholder',
        'master-text-style',
        'master-undo',
        'master-redo',
      ]) {
        await expect(masterView.getByTestId(testId)).toBeVisible()
      }

      const layoutThumbs = masterView.locator('.master-thumb-layout')
      const layoutsBefore = await layoutThumbs.count()
      await masterView.getByTestId('master-insert-layout').click()
      await expect(layoutThumbs).toHaveCount(layoutsBefore + 1, { timeout: 10_000 })
      await shot(launched.app, page, 't4-master-view-inserted-layout')

      // Press Ctrl+Z in MasterView and strictly verify Undo reverts the inserted layout cleanly
      await page.keyboard.press('Control+z')
      await expect(
        layoutThumbs,
        `MasterView Ctrl+Z must revert inserted layout back to ${layoutsBefore}`,
      ).toHaveCount(layoutsBefore, { timeout: 10_000 })

      await masterView.locator('.master-close-btn').click()
      await expect(masterView).toBeHidden({ timeout: 10_000 })

      // 2. P2-07: ThemeColorsDialog 12-slot customizer & ThemeFontsDialog Heading/Body pairs + custom pickers
      await clickRibbonTab(page, 'Design')
      await page.getByTestId('ribbon-theme-colors-btn').click()
      await expect(page.getByTestId('customize-theme-colors-btn')).toBeVisible({ timeout: 10_000 })
      await page.getByTestId('customize-theme-colors-btn').click()
      await expect(page.getByTestId('theme-colors-slot-grid')).toBeVisible({ timeout: 5_000 })
      expect(await page.locator('[data-testid^="theme-slot-"]').count()).toBe(12)
      await shot(launched.app, page, 't4-theme-colors-custom')
      await page.keyboard.press('Escape')

      await page.getByTestId('ribbon-theme-fonts-btn').click()
      await expect(page.locator('.theme-fonts-list')).toBeVisible({ timeout: 10_000 })
      expect(await page.locator('.theme-font-option').count()).toBeGreaterThanOrEqual(5)
      await page.getByTestId('customize-theme-fonts-btn').click()
      for (const id of [
        'theme-font-major-latin',
        'theme-font-minor-latin',
        'theme-font-major-ea',
        'theme-font-minor-ea',
      ]) {
        await expect(page.getByTestId(id)).toBeVisible()
      }
      await shot(launched.app, page, 't4-theme-fonts-custom')
      await page.keyboard.press('Escape')

      // 3. P2-08: AnimationPane visual timeline bars & second ruler + 3-tab AnimationEffectOptionsDialog
      await selectObjectByName(page, 'SquareOne')
      await clickRibbonTab(page, 'Animations')
      await page
        .locator('.ribbon-body button')
        .filter({ hasText: /Add Animation/i })
        .first()
        .click()
      await page.locator('.rb-drop button').filter({ hasText: /Fade/i }).first().click()
      await page.waitForTimeout(400)

      await page
        .locator('.ribbon-body button')
        .filter({ hasText: /Animation Pane/i })
        .first()
        .click()
      await expect(page.getByTestId('anim-timeline-ruler')).toBeVisible({ timeout: 10_000 })
      await expect(page.getByTestId('anim-timeline-bar-0')).toBeVisible({ timeout: 10_000 })
      await shot(launched.app, page, 't4-animation-timeline')

      await page.getByTestId('anim-options-btn-0').click()
      const animOptsDlg = page.getByTestId('anim-effect-options-dialog')
      await expect(animOptsDlg).toBeVisible({ timeout: 10_000 })
      await expect(animOptsDlg.getByTestId('anim-tab-effect')).toBeVisible()
      await expect(animOptsDlg.getByTestId('anim-tab-timing')).toBeVisible()
      await expect(animOptsDlg.getByTestId('anim-tab-text')).toBeVisible()
      await animOptsDlg.getByTestId('anim-tab-timing').click()
      await animOptsDlg.getByTestId('anim-tab-text').click()
      await shot(launched.app, page, 't4-animation-effect-options')
      await page.keyboard.press('Escape')
      await expect(animOptsDlg).toBeHidden()

      // 4. P2-07: Insert -> Icons dialog searchable SVG categories & insert onto slide
      await page.evaluate(() => window.slidesApi.save())
      const slide1BeforeIcon = await readShapeRectsFromPptx(deckPath, 1)
      await clickRibbonTab(page, 'Insert')
      await page.getByTestId('ribbon-insert-icons-btn').click()
      const iconsDlg = page.getByTestId('slides-icons-dialog')
      await expect(iconsDlg).toBeVisible({ timeout: 10_000 })
      expect(
        await iconsDlg.locator('.slides-icons-categories button[role="tab"]').count(),
      ).toBeGreaterThanOrEqual(8)
      await iconsDlg.getByTestId('slides-icons-search').fill('rocket')
      const rocketIcon = iconsDlg.locator('button[data-icon="rocket"]')
      await expect(rocketIcon).toBeVisible()
      await rocketIcon.click()
      await shot(launched.app, page, 't4-icons-dialog')
      await iconsDlg.getByTestId('slides-icons-insert-btn').click()
      await expect(iconsDlg).toBeHidden({ timeout: 15_000 })
      await page.waitForTimeout(500)

      // Verify icon inserted into Slide 1 (either picture or shape added to slide1.xml)
      await page.evaluate(() => window.slidesApi.save())
      const zipAfterIcon = await JSZip.loadAsync(await readFile(deckPath))
      const xmlAfterIcon = await zipAfterIcon.file('ppt/slides/slide1.xml')!.async('string')
      const picCount = (xmlAfterIcon.match(/<p:pic\b/g) ?? []).length
      const spCount = (await readShapeRectsFromPptx(deckPath, 1)).length
      expect(
        picCount > 0 || spCount > slide1BeforeIcon.length,
        'Inserting a Rocket icon must add a picture or shape element to slide1.xml',
      ).toBe(true)

      // 5. P2-07: Verify 5 built-in starter .pptx templates via slides:list-templates
      const templates = await page.evaluate(() => window.slidesApi.listTemplates())
      const builtinIds = templates
        .map((entry) => entry.builtinId)
        .filter((id): id is string => typeof id === 'string')
      expect(builtinIds).toEqual(
        expect.arrayContaining([
          'blank',
          'executive-pitch',
          'minimal-light',
          'dark-tech',
          'project-review',
        ]),
      )
      expect(builtinIds.length).toBeGreaterThanOrEqual(5)
    } finally {
      await closeAndSaveVideo(launched, 'req008-slides-t4')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })
})
