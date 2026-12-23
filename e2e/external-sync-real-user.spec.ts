/**
 * Comprehensive real-machine, real-user E2E verification for external AI hot-reload,
 * conflict resolution ("换成最新版本" / "保留我的编辑"), rapid multi-write coalescing,
 * background-tab updates, CLI open-documents.json contract, and zero ~$ lockfiles
 * across all 7 Mifolio document formats.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import { copyFile, mkdtemp, readdir, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { blankBoard, type Board } from '../apps/whiteboard/src/shared/board'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'external-sync-real-user'
const SIMPLE_DOCX = resolve(__dirname, '../fixtures/generated/simple.docx')
const KITCHEN_DOCX = resolve(__dirname, '../fixtures/generated/kitchen-sink.docx')

async function atomicWriteUtf8(targetPath: string, content: string): Promise<void> {
  const tmp = `${targetPath}.${Date.now()}.${Math.random().toString(36).slice(2)}.tmp`
  await writeFile(tmp, content, 'utf8')
  await rename(tmp, targetPath)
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
  const tmp = `${path}.${Date.now()}.tmp`
  await writeFile(tmp, await zip.generateAsync({ type: 'nodebuffer' }))
  await rename(tmp, path)
}

async function writeMinimalPptx(path: string, slideTexts: string[]): Promise<void> {
  const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
  const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
  const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const zip = new JSZip()

  const overrides = slideTexts
    .map(
      (_t, i) =>
        `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    )
    .join('')
  const sldIds = slideTexts
    .map((_t, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`)
    .join('')
  const sldRels = slideTexts
    .map(
      (_t, i) =>
        `<Relationship Id="rId${i + 1}" Type="${OFFICE_DOC}/slide" Target="slides/slide${i + 1}.xml"/>`,
    )
    .join('')

  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      overrides +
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
      `<p:sldIdLst>${sldIds}</p:sldIdLst>` +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">${sldRels}</Relationships>`,
  )

  slideTexts.forEach((rawText, i) => {
    const escaped = rawText.replace(/[<>&]/g, '')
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
    zip.file(`ppt/slides/slide${i + 1}.xml`, slide)
  })

  const tmp = `${path}.${Date.now()}.tmp`
  await writeFile(tmp, await zip.generateAsync({ type: 'nodebuffer' }))
  await rename(tmp, path)
}

async function writeMinimalPdf(path: string, pageCount: number): Promise<void> {
  const doc = await PDFDocument.create()
  for (let i = 0; i < pageCount; i++) doc.addPage([612, 792])
  const tmp = `${path}.${Date.now()}.tmp`
  await writeFile(tmp, await doc.save({ useObjectStreams: false }))
  await rename(tmp, path)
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

async function waitForMarkdownViewWithFile(app: ElectronApplication, fileName: string): Promise<Page> {
  let found: Page | null = null
  await expect
    .poll(
      async () => {
        for (const w of app.windows()) {
          if (!w.url().includes('://markdown/')) continue
          const txt = await w.locator('.status-bar').innerText().catch(() => '')
          if (txt.includes(fileName)) {
            found = w
            return true
          }
        }
        return false
      },
      { timeout: 25_000 },
    )
    .toBe(true)
  return found!
}

test('Real-user E2E Part 1: Markdown complex docs, rapid AI writes, WYSIWYG/Source conflicts, Keep Mine, background tabs & CLI registry', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'mifolio-realuser-md-'))
  const complexMd = join(dir, 'design-spec.md')
  const plainTxt = join(dir, 'notes.txt')
  const secondMd = join(dir, 'second-note.md')

  const mdV1 = [
    '---',
    'title: 产品设计文档',
    'tags: [architecture, sync]',
    '---',
    '',
    '# 核心架构设计',
    '',
    '参考链接：https://example.com/spec',
    '',
    '| 模块 | 状态 |',
    '| --- | --- |',
    '| 监听 | 正常 | 额外列 |',
    '',
    '- [ ] 验证静默热更新',
    '',
    '```ts',
    'export const version = 1',
    '```',
    '',
  ].join('\n')

  await writeFile(complexMd, mdV1, 'utf8')
  await writeFile(plainTxt, 'TXT_INITIAL_LINE_1\nTXT_INITIAL_LINE_2\n', 'utf8')
  await writeFile(secondMd, '# Second Note V1\n\nBackground tab test.\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'zh',
    videoDir: `${VIDEO_DIR}-part1`,
    settings: { defaultSaveDir: dir, theme: 'light' },
  })

  try {
    const { app, page, userDataDir } = launched
    const banner = page.locator('.ext-sync-banner')

    // Let spare views warm up just like a real user session
    await page.waitForTimeout(1500)

    // 1A. Open complex untouched .md via Workspace Sidebar click
    const specRow = page.locator('.ws-tree-row', { hasText: 'design-spec.md' })
    await expect(specRow).toBeVisible({ timeout: 15_000 })
    await specRow.click()

    const mdView = await waitForMarkdownViewWithFile(app, 'design-spec.md')
    await expect(mdView.locator('.ProseMirror')).toContainText('核心架构设计', { timeout: 20_000 })
    await page.waitForTimeout(800)

    // Verify open-documents.json reports hotReloadSupported & ZERO dirtyPaths on untouched complex doc!
    const regClean = JSON.parse(
      await readFile(join(userDataDir, 'open-documents.json'), 'utf8'),
    ) as { hotReloadSupported?: boolean; dirtyPaths?: string[]; paths: string[] }
    expect(regClean.hotReloadSupported).toBe(true)
    expect(regClean.dirtyPaths).toEqual([])

    // External AI atomic write -> MUST auto-reload silently with NO conflict banner
    await atomicWriteUtf8(
      complexMd,
      '---\ntitle: 产品设计文档 V2\ntags: [architecture, sync]\n---\n\n# 核心架构设计 V2\n\nAI_SILENT_UPDATE_OK\n',
    )
    await expect(mdView.locator('.ProseMirror')).toContainText('AI_SILENT_UPDATE_OK', {
      timeout: 12_000,
    })
    await expect(banner).toBeHidden()
    await expect(mdView.locator('.external-reload-toast')).toBeVisible({ timeout: 5_000 })

    // 1B. Rapid back-to-back external AI writes (V3 -> V4 -> V5 within 350ms) -> must converge to V5!
    await atomicWriteUtf8(complexMd, '# Rapid V3\n\nRAPID_WRITE_3\n')
    await page.waitForTimeout(120)
    await atomicWriteUtf8(complexMd, '# Rapid V4\n\nRAPID_WRITE_4\n')
    await page.waitForTimeout(120)
    await atomicWriteUtf8(complexMd, '# Rapid V5\n\nRAPID_FINAL_V5_CONVERGED\n')
    await expect(mdView.locator('.ProseMirror')).toContainText('RAPID_FINAL_V5_CONVERGED', {
      timeout: 12_000,
    })
    await expect(banner).toBeHidden()

    // 1C. Dirty WYSIWYG edit -> external AI write -> conflict banner + sidebar badge preserved on click -> "换成最新版本"
    await mdView.locator('.ProseMirror').click()
    await mdView.keyboard.press('End')
    await mdView.keyboard.type(' USER_UNSAVED_DRAFT')
    await expect(mdView.locator('.ProseMirror')).toContainText('USER_UNSAVED_DRAFT')

    // Confirm dirtyPaths now lists complexMd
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
      .toBe(1)

    await atomicWriteUtf8(complexMd, '# AI Version 6\n\nAI_CONFLICT_RESOLVED_V6\n')
    await expect(banner).toBeVisible({ timeout: 10_000 })
    await expect(specRow.locator('.ws-badge-conflict')).toBeVisible()

    // Clicking the conflicted file in the sidebar MUST NOT erase its unresolved conflict badge
    await specRow.click()
    await page.waitForTimeout(300)
    await expect(specRow.locator('.ws-badge-conflict')).toBeVisible()
    await expect(banner).toBeVisible()

    // Click "换成最新版本" -> banner hides AND body updates immediately!
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 10_000 })
    await expect(mdView.locator('.ProseMirror')).toContainText('AI_CONFLICT_RESOLVED_V6', {
      timeout: 10_000,
    })
    await expect(mdView.locator('.ProseMirror')).not.toContainText('USER_UNSAVED_DRAFT')

    // Next external AI edit after reloading MUST auto-reload silently (dirty cleared!)
    await atomicWriteUtf8(complexMd, '# AI Version 7\n\nPOST_RELOAD_AUTO_SYNC_V7\n')
    await expect(mdView.locator('.ProseMirror')).toContainText('POST_RELOAD_AUTO_SYNC_V7', {
      timeout: 12_000,
    })
    await expect(banner).toBeHidden()

    // 1D. Dirty edit -> external AI write -> "保留我的编辑" -> Ctrl+S save -> next AI edit auto-reloads
    await mdView.locator('.ProseMirror').click()
    await mdView.keyboard.press('End')
    await mdView.keyboard.type(' USERKEPTEDIT')
    await atomicWriteUtf8(complexMd, '# AI Version 8\n\nAI_DISCARDED_V8\n')
    await expect(banner).toBeVisible({ timeout: 10_000 })
    await banner.locator('.ext-sync-btn-secondary').click()
    await expect(banner).toBeHidden({ timeout: 5_000 })
    await expect(mdView.locator('.ProseMirror')).toContainText('USERKEPTEDIT')

    await mdView.locator('.ProseMirror').click()
    await mdView.keyboard.press('Control+s')
    await expect
      .poll(async () => readFile(complexMd, 'utf8'), { timeout: 10_000 })
      .toContain('USERKEPTEDIT')

    // After save, external AI update auto-reloads cleanly again
    await atomicWriteUtf8(complexMd, '# AI Version 9\n\nAFTER_KEEP_MINE_SAVE_V9\n')
    await expect(mdView.locator('.ProseMirror')).toContainText('AFTER_KEEP_MINE_SAVE_V9', {
      timeout: 12_000,
    })
    await expect(banner).toBeHidden()

    // 1E. Source View (Ctrl+E) dirty -> external AI update -> "换成最新版本" immediately updates textarea!
    await mdView.keyboard.press('Control+e')
    const sourceTa = mdView.locator('.source-textarea')
    await expect(sourceTa).toBeVisible({ timeout: 5_000 })
    await sourceTa.click()
    await mdView.keyboard.type('\nLOCAL_SOURCE_VIEW_EDIT')
    await atomicWriteUtf8(complexMd, '# AI Version 10\n\nSOURCE_VIEW_RELOAD_V10\n')
    await expect(banner).toBeVisible({ timeout: 10_000 })
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 10_000 })
    await expect(sourceTa).toHaveValue(/SOURCE_VIEW_RELOAD_V10/, { timeout: 8_000 })
    // Exit source view
    await mdView.keyboard.press('Control+e')
    await expect(mdView.locator('.ProseMirror')).toContainText('SOURCE_VIEW_RELOAD_V10')

    // 1F. Plain text (.txt) clean auto-reload + dirty conflict reload
    const txtRow = page.locator('.ws-tree-row', { hasText: 'notes.txt' })
    await txtRow.click()
    const txtView = await waitForMarkdownViewWithFile(app, 'notes.txt')
    await expect(txtView.locator('.cm-content')).toContainText('TXT_INITIAL_LINE_1', {
      timeout: 20_000,
    })
    await atomicWriteUtf8(plainTxt, 'TXT_AI_CLEAN_V2\n')
    await expect(txtView.locator('.cm-content')).toContainText('TXT_AI_CLEAN_V2', {
      timeout: 12_000,
    })
    await txtView.locator('.cm-content').click()
    await txtView.keyboard.type('TXT_LOCAL_DIRTY ')
    await atomicWriteUtf8(plainTxt, 'TXT_AI_CONFLICT_V3\n')
    await expect(banner).toBeVisible({ timeout: 10_000 })
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 10_000 })
    await expect(txtView.locator('.cm-content')).toContainText('TXT_AI_CONFLICT_V3', {
      timeout: 10_000,
    })

    // 1G. Multi-tab background clean auto-reload + background dirty conflict tab-switch banner!
    const secondRow = page.locator('.ws-tree-row', { hasText: 'second-note.md' })
    await secondRow.click()
    const secondView = await waitForMarkdownViewWithFile(app, 'second-note.md')
    await expect(secondView.locator('.ProseMirror')).toContainText('Second Note V1', {
      timeout: 20_000,
    })

    // Switch back to design-spec.md so second-note.md is in BACKGROUND (clean)
    await page.locator('.tab-item', { hasText: 'design-spec.md' }).click()
    await page.waitForTimeout(300)
    await atomicWriteUtf8(secondMd, '# Second Note V2\n\nBACKGROUND_CLEAN_UPDATED\n')
    await page.waitForTimeout(1500)
    await page.locator('.tab-item', { hasText: 'second-note.md' }).click()
    await expect(secondView.locator('.ProseMirror')).toContainText('BACKGROUND_CLEAN_UPDATED', {
      timeout: 10_000,
    })
    await expect(banner).toBeHidden()

    // Now make second-note.md DIRTY, switch away to design-spec.md, let AI edit second-note.md
    await secondView.locator('.ProseMirror').click()
    await secondView.keyboard.type('BG_DIRTY_EDIT ')
    await page.locator('.tab-item', { hasText: 'design-spec.md' }).click()
    await page.waitForTimeout(300)
    await atomicWriteUtf8(secondMd, '# Second Note V3\n\nBACKGROUND_CONFLICT_V3\n')
    await page.waitForTimeout(1500)

    // Banner must NOT show on clean active tab design-spec.md (y = 40)
    await expect(banner).toBeHidden()
    expect((await activeViewBounds(app))?.y).toBe(40)

    // Switch to conflicted tab second-note.md -> banner appears (y = 76)
    await page.locator('.tab-item', { hasText: 'second-note.md' }).click()
    await expect(banner).toBeVisible({ timeout: 5_000 })
    await expect
      .poll(async () => (await activeViewBounds(app))?.y ?? 0, { timeout: 5_000 })
      .toBe(76)

    // Click "换成最新版本" -> updates immediately and restores y = 40
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 10_000 })
    await expect(secondView.locator('.ProseMirror')).toContainText('BACKGROUND_CONFLICT_V3', {
      timeout: 10_000,
    })
    await expect
      .poll(async () => (await activeViewBounds(app))?.y ?? 0, { timeout: 5_000 })
      .toBe(40)

    // 1H. Verify CLI assertNotOpenInGui allows writing a Clean open file and blocks a Dirty open file
    const { assertNotOpenInGui } = await import('../packages/cli/src/gui')
    const cliEnv = { ...process.env, MIFOLIO_USER_DATA: userDataDir }
    // All tabs are clean right now -> CLI write must be allowed without --force!
    expect(() => assertNotOpenInGui(secondMd, cliEnv)).not.toThrow()
    // Make secondMd dirty -> CLI write must be blocked until saved/reloaded!
    await secondView.locator('.ProseMirror').click()
    await secondView.keyboard.type(' CLI_BLOCK_TEST')
    await expect
      .poll(
        () => {
          try {
            assertNotOpenInGui(secondMd, cliEnv)
            return 'allowed'
          } catch {
            return 'blocked'
          }
        },
        { timeout: 6_000 },
      )
      .toBe('blocked')
    // Clean up dirty state so close doesn't prompt
    await atomicWriteUtf8(secondMd, '# Second Note Clean Final\n')
    await expect(banner).toBeVisible({ timeout: 10_000 })
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 10_000 })
    await expect(secondView.locator('.ProseMirror')).toContainText('Second Note Clean Final', {
      timeout: 10_000,
    })
  } finally {
    await closeAndSaveVideo(launched, `${VIDEO_DIR}-part1`)
    await rm(dir, { recursive: true, force: true })
  }
})

test('Real-user E2E Part 2: Word (.docx), Excel (.xlsx/.csv), PPT (.pptx), PDF, HTML, Whiteboard — zero ~$ lockfiles, rapid writes & dirty conflict reloads', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'mifolio-realuser-office-'))
  const docxPath = join(dir, 'contract.docx')
  const xlsxPath = join(dir, 'financials.xlsx')
  const csvPath = join(dir, 'data.csv')
  const pptxPath = join(dir, 'pitch.pptx')
  const pdfPath = join(dir, 'spec.pdf')
  const htmlPath = join(dir, 'landing.html')
  const wbPath = join(dir, 'diagram.whiteboard')

  await copyFile(SIMPLE_DOCX, docxPath)
  await writeMinimalXlsx(xlsxPath, 'XLSX_V1')
  await writeFile(csvPath, 'Key,Val\nA,1\n', 'utf8')
  await writeMinimalPptx(pptxPath, ['Slide One V1'])
  await writeMinimalPdf(pdfPath, 1)
  await writeFile(htmlPath, '<!doctype html><html><body><h1>HTML_V1</h1></body></html>', 'utf8')
  await writeFile(wbPath, JSON.stringify(blankBoard('WB_V1')), 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'zh',
    videoDir: `${VIDEO_DIR}-part2`,
    env: { MIFOLIO_DEBUG_HOOKS: '1' },
    settings: { defaultSaveDir: dir, theme: 'light' },
  })

  try {
    const { app, page } = launched
    const banner = page.locator('.ext-sync-banner')
    await page.waitForTimeout(2000)

    const assertNoLockfiles = async () => {
      const files = await readdir(dir)
      const locks = files.filter((f) => f.startsWith('~$'))
      expect(locks).toEqual([])
    }

    // ---- 2. WORD (.docx): zero lockfiles + clean reload + rapid writes + dirty conflict reload ----
    await page.evaluate((p) => window.aiOffice.openPath(p), docxPath)
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toBeVisible({ timeout: 30_000 })
    await page.waitForTimeout(800)
    await assertNoLockfiles()

    const docsText1 = await docsView.locator('.ProseMirror').innerText()
    // Clean external AI update
    await copyFile(KITCHEN_DOCX, docxPath)
    await expect
      .poll(async () => docsView.locator('.ProseMirror').innerText(), { timeout: 15_000 })
      .not.toBe(docsText1)
    await expect(banner).toBeHidden()
    await assertNoLockfiles()

    // Rapid back-to-back writes (SIMPLE -> KITCHEN) -> converges to KITCHEN
    await copyFile(SIMPLE_DOCX, docxPath)
    await page.waitForTimeout(150)
    await copyFile(KITCHEN_DOCX, docxPath)
    await page.waitForTimeout(1500)
    await expect(banner).toBeHidden()
    const docsKitchenLen = (await docsView.locator('.ProseMirror').innerText()).length
    expect(docsKitchenLen).toBeGreaterThan(docsText1.length)

    // Dirty .docx -> external AI writes SIMPLE_DOCX -> conflict banner -> click "换成最新版本"
    await docsView.locator('.ProseMirror').click()
    await docsView.keyboard.type('LOCAL_WORD_UNSAVED ')
    await expect(docsView.locator('.ProseMirror')).toContainText('LOCAL_WORD_UNSAVED')
    await copyFile(SIMPLE_DOCX, docxPath)
    await expect(banner).toBeVisible({ timeout: 12_000 })
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 12_000 })
    await expect(docsView.locator('.ProseMirror')).not.toContainText('LOCAL_WORD_UNSAVED', {
      timeout: 12_000,
    })
    await assertNoLockfiles()

    // ---- 3. EXCEL (.xlsx): zero lockfiles + clean rapid reload + stays editable + dirty conflict reload ----
    await page.evaluate((p) => window.aiOffice.openPath(p), xlsxPath)
    const sheetsView = await waitForPageWithUrl(app, '://sheets/')
    const sheetCanvas = sheetsView.locator('canvas[id^="univer-sheet-main-canvas"]').first()
    await expect(sheetCanvas).toBeVisible({ timeout: 30_000 })
    await page.waitForTimeout(800)
    await assertNoLockfiles()

    const readA1 = () =>
      sheetsView.evaluate(() => {
        const dbg = (
          window as unknown as Record<
            string,
            {
              univerAPI?: {
                getActiveWorkbook: () => {
                  getActiveSheet: () => {
                    getRange: (r: number, c: number) => { getValue: () => unknown }
                  }
                } | null
              }
            }
          >
        ).__mifolioDebug
        return dbg?.univerAPI?.getActiveWorkbook()?.getActiveSheet()?.getRange(0, 0)?.getValue()
      })

    await expect.poll(readA1, { timeout: 10_000 }).toBe('XLSX_V1')

    // Rapid back-to-back clean external AI writes (V2 -> V3) -> MUST NOT show conflict, must converge to V3!
    await writeMinimalXlsx(xlsxPath, 'XLSX_RAPID_V2')
    await page.waitForTimeout(200)
    await writeMinimalXlsx(xlsxPath, 'XLSX_RAPID_V3')
    await expect.poll(readA1, { timeout: 15_000 }).toBe('XLSX_RAPID_V3')
    await expect(banner).toBeHidden()
    await assertNoLockfiles()

    // Verify workbook is STILL editable (not read-only!) by editing A1 -> makes dirty -> external AI writes V4 -> conflict -> reload!
    await sheetCanvas.click({ position: { x: 100, y: 80 } })
    await sheetsView.keyboard.type('LOCAL_SHEET_EDIT')
    await sheetsView.keyboard.press('Enter')
    await page.waitForTimeout(600)

    await writeMinimalXlsx(xlsxPath, 'XLSX_AFTER_CONFLICT_V4')
    await expect(banner).toBeVisible({ timeout: 12_000 })
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 12_000 })
    await expect.poll(readA1, { timeout: 15_000 }).toBe('XLSX_AFTER_CONFLICT_V4')
    await assertNoLockfiles()

    // ---- 4. POWERPOINT (.pptx): zero lockfiles + clean rapid reload + dirty conflict reload ----
    await page.evaluate((p) => window.aiOffice.openPath(p), pptxPath)
    const slidesView = await waitForPageWithUrl(app, '://slides/')
    await expect(slidesView.locator('canvas').first()).toBeVisible({ timeout: 30_000 })
    await page.waitForTimeout(800)
    await assertNoLockfiles()

    // Rapid back-to-back clean writes (2 slides -> 3 slides)
    await writeMinimalPptx(pptxPath, ['S1', 'S2'])
    await page.waitForTimeout(200)
    await writeMinimalPptx(pptxPath, ['S1', 'S2', 'S3'])
    await expect(slidesView.locator('.external-reload-toast')).toBeVisible({ timeout: 15_000 })
    await expect(banner).toBeHidden()
    await assertNoLockfiles()

    // Dirty .pptx (Ctrl+M adds a slide) -> external AI writes 1-slide deck -> conflict -> click "换成最新版本"
    await slidesView.keyboard.press('Control+m')
    await page.waitForTimeout(600)
    await writeMinimalPptx(pptxPath, ['AI Final Single Slide'])
    await expect(banner).toBeVisible({ timeout: 12_000 })
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 12_000 })
    await expect(slidesView.locator('.external-reload-toast')).toBeVisible({ timeout: 10_000 })
    await assertNoLockfiles()

    // ---- 5. PDF: clean rapid reload (1 -> 2 -> 4 pages) ----
    await page.evaluate((p) => window.aiOffice.openPath(p), pdfPath)
    const pdfView = await waitForPageWithUrl(app, '://pdf/')
    await expect(pdfView.locator('.pdf-page')).toHaveCount(1, { timeout: 30_000 })
    await writeMinimalPdf(pdfPath, 2)
    await page.waitForTimeout(200)
    await writeMinimalPdf(pdfPath, 4)
    await expect(pdfView.locator('.pdf-page')).toHaveCount(4, { timeout: 15_000 })
    await expect(banner).toBeHidden()

    // ---- 6. HTML: clean reload + dirty conflict reload (both code and iframe update!) ----
    await page.evaluate((p) => window.aiOffice.openPath(p), htmlPath)
    const htmlView = await waitForPageWithUrl(app, '://html/')
    await expect(htmlView.locator('iframe').first()).toBeVisible({ timeout: 25_000 })
    await atomicWriteUtf8(htmlPath, '<!doctype html><html><body><h1>HTML_CLEAN_V2</h1></body></html>')
    await expect
      .poll(
        async () =>
          htmlView
            .frameLocator('iframe')
            .first()
            .locator('body')
            .innerText()
            .catch(() => ''),
        { timeout: 12_000 },
      )
      .toContain('HTML_CLEAN_V2')

    // Switch to split view, edit -> external AI writes V3 -> conflict -> reload!
    await htmlView.keyboard.press('Control+\\')
    await expect(htmlView.locator('.cm-content')).toBeVisible({ timeout: 5_000 })
    await htmlView.locator('.cm-content').click()
    await htmlView.keyboard.type('<!-- USER_DIRTY -->')
    await atomicWriteUtf8(
      htmlPath,
      '<!doctype html><html><body><h1>HTML_CONFLICT_RELOADED_V3</h1></body></html>',
    )
    await expect(banner).toBeVisible({ timeout: 12_000 })
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 12_000 })
    await expect(htmlView.locator('.cm-content')).toContainText('HTML_CONFLICT_RELOADED_V3', {
      timeout: 10_000,
    })
    await expect
      .poll(
        async () =>
          htmlView
            .frameLocator('iframe')
            .first()
            .locator('body')
            .innerText()
            .catch(() => ''),
        { timeout: 10_000 },
      )
      .toContain('HTML_CONFLICT_RELOADED_V3')

    // ---- 7. WHITEBOARD: clean rapid reload + dirty conflict reload ----
    await page.evaluate((p) => window.aiOffice.openPath(p), wbPath)
    const wbView = await waitForPageWithUrl(app, '://whiteboard/')
    await expect(wbView.locator('main.whiteboard')).toBeVisible({ timeout: 25_000 })
    const makeBoard = (count: number): Board => ({
      ...blankBoard(`WB_${count}`),
      shapes: Array.from({ length: count }, (_, i) => ({
        id: `rect-${i}`,
        type: 'rectangle' as const,
        x: 100 + i * 150,
        y: 120,
        width: 120,
        height: 80,
        color: '#dbeafe',
        stroke: '#1d4ed8',
        strokeWidth: 2,
        text: `Box ${i + 1}`,
      })),
    })
    await atomicWriteUtf8(wbPath, JSON.stringify(makeBoard(1)))
    await page.waitForTimeout(150)
    await atomicWriteUtf8(wbPath, JSON.stringify(makeBoard(3)))
    await expect(wbView.locator('[data-shape]')).toHaveCount(3, { timeout: 12_000 })

    // Dirty whiteboard -> external AI writes 2 shapes -> conflict -> click "换成最新版本"
    await wbView.keyboard.press('r')
    await wbView.mouse.move(400, 350)
    await wbView.mouse.down()
    await wbView.mouse.move(520, 430)
    await wbView.mouse.up()
    await page.waitForTimeout(500)
    await atomicWriteUtf8(wbPath, JSON.stringify(makeBoard(2)))
    await expect(banner).toBeVisible({ timeout: 12_000 })
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 12_000 })
    await expect(wbView.locator('[data-shape]')).toHaveCount(2, { timeout: 10_000 })

    // Final lockfile check across entire folder
    await assertNoLockfiles()
  } finally {
    await closeAndSaveVideo(launched, `${VIDEO_DIR}-part2`)
    await rm(dir, { recursive: true, force: true })
  }
})
