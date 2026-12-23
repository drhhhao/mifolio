import { test, expect } from '@playwright/test'
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from '../../../helpers'
import {
  TEMP_ROOT,
  clearDialogLog,
  clickSheetsA1,
  getTabSummary,
  installDialogSpy,
  listTmpFiles,
  queueMsgBoxResponses,
  queueOpenDialogPaths,
  queueSaveDialogPaths,
  readDirtyPaths,
  readSheetA1,
  runOfficeOp,
  setReadOnlyAttr,
  startHolder,
  waitForDialog,
  waitForSheetsGridBox,
  type FileHolder,
} from './fs-helpers'

async function makeWorkDir(prefix: string): Promise<string> {
  await mkdir(TEMP_ROOT, { recursive: true })
  return mkdtemp(join(TEMP_ROOT, `${prefix}-`))
}

async function focusSlidesStage(slidesView: import('@playwright/test').Page): Promise<void> {
  await slidesView.evaluate(() => {
    const active = document.activeElement as HTMLElement | null
    if (active && active !== document.body) active.blur()
  })
  await slidesView
    .locator('.stage-wrap')
    .first()
    .click({ position: { x: 20, y: 20 } })
  await slidesView.evaluate(() => {
    const active = document.activeElement as HTMLElement | null
    if (active && active !== document.body) active.blur()
  })
  await slidesView.waitForTimeout(200)
}

async function triggerSlidesMenuSave(
  app: import('@playwright/test').ElectronApplication,
): Promise<void> {
  await app.evaluate(({ webContents }) => {
    const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://slides/'))
    wc?.send('slides:menu', 'save')
  })
}

async function triggerSheetsMenuSave(
  app: import('@playwright/test').ElectronApplication,
): Promise<void> {
  await app.evaluate(({ webContents }) => {
    const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
    wc?.send('menu:action', 'save')
  })
}

test('Item 1 & 2 (Docs): Word holds .docx -> open shows read-only/in-use notice, Ctrl+S Cancel keeps dirty & 0 .tmp, Save As creates Office-readable copy', async () => {
  test.setTimeout(180_000)
  const dir = await makeWorkDir('item12-docs')
  const docxPath = join(dir, 'held-word.docx')
  const saveAsPath = join(dir, 'held-word-copy.docx')
  runOfficeOp('create-docx', docxPath, 'WORD_HELD_INITIAL_CONTENT')

  let holder: FileHolder | null = null
  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: 'verify-fs-item12-docs',
    settings: { defaultSaveDir: dir },
  })

  try {
    const { app, page } = launched
    await installDialogSpy(app)

    holder = await startHolder('word', docxPath)
    await page.evaluate((p) => window.aiOffice.openPath(p), docxPath)
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toContainText('WORD_HELD_INITIAL_CONTENT', {
      timeout: 30_000,
    })

    const notice = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'info',
      15_000,
    )
    console.log('[ITEM1-DOCS-NOTICE]', JSON.stringify(notice))
    expect(notice.message).toMatch(/read-only|held-word\.docx/i)
    expect(notice.detail).toMatch(/Another program is using the file/i)
    expect(notice.detail).toMatch(/Used by:/i)

    // Edit + Ctrl+S -> Cancel
    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [1])
    await docsView.locator('.ProseMirror').click()
    await docsView.keyboard.press('End')
    await docsView.keyboard.type(' MIFOLIO_EDITED_WORD')
    await expect(docsView.locator('.ProseMirror')).toContainText('MIFOLIO_EDITED_WORD')
    await docsView.keyboard.press('Control+s')

    const blockedCancel = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'warning',
      15_000,
    )
    console.log('[ITEM2-DOCS-BLOCKED-CANCEL]', JSON.stringify(blockedCancel))
    expect(blockedCancel.buttons).toEqual(['Save As…', 'Cancel'])
    expect(blockedCancel.defaultId).toBe(0)
    expect(blockedCancel.cancelId).toBe(1)

    await page.waitForTimeout(800)
    await expect(docsView.locator('.ProseMirror')).toContainText('MIFOLIO_EDITED_WORD')
    expect(await listTmpFiles(dir)).toEqual([])
    const dirtyPathsAfterCancel = await readDirtyPaths(launched.userDataDir)
    console.log('[ITEM2-DOCS-AFTER-CANCEL]', JSON.stringify({ dirtyPathsAfterCancel }))
    expect(dirtyPathsAfterCancel.some((p) => p.toLowerCase().endsWith('held-word.docx'))).toBe(true)

    // Ctrl+S -> Save As -> saveAsPath
    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [0])
    await queueSaveDialogPaths(app, [saveAsPath])
    await docsView.locator('.ProseMirror').click()
    await docsView.keyboard.press('Control+s')

    const saveDlg = await waitForDialog(app, (d) => d.kind === 'saveDialog', 15_000)
    console.log('[ITEM2-DOCS-SAVEAS-DLG]', JSON.stringify(saveDlg))
    await expect.poll(() => existsSync(saveAsPath), { timeout: 15_000 }).toBe(true)
    expect(await listTmpFiles(dir)).toEqual([])
    const tabsAfterSaveAs = await getTabSummary(page)
    console.log('[ITEM2-DOCS-TABS-AFTER-SAVEAS]', JSON.stringify(tabsAfterSaveAs))
    expect(tabsAfterSaveAs.some((t) => t.text.includes('held-word-copy.docx'))).toBe(true)

    await holder.release()
    holder = null

    const wordRead = runOfficeOp('read-docx', saveAsPath)
    console.log('[ITEM2-DOCS-WORD-READBACK]', JSON.stringify(wordRead))
    expect(wordRead).toContain('WORD_HELD_INITIAL_CONTENT')
    expect(wordRead).toContain('MIFOLIO_EDITED_WORD')
  } finally {
    if (holder) await holder.release()
    await closeAndSaveVideo(launched, 'verify-fs-item12-docs')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Item 1 & 2 (Slides): PowerPoint holds .pptx -> open shows notice, Ctrl+S Cancel keeps dirty & 0 .tmp, Save As creates Office-readable copy', async () => {
  test.setTimeout(180_000)
  const dir = await makeWorkDir('item12-slides')
  const pptxPath = join(dir, 'held-ppt.pptx')
  const saveAsPath = join(dir, 'held-ppt-copy.pptx')
  runOfficeOp('create-pptx', pptxPath, 'PPT_HELD_SLIDE_1')

  let holder: FileHolder | null = null
  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: 'verify-fs-item12-slides',
    settings: { defaultSaveDir: dir },
  })

  try {
    const { app, page } = launched
    await installDialogSpy(app)

    holder = await startHolder('powerpoint', pptxPath)
    await page.evaluate((p) => window.aiOffice.openPath(p), pptxPath)
    const slidesView = await waitForPageWithUrl(app, '://slides/')
    await expect(slidesView.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })

    const notice = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'info',
      15_000,
    )
    console.log('[ITEM1-SLIDES-NOTICE]', JSON.stringify(notice))
    expect(notice.message).toMatch(/read-only|held-ppt\.pptx/i)
    expect(notice.detail).toMatch(/Another program is using the file/i)
    expect(notice.detail).toMatch(/Used by:/i)

    const readOnlyBarVisible = await slidesView.locator('.read-only-bar').isVisible()
    console.log('[ITEM1-SLIDES-READONLY-BAR-VISIBLE]', readOnlyBarVisible)
    expect(readOnlyBarVisible).toBe(false)

    // Direct edit slide 1 textbox (Tab -> F2 -> type -> Escape) WITHOUT clicking any "Edit anyway" -> Save -> Cancel
    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [1])
    await focusSlidesStage(slidesView)
    await slidesView.keyboard.press('Tab')
    await page.waitForTimeout(250)
    await slidesView.keyboard.press('F2')
    await page.waitForTimeout(300)
    await slidesView.keyboard.type(' MIFOLIO_EDITED_PPT')
    await slidesView.keyboard.press('Escape')
    await page.waitForTimeout(600)

    const dirtyBeforeSave = await slidesView.evaluate(() =>
      (window as unknown as { slidesApi: { isDirty: () => Promise<boolean> } }).slidesApi.isDirty(),
    )
    console.log('[ITEM2-SLIDES-DIRTY-BEFORE-SAVE]', dirtyBeforeSave)
    expect(dirtyBeforeSave).toBe(true)

    await triggerSlidesMenuSave(app)

    const blockedCancel = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'warning',
      15_000,
    )
    console.log('[ITEM2-SLIDES-BLOCKED-CANCEL]', JSON.stringify(blockedCancel))
    expect(blockedCancel.buttons).toEqual(['Save As…', 'Cancel'])
    expect(blockedCancel.defaultId).toBe(0)
    expect(blockedCancel.cancelId).toBe(1)

    await page.waitForTimeout(800)
    expect(await listTmpFiles(dir)).toEqual([])
    const dirtyAfterCancel = await slidesView.evaluate(() =>
      (window as unknown as { slidesApi: { isDirty: () => Promise<boolean> } }).slidesApi.isDirty(),
    )
    const dirtyPathsAfterCancel = await readDirtyPaths(launched.userDataDir)
    console.log(
      '[ITEM2-SLIDES-AFTER-CANCEL]',
      JSON.stringify({ dirtyAfterCancel, dirtyPathsAfterCancel }),
    )
    expect(dirtyAfterCancel).toBe(true)

    // Save -> Save As -> saveAsPath
    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [0])
    await queueSaveDialogPaths(app, [saveAsPath])
    await triggerSlidesMenuSave(app)

    const saveDlg = await waitForDialog(app, (d) => d.kind === 'saveDialog', 15_000)
    console.log('[ITEM2-SLIDES-SAVEAS-DLG]', JSON.stringify(saveDlg))
    await expect.poll(() => existsSync(saveAsPath), { timeout: 20_000 }).toBe(true)
    expect(await listTmpFiles(dir)).toEqual([])

    await holder.release()
    holder = null

    const pptRead = runOfficeOp('read-pptx', saveAsPath)
    console.log('[ITEM2-SLIDES-PPT-READBACK]', JSON.stringify(pptRead))
    expect(pptRead).toContain('PPT_HELD_SLIDE_1')
    expect(pptRead).toContain('MIFOLIO_EDITED_PPT')
  } finally {
    if (holder) await holder.release()
    await closeAndSaveVideo(launched, 'verify-fs-item12-slides')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Item 3, 5, 6 (Shell + Docs + Slides): Exclusive lock, Missing paths, Corrupted .docx & .pptx', async () => {
  test.setTimeout(240_000)
  const dir = await makeWorkDir('item356-ds')
  const goodDocx = join(dir, 'good.docx')
  const lockedDocx = join(dir, 'locked.docx')
  const lockedXlsx = join(dir, 'locked.xlsx')
  const goodPptx = join(dir, 'good.pptx')
  const lockedPptx = join(dir, 'locked.pptx')
  const missingDocx = join(dir, 'does-not-exist.docx')
  const missingXlsx = join(dir, 'does-not-exist.xlsx')
  const missingPptx = join(dir, 'does-not-exist.pptx')
  const corruptDocx = join(dir, 'corrupt.docx')
  const corruptPptx = join(dir, 'corrupt.pptx')

  runOfficeOp('create-docx', goodDocx, 'GOOD_DOCX_KEEP_ME')
  runOfficeOp('create-docx', lockedDocx, 'LOCKED_DOCX')
  runOfficeOp('create-xlsx', lockedXlsx, 'LOCKED_XLSX')
  runOfficeOp('create-pptx', goodPptx, 'GOOD_PPTX_KEEP_ME')
  runOfficeOp('create-pptx', lockedPptx, 'LOCKED_PPTX')
  await writeFile(corruptDocx, 'NOT A VALID DOCX ZIP FILE AT ALL', 'utf8')
  await writeFile(corruptPptx, 'NOT A VALID PPTX ZIP FILE AT ALL', 'utf8')

  const holders: FileHolder[] = []
  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: 'verify-fs-item356-ds',
    settings: { defaultSaveDir: dir },
  })

  try {
    const { app, page } = launched
    await installDialogSpy(app)
    await expect(page.locator('.tab-item').first()).toBeVisible({ timeout: 15_000 })

    // ---- Item 5: Missing file paths (.docx, .xlsx, .pptx) ----
    for (const [label, mPath] of [
      ['DOCX', missingDocx],
      ['XLSX', missingXlsx],
      ['PPTX', missingPptx],
    ] as const) {
      await clearDialogLog(app)
      const before = (await getTabSummary(page)).length
      await page.evaluate((p) => window.aiOffice.openPath(p), mPath)
      const mErr = await waitForDialog(
        app,
        (d) => d.kind === 'messageBox' && d.type === 'error',
        10_000,
      )
      console.log(`[ITEM5-MISSING-${label}]`, JSON.stringify(mErr))
      expect((await getTabSummary(page)).length).toBe(before)
    }

    // ---- Item 3A: Exclusive lock opened from shell (.docx, .xlsx, .pptx) ----
    holders.push(await startHolder('exclusive', lockedDocx))
    holders.push(await startHolder('exclusive', lockedXlsx))
    holders.push(await startHolder('exclusive', lockedPptx))

    for (const [label, lPath] of [
      ['DOCX', lockedDocx],
      ['XLSX', lockedXlsx],
      ['PPTX', lockedPptx],
    ] as const) {
      await clearDialogLog(app)
      const before = (await getTabSummary(page)).length
      await page.evaluate((p) => window.aiOffice.openPath(p), lPath)
      const lErr = await waitForDialog(
        app,
        (d) => d.kind === 'messageBox' && d.type === 'error',
        10_000,
      )
      console.log(`[ITEM3-SHELL-EXCL-${label}]`, JSON.stringify(lErr))
      expect((await getTabSummary(page)).length).toBe(before)
    }

    // ---- Item 6: Corrupted .docx and .pptx ----
    for (const [label, cPath] of [
      ['DOCX', corruptDocx],
      ['PPTX', corruptPptx],
    ] as const) {
      await clearDialogLog(app)
      const beforeTabs = (await getTabSummary(page)).length
      await page.evaluate((p) => window.aiOffice.openPath(p), cPath)
      const cErr = await waitForDialog(
        app,
        (d) => d.kind === 'messageBox' && d.type === 'error',
        20_000,
      )
      console.log(`[ITEM6-CORRUPT-${label}]`, JSON.stringify(cErr))
      await expect
        .poll(async () => (await getTabSummary(page)).length, { timeout: 10_000 })
        .toBe(beforeTabs)
    }

    // ---- Item 3B: Exclusive lock opened from INSIDE Docs and Slides (preserves current doc!) ----
    await page.evaluate((p) => window.aiOffice.openPath(p), goodDocx)
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toContainText('GOOD_DOCX_KEEP_ME', {
      timeout: 30_000,
    })
    await clearDialogLog(app)
    await queueOpenDialogPaths(app, [lockedDocx])
    await docsView.evaluate(async () => {
      const api = (window as unknown as { desktop?: { openDocx?: () => Promise<unknown> } }).desktop
      if (api?.openDocx) return api.openDocx()
      return 'no-openDocx'
    })
    const docsInEditorErr = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'error',
      10_000,
    )
    console.log('[ITEM3-INEDITOR-DOCS]', JSON.stringify(docsInEditorErr))
    await expect(docsView.locator('.ProseMirror')).toContainText('GOOD_DOCX_KEEP_ME')

    await page.evaluate((p) => window.aiOffice.openPath(p), goodPptx)
    const slidesView = await waitForPageWithUrl(app, '://slides/')
    await expect(slidesView.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    await clearDialogLog(app)
    await queueOpenDialogPaths(app, [lockedPptx])
    await slidesView.evaluate(async () => {
      const api = (
        window as unknown as { slidesApi: { openPptx: (w: number) => Promise<unknown> } }
      ).slidesApi
      return api.openPptx(960)
    })
    const slidesInEditorErr = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'error',
      10_000,
    )
    console.log('[ITEM3-INEDITOR-SLIDES]', JSON.stringify(slidesInEditorErr))
    await expect(slidesView.locator('.stage-wrap canvas').first()).toBeVisible()
    const slidesTabs = await getTabSummary(page)
    console.log('[ITEM3-INEDITOR-SLIDES-TABS]', JSON.stringify(slidesTabs))
    expect(slidesTabs.some((t) => t.text.includes('good.pptx'))).toBe(true)
  } finally {
    for (const h of holders) await h.release()
    await closeAndSaveVideo(launched, 'verify-fs-item356-ds')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Item 4 (Docs & Slides): Read-only attribute (attrib +R) -> opens with notice, Ctrl+S goes to Save As, zero .unsaved.tmp left', async () => {
  test.setTimeout(180_000)
  const dir = await makeWorkDir('item4-ro-ds')
  const roDocx = join(dir, 'readonly.docx')
  const roDocxCopy = join(dir, 'readonly-saved.docx')
  const roPptx = join(dir, 'readonly.pptx')
  const roPptxCopy = join(dir, 'readonly-saved.pptx')

  runOfficeOp('create-docx', roDocx, 'RO_DOCX_INIT')
  runOfficeOp('create-pptx', roPptx, 'RO_PPTX_INIT')
  setReadOnlyAttr(roDocx, true)
  setReadOnlyAttr(roPptx, true)

  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: 'verify-fs-item4-ds',
    settings: { defaultSaveDir: dir },
  })

  try {
    const { app, page } = launched
    await installDialogSpy(app)

    // Docs read-only
    await page.evaluate((p) => window.aiOffice.openPath(p), roDocx)
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toContainText('RO_DOCX_INIT', {
      timeout: 30_000,
    })
    const roDocxNotice = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'info',
      15_000,
    )
    console.log('[ITEM4-DOCS-NOTICE]', JSON.stringify(roDocxNotice))
    expect(roDocxNotice.detail).toMatch(/read-only/i)

    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [0])
    await queueSaveDialogPaths(app, [roDocxCopy])
    await docsView.locator('.ProseMirror').click()
    await docsView.keyboard.type('RO_EDIT ')
    await docsView.keyboard.press('Control+s')
    const roDocxSave = await waitForDialog(app, (d) => d.kind === 'saveDialog', 15_000)
    console.log('[ITEM4-DOCS-SAVEAS]', JSON.stringify(roDocxSave))
    await expect.poll(() => existsSync(roDocxCopy), { timeout: 15_000 }).toBe(true)
    expect(await listTmpFiles(dir)).toEqual([])

    // Slides read-only
    await clearDialogLog(app)
    await page.evaluate((p) => window.aiOffice.openPath(p), roPptx)
    const slidesView = await waitForPageWithUrl(app, '://slides/')
    await expect(slidesView.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const roPptxNotice = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'info',
      15_000,
    )
    console.log('[ITEM4-SLIDES-NOTICE]', JSON.stringify(roPptxNotice))
    expect(roPptxNotice.detail).toMatch(/read-only/i)

    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [0])
    await queueSaveDialogPaths(app, [roPptxCopy])
    await focusSlidesStage(slidesView)
    await slidesView.keyboard.press('Control+m')
    await page.waitForTimeout(500)
    await triggerSlidesMenuSave(app)
    const roPptxSave = await waitForDialog(app, (d) => d.kind === 'saveDialog', 15_000)
    console.log('[ITEM4-SLIDES-SAVEAS]', JSON.stringify(roPptxSave))
    await expect.poll(() => existsSync(roPptxCopy), { timeout: 15_000 }).toBe(true)
    expect(await listTmpFiles(dir)).toEqual([])
  } finally {
    setReadOnlyAttr(roDocx, false)
    setReadOnlyAttr(roPptx, false)
    await closeAndSaveVideo(launched, 'verify-fs-item4-ds')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Item 7 (Docs & Slides): External Office modification (clean reload, dirty conflict incl. Slides textbox/notes, and manual save guards)', async () => {
  test.setTimeout(240_000)
  const dir = await makeWorkDir('item7-ds')
  const docxPath = join(dir, 'ext-doc.docx')
  const pptxPath = join(dir, 'ext-deck.pptx')

  runOfficeOp('create-docx', docxPath, 'DOC_V1_INIT')
  runOfficeOp('create-pptx', pptxPath, 'SLIDE_V1_INIT')

  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: 'verify-fs-item7-ds',
    settings: { defaultSaveDir: dir },
  })

  try {
    const { app, page } = launched
    await installDialogSpy(app)
    const banner = page.locator('.ext-sync-banner')

    // ---- 7A: DOCS ----
    await page.evaluate((p) => window.aiOffice.openPath(p), docxPath)
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toContainText('DOC_V1_INIT', { timeout: 30_000 })
    await page.waitForTimeout(600)

    runOfficeOp('modify-docx', docxPath, 'DOC_V2_WORD_CLEAN')
    await expect(docsView.locator('.ProseMirror')).toContainText('DOC_V2_WORD_CLEAN', {
      timeout: 15_000,
    })
    await expect(banner).toBeHidden()
    console.log('[ITEM7-DOCS-CLEAN-RELOAD] OK')

    await docsView.locator('.ProseMirror').click()
    await docsView.keyboard.type('LOCAL_DOC_DIRTY ')
    await expect(docsView.locator('.ProseMirror')).toContainText('LOCAL_DOC_DIRTY')
    runOfficeOp('modify-docx', docxPath, 'DOC_V3_WORD_CONFLICT')
    await expect(banner).toBeVisible({ timeout: 15_000 })
    await expect(docsView.locator('.ProseMirror')).toContainText('LOCAL_DOC_DIRTY')
    console.log('[ITEM7-DOCS-DIRTY-CONFLICT] OK')

    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [1])
    await docsView.locator('.ProseMirror').click()
    await docsView.keyboard.press('Control+s')
    const extModDlg = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'warning',
      15_000,
    )
    console.log('[ITEM7-DOCS-EXTMOD-SAVE-DLG]', JSON.stringify(extModDlg))
    expect(extModDlg.defaultId).toBe(1)
    expect(extModDlg.cancelId).toBe(1)
    expect(extModDlg.buttons).toEqual(['Overwrite', 'Cancel'])
    const diskDocAfterCancel = runOfficeOp('read-docx', docxPath)
    expect(diskDocAfterCancel).toContain('DOC_V3_WORD_CONFLICT')
    expect(diskDocAfterCancel).not.toContain('LOCAL_DOC_DIRTY')

    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 10_000 })

    // ---- 7C: SLIDES ----
    await page.evaluate((p) => window.aiOffice.openPath(p), pptxPath)
    const slidesView = await waitForPageWithUrl(app, '://slides/')
    const stageCanvas = slidesView.locator('.stage-wrap canvas').first()
    await expect(stageCanvas).toBeVisible({ timeout: 30_000 })
    await page.waitForTimeout(800)

    // Clean external PowerPoint modification -> auto-reloads
    runOfficeOp('modify-pptx', pptxPath, 'SLIDE_V2_PPT_CLEAN')
    await expect(slidesView.locator('.external-reload-toast')).toBeVisible({ timeout: 15_000 })
    await expect(banner).toBeHidden()
    console.log('[ITEM7-SLIDES-CLEAN-RELOAD] OK')

    // 7C-1: Actively editing a textbox on the slide (uncommitted) -> external PPT mod -> conflict banner!
    // Tab selects the first shape on the slide; F2 enters inline text editing without committing
    await focusSlidesStage(slidesView)
    await slidesView.keyboard.press('Tab')
    await page.waitForTimeout(250)
    await slidesView.keyboard.press('F2')
    await page.waitForTimeout(350)
    await slidesView.keyboard.type(' UNCOMMITTED_TB')
    await page.waitForTimeout(400)
    const tbEditorState = await slidesView.evaluate(() => {
      const el = document.activeElement as HTMLElement | null
      return {
        activeTag: el?.tagName ?? null,
        isContentEditable: Boolean(el?.isContentEditable),
        activeClass: el?.className ?? null,
        activeText: el?.textContent ?? (el as HTMLTextAreaElement | null)?.value ?? null,
      }
    })
    console.log('[ITEM7-SLIDES-TB-EDITOR-STATE]', JSON.stringify(tbEditorState))
    runOfficeOp('modify-pptx', pptxPath, 'SLIDE_V3_PPT_WHILE_TB_EDITING')
    await expect(banner).toBeVisible({ timeout: 15_000 })
    console.log('[ITEM7-SLIDES-TB-CONFLICT] OK')

    // Reload clean before testing notes typing
    await banner.locator('.ext-sync-btn-primary').click()
    await expect(banner).toBeHidden({ timeout: 10_000 })
    await page.waitForTimeout(600)

    // 7C-2: Actively typing in speaker notes (uncommitted, no blur) -> external PPT mod -> conflict banner!
    const notesInput = slidesView
      .locator('.notes-pane textarea, .notes-pane [contenteditable="true"]')
      .first()
    await expect(notesInput).toBeVisible({ timeout: 10_000 })
    await notesInput.click()
    await slidesView.keyboard.type('UNCOMMITTED_SPEAKER_NOTE')
    await page.waitForTimeout(400)
    runOfficeOp('modify-pptx', pptxPath, 'SLIDE_V4_PPT_WHILE_NOTES_TYPING')
    await expect(banner).toBeVisible({ timeout: 15_000 })
    console.log('[ITEM7-SLIDES-NOTES-CONFLICT] OK')

    // 7C-3: Manual Ctrl+S in Slides while disk changed -> MUST refuse silent overwrite!
    await clearDialogLog(app)
    const saveRes = await slidesView.evaluate(async () => {
      const api = (
        window as unknown as {
          slidesApi: { save: (auto?: boolean) => Promise<{ ok: boolean; error?: string }> }
        }
      ).slidesApi
      return api.save(false)
    })
    console.log('[ITEM7-SLIDES-MANUAL-SAVE-RES]', JSON.stringify(saveRes))
    expect(saveRes.ok).toBe(false)
    expect(String(saveRes.error ?? '')).toMatch(/modified on disk/i)
    const diskPptAfterSave = runOfficeOp('read-pptx', pptxPath)
    console.log('[ITEM7-SLIDES-MANUAL-SAVE-DISK]', JSON.stringify({ diskPptAfterSave }))
    expect(diskPptAfterSave).toContain('SLIDE_V4_PPT_WHILE_NOTES_TYPING')
    expect(diskPptAfterSave).not.toContain('UNCOMMITTED_TB')
  } finally {
    await closeAndSaveVideo(launched, 'verify-fs-item7-ds')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Item 1 & 2 (Sheets): Excel holds .xlsx -> open shows notice with user, Save Cancel keeps edit/dirty & 0 .tmp, Save As creates Excel-readable copy', async () => {
  test.setTimeout(180_000)
  const dir = await makeWorkDir('sheets-item12')
  const xlsxPath = join(dir, 'held-excel.xlsx')
  const saveAsPath = join(dir, 'held-excel-copy.xlsx')
  runOfficeOp('create-xlsx', xlsxPath, 'EXCEL_HELD_A1')

  let holder: FileHolder | null = null
  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: 'verify-fs-sheets-item12',
    env: { MIFOLIO_DEBUG_HOOKS: '1' },
    settings: { defaultSaveDir: dir },
  })

  try {
    const { app, page } = launched
    await installDialogSpy(app)

    holder = await startHolder('excel', xlsxPath)
    await page.evaluate((p) => window.aiOffice.openPath(p), xlsxPath)
    const sheetsView = await waitForPageWithUrl(app, '://sheets/')
    await waitForSheetsGridBox(sheetsView, 30_000)
    await expect.poll(() => readSheetA1(sheetsView), { timeout: 15_000 }).toBe('EXCEL_HELD_A1')

    const notice = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'info',
      15_000,
    )
    console.log('[ITEM1-SHEETS-NOTICE]', JSON.stringify(notice))
    expect(notice.message).toMatch(/read-only|held-excel\.xlsx/i)
    expect(notice.detail).toMatch(/Another program is using the file/i)
    expect(notice.detail).toMatch(/Used by:/i)

    // Edit A1 -> Save -> Cancel (response 1)
    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [1])
    await clickSheetsA1(sheetsView)
    await sheetsView.keyboard.type('MIFOLIO_EDITED_EXCEL')
    await sheetsView.keyboard.press('Enter')
    await page.waitForTimeout(600)
    await triggerSheetsMenuSave(app)

    const blockedCancel = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'warning',
      15_000,
    )
    console.log('[ITEM2-SHEETS-BLOCKED-CANCEL]', JSON.stringify(blockedCancel))
    expect(blockedCancel.buttons).toEqual(['Save As…', 'Cancel'])
    expect(blockedCancel.defaultId).toBe(0)
    expect(blockedCancel.cancelId).toBe(1)

    await page.waitForTimeout(800)
    expect(await listTmpFiles(dir)).toEqual([])
    const a1AfterCancel = await readSheetA1(sheetsView)
    const dirtyPathsAfterCancel = await readDirtyPaths(launched.userDataDir)
    console.log(
      '[ITEM2-SHEETS-AFTER-CANCEL]',
      JSON.stringify({ a1AfterCancel, dirtyPathsAfterCancel }),
    )
    expect(a1AfterCancel).toBe('MIFOLIO_EDITED_EXCEL')
    expect(dirtyPathsAfterCancel.some((p) => p.toLowerCase().endsWith('held-excel.xlsx'))).toBe(
      true,
    )

    // Save -> Save As (response 0) -> saveAsPath
    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [0])
    await queueSaveDialogPaths(app, [saveAsPath])
    await triggerSheetsMenuSave(app)

    const saveDlg = await waitForDialog(app, (d) => d.kind === 'saveDialog', 15_000)
    console.log('[ITEM2-SHEETS-SAVEAS-DLG]', JSON.stringify(saveDlg))
    await expect.poll(() => existsSync(saveAsPath), { timeout: 20_000 }).toBe(true)
    expect(await listTmpFiles(dir)).toEqual([])
    await expect
      .poll(
        async () =>
          (await getTabSummary(page)).some((t) => t.text.includes('held-excel-copy.xlsx')),
        {
          timeout: 10_000,
        },
      )
      .toBe(true)

    await holder.release()
    holder = null

    const excelRead = runOfficeOp('read-xlsx', saveAsPath)
    console.log('[ITEM2-SHEETS-EXCEL-READBACK]', JSON.stringify(excelRead))
    expect(excelRead).toContain('MIFOLIO_EDITED_EXCEL')
  } finally {
    if (holder) await holder.release()
    await closeAndSaveVideo(launched, 'verify-fs-sheets-item12')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Item 3 (in-editor), 4 (attrib +R), 6 (corrupt) (Sheets): Exclusive lock in-editor, Read-only Save As, Corrupt .xlsx closes blank tab', async () => {
  test.setTimeout(240_000)
  const dir = await makeWorkDir('sheets-item346')
  const corruptXlsx = join(dir, 'corrupt.xlsx')
  const goodXlsx = join(dir, 'good.xlsx')
  const lockedXlsx = join(dir, 'locked.xlsx')
  const roXlsx = join(dir, 'readonly.xlsx')
  const roXlsxCopy = join(dir, 'readonly-saved.xlsx')

  await writeFile(corruptXlsx, 'NOT A VALID XLSX ZIP FILE AT ALL', 'utf8')
  runOfficeOp('create-xlsx', goodXlsx, 'GOOD_XLSX_KEEP_ME')
  runOfficeOp('create-xlsx', lockedXlsx, 'LOCKED_XLSX')
  runOfficeOp('create-xlsx', roXlsx, 'RO_XLSX_INIT')
  setReadOnlyAttr(roXlsx, true)

  let holder: FileHolder | null = null
  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: 'verify-fs-sheets-item346',
    env: { MIFOLIO_DEBUG_HOOKS: '1' },
    settings: { defaultSaveDir: dir },
  })

  try {
    const { app, page } = launched
    await installDialogSpy(app)
    await expect(page.locator('.tab-item').first()).toBeVisible({ timeout: 15_000 })

    // ---- Item 6: Corrupted .xlsx -> error dialog & closes blank tab ----
    await clearDialogLog(app)
    const tabsBeforeCorrupt = (await getTabSummary(page)).length
    await page.evaluate((p) => window.aiOffice.openPath(p), corruptXlsx)
    const corruptErr = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'error',
      20_000,
    )
    console.log('[ITEM6-CORRUPT-XLSX]', JSON.stringify(corruptErr))
    await expect
      .poll(async () => (await getTabSummary(page)).length, { timeout: 10_000 })
      .toBe(tabsBeforeCorrupt)

    // ---- Item 3 (in-editor): Open good.xlsx, then File > Open exclusively locked .xlsx ----
    await clearDialogLog(app)
    await page.evaluate((p) => window.aiOffice.openPath(p), goodXlsx)
    const sheetsView = await waitForPageWithUrl(app, '://sheets/')
    await waitForSheetsGridBox(sheetsView, 30_000)
    await expect.poll(() => readSheetA1(sheetsView), { timeout: 15_000 }).toBe('GOOD_XLSX_KEEP_ME')

    holder = await startHolder('exclusive', lockedXlsx)
    await clearDialogLog(app)
    await queueOpenDialogPaths(app, [lockedXlsx])
    const openOutcome = await sheetsView.evaluate(async () => {
      try {
        const res = await (
          window as unknown as { desktopApi: { selectWorkbook: () => Promise<unknown> } }
        ).desktopApi.selectWorkbook()
        return { ok: true, res }
      } catch (e) {
        return { ok: false, err: String(e) }
      }
    })
    const inEditorErr = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'error',
      10_000,
    )
    console.log(
      '[ITEM3-INEDITOR-SHEETS]',
      JSON.stringify({ openOutcome, inEditorErr, a1: await readSheetA1(sheetsView) }),
    )
    expect(await readSheetA1(sheetsView)).toBe('GOOD_XLSX_KEEP_ME')
    const tabsAfterInEditor = await getTabSummary(page)
    expect(tabsAfterInEditor.some((t) => t.text.includes('good.xlsx'))).toBe(true)

    await holder.release()
    holder = null

    // ---- Item 4: Read-only attribute (attrib +R) .xlsx ----
    await clearDialogLog(app)
    await page.evaluate((p) => window.aiOffice.openPath(p), roXlsx)
    let roSheetsView: import('@playwright/test').Page | null = null
    await expect
      .poll(
        async () => {
          for (const w of app.windows()) {
            if (!w.url().includes('://sheets/')) continue
            const val = await readSheetA1(w).catch(() => null)
            if (val === 'RO_XLSX_INIT') {
              roSheetsView = w
              return true
            }
          }
          return false
        },
        { timeout: 30_000 },
      )
      .toBe(true)

    const roNotice = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'info',
      15_000,
    )
    console.log('[ITEM4-SHEETS-NOTICE]', JSON.stringify(roNotice))
    expect(roNotice.detail).toMatch(/read-only/i)

    await clearDialogLog(app)
    await queueMsgBoxResponses(app, [0])
    await queueSaveDialogPaths(app, [roXlsxCopy])
    await clickSheetsA1(roSheetsView!)
    await roSheetsView!.keyboard.type('RO_XLSX_EDITED')
    await roSheetsView!.keyboard.press('Enter')
    await page.waitForTimeout(600)
    // Send menu:action 'save' to all sheets views (only roSheetsView has pending edits)
    await app.evaluate(({ webContents }) => {
      for (const wc of webContents.getAllWebContents()) {
        if (wc.getURL().includes('://sheets/')) wc.send('menu:action', 'save')
      }
    })

    const roBlocked = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'warning',
      15_000,
    )
    const roSaveDlg = await waitForDialog(app, (d) => d.kind === 'saveDialog', 15_000)
    console.log('[ITEM4-SHEETS-SAVEAS]', JSON.stringify({ roBlocked, roSaveDlg }))
    await expect.poll(() => existsSync(roXlsxCopy), { timeout: 20_000 }).toBe(true)
    expect(await listTmpFiles(dir)).toEqual([])
    const roReadback = runOfficeOp('read-xlsx', roXlsxCopy)
    console.log('[ITEM4-SHEETS-READBACK]', JSON.stringify(roReadback))
    expect(roReadback).toContain('RO_XLSX_EDITED')
  } finally {
    setReadOnlyAttr(roXlsx, false)
    if (holder) await holder.release()
    await closeAndSaveVideo(launched, 'verify-fs-sheets-item346')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Item 7 (Sheets): External Excel modification (clean auto-reload, active in-cell editing conflict, manual save refuses overwrite)', async () => {
  test.setTimeout(180_000)
  const dir = await makeWorkDir('sheets-item7')
  const xlsxPath = join(dir, 'ext-sheet.xlsx')
  runOfficeOp('create-xlsx', xlsxPath, 'SHEET_V1_INIT')

  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: 'verify-fs-sheets-item7',
    env: { MIFOLIO_DEBUG_HOOKS: '1' },
    settings: { defaultSaveDir: dir },
  })

  try {
    const { app, page } = launched
    await installDialogSpy(app)
    const banner = page.locator('.ext-sync-banner')

    await page.evaluate((p) => window.aiOffice.openPath(p), xlsxPath)
    const sheetsView = await waitForPageWithUrl(app, '://sheets/')
    await waitForSheetsGridBox(sheetsView, 30_000)
    await expect.poll(() => readSheetA1(sheetsView), { timeout: 15_000 }).toBe('SHEET_V1_INIT')
    await page.waitForTimeout(600)

    // Clean external Excel modification -> auto-reloads
    runOfficeOp('modify-xlsx', xlsxPath, 'SHEET_V2_EXCEL_CLEAN')
    await expect
      .poll(() => readSheetA1(sheetsView), { timeout: 15_000 })
      .toBe('SHEET_V2_EXCEL_CLEAN')
    await expect(banner).toBeHidden()
    console.log('[ITEM7-SHEETS-CLEAN-RELOAD] OK')

    // Actively typing in a cell (do NOT press Enter!) -> external Excel modification -> conflict banner!
    await clickSheetsA1(sheetsView, true)
    await sheetsView.keyboard.type('TYPING_IN_CELL_UNCOMMITTED')
    await page.waitForTimeout(400)
    runOfficeOp('modify-xlsx', xlsxPath, 'SHEET_V3_EXCEL_WHILE_TYPING')
    await expect(banner).toBeVisible({ timeout: 15_000 })
    console.log('[ITEM7-SHEETS-CELL-EDITING-CONFLICT] OK')

    // Commit the cell edit so workbook is dirty, then manual Save -> MUST refuse silent overwrite!
    await sheetsView.keyboard.press('Enter')
    await page.waitForTimeout(600)
    await clearDialogLog(app)
    await triggerSheetsMenuSave(app)
    await page.waitForTimeout(1500)
    const statusText = await sheetsView.evaluate(() => document.body.innerText.slice(-400))
    const diskXlsxAfterSave = runOfficeOp('read-xlsx', xlsxPath)
    console.log(
      '[ITEM7-SHEETS-MANUAL-SAVE-GUARD]',
      JSON.stringify({ diskXlsxAfterSave, statusSnippet: statusText.slice(-200) }),
    )
    expect(diskXlsxAfterSave).toContain('SHEET_V3_EXCEL_WHILE_TYPING')
    expect(diskXlsxAfterSave).not.toContain('TYPING_IN_CELL_UNCOMMITTED')
  } finally {
    await closeAndSaveVideo(launched, 'verify-fs-sheets-item7')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Item 8 (Sheets CSV): Excel holds .csv -> Mifolio save triggers Save As .xlsx flow cleanly', async () => {
  test.setTimeout(180_000)
  const dir = await makeWorkDir('sheets-item8')
  const csvPath = join(dir, 'held-data.csv')
  const saveAsCsvXlsx = join(dir, 'held-data-saved.xlsx')
  await writeFile(csvPath, 'Item,Qty\nApple,10\n', 'utf8')

  let holder: FileHolder | null = null
  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    videoDir: 'verify-fs-sheets-item8',
    env: { MIFOLIO_DEBUG_HOOKS: '1' },
    settings: { defaultSaveDir: dir },
  })

  try {
    const { app, page } = launched
    await installDialogSpy(app)

    holder = await startHolder('excel', csvPath)
    await page.evaluate((p) => window.aiOffice.openPath(p), csvPath)
    const sheetsView = await waitForPageWithUrl(app, '://sheets/')
    await waitForSheetsGridBox(sheetsView, 30_000)
    await expect.poll(() => readSheetA1(sheetsView), { timeout: 15_000 }).toBe('Item')

    const notice = await waitForDialog(
      app,
      (d) => d.kind === 'messageBox' && d.type === 'info',
      15_000,
    )
    console.log('[ITEM8-CSV-NOTICE]', JSON.stringify(notice))

    await clearDialogLog(app)
    // 1st dialog: "Keep saving in CSV format?" -> 0 ("Continue as CSV")
    // 2nd dialog: "Can't save held-data.csv" -> 0 ("Save As…")
    await queueMsgBoxResponses(app, [0, 0])
    await queueSaveDialogPaths(app, [saveAsCsvXlsx])
    await clickSheetsA1(sheetsView)
    await sheetsView.keyboard.type('CSV_EDITED_HEADER')
    await sheetsView.keyboard.press('Enter')
    await page.waitForTimeout(600)
    await triggerSheetsMenuSave(app)

    const blockedDlg = await waitForDialog(
      app,
      (d) =>
        d.kind === 'messageBox' &&
        d.type === 'warning' &&
        String(d.message ?? '').includes('held-data.csv'),
      15_000,
    )
    const saveDlg = await waitForDialog(app, (d) => d.kind === 'saveDialog', 15_000)
    console.log('[ITEM8-CSV-SAVE]', JSON.stringify({ blockedDlg, saveDlg }))
    expect(String(saveDlg.defaultPath ?? '')).toMatch(/\.xlsx$/i)

    await expect.poll(() => existsSync(saveAsCsvXlsx), { timeout: 20_000 }).toBe(true)
    expect(await listTmpFiles(dir)).toEqual([])

    await holder.release()
    holder = null

    const savedRead = runOfficeOp('read-xlsx', saveAsCsvXlsx)
    console.log('[ITEM8-CSV-EXCEL-READBACK]', JSON.stringify(savedRead))
    expect(savedRead).toContain('CSV_EDITED_HEADER')
    const origCsv = await readFile(csvPath, 'utf8')
    expect(origCsv).toContain('Item,Qty')
  } finally {
    if (holder) await holder.release()
    await closeAndSaveVideo(launched, 'verify-fs-sheets-item8')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
