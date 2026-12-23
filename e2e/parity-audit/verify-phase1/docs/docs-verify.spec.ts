import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { copyFileSync, existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from '../../../helpers'

const TMP_DIR = 'C:\\Users\\Administrator\\AppData\\Local\\Temp\\parity\\verify-phase1\\docs'
const PS_TOOLS = join(TMP_DIR, 'word-com-tools.ps1')
const RESULTS_FILE = join(TMP_DIR, 'verify-results.json')
const POLL = { timeout: 15_000, intervals: [200, 400, 800] }

interface AidocsEditorLike {
  state: {
    doc: {
      childCount: number
      content: { size: number }
      textContent: string
      child: (i: number) => {
        type: { name: string }
        attrs: Record<string, unknown>
        textContent: string
        nodeSize: number
        childCount: number
      }
      descendants: (
        cb: (
          node: {
            isText: boolean
            text?: string
            type: { name: string }
            attrs: Record<string, unknown>
            marks: Array<{ type: { name: string }; attrs: Record<string, unknown> }>
            textContent: string
            childCount: number
          },
          pos: number,
        ) => boolean | void,
      ) => void
      resolve: (pos: number) => {
        parent: { type: { name: string }; attrs: Record<string, unknown>; textContent: string }
        parentOffset: number
        depth: number
        index: (d?: number) => number
        before: (d?: number) => number
        after: (d?: number) => number
      }
    }
    selection: {
      from: number
      to: number
      empty: boolean
      $anchorCell?: unknown
      $headCell?: unknown
    }
    tr: unknown
  }
  commands: {
    focus: () => boolean
    setTextSelection: (sel: number | { from: number; to: number }) => boolean
  }
  view: {
    dom: HTMLElement
    coordsAtPos: (pos: number) => { left: number; right: number; top: number; bottom: number }
  }
}

interface AidocsWindow {
  __aidocs?: {
    editor?: AidocsEditorLike
    save?: () => Promise<unknown>
    openPath?: (p: string) => Promise<unknown>
    subEditor?: () => AidocsEditorLike | null
    edited?: () => boolean
    pagesSettled?: () => boolean
  }
}

function recordResult(item: string, data: Record<string, unknown>): void {
  mkdirSync(TMP_DIR, { recursive: true })
  let all: Record<string, unknown> = {}
  if (existsSync(RESULTS_FILE)) {
    try {
      all = JSON.parse(readFileSync(RESULTS_FILE, 'utf8')) as Record<string, unknown>
    } catch {
      all = {}
    }
  }
  all[item] = data
  writeFileSync(RESULTS_FILE, JSON.stringify(all, null, 2), 'utf8')
  console.log(`[VERIFY ${item}]`, JSON.stringify(data))
}

function runWordCom(
  mode: 'inspect-docx' | 'inspect-html',
  filePath: string,
): Record<string, unknown> {
  const out = execFileSync(
    'powershell',
    [
      '-NoProfile',
      '-ExecutionPolicy',
      'Bypass',
      '-File',
      PS_TOOLS,
      '-Mode',
      mode,
      '-Path',
      filePath,
    ],
    { encoding: 'utf8', timeout: 60_000 },
  ).trim()
  const lines = out.split(/\r?\n/).filter((l) => l.trim().startsWith('{'))
  return JSON.parse(lines[lines.length - 1]!) as Record<string, unknown>
}

async function stubDialogs(app: ElectronApplication, savePath?: string): Promise<void> {
  await app.evaluate(({ dialog }, sp: string | undefined) => {
    dialog.showOpenDialog = (async () => ({
      canceled: true,
      filePaths: [],
    })) as typeof dialog.showOpenDialog
    dialog.showSaveDialog = (async () => ({
      canceled: !sp,
      filePath: sp ?? '',
    })) as typeof dialog.showSaveDialog
    dialog.showMessageBox = (async () => ({
      response: 0,
      checkboxChecked: false,
    })) as typeof dialog.showMessageBox
  }, savePath)
}

async function launchDocs(opts?: { openFile?: string; saveDialogPath?: string }) {
  mkdirSync(TMP_DIR, { recursive: true })
  const launched = await launchShell({
    onboardingSeen: true,
    lang: 'en',
    settings: { defaultSaveDir: TMP_DIR },
    openFile: opts?.openFile,
    videoDir: 'verify-docs-silent',
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  await stubDialogs(launched.app, opts?.saveDialogPath)
  if (!opts?.openFile) {
    await launched.page.locator('.quick-card').first().click()
  }
  const editor = await waitForPageWithUrl(launched.app, '://docs/')
  await editor.locator('.doc-page[contenteditable="true"]').waitFor({ timeout: 25_000 })
  return { launched, editor }
}

async function clickRibbonTab(editor: Page, label: string): Promise<void> {
  const tab = editor
    .locator('.ribbon-tabs button')
    .filter({ hasText: new RegExp(`^${label}$`, 'i') })
    .first()
  await tab.click()
}

async function placeCaretInWord(editor: Page, needle: string, offsetInside = 0): Promise<void> {
  await editor.evaluate(
    ({ target, off }) => {
      const ed = (window as unknown as AidocsWindow).__aidocs?.editor
      if (!ed) throw new Error('__aidocs.editor missing')
      let caret = -1
      ed.state.doc.descendants((node, pos) => {
        if (caret >= 0 || !node.isText || !node.text) return
        const idx = node.text.indexOf(target)
        if (idx >= 0) {
          caret = pos + idx + Math.min(off, target.length)
          return false
        }
      })
      if (caret < 0) throw new Error(`Word "${target}" not found in doc`)
      ed.commands.focus()
      ed.commands.setTextSelection(caret)
    },
    { target: needle, off: offsetInside },
  )
}

async function selectWordInEditor(
  editor: Page,
  needle: string,
): Promise<{ from: number; to: number }> {
  return editor.evaluate((target) => {
    const ed = (window as unknown as AidocsWindow).__aidocs?.editor
    if (!ed) throw new Error('__aidocs.editor missing')
    let found: { from: number; to: number } | null = null
    ed.state.doc.descendants((node, pos) => {
      if (found || !node.isText || !node.text) return
      const idx = node.text.indexOf(target)
      if (idx >= 0) {
        found = { from: pos + idx, to: pos + idx + target.length }
        return false
      }
    })
    if (!found) throw new Error(`Word "${target}" not found in doc`)
    ed.commands.focus()
    ed.commands.setTextSelection(found)
    return found
  }, needle)
}

async function wordCenterInPage(editor: Page, word: string): Promise<{ x: number; y: number }> {
  return editor.evaluate((w) => {
    const page = document.querySelector('.doc-page[contenteditable="true"]')
    if (!page) throw new Error('.doc-page missing')
    const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT)
    let tn: Node | null
    while ((tn = walker.nextNode())) {
      const i = (tn.textContent ?? '').indexOf(w)
      if (i < 0) continue
      const r = document.createRange()
      r.setStart(tn, i)
      r.setEnd(tn, i + w.length)
      tn.parentElement?.scrollIntoView({ block: 'center' })
      const b = r.getBoundingClientRect()
      return { x: b.left + b.width / 2, y: b.top + b.height / 2 }
    }
    throw new Error(`word not found in DOM: ${w}`)
  }, word)
}

async function clickNextPageSectionBreak(editor: Page): Promise<void> {
  await clickRibbonTab(editor, 'Layout')
  await editor
    .locator('.ribbon-body button.rb-big')
    .filter({ hasText: /^Breaks$/i })
    .first()
    .click()
  await editor
    .locator('.layout-menu button')
    .filter({ has: editor.locator('b', { hasText: /^Next Page$/ }) })
    .first()
    .click()
}

async function insertTableViaRibbon(editor: Page, rows: number, cols: number): Promise<void> {
  await clickRibbonTab(editor, 'Insert')
  const tableBtn = editor
    .locator('.ribbon-body button.rb-big')
    .filter({ hasText: /^Table$/i })
    .first()
  await tableBtn.click()
  const picker = editor.locator('.table-picker')
  await picker.waitFor({ state: 'visible' })
  const cellIndex = (rows - 1) * 10 + (cols - 1)
  await picker.locator('.table-picker-grid .table-cell').nth(cellIndex).click()
  await expect(editor.locator('.doc-page table.doc-table').first()).toBeVisible(POLL)
}

async function saveAndWaitMtime(editor: Page, filePath: string): Promise<void> {
  const before = existsSync(filePath) ? statSync(filePath).mtimeMs : 0
  await editor.evaluate(async () => {
    const fn = (window as unknown as AidocsWindow).__aidocs?.save
    if (fn) await fn()
  })
  await expect
    .poll(() => (existsSync(filePath) ? statSync(filePath).mtimeMs : 0), POLL)
    .toBeGreaterThan(before)
}

async function getTopBlocks(editor: Page) {
  return editor.evaluate(() => {
    const ed = (window as unknown as AidocsWindow).__aidocs?.editor
    if (!ed) return []
    const out: Array<{ type: string; text: string; attrs: Record<string, unknown> }> = []
    for (let i = 0; i < ed.state.doc.childCount; i++) {
      const ch = ed.state.doc.child(i)
      out.push({ type: ch.type.name, text: ch.textContent, attrs: ch.attrs })
    }
    return out
  })
}

test.describe('Phase 1 Real-Machine Verification: Docs', () => {
  // =========================================================================
  // ITEM 1: Mid-paragraph Next Page Section Break + no auto-save on disk
  // =========================================================================
  test('Item 1: mid-paragraph Next Page section break & no disk write before save (S-H1/S-H5)', async () => {
    test.setTimeout(120_000)
    const src = join(TMP_DIR, 'item1-secbreak.docx')
    const work = join(TMP_DIR, 'item1-work.docx')
    copyFileSync(src, work)
    const mtimeBefore = statSync(work).mtimeMs

    const { launched, editor } = await launchDocs({ openFile: work })
    try {
      await expect(editor.locator('.doc-page[contenteditable="true"]')).toContainText(
        'Para Two SplitHere Tail',
        POLL,
      )

      // Place caret between "Split" and "Here" in "Para Two SplitHere Tail"
      await placeCaretInWord(editor, 'SplitHere', 5)

      // Layout > Breaks > Next Page
      await clickNextPageSectionBreak(editor)

      // Wait briefly to ensure no background auto-save writes to disk
      await editor.waitForTimeout(1500)
      const mtimeAfterBreak = statSync(work).mtimeMs
      const editedFlag = await editor.evaluate(() =>
        (window as unknown as AidocsWindow).__aidocs?.edited?.(),
      )
      const blocksAfterBreak = await getTopBlocks(editor)

      // Now explicitly save via Ctrl+S and verify with Word COM
      await editor.keyboard.press('Control+s')
      await expect.poll(() => statSync(work).mtimeMs, POLL).toBeGreaterThan(mtimeBefore)
      const mtimeAfterSave = statSync(work).mtimeMs

      const wordInfo = runWordCom('inspect-docx', work)
      const data = {
        mtimeBefore,
        mtimeAfterBreak,
        diskUnchangedBeforeSave: mtimeAfterBreak === mtimeBefore,
        mtimeAfterSave,
        diskUpdatedOnSave: mtimeAfterSave > mtimeBefore,
        editedFlag,
        blocksAfterBreak: blocksAfterBreak.map((b) => ({
          type: b.type,
          text: b.text,
          label: b.attrs.label ?? null,
        })),
        wordSectionCount: wordInfo.sectionCount,
        wordSections: (wordInfo.sections as Array<Record<string, unknown>>).map((s) => ({
          index: s.index,
          paragraphs: s.paragraphs,
        })),
      }
      recordResult('item1', data)

      expect(data.diskUnchangedBeforeSave).toBe(true)
      expect(data.diskUpdatedOnSave).toBe(true)
      expect(data.wordSectionCount).toBe(2)
      const s1Paras = (
        (wordInfo.sections as Array<Record<string, unknown>>)[0].paragraphs as string[]
      ).join('|')
      const s2Paras = (
        (wordInfo.sections as Array<Record<string, unknown>>)[1].paragraphs as string[]
      ).join('|')
      expect(s1Paras).toContain('Para Two Split')
      expect(s1Paras).not.toContain('Here Tail')
      expect(s2Paras).toContain('Here Tail')
    } finally {
      await closeAndSaveVideo(launched, 'item1')
    }
  })

  // =========================================================================
  // ITEM 2: After section break, edit header in new section, save, reopen,
  //         Word COM verify + Undo removes section break cleanly
  // =========================================================================
  test('Item 2: section break + edit new section header + reopen + Word COM + Undo section break', async () => {
    test.setTimeout(150_000)
    const src = join(TMP_DIR, 'item2-sec-header.docx')
    const work = join(TMP_DIR, 'item2-work.docx')
    const workUndo = join(TMP_DIR, 'item2-undo.docx')
    copyFileSync(src, work)
    copyFileSync(src, workUndo)

    // Part A: insert section break, edit new section header, save, reopen, Word COM
    const { launched, editor } = await launchDocs({ openFile: work })
    let linkWasActiveInitially: boolean
    try {
      await expect(editor.locator('.doc-page[contenteditable="true"]')).toContainText(
        'Beta Second',
        POLL,
      )
      // Place caret at start of "Beta Second" -> insert Next Page section break
      await placeCaretInWord(editor, 'Beta', 0)
      await clickNextPageSectionBreak(editor)
      await editor.waitForTimeout(400)

      // Open Header editing while caret is in Section 2
      await clickRibbonTab(editor, 'Insert')
      await editor
        .locator('.ribbon-body button.rb-big')
        .filter({ hasText: /^Header$/i })
        .first()
        .click()
      await editor
        .locator('.layout-menu button')
        .filter({ hasText: /Edit Header/i })
        .first()
        .click()
      await expect(editor.locator('.hf-ribbon-body')).toBeVisible(POLL)

      // Check Link to Previous state; if linked, unlink so Sec 2 gets its own distinct header
      const linkBtn = editor
        .locator('.hf-ribbon-body button')
        .filter({ hasText: /Link to Previous/i })
        .first()
      linkWasActiveInitially = await linkBtn.evaluate((el) => el.classList.contains('active'))
      if (linkWasActiveInitially) {
        await linkBtn.click()
        await expect(linkBtn).not.toHaveClass(/active/, POLL)
      }

      // Edit section 2 header text
      const hfEditable = editor.locator('.page-hf-editing [contenteditable="true"]').first()
      await hfEditable.waitFor({ state: 'visible', timeout: 10_000 })
      await hfEditable.click()
      await editor.keyboard.press('Control+a')
      await editor.keyboard.type('Sec2Hdr', { delay: 15 })

      // Close Header and Footer
      await editor.locator('.hf-ribbon-body button.hf-close').click()
      await expect(editor.locator('.hf-ribbon-body')).toHaveCount(0, POLL)

      // Save
      await saveAndWaitMtime(editor, work)
    } finally {
      await closeAndSaveVideo(launched, 'item2-a')
    }

    // Reopen saved file in Mifolio to verify both headers render distinctly
    const { launched: launched2, editor: editor2 } = await launchDocs({ openFile: work })
    let reopenedHeaders: string[]
    try {
      await expect(editor2.locator('.doc-page[contenteditable="true"]')).toContainText(
        'Beta Second',
        POLL,
      )
      await editor2.waitForTimeout(800)
      reopenedHeaders = await editor2.evaluate(() =>
        Array.from(document.querySelectorAll('.page-hf-header')).map((el) =>
          (el.textContent ?? '').trim(),
        ),
      )
    } finally {
      await closeAndSaveVideo(launched2, 'item2-reopen')
    }

    const wordInfo = runWordCom('inspect-docx', work)

    // Part B: Undo removes section break cleanly
    const { launched: launchedUndo, editor: editorUndo } = await launchDocs({ openFile: workUndo })
    let blocksBeforeUndo: Array<{ type: string; text: string }>
    let blocksAfterUndo: Array<{ type: string; text: string }>
    try {
      await expect(editorUndo.locator('.doc-page[contenteditable="true"]')).toContainText(
        'Beta Second',
        POLL,
      )
      await placeCaretInWord(editorUndo, 'Beta', 2) // mid-word split
      await clickNextPageSectionBreak(editorUndo)
      await editorUndo.waitForTimeout(300)
      blocksBeforeUndo = (await getTopBlocks(editorUndo)).map((b) => ({
        type: b.type,
        text: b.text,
      }))

      // Single Undo
      await editorUndo.locator('.doc-page[contenteditable="true"]').focus()
      await editorUndo.keyboard.press('Control+z')
      await editorUndo.waitForTimeout(400)
      blocksAfterUndo = (await getTopBlocks(editorUndo)).map((b) => ({
        type: b.type,
        text: b.text,
      }))

      await saveAndWaitMtime(editorUndo, workUndo)
    } finally {
      await closeAndSaveVideo(launchedUndo, 'item2-undo')
    }

    const wordUndoInfo = runWordCom('inspect-docx', workUndo)
    const secs = wordInfo.sections as Array<Record<string, unknown>>
    const data = {
      linkWasActiveInitially,
      reopenedHeaders,
      wordSectionCount: wordInfo.sectionCount,
      wordSec1Header: secs[0]?.primaryHeader,
      wordSec2Header: secs[1]?.primaryHeader,
      wordSec2Linked: secs[1]?.primaryHeaderLinked,
      blocksBeforeUndo,
      blocksAfterUndo,
      wordUndoSectionCount: wordUndoInfo.sectionCount,
      wordUndoParas: (wordUndoInfo.paragraphs as Array<Record<string, unknown>>).map((p) => p.text),
    }
    recordResult('item2', data)

    expect(wordInfo.sectionCount).toBe(2)
    expect(String(secs[0]?.primaryHeader)).toContain('Sec1Hdr')
    expect(String(secs[1]?.primaryHeader)).toContain('Sec2Hdr')
    expect(wordUndoInfo.sectionCount).toBe(1)
    expect(blocksAfterUndo.some((b) => b.type === 'docProtected')).toBe(false)
    expect(blocksAfterUndo.map((b) => b.text).join('|')).toContain('Beta Second')
  })

  // =========================================================================
  // ITEM 3: 3-section doc, cursor in section 2 (S-H3)
  // =========================================================================
  test('Item 3: 3-section doc, cursor in section 2 -> header/footer/pageNum/DiffFirst/LinkToPrev only touch section 2', async () => {
    test.setTimeout(150_000)
    const src = join(TMP_DIR, 'item3-three-sections.docx')
    const work = join(TMP_DIR, 'item3-work.docx')
    copyFileSync(src, work)

    const { launched, editor } = await launchDocs({ openFile: work })
    try {
      await expect(editor.locator('.doc-page[contenteditable="true"]')).toContainText(
        'Section Two Body',
        POLL,
      )
      await editor.waitForTimeout(600)

      // Place caret in Section 2
      await placeCaretInWord(editor, 'Section Two Body', 4)

      // 1. Edit Header in Section 2 -> unlink Link to Previous -> write H2-Edited
      await clickRibbonTab(editor, 'Insert')
      await editor
        .locator('.ribbon-body button.rb-big')
        .filter({ hasText: /^Header$/i })
        .first()
        .click()
      await editor
        .locator('.layout-menu button')
        .filter({ hasText: /Edit Header/i })
        .first()
        .click()
      await expect(editor.locator('.hf-ribbon-body')).toBeVisible(POLL)

      const linkBtn = editor
        .locator('.hf-ribbon-body button')
        .filter({ hasText: /Link to Previous/i })
        .first()
      const headerLinkInitial = await linkBtn.evaluate((el) => el.classList.contains('active'))
      if (headerLinkInitial) {
        await linkBtn.click()
        await expect(linkBtn).not.toHaveClass(/active/, POLL)
      }
      const hfEdit1 = editor.locator('.page-hf-editing [contenteditable="true"]').first()
      await hfEdit1.waitFor({ state: 'visible', timeout: 10_000 })
      await hfEdit1.click()
      await editor.keyboard.press('Control+a')
      await editor.keyboard.type('H2-Edited', { delay: 15 })
      await editor.locator('.hf-ribbon-body button.hf-close').click()
      await expect(editor.locator('.hf-ribbon-body')).toHaveCount(0, POLL)

      // Ensure caret is back in Section 2
      await placeCaretInWord(editor, 'Section Two Body', 4)

      // 2. Edit Footer in Section 2 -> unlink Link to Previous -> write F2-Edited + insert Page Number (Current Position)
      await clickRibbonTab(editor, 'Insert')
      await editor
        .locator('.ribbon-body button.rb-big')
        .filter({ hasText: /^Footer$/i })
        .first()
        .click()
      await editor
        .locator('.layout-menu button')
        .filter({ hasText: /Edit Footer/i })
        .first()
        .click()
      await expect(editor.locator('.hf-ribbon-body')).toBeVisible(POLL)

      const linkBtnF = editor
        .locator('.hf-ribbon-body button')
        .filter({ hasText: /Link to Previous/i })
        .first()
      const footerLinkInitial = await linkBtnF.evaluate((el) => el.classList.contains('active'))
      if (footerLinkInitial) {
        await linkBtnF.click()
        await expect(linkBtnF).not.toHaveClass(/active/, POLL)
      }
      const hfEdit2 = editor.locator('.page-hf-editing [contenteditable="true"]').first()
      await hfEdit2.waitFor({ state: 'visible', timeout: 10_000 })
      await hfEdit2.click()
      await editor.keyboard.press('Control+a')
      await editor.keyboard.type('F2-Edited ', { delay: 15 })

      // Insert Page Number at Current Position via Header & Footer ribbon
      await editor
        .locator('.hf-ribbon-body button.rb-big')
        .filter({ hasText: /^Page Number$/i })
        .first()
        .click()
      await editor
        .locator('.layout-menu button')
        .filter({ hasText: /Current Position/i })
        .first()
        .click()
      await editor.waitForTimeout(300)

      // 3. Toggle Different First Page ON (while still in Section 2 HF)
      // Note: toggleTitlePg exits HF editing mode in Mifolio, so check state by reopening HF on Section 2
      const diffFirstBtn = editor
        .locator('.hf-ribbon-body button')
        .filter({ hasText: /Different First Page/i })
        .first()
      const diffFirstInitial = await diffFirstBtn.evaluate((el) => el.classList.contains('active'))
      if (!diffFirstInitial) {
        await diffFirstBtn.click()
        await editor.waitForTimeout(400)
      }

      const hfStillOpenAfterDiffFirst = (await editor.locator('.hf-ribbon-body').count()) > 0
      if (hfStillOpenAfterDiffFirst) {
        await editor.locator('.hf-ribbon-body button.hf-close').click()
        await expect(editor.locator('.hf-ribbon-body')).toHaveCount(0, POLL)
      }

      // Re-verify Different First Page state on Section 2 by placing caret in Section 2 and opening Header
      await placeCaretInWord(editor, 'Section Two Body', 4)
      await clickRibbonTab(editor, 'Insert')
      await editor
        .locator('.ribbon-body button.rb-big')
        .filter({ hasText: /^Header$/i })
        .first()
        .click()
      await editor
        .locator('.layout-menu button')
        .filter({ hasText: /Edit Header/i })
        .first()
        .click()
      await expect(editor.locator('.hf-ribbon-body')).toBeVisible(POLL)
      const diffFirstAfter = await editor
        .locator('.hf-ribbon-body button')
        .filter({ hasText: /Different First Page/i })
        .first()
        .evaluate((el) => el.classList.contains('active'))
      await editor.locator('.hf-ribbon-body button.hf-close').click()
      await expect(editor.locator('.hf-ribbon-body')).toHaveCount(0, POLL)

      await saveAndWaitMtime(editor, work)

      const wordInfo = runWordCom('inspect-docx', work)
      const secs = wordInfo.sections as Array<Record<string, unknown>>
      const data = {
        headerLinkInitial,
        footerLinkInitial,
        diffFirstInitial,
        hfStillOpenAfterDiffFirst,
        diffFirstAfter,
        sectionCount: wordInfo.sectionCount,
        sec1: secs[0],
        sec2: secs[1],
        sec3: secs[2],
      }
      recordResult('item3', data)

      expect(wordInfo.sectionCount).toBe(3)
      expect(diffFirstAfter).toBe(true)
      // Section 1 untouched
      expect(String(secs[0].primaryHeader)).toBe('H1')
      expect(String(secs[0].primaryFooter)).toBe('F1')
      expect(secs[0].differentFirstPage).toBe(0)
      // Section 2 modified
      expect(secs[1].primaryHeaderLinked).toBe(false)
      expect(secs[1].primaryFooterLinked).toBe(false)
      expect(secs[1].differentFirstPage).not.toBe(0)
      expect(String(secs[1].primaryHeader)).toContain('H2-Edited')
      expect(String(secs[1].primaryFooter)).toContain('F2-Edited')
      expect((secs[1].primaryFooterFields as string[]).some((f) => f.includes('PAGE'))).toBe(true)
      // Section 3 untouched
      expect(String(secs[2].primaryHeader)).toBe('H3')
      expect(String(secs[2].primaryFooter)).toBe('F3')
      expect(secs[2].differentFirstPage).toBe(0)
    } finally {
      await closeAndSaveVideo(launched, 'item3')
    }
  })

  // =========================================================================
  // ITEM 4: Ctrl+Enter page break + inside table Ctrl+Enter & Ctrl+Shift+Enter
  // =========================================================================
  test('Item 4: Ctrl+Enter page break & table split via Ctrl+Enter and Ctrl+Shift+Enter (S-M4/S-H2)', async () => {
    test.setTimeout(150_000)
    const blankSrc = join(TMP_DIR, 'blank.docx')
    const pbFile = join(TMP_DIR, 'item4-pagebreak.docx')
    const tbl1File = join(TMP_DIR, 'item4-tbl-ctrl-enter.docx')
    const tbl2File = join(TMP_DIR, 'item4-tbl-ctrl-shift-enter.docx')
    copyFileSync(blankSrc, pbFile)
    copyFileSync(blankSrc, tbl1File)
    copyFileSync(blankSrc, tbl2File)

    // 4A: Ctrl+Enter page break in body
    const { launched: l1, editor: e1 } = await launchDocs({ openFile: pbFile })
    let immediateBreaks: number
    try {
      const docPage = e1.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await e1.keyboard.type('BeforeBreak', { delay: 10 })
      await e1.keyboard.press('Control+Enter')
      await e1.keyboard.type('AfterBreak', { delay: 10 })
      await e1.waitForTimeout(500)

      immediateBreaks = await e1.evaluate(() => {
        const gaps = document.querySelectorAll(
          '.page-gap, .page-break-bar, [data-block-type="pageBreak"], .doc-page-break',
        ).length
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        let pmBreaks = 0
        ed?.state.doc.descendants((n) => {
          if (
            n.type.name === 'docPageBreak' ||
            n.attrs.blockType === 'pageBreak' ||
            (n.attrs.fieldDisplay as { kind?: string } | null)?.kind === 'pageBreak'
          )
            pmBreaks++
        })
        return gaps + pmBreaks
      })

      await saveAndWaitMtime(e1, pbFile)
    } finally {
      await closeAndSaveVideo(l1, 'item4-a')
    }

    // Reopen pbFile to confirm persistence in Mifolio
    const { launched: l1r, editor: e1r } = await launchDocs({ openFile: pbFile })
    let reopenedPageCount: number
    try {
      await expect(e1r.locator('.doc-page[contenteditable="true"]')).toContainText(
        'AfterBreak',
        POLL,
      )
      await e1r.waitForTimeout(600)
      reopenedPageCount = await e1r.evaluate(
        () => document.querySelectorAll('.page-gap').length + 1,
      )
    } finally {
      await closeAndSaveVideo(l1r, 'item4-a-reopen')
    }
    const wordPb = runWordCom('inspect-docx', pbFile)
    const pbXml =
      (await (
        await JSZip.loadAsync(readFileSync(pbFile))
      )
        .file('word/document.xml')
        ?.async('string')) ?? ''

    // 4B: Table split with Ctrl+Enter
    const { launched: l2, editor: e2 } = await launchDocs({ openFile: tbl1File })
    let tblCountAfterCtrlEnter: number
    try {
      const docPage = e2.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await insertTableViaRibbon(e2, 3, 2)
      const cells = e2.locator('.doc-page[contenteditable="true"] table.doc-table td')
      await cells.nth(0).click()
      await e2.keyboard.type('R1C1', { delay: 10 })
      await cells.nth(2).click()
      await e2.keyboard.type('R2C1', { delay: 10 })
      await cells.nth(4).click()
      await e2.keyboard.type('R3C1', { delay: 10 })

      // Place caret at start of R2C1 and press Ctrl+Enter
      await placeCaretInWord(e2, 'R2C1', 0)
      await e2.keyboard.press('Control+Enter')
      await e2.waitForTimeout(400)
      tblCountAfterCtrlEnter = await e2
        .locator('.doc-page[contenteditable="true"] table.doc-table')
        .count()

      await saveAndWaitMtime(e2, tbl1File)
    } finally {
      await closeAndSaveVideo(l2, 'item4-b')
    }
    const wordTbl1 = runWordCom('inspect-docx', tbl1File)

    // 4C: Table split with Ctrl+Shift+Enter
    const { launched: l3, editor: e3 } = await launchDocs({ openFile: tbl2File })
    let tblCountAfterCtrlShiftEnter: number
    try {
      const docPage = e3.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await insertTableViaRibbon(e3, 3, 2)
      const cells = e3.locator('.doc-page[contenteditable="true"] table.doc-table td')
      await cells.nth(0).click()
      await e3.keyboard.type('T1', { delay: 10 })
      await cells.nth(2).click()
      await e3.keyboard.type('T2', { delay: 10 })
      await cells.nth(4).click()
      await e3.keyboard.type('T3', { delay: 10 })

      await placeCaretInWord(e3, 'T2', 0)
      await e3.keyboard.press('Control+Shift+Enter')
      await e3.waitForTimeout(400)
      tblCountAfterCtrlShiftEnter = await e3
        .locator('.doc-page[contenteditable="true"] table.doc-table')
        .count()

      await saveAndWaitMtime(e3, tbl2File)
    } finally {
      await closeAndSaveVideo(l3, 'item4-c')
    }
    const wordTbl2 = runWordCom('inspect-docx', tbl2File)

    const data = {
      immediateBreaks,
      reopenedPageCount,
      pbXmlHasBrPage: /<w:br\s[^>]*w:type="page"/.test(pbXml),
      pbXmlHasPageBreakBefore: pbXml.includes('pageBreakBefore'),
      wordPbCount: wordPb.pageBreakCount,
      wordPbBeforeParas: wordPb.pageBreakBeforeParas,
      tblCountAfterCtrlEnter,
      wordTbl1Count: wordTbl1.tablesCount,
      tblCountAfterCtrlShiftEnter,
      wordTbl2Count: wordTbl2.tablesCount,
    }
    recordResult('item4', data)

    expect(data.immediateBreaks).toBeGreaterThan(0)
    expect(data.reopenedPageCount).toBeGreaterThanOrEqual(2)
    expect(data.pbXmlHasBrPage).toBe(true)
    expect(data.pbXmlHasPageBreakBefore).toBe(false)
    expect(wordPb.pageBreakCount).toBeGreaterThanOrEqual(1)
    expect(tblCountAfterCtrlEnter).toBe(2)
    expect(wordTbl1.tablesCount).toBe(2)
    expect(tblCountAfterCtrlShiftEnter).toBe(2)
    expect(wordTbl2.tablesCount).toBe(2)
  })

  // =========================================================================
  // ITEM 5: Insert TOC with no args + Word COM verify + Update + single Undo
  // =========================================================================
  test('Item 5: Insert TOC default (levels 1-3, page nums, hyperlinks/PAGEREF) + update + single Undo', async () => {
    test.setTimeout(150_000)
    const tocFile = join(TMP_DIR, 'item5-toc.docx')
    copyFileSync(join(TMP_DIR, 'blank.docx'), tocFile)
    const { launched, editor } = await launchDocs({ openFile: tocFile })
    try {
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.click()

      // First empty line where TOC will be inserted
      await editor.keyboard.press('Enter')

      // Heading 1
      await editor.keyboard.type('Chapter One', { delay: 10 })
      await editor.keyboard.press('Control+Alt+1')
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Body text under chapter one.', { delay: 10 })
      await editor.keyboard.press('Enter')

      // Heading 2
      await editor.keyboard.type('Section Two', { delay: 10 })
      await editor.keyboard.press('Control+Alt+2')
      await editor.keyboard.press('Enter')

      // Page break so Heading 3 & 4 are on Page 2
      await editor.keyboard.press('Control+Enter')

      // Heading 3
      await editor.keyboard.type('Subsection Three', { delay: 10 })
      await editor.keyboard.press('Control+Alt+3')
      await editor.keyboard.press('Enter')

      // Heading 4 (must NOT appear in default 1-3 TOC)
      await editor.keyboard.type('Deep Heading Four', { delay: 10 })
      await clickRibbonTab(editor, 'Home')
      const h4Btn = editor
        .locator('.style-gallery button, .ribbon-body button')
        .filter({ hasText: /Heading 4/i })
        .first()
      if (await h4Btn.isVisible().catch(() => false)) {
        await h4Btn.click()
      } else {
        // Apply Heading 4 via ProseMirror node conversion matching Heading 4 style
        await editor.evaluate(() => {
          const ed = (window as unknown as AidocsWindow).__aidocs?.editor as unknown as {
            chain: () => {
              focus: () => {
                setNode: (t: string, a: Record<string, unknown>) => { run: () => boolean }
              }
            }
          }
          ed.chain().focus().setNode('docHeading', { level: 4, styleId: 'Heading4' }).run()
        })
      }

      // Move caret to very start of document
      await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        ed?.commands.focus()
        ed?.commands.setTextSelection(1)
      })

      // Click References > Table of Contents (no args)
      await clickRibbonTab(editor, 'References')
      await editor
        .locator('.ribbon-body button.rb-big')
        .filter({ hasText: /^Table of Contents$/i })
        .first()
        .click()
      await editor.waitForTimeout(800)

      const tocTextInitial = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        const out: string[] = []
        ed?.state.doc.descendants((n) => {
          if (n.type.name === 'docProtected' && n.attrs.fieldDisplay) {
            const fd = n.attrs.fieldDisplay as { left?: string; right?: string; kind?: string }
            if (fd.left || fd.right) out.push(`${fd.left ?? ''} [${fd.right ?? ''}]`)
          }
        })
        return out
      })

      // Save and verify via Word COM
      await saveAndWaitMtime(editor, tocFile)
      const wordToc = runWordCom('inspect-docx', tocFile)

      // Now add a new Heading 1 at the end, click Update Table, verify update, then single Undo
      await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        ed?.commands.focus()
        ed?.commands.setTextSelection(ed.state.doc.content.size - 1)
      })
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Chapter Added', { delay: 10 })
      await editor.keyboard.press('Control+Alt+1')
      await editor.waitForTimeout(300)

      await clickRibbonTab(editor, 'References')
      await editor
        .locator('.ribbon-body button.rb-small')
        .filter({ hasText: /^Update Table$/i })
        .first()
        .click()
      await editor.waitForTimeout(600)

      const tocAfterUpdate = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        const out: string[] = []
        ed?.state.doc.descendants((n) => {
          if (n.type.name === 'docProtected' && n.attrs.fieldDisplay) {
            const fd = n.attrs.fieldDisplay as { left?: string; right?: string }
            if (fd.left || fd.right) out.push(`${fd.left ?? ''} [${fd.right ?? ''}]`)
          }
        })
        return out
      })

      // Single Undo restores TOC before update
      await docPage.focus()
      await editor.keyboard.press('Control+z')
      await editor.waitForTimeout(500)

      const tocAfterUndo = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        const out: string[] = []
        ed?.state.doc.descendants((n) => {
          if (n.type.name === 'docProtected' && n.attrs.fieldDisplay) {
            const fd = n.attrs.fieldDisplay as { left?: string; right?: string }
            if (fd.left || fd.right) out.push(`${fd.left ?? ''} [${fd.right ?? ''}]`)
          }
        })
        return out
      })

      const wordTocEntry = (wordToc.tocs as Array<Record<string, unknown>>)[0] ?? null
      const data = {
        tocTextInitial,
        tocAfterUpdate,
        tocAfterUndo,
        wordTocsCount: wordToc.tocsCount,
        wordTocEntry,
      }
      recordResult('item5', data)

      const initJoined = tocTextInitial.join('\n')
      expect(initJoined).toContain('Chapter One')
      expect(initJoined).toContain('Section Two')
      expect(initJoined).toContain('Subsection Three')
      expect(initJoined).not.toContain('Deep Heading Four')
      expect(wordToc.tocsCount).toBe(1)
      expect(String(wordTocEntry?.fieldCode)).toContain('1-3')
      expect(Number(wordTocEntry?.hyperlinksCount)).toBeGreaterThanOrEqual(3)
      expect(Number(wordTocEntry?.pagerefCount)).toBeGreaterThanOrEqual(3)
      expect(wordTocEntry?.updateOk).toBe(true)
      expect(tocAfterUpdate.join('\n')).toContain('Chapter Added')
      expect(tocAfterUndo.join('\n')).not.toContain('Chapter Added')
      expect(tocAfterUndo.join('\n')).toContain('Chapter One')
    } finally {
      await closeAndSaveVideo(launched, 'item5')
    }
  })

  // =========================================================================
  // ITEM 6: Select entire table + Delete (clears cells) vs Backspace (deletes table)
  // =========================================================================
  test('Item 6: select entire table + Delete clears cells only; Backspace deletes table (S-H4)', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs()
    try {
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await insertTableViaRibbon(editor, 2, 2)

      const cells = editor.locator('.doc-page table.doc-table td')
      await cells.nth(0).click()
      await editor.keyboard.type('A1', { delay: 10 })
      await cells.nth(1).click()
      await editor.keyboard.type('B1', { delay: 10 })
      await cells.nth(2).click()
      await editor.keyboard.type('C1', { delay: 10 })
      await cells.nth(3).click()
      await editor.keyboard.type('D1', { delay: 10 })

      // Drag from first cell (0) to last cell (3) to select entire table
      const c0 = await cells.nth(0).boundingBox()
      const c3 = await cells.nth(3).boundingBox()
      expect(c0).not.toBeNull()
      expect(c3).not.toBeNull()
      await editor.mouse.move(c0!.x + c0!.width / 2, c0!.y + c0!.height / 2)
      await editor.mouse.down()
      await editor.mouse.move(c3!.x + c3!.width / 2, c3!.y + c3!.height / 2, { steps: 10 })
      await editor.mouse.up()

      // Press Delete -> table stays, cell contents cleared
      await editor.keyboard.press('Delete')
      await editor.waitForTimeout(300)

      const afterDelete = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        let tableCount = 0
        const cellTexts: string[] = []
        ed?.state.doc.descendants((n) => {
          if (n.type.name === 'docTable') tableCount++
          if (n.type.name === 'docTableCell') cellTexts.push(n.textContent)
        })
        return { tableCount, cellTexts }
      })

      // Type something into cell 0, select entire table again, press Backspace -> table deleted
      await cells.nth(0).click()
      await editor.keyboard.type('Z1', { delay: 10 })
      const c0b = await cells.nth(0).boundingBox()
      const c3b = await cells.nth(3).boundingBox()
      await editor.mouse.move(c0b!.x + c0b!.width / 2, c0b!.y + c0b!.height / 2)
      await editor.mouse.down()
      await editor.mouse.move(c3b!.x + c3b!.width / 2, c3b!.y + c3b!.height / 2, { steps: 10 })
      await editor.mouse.up()

      await editor.keyboard.press('Backspace')
      await editor.waitForTimeout(300)

      const afterBackspace = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        let tableCount = 0
        ed?.state.doc.descendants((n) => {
          if (n.type.name === 'docTable') tableCount++
        })
        return { tableCount, text: ed?.state.doc.textContent ?? '' }
      })

      const data = { afterDelete, afterBackspace }
      recordResult('item6', data)

      expect(afterDelete.tableCount).toBe(1)
      expect(afterDelete.cellTexts.every((t) => t === '')).toBe(true)
      expect(afterBackspace.tableCount).toBe(0)
    } finally {
      await closeAndSaveVideo(launched, 'item6')
    }
  })

  // =========================================================================
  // ITEM 7: Copy Heading 1 (with paragraph boundary) & paste at start of
  //         another paragraph (E-H3); Enter at start of Heading (E-M8)
  // =========================================================================
  test('Item 7: copy/paste Heading 1 with paragraph boundary (E-H3) & Enter at start of Heading (E-M8)', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs()
    try {
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.click()

      await editor.keyboard.type('My Heading One', { delay: 10 })
      await editor.keyboard.press('Control+Alt+1')
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Normal Target Para', { delay: 10 })
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Second Heading', { delay: 10 })
      await editor.keyboard.press('Control+Alt+1')

      // Part A (E-H3): select Heading 1 from offset 0 through start of paragraph 2 (paragraph boundary included),
      // copy via synthetic ClipboardEvent, paste at start of Normal Target Para
      const copyPayload = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) throw new Error('no editor')
        const h1 = ed.state.doc.child(0)
        // from = 1 (start of H1), to = h1.nodeSize + 1 (start of next para -> includes H1 paragraph mark)
        ed.commands.focus()
        ed.commands.setTextSelection({ from: 1, to: h1.nodeSize + 1 })
        const dt = new DataTransfer()
        const ev = new ClipboardEvent('copy', {
          bubbles: true,
          cancelable: true,
          clipboardData: dt,
        })
        ed.view.dom.dispatchEvent(ev)
        return { html: dt.getData('text/html'), plain: dt.getData('text/plain') }
      })

      // Place caret at start of "Normal Target Para" (index 1) and dispatch synthetic paste
      await editor.evaluate(({ html, plain }) => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) throw new Error('no editor')
        const h1 = ed.state.doc.child(0)
        const targetStart = h1.nodeSize + 1
        ed.commands.focus()
        ed.commands.setTextSelection(targetStart)
        const dt = new DataTransfer()
        if (html) dt.setData('text/html', html)
        if (plain) dt.setData('text/plain', plain)
        const ev = new ClipboardEvent('paste', {
          bubbles: true,
          cancelable: true,
          clipboardData: dt,
        })
        ed.view.dom.dispatchEvent(ev)
      }, copyPayload)
      await editor.waitForTimeout(300)

      const blocksAfterPaste = (await getTopBlocks(editor)).map((b) => ({
        type: b.type,
        level: b.attrs.level ?? null,
        text: b.text,
      }))

      // Part B (E-M8): place caret at start of "Second Heading" and press Enter
      await placeCaretInWord(editor, 'Second Heading', 0)
      await editor.keyboard.press('Enter')
      await editor.waitForTimeout(300)

      const blocksAfterEnter = (await getTopBlocks(editor)).map((b) => ({
        type: b.type,
        level: b.attrs.level ?? null,
        text: b.text,
      }))

      const data = {
        copyPayloadHtmlLen: copyPayload.html.length,
        blocksAfterPaste,
        blocksAfterEnter,
      }
      recordResult('item7', data)

      // Pasted block at index 1 should remain docHeading level 1
      expect(blocksAfterPaste[1]).toMatchObject({
        type: 'docHeading',
        level: 1,
        text: 'My Heading One',
      })
      // Original target stays Normal below it
      expect(blocksAfterPaste[2]).toMatchObject({
        type: 'docParagraph',
        text: 'Normal Target Para',
      })

      // Enter at start of Second Heading -> upper empty paragraph stays docHeading level 1
      const secIdx = blocksAfterEnter.findIndex((b) => b.text === 'Second Heading')
      expect(secIdx).toBeGreaterThan(0)
      expect(blocksAfterEnter[secIdx - 1]).toMatchObject({ type: 'docHeading', level: 1, text: '' })
      expect(blocksAfterEnter[secIdx]).toMatchObject({
        type: 'docHeading',
        level: 1,
        text: 'Second Heading',
      })
    } finally {
      await closeAndSaveVideo(launched, 'item7')
    }
  })

  // =========================================================================
  // ITEM 8: Format Painter from bold word in body onto another word (E-M11)
  // =========================================================================
  test('Item 8: Format Painter transfers bold ONLY, does not stamp explicit 11pt Calibri (E-M11)', async () => {
    test.setTimeout(120_000)
    const fpFile = join(TMP_DIR, 'item8-format-painter.docx')
    copyFileSync(join(TMP_DIR, 'blank.docx'), fpFile)
    const { launched, editor } = await launchDocs({ openFile: fpFile })
    try {
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await editor.keyboard.type('This is boldsrc and plaintgt here.', { delay: 10 })

      // Bold only "boldsrc"
      await selectWordInEditor(editor, 'boldsrc')
      await editor.keyboard.press('Control+b')

      const sourceMarks = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        const marks: Array<{ name: string; attrs: Record<string, unknown> }> = []
        ed?.state.doc.descendants((n) => {
          if (n.isText && n.text?.includes('boldsrc')) {
            for (const m of n.marks) marks.push({ name: m.type.name, attrs: m.attrs })
          }
        })
        return marks
      })

      // Select "boldsrc" and activate Format Painter
      await selectWordInEditor(editor, 'boldsrc')
      await clickRibbonTab(editor, 'Home')
      const painterBtn = editor.getByRole('button', { name: /^Format Painter/ }).first()
      await painterBtn.click()
      await expect(painterBtn).toHaveAttribute('aria-pressed', 'true')

      // Click on "plaintgt" and wait for Format Painter to disarm (rAF in hidden Electron window)
      const coords = await wordCenterInPage(editor, 'plaintgt')
      await editor.mouse.click(coords.x, coords.y)
      await expect(painterBtn)
        .toHaveAttribute('aria-pressed', 'false', POLL)
        .catch(() => {})
      const painterPressedAfterClick = await painterBtn.getAttribute('aria-pressed')

      const targetMarks = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        const marks: Array<{ name: string; attrs: Record<string, unknown> }> = []
        ed?.state.doc.descendants((n) => {
          if (n.isText && n.text?.includes('plaintgt')) {
            for (const m of n.marks) marks.push({ name: m.type.name, attrs: m.attrs })
          }
        })
        return marks
      })

      await saveAndWaitMtime(editor, fpFile)

      const docXml =
        (await (
          await JSZip.loadAsync(readFileSync(fpFile))
        )
          .file('word/document.xml')
          ?.async('string')) ?? ''
      const runMatch = docXml.match(/<w:r>(?:(?!<\/w:r>).)*plaintgt(?:(?!<\/w:r>).)*<\/w:r>/)
      const targetRunXml = runMatch ? runMatch[0] : ''

      const data = {
        sourceMarks,
        coords,
        painterPressedAfterClick,
        targetMarks,
        targetRunXml,
        hasBold: targetMarks.some((m) => m.name === 'bold'),
        stampedFontFamily: targetMarks.some(
          (m) => m.attrs.font != null || m.attrs.fontAscii != null || m.attrs.fontFamily != null,
        ),
        stampedFontSize: targetMarks.some(
          (m) => m.attrs.sizeHalfPoints != null || m.attrs.fontSize != null,
        ),
        xmlHasRFonts: /<w:rFonts\b/.test(targetRunXml),
        xmlHasSz: /<w:sz\b/.test(targetRunXml),
      }
      recordResult('item8', data)

      expect(data.hasBold).toBe(true)
      expect(data.stampedFontFamily).toBe(false)
      expect(data.stampedFontSize).toBe(false)
      expect(data.xmlHasRFonts).toBe(false)
      expect(data.xmlHasSz).toBe(false)
    } finally {
      await closeAndSaveVideo(launched, 'item8')
    }
  })

  // =========================================================================
  // ITEM 9: Word count (status bar includes TOC + selection Ctrl+Shift+G)
  // =========================================================================
  test('Item 9: Word count status bar includes TOC & Ctrl+Shift+G selection scope (S-M5/S-M6/S-M23)', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs()
    try {
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.click()

      // Line 1: empty (for TOC later)
      await editor.keyboard.press('Enter')
      // Heading 1 (2 words)
      await editor.keyboard.type('Alpha Heading', { delay: 10 })
      await editor.keyboard.press('Control+Alt+1')
      await editor.keyboard.press('Enter')
      // Body paragraph 1 (4 words, 21 chars with spaces, 18 without spaces)
      await editor.keyboard.type('Second line two three', { delay: 10 })
      await editor.keyboard.press('Enter')
      // Body paragraph 2 (2 words, 10 chars with space, 9 without)
      await editor.keyboard.type('Third para', { delay: 10 })

      await editor.waitForTimeout(800)
      const statusBeforeToc = (await editor.locator('.status-wordcount').innerText()).trim()

      // Check full-doc char count via Ctrl+Shift+G (verify no extra space per paragraph break!)
      // "Alpha Heading" (13) + "Second line two three" (21) + "Third para" (10) = 44 charsWithSpace
      await docPage.click()
      await editor.keyboard.press('Control+Shift+g')
      const wcDialog = editor.locator('.word-count-dialog')
      await expect(wcDialog).toBeVisible(POLL)
      const readStats = async () => {
        const rows = await wcDialog.locator('tr[data-stat]').all()
        const out: Record<string, number> = {}
        for (const row of rows) {
          const k = (await row.getAttribute('data-stat')) ?? ''
          const v = Number((await row.locator('td').nth(1).innerText()).trim())
          out[k] = v
        }
        return out
      }
      const fullStatsBeforeToc = await readStats()
      await editor.keyboard.press('Escape')
      await expect(wcDialog).toHaveCount(0)

      // Insert TOC at top -> status bar word count MUST increase to include TOC display text
      await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        ed?.commands.focus()
        ed?.commands.setTextSelection(1)
      })
      await clickRibbonTab(editor, 'References')
      await editor
        .locator('.ribbon-body button.rb-big')
        .filter({ hasText: /^Table of Contents$/i })
        .first()
        .click()
      await editor.waitForTimeout(1000)
      const statusAfterToc = (await editor.locator('.status-wordcount').innerText()).trim()

      // Select ONLY "Second line two three" and open Ctrl+Shift+G
      await selectWordInEditor(editor, 'Second line two three')
      await editor.waitForTimeout(500)
      const statusWithSelection = (await editor.locator('.status-wordcount').innerText()).trim()

      await editor.keyboard.press('Control+Shift+g')
      await expect(wcDialog).toBeVisible(POLL)
      const selectionStats = await readStats()
      await editor.keyboard.press('Escape')

      const numBefore = Number((statusBeforeToc.match(/(\d+)\s+words?/i) ?? ['0', '0'])[1])
      const numAfter = Number((statusAfterToc.match(/(\d+)\s+words?/i) ?? ['0', '0'])[1])
      const data = {
        statusBeforeToc,
        numBefore,
        statusAfterToc,
        numAfter,
        tocAddedWordsToStatus: numAfter > numBefore,
        fullStatsBeforeToc,
        statusWithSelection,
        selectionStats,
      }
      recordResult('item9', data)

      expect(data.tocAddedWordsToStatus).toBe(true)
      // Full doc before TOC: "Alpha Heading" (13) + "Second line two three" (21) + "Third para" (10) = 44
      expect(fullStatsBeforeToc.charsWithSpace).toBe(44)
      expect(fullStatsBeforeToc.words).toBe(8)
      // Selection only: "Second line two three" -> 4 words, 21 charsWithSpace, 18 charsNoSpace, 1 para, 1 page, >=1 line
      expect(selectionStats.words).toBe(4)
      expect(selectionStats.charsWithSpace).toBe(21)
      expect(selectionStats.charsNoSpace).toBe(18)
      expect(selectionStats.paragraphs).toBe(1)
      expect(selectionStats.pages).toBe(1)
      expect(selectionStats.lines).toBeGreaterThanOrEqual(1)
    } finally {
      await closeAndSaveVideo(launched, 'item9')
    }
  })

  // =========================================================================
  // ITEM 10: Paste fidelity (Word HTML -> Docs, Sheets HTML table fill -> Docs,
  //          Docs list+table synthetic copy -> Word COM reads bullets/numbering)
  // =========================================================================
  test('Item 10: paste fidelity (Word HTML -> Docs, Sheets table fill -> Docs, Docs copy -> Word COM)', async () => {
    test.setTimeout(150_000)
    const wordHtmlPath = join(TMP_DIR, 'item10-word-source.html')
    const sheetsPasteDocx = join(TMP_DIR, 'item10-sheets-paste.docx')
    const docsCopyHtmlPath = join(TMP_DIR, 'item10-docs-copied.html')

    // 10A: Paste real Word-saved HTML into Docs via synthetic ClipboardEvent
    const wordHtmlBuf = readFileSync(wordHtmlPath)
    const wordHtmlRaw = wordHtmlBuf.toString('latin1')
    const wordHtml = /charset=gb/i.test(wordHtmlRaw)
      ? new TextDecoder('gb18030').decode(wordHtmlBuf)
      : wordHtmlBuf.toString('utf8')

    const { launched: lA, editor: eA } = await launchDocs()
    let wordPasteSummary: Record<string, unknown>
    try {
      const docPage = eA.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await eA.evaluate((html) => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) throw new Error('no editor')
        ed.commands.focus()
        const dt = new DataTransfer()
        dt.setData('text/html', html)
        const ev = new ClipboardEvent('paste', {
          bubbles: true,
          cancelable: true,
          clipboardData: dt,
        })
        ed.view.dom.dispatchEvent(ev)
      }, wordHtml)
      await eA.waitForTimeout(600)

      wordPasteSummary = await eA.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) return {}
        const nodes: Array<{ type: string; attrs: Record<string, unknown>; text: string }> = []
        const styledRuns: Array<{
          text: string
          marks: Array<{ name: string; attrs: Record<string, unknown> }>
        }> = []
        ed.state.doc.descendants((n) => {
          if (['docHeading', 'docListItem', 'docTable', 'docParagraph'].includes(n.type.name)) {
            nodes.push({ type: n.type.name, attrs: n.attrs, text: n.textContent })
          }
          if (n.isText && n.marks.length > 0) {
            styledRuns.push({
              text: n.text ?? '',
              marks: n.marks.map((m) => ({ name: m.type.name, attrs: m.attrs })),
            })
          }
        })
        return { nodes, styledRuns }
      })
    } finally {
      await closeAndSaveVideo(lA, 'item10-a')
    }

    // 10B: Paste Sheets HTML table with cell background colors (inline + <style> class + bgcolor)
    const sheetsHtml =
      '<html><head><style>.s-green{background-color:#c6efce;}</style></head><body>' +
      '<table><tbody>' +
      '<tr><td style="background-color:#ffeb9c">GoldCell</td><td class="s-green">GreenCell</td></tr>' +
      '<tr><td bgcolor="#bdd7ee">BlueCell</td><td>PlainCell</td></tr>' +
      '</tbody></table></body></html>'

    copyFileSync(join(TMP_DIR, 'blank.docx'), sheetsPasteDocx)
    const { launched: lB, editor: eB } = await launchDocs({ openFile: sheetsPasteDocx })
    let sheetsCellAttrs: Array<{ text: string; shadingFill: unknown }>
    try {
      const docPage = eB.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await eB.evaluate((html) => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) throw new Error('no editor')
        ed.commands.focus()
        const dt = new DataTransfer()
        dt.setData('text/html', html)
        const ev = new ClipboardEvent('paste', {
          bubbles: true,
          cancelable: true,
          clipboardData: dt,
        })
        ed.view.dom.dispatchEvent(ev)
      }, sheetsHtml)
      await eB.waitForTimeout(500)

      sheetsCellAttrs = await eB.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        const out: Array<{ text: string; shadingFill: unknown }> = []
        ed?.state.doc.descendants((n) => {
          if (n.type.name === 'docTableCell') {
            out.push({
              text: n.textContent,
              shadingFill: n.attrs.shading ?? n.attrs.shadingFill ?? n.attrs.background ?? n.attrs,
            })
          }
        })
        return out
      })

      await saveAndWaitMtime(eB, sheetsPasteDocx)
    } finally {
      await closeAndSaveVideo(lB, 'item10-b')
    }
    const wordSheetsCheck = runWordCom('inspect-docx', sheetsPasteDocx)

    // 10C: Copy Docs list (bullet + nested bullet + ordered) and table via synthetic ClipboardEvent('copy'),
    // save HTML, open in invisible Word COM and verify Word reads bullets & numbering + table!
    const { launched: lC, editor: eC } = await launchDocs()
    let copiedHtml: string
    try {
      const docPage = eC.locator('.doc-page[contenteditable="true"]')
      await docPage.click()

      // Bullet list
      await eC.keyboard.type('DocBullet1', { delay: 10 })
      await eC.keyboard.press('Control+Shift+L')
      await eC.keyboard.press('Enter')
      await eC.keyboard.press('Tab')
      await eC.keyboard.type('DocBulletNested', { delay: 10 })
      await eC.keyboard.press('Enter')
      await eC.keyboard.press('Shift+Tab')
      await eC.keyboard.press('Enter') // exit bullet list

      // Ordered list via ribbon button
      await eC.keyboard.type('DocNum1', { delay: 10 })
      await clickRibbonTab(eC, 'Home')
      const numBtn = eC.locator('[data-tip*="Numbering"], button[aria-label*="Numbering"]').first()
      if (await numBtn.isVisible().catch(() => false)) {
        await numBtn.click()
      } else {
        await eC.evaluate(() => {
          const ed = (window as unknown as AidocsWindow).__aidocs?.editor as unknown as {
            chain: () => {
              focus: () => {
                setNode: (t: string, a: Record<string, unknown>) => { run: () => boolean }
              }
            }
          }
          ed.chain().focus().setNode('docListItem', { kind: 'ordered', numId: '2', ilvl: 0 }).run()
        })
      }
      await eC.keyboard.press('Enter')
      await eC.keyboard.type('DocNum2', { delay: 10 })
      await eC.keyboard.press('Enter')
      await eC.keyboard.press('Enter') // exit ordered list

      // Insert a 2x2 table
      await insertTableViaRibbon(eC, 2, 2)
      const tCells = eC.locator('.doc-page table.doc-table td')
      await tCells.nth(0).click()
      await eC.keyboard.type('TC1', { delay: 10 })
      await tCells.nth(1).click()
      await eC.keyboard.type('TC2', { delay: 10 })

      // Select all and dispatch synthetic copy event
      await eC.keyboard.press('Control+a')
      copiedHtml = await eC.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) throw new Error('no editor')
        const dt = new DataTransfer()
        const ev = new ClipboardEvent('copy', {
          bubbles: true,
          cancelable: true,
          clipboardData: dt,
        })
        ed.view.dom.dispatchEvent(ev)
        return dt.getData('text/html')
      })
    } finally {
      await closeAndSaveVideo(lC, 'item10-c')
    }

    writeFileSync(
      docsCopyHtmlPath,
      `<!doctype html><html><head><meta charset="utf-8"></head><body>${copiedHtml}</body></html>`,
      'utf8',
    )
    const wordReadCopiedHtml = runWordCom('inspect-html', docsCopyHtmlPath)

    const data = {
      wordPasteNodes: (wordPasteSummary.nodes as Array<Record<string, unknown>>)?.map((n) => ({
        type: n.type,
        level: n.attrs?.level ?? null,
        kind: n.attrs?.kind ?? null,
        ilvl: n.attrs?.ilvl ?? null,
        text: n.text,
      })),
      wordPasteStyledRuns: wordPasteSummary.styledRuns,
      sheetsCellAttrs,
      wordSheetsTable: (wordSheetsCheck.tables as Array<Record<string, unknown>>)[0] ?? null,
      copiedHtmlSnippet: copiedHtml.slice(0, 600),
      wordReadCopiedHtml,
    }
    recordResult('item10', data)

    // Assert 10A: Word HTML -> Docs
    const wpNodes = data.wordPasteNodes ?? []
    expect(
      wpNodes.some((n) => n.type === 'docHeading' && String(n.text).includes('Word Heading One')),
    ).toBe(true)
    expect(
      wpNodes.some(
        (n) =>
          n.type === 'docListItem' && n.kind === 'bullet' && n.ilvl === 0 && n.text === 'Bullet A',
      ),
    ).toBe(true)
    expect(
      wpNodes.some(
        (n) =>
          n.type === 'docListItem' && n.kind === 'bullet' && n.ilvl === 0 && n.text === 'Bullet B',
      ),
    ).toBe(true)
    expect(
      wpNodes.some(
        (n) =>
          n.type === 'docListItem' && n.kind === 'ordered' && n.ilvl === 0 && n.text === 'Step One',
      ),
    ).toBe(true)
    expect(
      wpNodes.some(
        (n) =>
          n.type === 'docListItem' && n.kind === 'ordered' && n.ilvl === 1 && n.text === 'Step Two',
      ),
    ).toBe(true)
    expect(wpNodes.some((n) => n.type === 'docTable')).toBe(true)
    const runs = (data.wordPasteStyledRuns ?? []) as Array<{
      text: string
      marks: Array<{ name: string; attrs: Record<string, unknown> }>
    }>
    expect(
      runs.some(
        (r) =>
          r.text.includes('RedWord') &&
          r.marks.some((m) => String(m.attrs.color ?? '').toUpperCase() === 'FF0000'),
      ),
    ).toBe(true)
    expect(
      runs.some(
        (r) => r.text.includes('HighlightWord') && r.marks.some((m) => m.attrs.highlight != null),
      ),
    ).toBe(true)

    // Assert 10B: Sheets HTML table fills preserved in ProseMirror & Word COM
    expect(wordSheetsCheck.tablesCount).toBe(1)
    const wTblCells = (
      (
        wordSheetsCheck.tables as Array<{ cells: Array<Array<{ text: string; bgColor: number }>> }>
      )[0]?.cells ?? []
    ).flat()
    expect(wTblCells.find((c) => c.text === 'GoldCell')?.bgColor).toBe(0x9cebff) // #FFEB9C in BGR
    expect(wTblCells.find((c) => c.text === 'GreenCell')?.bgColor).toBe(0xceefc6) // #C6EFCE in BGR
    expect(wTblCells.find((c) => c.text === 'BlueCell')?.bgColor).toBe(0xeed7bd) // #BDD7EE in BGR

    // Assert 10C: Docs copy HTML -> Word COM reads bullets (listType=2 or 4 with bullet glyph) and numbering (listType=3/4/5 with 1.) + table
    const wcParas = (wordReadCopiedHtml.paragraphs as Array<Record<string, unknown>>) ?? []
    const b1 = wcParas.find((p) => String(p.text).includes('DocBullet1'))
    const bn = wcParas.find((p) => String(p.text).includes('DocBulletNested'))
    const n1 = wcParas.find((p) => String(p.text).includes('DocNum1'))
    const n2 = wcParas.find((p) => String(p.text).includes('DocNum2'))
    expect([2, 4, 5]).toContain(b1?.listType)
    expect([2, 4, 5]).toContain(bn?.listType)
    expect(Number(bn?.listLevel)).toBeGreaterThanOrEqual(2)
    expect([3, 4, 5]).toContain(n1?.listType)
    expect(String(n1?.listString)).toContain('1')
    expect(String(n2?.listString)).toContain('2')
    expect(wordReadCopiedHtml.tablesCount).toBe(1)
  })
})
