import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { existsSync, mkdirSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from '../../../helpers'

const TMP_DIR = 'C:\\Users\\Administrator\\AppData\\Local\\Temp\\parity\\verify-phase2\\docs'
const PS_INSPECT = join(TMP_DIR, 'word-com-inspect.ps1')
const RESULTS_FILE = join(TMP_DIR, 'verify-p2-docs-results.json')
const POLL = { timeout: 15_000, intervals: [150, 300, 600] }

interface AidocsEditorLike {
  state: {
    doc: {
      childCount: number
      content: { size: number }
      textContent: string
      textBetween: (from: number, to: number, blockSep?: string) => string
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
        start: (d?: number) => number
        end: (d?: number) => number
      }
    }
    selection: {
      from: number
      to: number
      empty: boolean
      $head: {
        parent: { type: { name: string }; textContent: string }
        parentOffset: number
      }
    }
  }
  commands: {
    focus: () => boolean
    setTextSelection: (sel: number | { from: number; to: number }) => boolean
    setContent: (c: unknown) => boolean
  }
  view: {
    dom: HTMLElement
  }
}

interface AidocsWindow {
  __aidocs?: {
    editor?: AidocsEditorLike
    save?: () => Promise<unknown>
    edited?: () => boolean
  }
}

interface CapturedDialogs {
  saveCalls: Array<{
    defaultPath?: string
    filters?: Array<{ name: string; extensions: string[] }>
  }>
  openCalls: Array<{
    defaultPath?: string
    filters?: Array<{ name: string; extensions: string[] }>
  }>
  msgBoxCalls: Array<{
    type?: string
    title?: string
    message?: string
    detail?: string
    buttons?: string[]
  }>
}

function recordResult(key: string, data: Record<string, unknown>): void {
  mkdirSync(TMP_DIR, { recursive: true })
  let all: Record<string, unknown> = {}
  if (existsSync(RESULTS_FILE)) {
    try {
      all = JSON.parse(readFileSync(RESULTS_FILE, 'utf8')) as Record<string, unknown>
    } catch {
      all = {}
    }
  }
  all[key] = data
  writeFileSync(RESULTS_FILE, JSON.stringify(all, null, 2), 'utf8')
  console.log(`[P2-DOCS ${key}]`, JSON.stringify(data))
}

function runWordComInspect(filePath: string): Record<string, unknown> {
  const out = execFileSync(
    'powershell',
    ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', PS_INSPECT, '-Path', filePath],
    { encoding: 'utf8', timeout: 60_000 },
  ).trim()
  const lines = out.split(/\r?\n/).filter((l) => l.trim().startsWith('{'))
  return JSON.parse(lines[lines.length - 1]!) as Record<string, unknown>
}

async function installDialogInterceptor(
  app: ElectronApplication,
  opts?: { savePath?: string; msgResponse?: number },
): Promise<void> {
  await app.evaluate(({ dialog }, cfg: { savePath?: string; msgResponse?: number }) => {
    const g = globalThis as unknown as {
      __p2Dialogs?: CapturedDialogs
      __p2SavePath?: string
      __p2MsgResponse?: number
    }
    g.__p2Dialogs = { saveCalls: [], openCalls: [], msgBoxCalls: [] }
    g.__p2SavePath = cfg.savePath
    g.__p2MsgResponse = cfg.msgResponse ?? 1

    dialog.showSaveDialog = (async (...args: unknown[]) => {
      const options = (args.length === 2 ? args[1] : args[0]) as
        | {
            defaultPath?: string
            filters?: Array<{ name: string; extensions: string[] }>
          }
        | undefined
      g.__p2Dialogs!.saveCalls.push({
        defaultPath: options?.defaultPath,
        filters: options?.filters,
      })
      const sp = g.__p2SavePath
      return { canceled: !sp, filePath: sp ?? '' }
    }) as typeof dialog.showSaveDialog

    dialog.showOpenDialog = (async (...args: unknown[]) => {
      const options = (args.length === 2 ? args[1] : args[0]) as
        | {
            defaultPath?: string
            filters?: Array<{ name: string; extensions: string[] }>
          }
        | undefined
      g.__p2Dialogs!.openCalls.push({
        defaultPath: options?.defaultPath,
        filters: options?.filters,
      })
      return { canceled: true, filePaths: [] }
    }) as typeof dialog.showOpenDialog

    dialog.showMessageBox = (async (...args: unknown[]) => {
      const options = (args.length === 2 ? args[1] : args[0]) as
        | {
            type?: string
            title?: string
            message?: string
            detail?: string
            buttons?: string[]
          }
        | undefined
      g.__p2Dialogs!.msgBoxCalls.push({
        type: options?.type,
        title: options?.title,
        message: options?.message,
        detail: options?.detail,
        buttons: options?.buttons,
      })
      return { response: g.__p2MsgResponse ?? 1, checkboxChecked: false }
    }) as typeof dialog.showMessageBox
  }, opts ?? {})
}

async function setNextSavePath(app: ElectronApplication, savePath?: string): Promise<void> {
  await app.evaluate((_e, sp: string | undefined) => {
    ;(globalThis as unknown as { __p2SavePath?: string }).__p2SavePath = sp
  }, savePath)
}

async function getCapturedDialogs(app: ElectronApplication): Promise<CapturedDialogs> {
  return app.evaluate(() => {
    const g = globalThis as unknown as { __p2Dialogs?: CapturedDialogs }
    return g.__p2Dialogs ?? { saveCalls: [], openCalls: [], msgBoxCalls: [] }
  })
}

async function clearCapturedDialogs(app: ElectronApplication): Promise<void> {
  await app.evaluate(() => {
    const g = globalThis as unknown as { __p2Dialogs?: CapturedDialogs }
    g.__p2Dialogs = { saveCalls: [], openCalls: [], msgBoxCalls: [] }
  })
}

async function launchDocs(opts?: {
  lang?: string
  savePath?: string
  msgResponse?: number
  saveDir?: string
}) {
  const saveDir = opts?.saveDir ?? TMP_DIR
  mkdirSync(saveDir, { recursive: true })
  const launched = await launchShell({
    onboardingSeen: true,
    lang: opts?.lang ?? 'en',
    settings: { defaultSaveDir: saveDir },
    videoDir: 'verify-p2-docs',
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  await installDialogInterceptor(launched.app, {
    savePath: opts?.savePath,
    msgResponse: opts?.msgResponse,
  })
  await launched.page.locator('.quick-card').first().click()
  const editor = await waitForPageWithUrl(launched.app, '://docs/')
  await editor.locator('.doc-page[contenteditable="true"]').waitFor({ timeout: 25_000 })
  await editor.waitForTimeout(300)
  return { launched, editor }
}

async function setDocParagraphs(editor: Page, paragraphs: string[]): Promise<void> {
  await editor.evaluate((paras) => {
    const ed = (window as unknown as AidocsWindow).__aidocs?.editor
    if (!ed) throw new Error('__aidocs.editor missing')
    ed.commands.setContent({
      type: 'doc',
      content: paras.map((text) => ({
        type: 'docParagraph',
        content: text ? [{ type: 'text', text }] : [],
      })),
    })
    ed.commands.focus()
    ed.commands.setTextSelection(1)
  }, paragraphs)
  await editor.waitForTimeout(100)
}

async function getDocState(editor: Page) {
  return editor.evaluate(() => {
    const ed = (window as unknown as AidocsWindow).__aidocs?.editor
    if (!ed) throw new Error('__aidocs.editor missing')
    const blocks: Array<{ type: string; text: string; attrs: Record<string, unknown> }> = []
    for (let i = 0; i < ed.state.doc.childCount; i++) {
      const ch = ed.state.doc.child(i)
      blocks.push({ type: ch.type.name, text: ch.textContent, attrs: ch.attrs })
    }
    const sel = ed.state.selection
    const selectedText = sel.empty ? '' : ed.state.doc.textBetween(sel.from, sel.to, '\n')
    const head = sel.$head
    return {
      blocks,
      from: sel.from,
      to: sel.to,
      empty: sel.empty,
      selectedText,
      headText: head.parent.textContent,
      headOffset: head.parentOffset,
      fullText: ed.state.doc.textContent,
    }
  })
}

async function placeCaretInWord(editor: Page, needle: string, offsetInside = 0): Promise<number> {
  return editor.evaluate(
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
      if (caret < 0) throw new Error(`Word "${target}" not found`)
      ed.commands.focus()
      ed.commands.setTextSelection(caret)
      return caret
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
    if (!found) throw new Error(`Word "${target}" not found`)
    ed.commands.focus()
    ed.commands.setTextSelection(found)
    return found
  }, needle)
}

async function clickRibbonTab(editor: Page, label: string): Promise<void> {
  const tab = editor
    .locator('.ribbon-tabs button')
    .filter({ hasText: new RegExp(`^${label}$`, 'i') })
    .first()
  await tab.click()
}

test.describe('Phase 2A Real-Machine E2E Verification: Docs', () => {
  // =========================================================================
  // GROUP 1A: Save As on Ctrl+S for untitled doc, filters, dotx & txt export, F12
  // =========================================================================
  test('G1A: untitled Ctrl+S -> showSaveDialog, filters, dotx & txt export, F12 (C-H3/E-M7/C-H5/C-M1)', async () => {
    test.setTimeout(120_000)
    const subDir = join(TMP_DIR, 'g1a-save-dir')
    mkdirSync(subDir, { recursive: true })
    const beforeFiles = new Set(readdirSync(subDir))
    const dotxPath = join(subDir, 'exported-template.dotx')
    const txtPath = join(subDir, 'exported-plain.txt')

    const { launched, editor } = await launchDocs({ lang: 'en', saveDir: subDir })
    try {
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await editor.keyboard.type('Hello Phase Two Export', { delay: 10 })
      await editor.waitForTimeout(300)

      // 1) Ctrl+S with canceled save dialog -> must call showSaveDialog and NOT silently write to disk
      await setNextSavePath(launched.app, undefined)
      await editor.keyboard.press('Control+s')
      await expect
        .poll(async () => (await getCapturedDialogs(launched.app)).saveCalls.length, POLL)
        .toBeGreaterThanOrEqual(1)

      const firstSaveCall = (await getCapturedDialogs(launched.app)).saveCalls[0]!
      const filesAfterCanceledSave = readdirSync(subDir).filter((f) => !beforeFiles.has(f))
      const filterExts = (firstSaveCall.filters ?? []).flatMap((f) => f.extensions)

      // 2) Ctrl+S exporting .dotx
      await clearCapturedDialogs(launched.app)
      await setNextSavePath(launched.app, dotxPath)
      await editor.keyboard.press('Control+s')
      await expect.poll(() => existsSync(dotxPath) && statSync(dotxPath).size > 0, POLL).toBe(true)

      const dotxZip = await JSZip.loadAsync(readFileSync(dotxPath))
      const dotxContentTypes = (await dotxZip.file('[Content_Types].xml')?.async('string')) ?? ''
      const dotxWordInfo = runWordComInspect(dotxPath)

      // 3) F12 (Save As) exporting .txt
      await clearCapturedDialogs(launched.app)
      await setNextSavePath(launched.app, txtPath)
      await docPage.focus()
      await editor.keyboard.press('F12')
      await expect
        .poll(async () => (await getCapturedDialogs(launched.app)).saveCalls.length, POLL)
        .toBeGreaterThanOrEqual(1)
      await expect.poll(() => existsSync(txtPath) && statSync(txtPath).size > 0, POLL).toBe(true)
      const txtContent = readFileSync(txtPath, 'utf8')

      const data = {
        ctrlSDefaultPath: firstSaveCall.defaultPath,
        defaultPathInsideSaveDir: Boolean(
          firstSaveCall.defaultPath &&
          firstSaveCall.defaultPath.toLowerCase().startsWith(subDir.toLowerCase()),
        ),
        silentDiskWriteHappened: filesAfterCanceledSave.length > 0,
        filterExts,
        hasAllExpectedExts: ['docx', 'dotx', 'pdf', 'html', 'md', 'txt'].every((e) =>
          filterExts.includes(e),
        ),
        dotxHasTemplateContentType: dotxContentTypes.includes('wordprocessingml.template.main+xml'),
        dotxWordParas: dotxWordInfo.paragraphs,
        f12TriggeredSaveDialog: (await getCapturedDialogs(launched.app)).saveCalls.length >= 1,
        txtContent: txtContent.trim(),
      }
      recordResult('G1A_save_and_export', data)

      expect(data.silentDiskWriteHappened).toBe(false)
      expect(data.defaultPathInsideSaveDir).toBe(true)
      expect(data.hasAllExpectedExts).toBe(true)
      expect(data.dotxHasTemplateContentType).toBe(true)
      expect((dotxWordInfo.paragraphs as string[]).join(' ')).toContain('Hello Phase Two Export')
      expect(data.f12TriggeredSaveDialog).toBe(true)
      expect(data.txtContent).toContain('Hello Phase Two Export')
    } finally {
      await closeAndSaveVideo(launched, 'g1a')
    }
  })

  // =========================================================================
  // GROUP 1B: F12 family + Ctrl+Shift+S -> Styles pane (NOT Save As)
  // =========================================================================
  test('G1B: Shift+F12 (Save), Ctrl+F12 (Open), Ctrl+Shift+F12 (Print), Ctrl+Shift+S (Styles pane) (C-M1/C-M2)', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs({ lang: 'en' })
    try {
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await editor.keyboard.type('Shortcut test', { delay: 10 })
      await editor.waitForTimeout(200)

      // Shift+F12 -> Save (untitled -> triggers showSaveDialog)
      await clearCapturedDialogs(launched.app)
      await setNextSavePath(launched.app, undefined)
      await editor.keyboard.press('Shift+F12')
      await expect
        .poll(async () => (await getCapturedDialogs(launched.app)).saveCalls.length, POLL)
        .toBeGreaterThanOrEqual(1)
      const shiftF12Saved = (await getCapturedDialogs(launched.app)).saveCalls.length

      // Ctrl+F12 -> Open (triggers showOpenDialog)
      await clearCapturedDialogs(launched.app)
      await docPage.focus()
      await editor.keyboard.press('Control+F12')
      await expect
        .poll(async () => (await getCapturedDialogs(launched.app)).openCalls.length, POLL)
        .toBeGreaterThanOrEqual(1)
      const ctrlF12Opened = (await getCapturedDialogs(launched.app)).openCalls.length

      // Ctrl+Shift+S -> opens Styles pane and does NOT trigger Save As
      await clearCapturedDialogs(launched.app)
      await docPage.focus()
      await editor.keyboard.press('Control+Shift+s')
      await expect(editor.locator('.styles-pane')).toBeVisible(POLL)
      await editor.waitForTimeout(300)
      const stylesPaneOpen = await editor.locator('.styles-pane').isVisible()
      const saveCallsOnCtrlShiftS = (await getCapturedDialogs(launched.app)).saveCalls.length
      // Close styles pane
      await editor.locator('.styles-pane .nav-pane-close').click()

      // Ctrl+Shift+F12 -> Print dialog
      await docPage.focus()
      await editor.keyboard.press('Control+Shift+F12')
      await expect(editor.locator('.print-dialog')).toBeVisible(POLL)
      const printDialogOpen = await editor.locator('.print-dialog').isVisible()
      await editor.keyboard.press('Escape')

      const data = {
        shiftF12Saved,
        ctrlF12Opened,
        stylesPaneOpen,
        saveCallsOnCtrlShiftS,
        printDialogOpen,
      }
      recordResult('G1B_f12_and_styles', data)

      expect(shiftF12Saved).toBeGreaterThanOrEqual(1)
      expect(ctrlF12Opened).toBeGreaterThanOrEqual(1)
      expect(stylesPaneOpen).toBe(true)
      expect(saveCallsOnCtrlShiftS).toBe(0)
      expect(printDialogOpen).toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'g1b')
    }
  })

  // =========================================================================
  // GROUP 1C: Dirty doc close prompt contains filename (en & zh) (C-M11)
  // =========================================================================
  test('G1C: closing dirty doc triggers prompt with filename (en & zh) (C-M11)', async () => {
    test.setTimeout(120_000)

    // Test zh first
    const { launched: lZh, editor: eZh } = await launchDocs({ lang: 'zh', msgResponse: 1 })
    let zhMsg: string
    let zhDetail: string
    try {
      await eZh.locator('.doc-page[contenteditable="true"]').click()
      await eZh.keyboard.type('未保存测试', { delay: 10 })
      await eZh.waitForTimeout(300)
      await clearCapturedDialogs(lZh.app)
      // Trigger close on the active dirty Docs tab via tab close button (same closeTab guard as Ctrl+W/Ctrl+F4)
      await lZh.page.locator('.tab-close').last().click()
      await expect
        .poll(async () => (await getCapturedDialogs(lZh.app)).msgBoxCalls.length, POLL)
        .toBeGreaterThanOrEqual(1)
      const call = (await getCapturedDialogs(lZh.app)).msgBoxCalls[0]!
      zhMsg = call.message ?? ''
      zhDetail = call.detail ?? ''
    } finally {
      await closeAndSaveVideo(lZh, 'g1c-zh')
    }

    // Test en via tab close button
    const { launched: lEn, editor: eEn } = await launchDocs({ lang: 'en', msgResponse: 1 })
    let enMsg: string
    let enDetail: string
    try {
      await eEn.locator('.doc-page[contenteditable="true"]').click()
      await eEn.keyboard.type('Unsaved change test', { delay: 10 })
      await eEn.waitForTimeout(300)
      await clearCapturedDialogs(lEn.app)
      await lEn.page.locator('.tab-close').last().click()
      await expect
        .poll(async () => (await getCapturedDialogs(lEn.app)).msgBoxCalls.length, POLL)
        .toBeGreaterThanOrEqual(1)
      const call = (await getCapturedDialogs(lEn.app)).msgBoxCalls[0]!
      enMsg = call.message ?? ''
      enDetail = call.detail ?? ''
    } finally {
      await closeAndSaveVideo(lEn, 'g1c-en')
    }

    const data = {
      zhMsg,
      zhDetail,
      zhHasDocName: /文档\s*1|未命名/.test(`${zhMsg} ${zhDetail}`),
      enMsg,
      enDetail,
      enHasDocName: /Document\s*1|Untitled/i.test(`${enMsg} ${enDetail}`),
    }
    recordResult('G1C_close_prompt', data)

    expect(data.zhHasDocName).toBe(true)
    expect(data.enHasDocName).toBe(true)
  })

  // =========================================================================
  // GROUP 2A: Ctrl+ArrowDown/Up & Ctrl+Shift+ArrowDown/Up + Smart Cut & Paste (E-H1, E-H2)
  // =========================================================================
  test('G2A: Ctrl+Up/Down paragraph nav & Smart Cut/Paste (E-H1, E-H2)', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs({ lang: 'en' })
    try {
      // --- E-H1: Ctrl+ArrowDown / Ctrl+ArrowUp / Ctrl+Shift+ArrowDown / Ctrl+Shift+ArrowUp ---
      await setDocParagraphs(editor, [
        'First paragraph text',
        'Second paragraph text',
        'Third paragraph text',
      ])
      await placeCaretInWord(editor, 'paragraph', 0) // middle of P1
      await editor.keyboard.press('Control+ArrowDown')
      const afterDown = await getDocState(editor)

      // Move inside P2, Ctrl+Up -> start of P2, second Ctrl+Up -> start of P1
      await placeCaretInWord(editor, 'Second', 4)
      await editor.keyboard.press('Control+ArrowUp')
      const afterUp1 = await getDocState(editor)
      await editor.keyboard.press('Control+ArrowUp')
      const afterUp2 = await getDocState(editor)

      // Ctrl+Shift+ArrowDown from start of P1 extends selection to start of P2
      await editor.keyboard.press('Control+Shift+ArrowDown')
      const afterShiftDown = await getDocState(editor)

      // Ctrl+Shift+ArrowUp from start of P2 collapses/extends back toward P1
      await placeCaretInWord(editor, 'Third', 0)
      await editor.keyboard.press('Control+Shift+ArrowUp')
      const afterShiftUp = await getDocState(editor)

      // --- E-H2: Smart Cut & Paste (no OS clipboard touched!) ---
      await setDocParagraphs(editor, ['Alpha beta gamma'])
      await selectWordInEditor(editor, 'beta')
      await editor.keyboard.press('Delete')
      const afterDeleteBeta = (await getDocState(editor)).blocks[0]!.text

      await setDocParagraphs(editor, ['Alpha beta gamma'])
      await selectWordInEditor(editor, 'beta')
      await editor.keyboard.press('Backspace')
      const afterBackspaceBeta = (await getDocState(editor)).blocks[0]!.text

      // Synthetic paste of "beta" right before "Third"
      await setDocParagraphs(editor, ['Third one'])
      await placeCaretInWord(editor, 'Third', 0)
      await editor.evaluate(() => {
        const dom = (window as unknown as AidocsWindow).__aidocs?.editor?.view.dom
        if (!dom) throw new Error('editor dom missing')
        const dt = new DataTransfer()
        dt.setData('text/plain', 'beta')
        const ev = new ClipboardEvent('paste', {
          clipboardData: dt,
          bubbles: true,
          cancelable: true,
        })
        dom.dispatchEvent(ev)
      })
      await editor.waitForTimeout(150)
      const afterPasteBeforeThird = (await getDocState(editor)).blocks[0]!.text

      const data = {
        afterDown: { headText: afterDown.headText, headOffset: afterDown.headOffset },
        afterUp1: { headText: afterUp1.headText, headOffset: afterUp1.headOffset },
        afterUp2: { headText: afterUp2.headText, headOffset: afterUp2.headOffset },
        afterShiftDown: {
          selectedText: afterShiftDown.selectedText,
          from: afterShiftDown.from,
          to: afterShiftDown.to,
        },
        afterShiftUp: {
          selectedText: afterShiftUp.selectedText,
          from: afterShiftUp.from,
          to: afterShiftUp.to,
        },
        afterDeleteBeta,
        afterBackspaceBeta,
        afterPasteBeforeThird,
      }
      recordResult('G2A_para_nav_smart_paste', data)

      expect(afterDown.headText).toBe('Second paragraph text')
      expect(afterDown.headOffset).toBe(0)
      expect(afterUp1.headText).toBe('Second paragraph text')
      expect(afterUp1.headOffset).toBe(0)
      expect(afterUp2.headText).toBe('First paragraph text')
      expect(afterUp2.headOffset).toBe(0)
      expect(afterShiftDown.selectedText).toContain('First paragraph text')
      expect(afterShiftUp.selectedText).toContain('Second paragraph text')
      expect(afterDeleteBeta).toBe('Alpha gamma')
      expect(afterBackspaceBeta).toBe('Alpha gamma')
      expect(afterPasteBeforeThird).toBe('beta Third one')
    } finally {
      await closeAndSaveVideo(launched, 'g2a')
    }
  })

  // =========================================================================
  // GROUP 2B: AutoCorrect & Capitalize, Undo Grouping, Repeat (F4 / Alt+Enter), Redo (Alt+Shift+Backspace)
  // =========================================================================
  test('G2B: AutoCorrect/Capitalize, Action Undo, F4/Alt+Enter Repeat, Alt+Shift+Backspace Redo (E-M1..E-M5)', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs({ lang: 'en' })
    try {
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.click()

      // --- E-M1 & E-M2: AutoCorrect & Capitalize ---
      // Para 0: "so teh " -> "So the " (mid-sentence teh -> the, sentence start capitalized)
      await editor.keyboard.type('so teh ', { delay: 15 })
      await editor.keyboard.press('Enter')
      // Para 1: "so i " -> "So I "
      await editor.keyboard.type('so i ', { delay: 15 })
      await editor.keyboard.press('Enter')
      // Para 2: "hello. world " -> "Hello. World "
      await editor.keyboard.type('hello. world ', { delay: 15 })
      await editor.keyboard.press('Enter')
      // Para 3: "Mr. smith " -> "Mr. smith " (abbreviation exception!)
      await editor.keyboard.type('Mr. smith ', { delay: 15 })
      await editor.waitForTimeout(200)
      const acState = await getDocState(editor)
      const acParas = acState.blocks.map((b) => b.text)

      // --- E-M3 & E-M5: Action-based Undo & Alt+Shift+Backspace Redo ---
      await setDocParagraphs(editor, [''])
      await docPage.click()
      await editor.keyboard.type('Hello', { delay: 15 })
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('world', { delay: 15 })
      await editor.waitForTimeout(150)
      const beforeUndo = (await getDocState(editor)).blocks.map((b) => b.text)

      await editor.keyboard.press('Control+z')
      await editor.waitForTimeout(150)
      const afterSingleUndo = (await getDocState(editor)).blocks.map((b) => b.text)

      await editor.keyboard.press('Alt+Shift+Backspace')
      await editor.waitForTimeout(150)
      const afterAltShiftBsRedo = (await getDocState(editor)).blocks.map((b) => b.text)

      // --- E-M4 & E-M5: Repeat typing & formatting via F4 and Alt+Enter ---
      await setDocParagraphs(editor, [''])
      await docPage.click()
      await editor.keyboard.type('abc', { delay: 15 })
      await editor.keyboard.press('F4')
      await editor.waitForTimeout(100)
      const afterF4Typing = (await getDocState(editor)).blocks[0]!.text
      await editor.keyboard.press('Alt+Enter')
      await editor.waitForTimeout(100)
      const afterAltEnterTyping = (await getDocState(editor)).blocks[0]!.text

      // Repeat formatting: Ctrl+E on para 0, move to para 1, press F4 -> para 1 centered
      await setDocParagraphs(editor, ['Para One', 'Para Two', 'Para Three'])
      await placeCaretInWord(editor, 'One', 0)
      await editor.keyboard.press('Control+e')
      await editor.waitForTimeout(100)
      await placeCaretInWord(editor, 'Two', 0)
      await editor.keyboard.press('F4')
      await editor.waitForTimeout(100)
      const p2AlignAfterF4 = (await getDocState(editor)).blocks[1]!.attrs.align

      // Repeat formatting via Alt+Enter: Ctrl+Alt+1 on para 0, move to para 2, press Alt+Enter -> Heading 1
      await placeCaretInWord(editor, 'One', 0)
      await editor.keyboard.press('Control+Alt+1')
      await editor.waitForTimeout(100)
      await placeCaretInWord(editor, 'Three', 0)
      await editor.keyboard.press('Alt+Enter')
      await editor.waitForTimeout(100)
      const p3BlockAfterAltEnter = (await getDocState(editor)).blocks[2]!

      const data = {
        acParas,
        beforeUndo,
        afterSingleUndo,
        afterAltShiftBsRedo,
        afterF4Typing,
        afterAltEnterTyping,
        p2AlignAfterF4,
        p3TypeAfterAltEnter: p3BlockAfterAltEnter.type,
        p3LevelAfterAltEnter: p3BlockAfterAltEnter.attrs.level,
      }
      recordResult('G2B_autocorrect_undo_repeat', data)

      expect(acParas[0]).toBe('So the ')
      expect(acParas[1]).toBe('So I ')
      expect(acParas[2]).toBe('Hello. World ')
      expect(acParas[3]).toBe('Mr. smith ')
      expect(afterSingleUndo).toEqual(['Hello', ''])
      expect(afterAltShiftBsRedo).toEqual(['Hello', 'world'])
      expect(afterF4Typing).toBe('abcabc')
      expect(afterAltEnterTyping).toBe('abcabcabc')
      expect(p2AlignAfterF4).toBe('center')
      expect(p3BlockAfterAltEnter.type).toBe('docHeading')
      expect(p3BlockAfterAltEnter.attrs.level).toBe(1)
    } finally {
      await closeAndSaveVideo(launched, 'g2b')
    }
  })

  // =========================================================================
  // GROUP 2C: Ctrl+Backspace/Delete, Footnote/Endnote inline, Shift+F3, Shift+End, F8, Ctrl+Shift+N
  // =========================================================================
  test('G2C: word delete, inline footnote/endnote, Shift+F3, Shift+End, F8, Ctrl+Shift+N (E-M6/M9/M10/M12-14)', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs({ lang: 'en' })
    try {
      // --- E-M6: Ctrl+Backspace & Ctrl+Delete word deletion boundaries ---
      const sample = 'Alpha beta gamma delta. Second'
      const runDelCase = async (offset: number, key: 'Control+Backspace' | 'Control+Delete') => {
        await setDocParagraphs(editor, [sample])
        await editor.evaluate((pos) => {
          const ed = (window as unknown as AidocsWindow).__aidocs!.editor
          ed.commands.focus()
          ed.commands.setTextSelection(1 + pos)
        }, offset)
        await editor.keyboard.press(key)
        await editor.waitForTimeout(80)
        return (await getDocState(editor)).blocks[0]!.text
      }
      const d04 = await runDelCase(10, 'Control+Backspace') // "Alpha beta| gamma..." -> "Alpha gamma..."
      const d05 = await runDelCase(11, 'Control+Backspace') // "Alpha beta |gamma..." -> "Alpha gamma..."
      const d06 = await runDelCase(8, 'Control+Backspace') // "Alpha be|ta gamma..." -> "Alpha ta gamma..."
      const d10 = await runDelCase(23, 'Control+Backspace') // "...delta.| Second" -> "...delta Second"
      const d07 = await runDelCase(6, 'Control+Delete') // "Alpha |beta gamma..." -> "Alpha gamma..."
      const d08 = await runDelCase(8, 'Control+Delete') // "Alpha be|ta gamma..." -> "Alpha be gamma..."
      const d09 = await runDelCase(10, 'Control+Delete') // "Alpha beta| gamma..." -> "Alpha beta delta..."
      const d18 = await runDelCase(22, 'Control+Delete') // "...delta|. Second" -> "...deltaSecond"

      // --- E-M10: Shift+F3 collapsed caret inside "be|ta" ---
      await setDocParagraphs(editor, ['Alpha beta gamma'])
      await placeCaretInWord(editor, 'beta', 2)
      await editor.keyboard.press('Shift+F3')
      const case1 = (await getDocState(editor)).blocks[0]!.text
      await editor.keyboard.press('Shift+F3')
      const case2 = (await getDocState(editor)).blocks[0]!.text
      await editor.keyboard.press('Shift+F3')
      const case3 = (await getDocState(editor)).blocks[0]!.text

      // --- E-M12 & E-M13: Shift+End, F8x2 (word + trailing space), F8x4 (para with boundary) ---
      await setDocParagraphs(editor, ['Alpha beta gamma', 'Second para'])
      await placeCaretInWord(editor, 'Alpha', 0)
      await editor.keyboard.press('Shift+End')
      const shiftEndState = await getDocState(editor)
      // para 1 is 16 chars -> positions 1..17; crossing boundary means to >= 18
      const shiftEndCrossesBoundary = shiftEndState.to > 17

      // Reset extend mode via Esc, place caret inside "be|ta"
      await editor.keyboard.press('Escape')
      await placeCaretInWord(editor, 'beta', 2)
      await editor.keyboard.press('F8')
      await editor.keyboard.press('F8')
      const f8x2Text = (await getDocState(editor)).selectedText
      await editor.keyboard.press('F8')
      await editor.keyboard.press('F8')
      const f8x4State = await getDocState(editor)
      const f8x4CrossesBoundary = f8x4State.from === 1 && f8x4State.to > 17
      await editor.keyboard.press('Escape')

      // --- E-M14: Ctrl+Shift+N on bulleted paragraph converts back to docParagraph ---
      await setDocParagraphs(editor, ['Bullet item'])
      await placeCaretInWord(editor, 'Bullet', 0)
      await editor.keyboard.press('Control+Shift+L')
      await editor.waitForTimeout(150)
      const beforeCtrlShiftN = (await getDocState(editor)).blocks[0]!.type
      await editor.keyboard.press('Control+Shift+N')
      await editor.waitForTimeout(150)
      const afterCtrlShiftN = (await getDocState(editor)).blocks[0]!.type

      // --- E-M9 / S-M1: Ctrl+Alt+F and Ctrl+Alt+D insert footnote/endnote inline & focus InlineNoteEditor with NO modal ---
      await setDocParagraphs(editor, ['Body text for notes'])
      await placeCaretInWord(editor, 'notes', 5)
      await editor.keyboard.press('Control+Alt+f')
      await expect(editor.locator('.inline-note-editor-wrap .inline-note-surface')).toBeVisible(
        POLL,
      )
      const fnModalCount = await editor.locator('.modal, .modal-backdrop, [role="dialog"]').count()
      const fnFocused = await editor.evaluate(
        () => document.activeElement?.classList.contains('inline-note-surface') ?? false,
      )
      await editor.keyboard.type('My inline footnote', { delay: 10 })
      await editor.keyboard.press('Escape')
      await editor.waitForTimeout(200)

      // Now insert Endnote via Ctrl+Alt+D
      await placeCaretInWord(editor, 'Body', 4)
      await editor.keyboard.press('Control+Alt+d')
      await expect(editor.locator('.inline-note-editor-wrap .inline-note-surface')).toBeVisible(
        POLL,
      )
      const enModalCount = await editor.locator('.modal, .modal-backdrop, [role="dialog"]').count()
      const enFocused = await editor.evaluate(
        () => document.activeElement?.classList.contains('inline-note-surface') ?? false,
      )
      await editor.keyboard.type('My inline endnote', { delay: 10 })
      await editor.keyboard.press('Escape')
      await editor.waitForTimeout(200)

      const noteRefKinds = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs!.editor
        const kinds: string[] = []
        ed.state.doc.descendants((n) => {
          if (n.type.name === 'docNoteRef') kinds.push(String(n.attrs.kind))
        })
        return kinds
      })

      const data = {
        wordDel: { d04, d05, d06, d10, d07, d08, d09, d18 },
        shiftF3: { case1, case2, case3 },
        shiftEnd: {
          from: shiftEndState.from,
          to: shiftEndState.to,
          crossesBoundary: shiftEndCrossesBoundary,
        },
        f8x2Text,
        f8x4: { from: f8x4State.from, to: f8x4State.to, crossesBoundary: f8x4CrossesBoundary },
        ctrlShiftN: { before: beforeCtrlShiftN, after: afterCtrlShiftN },
        footnote: { modalCount: fnModalCount, focused: fnFocused },
        endnote: { modalCount: enModalCount, focused: enFocused },
        noteRefKinds,
      }
      recordResult('G2C_editing_suite', data)

      expect(d04).toBe('Alpha gamma delta. Second')
      expect(d05).toBe('Alpha gamma delta. Second')
      expect(d06).toBe('Alpha ta gamma delta. Second')
      expect(d10).toBe('Alpha beta gamma delta Second')
      expect(d07).toBe('Alpha gamma delta. Second')
      expect(d08).toBe('Alpha be gamma delta. Second')
      expect(d09).toBe('Alpha beta delta. Second')
      expect(d18).toBe('Alpha beta gamma deltaSecond')

      expect(case1).toBe('Alpha Beta gamma')
      expect(case2).toBe('Alpha BETA gamma')
      expect(case3).toBe('Alpha beta gamma')

      expect(shiftEndCrossesBoundary).toBe(true)
      expect(f8x2Text).toBe('beta ')
      expect(f8x4CrossesBoundary).toBe(true)

      expect(beforeCtrlShiftN).toBe('docListItem')
      expect(afterCtrlShiftN).toBe('docParagraph')

      expect(fnModalCount).toBe(0)
      expect(fnFocused).toBe(true)
      expect(enModalCount).toBe(0)
      expect(enFocused).toBe(true)
      expect(noteRefKinds).toContain('footnote')
      expect(noteRefKinds).toContain('endnote')
    } finally {
      await closeAndSaveVideo(launched, 'g2c')
    }
  })

  // =========================================================================
  // GROUP 3A: zh Blank Defaults via Word COM + Ctrl+M / Ctrl+T step (S-M17..21, S-M2/M3)
  // =========================================================================
  test('G3A: zh blank defaults (Word COM) & Ctrl+M / Ctrl+T 21pt steps (S-M17..21, S-M2/M3)', async () => {
    test.setTimeout(120_000)
    const zhBlankPath = join(TMP_DIR, 'zh-blank-defaults.docx')
    const { launched, editor } = await launchDocs({ lang: 'zh', savePath: zhBlankPath })
    try {
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.click()
      await editor.waitForTimeout(200)

      // Save pristine blank doc via F12 (Save As)
      await editor.keyboard.press('F12')
      await expect
        .poll(() => existsSync(zhBlankPath) && statSync(zhBlankPath).size > 0, POLL)
        .toBe(true)

      const wordInfo = runWordComInspect(zhBlankPath)
      const zip = await JSZip.loadAsync(readFileSync(zhBlankPath))
      const stylesXml = (await zip.file('word/styles.xml')?.async('string')) ?? ''
      const themeXml = (await zip.file('word/theme/theme1.xml')?.async('string')) ?? ''
      const settingsXml = (await zip.file('word/settings.xml')?.async('string')) ?? ''

      // Test Ctrl+M & Ctrl+T in this zh doc
      await setDocParagraphs(editor, ['缩进测试一', '悬挂缩进测试二'])
      await placeCaretInWord(editor, '缩进测试一', 0)
      await editor.keyboard.press('Control+m')
      await editor.waitForTimeout(100)
      const ctrlM1 = (await getDocState(editor)).blocks[0]!.attrs.indentLeft
      await editor.keyboard.press('Control+m')
      await editor.waitForTimeout(100)
      const ctrlM2 = (await getDocState(editor)).blocks[0]!.attrs.indentLeft

      await placeCaretInWord(editor, '悬挂缩进测试二', 0)
      await editor.keyboard.press('Control+t')
      await editor.keyboard.press('Control+t')
      await editor.waitForTimeout(100)
      const p2Attrs = (await getDocState(editor)).blocks[1]!.attrs

      const h1Xml =
        stylesXml.match(/<w:style[^>]*w:styleId="Heading1"[\s\S]*?<\/w:style>/)?.[0] ?? ''
      const data = {
        wordInfo,
        xmlChecks: {
          hasMinorEastAsia: stylesXml.includes('w:eastAsiaTheme="minorEastAsia"'),
          themeHasDengXian: themeXml.includes('<a:ea typeface="DengXian"/>'),
          h1Accent1: h1Xml.includes('w:themeColor="accent1"'),
          h1NoBold: !h1Xml.includes('<w:b/>'),
          h1Sz48: h1Xml.includes('w:sz w:val="48"'),
          defaultTabStop420Xml: settingsXml.includes('w:defaultTabStop w:val="420"'),
        },
        ctrlM1,
        ctrlM2,
        ctrlTx2Left: p2Attrs.indentLeft,
        ctrlTx2FirstLine: p2Attrs.indentFirstLine,
      }
      recordResult('G3A_zh_defaults_and_indent', data)

      const normal = wordInfo.normal as Record<string, unknown>
      const h1 = wordInfo.heading1 as Record<string, unknown>
      const margins = wordInfo.margins as Record<string, unknown>

      expect(String(normal.fontNameFarEast)).toMatch(/等线|DengXian|\+中文正文|\+Body Asian/i)
      expect(String(wordInfo.themeMinorEastAsia ?? '')).toMatch(/等线|DengXian/i)
      expect(data.xmlChecks.hasMinorEastAsia).toBe(true)
      expect(data.xmlChecks.themeHasDengXian).toBe(true)
      expect(h1.fontSize).toBe(24)
      expect(h1.bold).toBe(0)
      expect(data.xmlChecks.h1Accent1).toBe(true)
      expect(wordInfo.defaultTabStopTwips).toBe(420)
      expect(margins.leftTwips).toBe(1800)
      expect(margins.rightTwips).toBe(1800)
      expect(ctrlM1).toBe(420)
      expect(ctrlM2).toBe(840)
      expect(p2Attrs.indentLeft).toBe(840)
      expect(p2Attrs.indentFirstLine).toBe(-840)
    } finally {
      await closeAndSaveVideo(launched, 'g3a')
    }
  })

  // =========================================================================
  // GROUP 3B: Case-preserving Replace All + Wildcard case-sensitive search (S-M9, S-M10)
  // =========================================================================
  test('G3B: Replace All case-matching & Wildcard case-sensitivity (S-M9, S-M10)', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs({ lang: 'en' })
    try {
      // S-M9: Case-insensitive Replace All cat -> dog
      await setDocParagraphs(editor, ['cat / Cat / CAT'])
      await editor.keyboard.press('Control+h')
      const findPanel = editor.locator('.find-panel')
      await expect(findPanel).toBeVisible(POLL)

      const inputs = findPanel.locator('input.find-input')
      await inputs.nth(0).fill('cat')
      await inputs.nth(1).fill('dog')
      await editor.waitForTimeout(200)
      await findPanel
        .locator('button.find-action')
        .filter({ hasText: /Replace All/i })
        .click()
      await editor.waitForTimeout(200)
      const afterReplaceAll = (await getDocState(editor)).blocks[0]!.text
      await editor.keyboard.press('Escape')

      // S-M10: Wildcard search <[Cc]at> must NOT match CAT
      await setDocParagraphs(editor, ['cat Cat CAT concat'])
      await editor.keyboard.press('Control+f')
      await expect(findPanel).toBeVisible(POLL)
      // Click wildcard toggle button (*?)
      const wildcardBtn = findPanel
        .locator('.find-options button')
        .filter({ hasText: '*?' })
        .first()
      await wildcardBtn.click()
      await findPanel.locator('input.find-input').first().fill('<[Cc]at>')
      await editor.waitForTimeout(300)
      const countText = (await findPanel.locator('.find-count').textContent())?.trim() ?? ''

      const data = { afterReplaceAll, wildcardCountText: countText }
      recordResult('G3B_find_replace', data)

      expect(afterReplaceAll).toBe('dog / Dog / DOG')
      expect(countText).toMatch(/1\s*\/\s*2|2\b/)
      expect(countText).not.toMatch(/\/\s*3/)
    } finally {
      await closeAndSaveVideo(launched, 'g3b')
    }
  })

  // =========================================================================
  // GROUP 3C: ListBullet style, Align toggles, Distributed, Ctrl+Tab in table (S-M11..14)
  // =========================================================================
  test('G3C: Ctrl+Shift+L ListBullet, Ctrl+E/R/J toggle, Ctrl+Shift+J distribute, Ctrl+Tab in table (S-M11..14)', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs({ lang: 'en' })
    try {
      // Shell already has 2 tabs (Home + Docs). Record tab count & active tab title before Ctrl+Tab.
      const tabCountBefore = await launched.page.locator('[role="tab"], .tab-item, .tab').count()
      const activeTabBefore = await launched.page.evaluate(() => {
        const active = document.querySelector(
          '.tab.active .tab-title, .tab-item.active .tab-title, [role="tab"][aria-selected="true"]',
        )
        return active?.textContent?.trim() ?? ''
      })

      // S-M11: Ctrl+Shift+L -> ListBullet
      await setDocParagraphs(editor, ['Bullet style para', 'Align test para'])
      await placeCaretInWord(editor, 'Bullet', 0)
      await editor.keyboard.press('Control+Shift+L')
      await editor.waitForTimeout(150)
      const bulletBlock = (await getDocState(editor)).blocks[0]!

      // S-M12 & S-M13: Ctrl+E / Ctrl+R / Ctrl+J toggle + Ctrl+Shift+J distribute
      await placeCaretInWord(editor, 'Align', 0)
      await editor.keyboard.press('Control+e')
      const e1 = (await getDocState(editor)).blocks[1]!.attrs.align
      await editor.keyboard.press('Control+e')
      const e2 = (await getDocState(editor)).blocks[1]!.attrs.align

      await editor.keyboard.press('Control+r')
      const r1 = (await getDocState(editor)).blocks[1]!.attrs.align
      await editor.keyboard.press('Control+r')
      const r2 = (await getDocState(editor)).blocks[1]!.attrs.align

      await editor.keyboard.press('Control+j')
      const j1 = (await getDocState(editor)).blocks[1]!.attrs.align
      await editor.keyboard.press('Control+j')
      const j2 = (await getDocState(editor)).blocks[1]!.attrs.align

      await editor.keyboard.press('Control+Shift+J')
      const dist = (await getDocState(editor)).blocks[1]!.attrs.align

      // S-M14: Ctrl+Tab inside a table inserts \t and does NOT switch shell tab
      await setDocParagraphs(editor, [''])
      await clickRibbonTab(editor, 'Insert')
      await editor
        .locator('.ribbon-body button.rb-big')
        .filter({ hasText: /^Table$/i })
        .first()
        .click()
      const picker = editor.locator('.table-picker')
      await picker.waitFor({ state: 'visible' })
      await picker.locator('.table-picker-grid .table-cell').nth(11).click() // 2x2
      await expect(editor.locator('.doc-page table.doc-table').first()).toBeVisible(POLL)

      const cell0 = editor.locator('.doc-page table.doc-table td').first()
      await cell0.click()
      await editor.keyboard.type('Left', { delay: 10 })
      await editor.keyboard.press('Control+Tab')
      await editor.keyboard.type('Right', { delay: 10 })
      await editor.waitForTimeout(150)

      const cell0Text = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs!.editor
        let txt = ''
        ed.state.doc.descendants((n) => {
          if (!txt && (n.type.name === 'docTableCell' || n.type.name === 'docTableHeader')) {
            txt = n.textContent
            return false
          }
        })
        return txt
      })
      const activeTabAfter = await launched.page.evaluate(() => {
        const active = document.querySelector(
          '.tab.active .tab-title, .tab-item.active .tab-title, [role="tab"][aria-selected="true"]',
        )
        return active?.textContent?.trim() ?? ''
      })

      const data = {
        tabCountBefore,
        activeTabBefore,
        activeTabAfter,
        stayedOnDocsTab: activeTabAfter === activeTabBefore && activeTabBefore !== '',
        bulletType: bulletBlock.type,
        bulletStyleId: bulletBlock.attrs.styleId,
        aligns: { e1, e2, r1, r2, j1, j2, dist },
        cell0Text,
        hasTabInCell: cell0Text.includes('\t'),
      }
      recordResult('G3C_styles_align_ctrltab', data)

      expect(bulletBlock.type).toBe('docListItem')
      expect(bulletBlock.attrs.styleId).toBe('ListBullet')
      expect(e1).toBe('center')
      expect(e2).toBeNull()
      expect(r1).toBe('right')
      expect(r2).toBeNull()
      expect(j1).toBe('justify')
      expect(j2).toBeNull()
      expect(dist).toBe('distribute')
      expect(data.stayedOnDocsTab).toBe(true)
      expect(data.hasTabInCell).toBe(true)
      expect(cell0Text).toBe('Left\tRight')
    } finally {
      await closeAndSaveVideo(launched, 'g3c')
    }
  })

  // =========================================================================
  // GROUP 4A: Context menu Paragraph… no Ctrl+Alt+M + zh i18n checks (C-M12, C-M16, C-M17)
  // =========================================================================
  test('G4A: context menu Paragraph no Ctrl+Alt+M & zh Review/Print/Table i18n (C-M12, C-M16, C-M17)', async () => {
    test.setTimeout(120_000)

    // Check Context Menu in en
    const { launched: lEn, editor: eEn } = await launchDocs({ lang: 'en' })
    let paragraphMenuItemText: string
    try {
      await setDocParagraphs(eEn, ['Right click target text'])
      const box = await eEn.locator('.doc-page[contenteditable="true"] p').first().boundingBox()
      if (!box) throw new Error('paragraph box missing')
      await eEn.mouse.click(box.x + 20, box.y + box.height / 2, { button: 'right' })
      const menu = eEn.locator('[role="menu"]').first()
      await expect(menu).toBeVisible(POLL)
      const paraItem = menu
        .locator('[role="menuitem"]')
        .filter({ hasText: /Paragraph/i })
        .first()
      paragraphMenuItemText = ((await paraItem.textContent()) ?? '').trim()
      await eEn.keyboard.press('Escape')
    } finally {
      await closeAndSaveVideo(lEn, 'g4a-en')
    }

    // Check zh UI: Review Accessibility, PrintDialog, Table contextual tabs (表设计 / 表布局)
    const { launched: lZh, editor: eZh } = await launchDocs({ lang: 'zh' })
    let reviewA11yText: string
    let printDialogText: string
    let tableContextualTabs: string[]
    let tableLayoutRibbonText = ''
    try {
      // 1) Review tab (审阅)
      await clickRibbonTab(eZh, '审阅')
      await eZh.waitForTimeout(200)
      reviewA11yText = ((await eZh.locator('.ribbon-body').textContent()) ?? '').trim()

      // 2) Print dialog (Ctrl+P)
      await eZh.locator('.doc-page[contenteditable="true"]').click()
      await eZh.keyboard.press('Control+p')
      await expect(eZh.locator('.print-preview-pane')).toBeVisible(POLL)
      printDialogText = (
        (await eZh.locator('.modal, .print-dialog').first().textContent()) ?? ''
      ).trim()
      await eZh.keyboard.press('Escape')
      await eZh.waitForTimeout(200)

      // 3) Insert table and inspect contextual tabs + 表布局 labels
      await clickRibbonTab(eZh, '插入')
      await eZh
        .locator('.ribbon-body button.rb-big')
        .filter({ hasText: /^表格$/ })
        .first()
        .click()
      const picker = eZh.locator('.table-picker')
      await picker.waitFor({ state: 'visible' })
      await picker.locator('.table-picker-grid .table-cell').nth(11).click()
      await expect(eZh.locator('.doc-page table.doc-table').first()).toBeVisible(POLL)
      await eZh.locator('.doc-page table.doc-table td').first().click()
      await eZh.waitForTimeout(300)

      tableContextualTabs = await eZh.locator('.ribbon-tabs button').allInnerTexts()
      const layoutTab = eZh
        .locator('.ribbon-tabs button')
        .filter({ hasText: /^表布局$/ })
        .first()
      if (await layoutTab.isVisible().catch(() => false)) {
        await layoutTab.click()
        await eZh.waitForTimeout(200)
        tableLayoutRibbonText = ((await eZh.locator('.ribbon-body').textContent()) ?? '').trim()
      }
    } finally {
      await closeAndSaveVideo(lZh, 'g4a-zh')
    }

    const data = {
      paragraphMenuItemText,
      paragraphMenuHasCtrlAltM: /Ctrl\+Alt\+M/i.test(paragraphMenuItemText),
      reviewHasZhA11y:
        reviewA11yText.includes('辅助功能') && reviewA11yText.includes('检查辅助功能'),
      reviewHasEnA11y: /\bAccessibility\b/i.test(reviewA11yText),
      printHasZhLabels:
        printDialogText.includes('打印所选内容') &&
        printDialogText.includes('每版页数') &&
        printDialogText.includes('纸张大小') &&
        printDialogText.includes('页边距'),
      printSample: printDialogText.slice(0, 300),
      tableContextualTabs: tableContextualTabs.map((s) => s.trim()),
      hasTableDesignZh: tableContextualTabs.some((t) => t.trim() === '表设计'),
      hasTableLayoutZh: tableContextualTabs.some((t) => t.trim() === '表布局'),
      tableLayoutHasZhLabels:
        tableLayoutRibbonText.includes('自动调整') &&
        tableLayoutRibbonText.includes('重复标题行') &&
        tableLayoutRibbonText.includes('属性'),
    }
    recordResult('G4A_chrome_and_zh_i18n', data)

    expect(data.paragraphMenuHasCtrlAltM).toBe(false)
    expect(data.reviewHasZhA11y).toBe(true)
    expect(data.reviewHasEnA11y).toBe(false)
    expect(data.printHasZhLabels).toBe(true)
    expect(data.hasTableDesignZh).toBe(true)
    expect(data.hasTableLayoutZh).toBe(true)
    expect(data.tableLayoutHasZhLabels).toBe(true)
  })

  // =========================================================================
  // GROUP 4B: Multi-Level KeyTips (C-H2, C-M6, C-M7, C-M8)
  // =========================================================================
  test('G4B: KeyTips badges, Alt H R, Alt P J, Alt H B A, Alt N T I, Alt P O L, Esc step-back, zero leak', async () => {
    test.setTimeout(120_000)
    const { launched, editor } = await launchDocs({ lang: 'en' })
    try {
      await setDocParagraphs(editor, ['CleanDoc'])
      await placeCaretInWord(editor, 'CleanDoc', 8)

      const tapAlt = async () => {
        await editor.keyboard.press('Alt')
        await editor.waitForTimeout(150)
      }
      const getVisibleTips = async () =>
        editor.evaluate(() =>
          Array.from(document.querySelectorAll('.gs-keytip-badge'))
            .map((el) => el.getAttribute('data-keytip') ?? '')
            .filter(Boolean),
        )

      // 1) Alt -> root badges, then H -> Home control badges
      await tapAlt()
      const rootTips = await getVisibleTips()
      await editor.keyboard.press('h')
      await editor.waitForTimeout(150)
      const homeTips = await getVisibleTips()

      // Esc steps back to root, second Esc dismisses
      await editor.keyboard.press('Escape')
      await editor.waitForTimeout(120)
      const tipsAfterEsc1 = await getVisibleTips()
      await editor.keyboard.press('Escape')
      await editor.waitForTimeout(120)
      const tipsAfterEsc2 = await getVisibleTips()

      // 2) Alt H R -> opens Replace panel
      await tapAlt()
      await editor.keyboard.press('h')
      await editor.waitForTimeout(100)
      await editor.keyboard.press('r')
      await expect(editor.locator('.find-panel')).toBeVisible(POLL)
      const replaceInputsCount = await editor.locator('.find-panel input.find-input').count()
      await editor.keyboard.press('Escape')
      await editor.waitForTimeout(150)

      // 3) Alt P J -> opens Columns dropdown
      await editor.locator('.doc-page[contenteditable="true"]').focus()
      await tapAlt()
      await editor.keyboard.press('p')
      await editor.waitForTimeout(100)
      await editor.keyboard.press('j')
      await editor.waitForTimeout(200)
      const columnsMenuOpen = await editor
        .locator('.layout-menu, .rb-dropdown, .ribbon-dropdown')
        .filter({ hasText: /Two|Columns|One/i })
        .first()
        .isVisible()
        .catch(() => false)
      await editor.keyboard.press('Escape')
      await editor.waitForTimeout(150)

      // 4) Multi-level Alt H B -> Esc steps back & closes dropdown -> B -> A applies All Borders ('tblr')
      await editor.locator('.doc-page[contenteditable="true"]').focus()
      await tapAlt()
      await editor.keyboard.press('h')
      await editor.waitForTimeout(100)
      await editor.keyboard.press('b')
      await editor.waitForTimeout(150)
      const borderSubTips = await getVisibleTips()
      await editor.keyboard.press('Escape')
      await editor.waitForTimeout(150)
      const tipsAfterBorderEsc = await getVisibleTips()
      // Now back in home scope -> press B then A
      await editor.keyboard.press('b')
      await editor.waitForTimeout(120)
      await editor.keyboard.press('a')
      await editor.waitForTimeout(200)
      const paraBordersAfterAltHBA = (await getDocState(editor)).blocks[0]!.attrs.borders

      // 5) Multi-level Alt N T I -> opens Insert Table dialog
      await editor.locator('.doc-page[contenteditable="true"]').focus()
      await tapAlt()
      await editor.keyboard.press('n')
      await editor.waitForTimeout(100)
      await editor.keyboard.press('t')
      await editor.waitForTimeout(150)
      const tableMenuSubTips = await getVisibleTips()
      await editor.keyboard.press('i')
      await editor.waitForTimeout(250)
      const insertTableDialogOpen = await editor
        .locator('.modal, [role="dialog"]')
        .filter({ hasText: /Insert Table|Columns|Rows/i })
        .first()
        .isVisible()
        .catch(() => false)
      await editor.keyboard.press('Escape')
      await editor.waitForTimeout(150)

      // 6) Multi-level Alt P O L -> sets Landscape orientation
      await editor.locator('.doc-page[contenteditable="true"]').focus()
      const pageWidthBefore = await editor.evaluate(() => {
        const el = document.querySelector('.doc-page') as HTMLElement | null
        return el ? el.getBoundingClientRect().width : 0
      })
      await tapAlt()
      await editor.keyboard.press('p')
      await editor.waitForTimeout(100)
      await editor.keyboard.press('o')
      await editor.waitForTimeout(150)
      const orientSubTips = await getVisibleTips()
      await editor.keyboard.press('l')
      await editor.waitForTimeout(300)
      const pageWidthAfter = await editor.evaluate(() => {
        const el = document.querySelector('.doc-page') as HTMLElement | null
        return el ? el.getBoundingClientRect().width : 0
      })

      const docTextEnd = (await getDocState(editor)).blocks[0]!.text

      const expectedHomeTips = [
        '1',
        '2',
        '3',
        '4',
        'FF',
        'FS',
        'FC',
        'I',
        'H',
        'B',
        'L',
        'R',
        'FD',
        'FN',
        'PG',
        'FY',
      ]
      const missingHomeTips = expectedHomeTips.filter((t) => !homeTips.includes(t))

      const data = {
        rootTips,
        homeTips,
        missingHomeTips,
        esc1BackToRoot: tipsAfterEsc1.includes('H') && tipsAfterEsc1.includes('N'),
        esc2Dismissed: tipsAfterEsc2.length === 0,
        altHROpenedReplace: replaceInputsCount >= 2,
        altPJOpenedColumns: columnsMenuOpen,
        borderSubTips,
        borderEscBackToHome: tipsAfterBorderEsc.includes('1') && tipsAfterBorderEsc.includes('B'),
        paraBordersAfterAltHBA,
        tableMenuSubTips,
        altNTIOpenedInsertTableDialog: insertTableDialogOpen,
        orientSubTips,
        pageWidthBefore,
        pageWidthAfter,
        orientationChangedToLandscape: pageWidthAfter > pageWidthBefore + 50,
        docTextEnd,
        zeroLeakedLetters: docTextEnd === 'CleanDoc',
      }
      recordResult('G4B_keytips', data)

      expect(rootTips).toContain('H')
      expect(missingHomeTips).toEqual([])
      expect(data.esc1BackToRoot).toBe(true)
      expect(data.esc2Dismissed).toBe(true)
      expect(data.altHROpenedReplace).toBe(true)
      expect(data.altPJOpenedColumns).toBe(true)
      expect(borderSubTips).toContain('A')
      expect(data.borderEscBackToHome).toBe(true)
      expect(paraBordersAfterAltHBA).toBeTruthy()
      expect(tableMenuSubTips).toContain('I')
      expect(data.altNTIOpenedInsertTableDialog).toBe(true)
      expect(orientSubTips).toContain('L')
      expect(data.orientationChangedToLandscape).toBe(true)
      expect(data.zeroLeakedLetters).toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'g4b')
    }
  })
})
