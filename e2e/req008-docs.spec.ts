/**
 * REQ-008 Comprehensive Real Electron Playwright E2E Suite for Docs.
 *
 * Covers P0, P1, and P2 features end-to-end against the real built Electron
 * shell (`apps/shell`) + Docs WebContentsView (`apps/docs`):
 *   - Test 1: P0-01 nested table save round-trip, P0-08 RTF open & built-in
 *     templates, P2-02 offline WordNet Thesaurus.
 *   - Test 2: P0-09 Windows shortcuts, P0-13a AutoCorrect/AutoLink undo,
 *     P0-13b Format Painter char-only rule, P0-14 Table CellSelection drag +
 *     context menu Merge Cells, P0-06a zoomed horizontal Ruler tab stop.
 *   - Test 3: P1-01 MiniToolbar, P1-02 Alt KeyTips & F6 pane cycling,
 *     P1-03 QAT Undo dropdown & Alt+Q CommandSearchBox, P1-04 collapsed
 *     ribbon peek overlay & Group Dialog Launchers, P1-16 single-click Status
 *     Bar ZoomDialog, P0-16 PrintDialog left settings / right preview layout.
 *   - Test 4: P1-05..08 Table hover insert handle & ruler column markers,
 *     context menu Paste Options icon row & arrow-key navigation, InlineNoteEditor
 *     in-place footnote editing, FindPanel Format/Special filters, P2-01
 *     EditableSplitPane live dual ProseMirror sync, P2-06 StyleDialog &
 *     RevealFormattingDialog 4-layer inspector, P2-08 AccessibilityCheckerPane.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const SCREENSHOTS_DIR = resolve(__dirname, 'artifacts/req008-docs')
const POLL = { timeout: 15_000, intervals: [200, 400, 800] }
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

interface AidocsEditorLike {
  state: {
    doc: {
      content: { size: number }
      textContent: string
      textBetween: (from: number, to: number, blockSep?: string) => string
      resolve: (pos: number) => {
        parent: { type: { name: string }; attrs: Record<string, unknown>; textContent: string }
        depth: number
        node: (d: number) => { type: { name: string }; attrs: Record<string, unknown> }
      }
      descendants: (
        cb: (
          node: {
            isText: boolean
            text?: string
            type: { name: string }
            attrs: Record<string, unknown>
            marks: Array<{ type: { name: string }; attrs: Record<string, unknown> }>
          },
          pos: number,
        ) => boolean | void,
      ) => void
    }
    selection: {
      from: number
      to: number
      empty: boolean
      $anchorCell?: unknown
      $headCell?: unknown
    }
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
  }
  desktop?: {
    listTemplates: () => Promise<Array<{ name: string; thumbnail?: string }>>
  }
}

function ensureScreenshotDir(): void {
  mkdirSync(SCREENSHOTS_DIR, { recursive: true })
}

async function safeScreenshot(page: Page, filename: string): Promise<void> {
  await page
    .screenshot({
      path: join(SCREENSHOTS_DIR, filename),
      animations: 'disabled',
      timeout: 8_000,
    })
    .catch((err) => {
      console.log(`[screenshot skipped: ${filename}] ${String(err)}`)
    })
}

function attachDiagnostics(page: Page, label: string): string[] {
  const errors: string[] = []
  page.on('pageerror', (err) => {
    errors.push(`[${label} pageerror] ${err.message}`)
  })
  page.on('console', (msg) => {
    if (msg.type() === 'error') {
      errors.push(`[${label} console.error] ${msg.text()}`)
    }
  })
  return errors
}

async function openBlankDocsEditor(app: ElectronApplication, shellPage: Page): Promise<Page> {
  await shellPage.locator('.quick-card').first().click()
  const editor = await waitForPageWithUrl(app, '://docs/')
  await editor.locator('.doc-page[contenteditable="true"]').waitFor({ timeout: 20_000 })
  return editor
}

/** Build a valid OOXML .docx buffer containing a nested 2x2 table inside an outer 2x2 table. */
async function buildNestedTableDocx(): Promise<Buffer> {
  const nestedTbl =
    '<w:tbl>' +
    '<w:tblPr><w:tblW w:w="3600" w:type="dxa"/><w:tblBorders>' +
    '<w:top w:val="single" w:sz="4" w:space="0" w:color="888888"/>' +
    '<w:left w:val="single" w:sz="4" w:space="0" w:color="888888"/>' +
    '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="888888"/>' +
    '<w:right w:val="single" w:sz="4" w:space="0" w:color="888888"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="888888"/>' +
    '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="888888"/>' +
    '</w:tblBorders></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="1800"/></w:tblGrid>' +
    '<w:tr>' +
    '<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Nested One</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Nested Two</w:t></w:r></w:p></w:tc>' +
    '</w:tr>' +
    '<w:tr>' +
    '<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Nested Three</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Nested Four</w:t></w:r></w:p></w:tc>' +
    '</w:tr>' +
    '</w:tbl>'

  const outerTbl =
    '<w:tbl>' +
    '<w:tblPr><w:tblW w:w="8640" w:type="dxa"/><w:tblBorders>' +
    '<w:top w:val="single" w:sz="6" w:space="0" w:color="333333"/>' +
    '<w:left w:val="single" w:sz="6" w:space="0" w:color="333333"/>' +
    '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="333333"/>' +
    '<w:right w:val="single" w:sz="6" w:space="0" w:color="333333"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="666666"/>' +
    '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="666666"/>' +
    '</w:tblBorders></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="4320"/><w:gridCol w:w="4320"/></w:tblGrid>' +
    '<w:tr>' +
    `<w:tc><w:tcPr><w:tcW w:w="4320" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Outer A1</w:t></w:r></w:p>${nestedTbl}<w:p><w:r><w:t>After Nested</w:t></w:r></w:p></w:tc>` +
    '<w:tc><w:tcPr><w:tcW w:w="4320" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Outer A2</w:t></w:r></w:p></w:tc>' +
    '</w:tr>' +
    '<w:tr>' +
    '<w:tc><w:tcPr><w:tcW w:w="4320" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Outer B1</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:tcPr><w:tcW w:w="4320" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Outer B2</w:t></w:r></w:p></w:tc>' +
    '</w:tr>' +
    '</w:tbl>'

  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${W_NS}><w:body>${outerTbl}<w:p><w:r><w:t>Tail paragraph</w:t></w:r></w:p></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** Select the first occurrence of `needle` inside the ProseMirror document. */
async function selectWordInEditor(
  editor: Page,
  needle: string,
): Promise<{ from: number; to: number }> {
  const range = await editor.evaluate((target) => {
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
  return range
}

/** Place caret inside a word in the ProseMirror document. */
async function placeCaretInWord(editor: Page, needle: string, offsetInside = 2): Promise<void> {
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

/** Move caret to the end of the ProseMirror document cleanly. */
async function moveCaretToDocEnd(editor: Page): Promise<void> {
  await editor.evaluate(() => {
    const ed = (window as unknown as AidocsWindow).__aidocs?.editor
    if (!ed) throw new Error('__aidocs.editor missing')
    ed.commands.focus()
    ed.commands.setTextSelection(ed.state.doc.content.size - 1)
  })
}

/** Client center of `word` inside `.doc-page` via DOM Range (matches docs-selection-bar-painter.spec.ts). */
async function wordCenterInPage(editor: Page, word: string): Promise<{ x: number; y: number }> {
  return editor.evaluate((w) => {
    const page = document.querySelector('.doc-page')
    if (!page) throw new Error('.doc-page missing')
    const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT)
    let tn: Node | null
    while ((tn = walker.nextNode())) {
      const i = (tn.textContent ?? '').indexOf(w)
      if (i < 0) continue
      const r = document.createRange()
      r.setStart(tn, i)
      r.setEnd(tn, i + w.length)
      const el = tn.parentElement
      el?.scrollIntoView({ block: 'center' })
      const b = r.getBoundingClientRect()
      return { x: b.left + b.width / 2, y: b.top + b.height / 2 }
    }
    throw new Error(`word not found in DOM: ${w}`)
  }, word)
}

/** Click a ribbon tab by visible label text. */
async function clickRibbonTab(editor: Page, label: string): Promise<void> {
  const tab = editor
    .locator('.ribbon-tabs button')
    .filter({ hasText: new RegExp(`^${label}$`, 'i') })
    .first()
  await tab.click()
}

/** Insert an R x C table via Insert -> Table grid picker. */
async function insertTableViaRibbon(editor: Page, rows: number, cols: number): Promise<void> {
  await clickRibbonTab(editor, 'Insert')
  const tableBtn = editor
    .locator('.ribbon-body button.rb-big')
    .filter({ hasText: /^Table$/i })
    .first()
  await tableBtn.click()
  const picker = editor.locator('.table-picker')
  await picker.waitFor({ state: 'visible' })
  // Grid is 8 rows x 10 cols
  const cellIndex = (rows - 1) * 10 + (cols - 1)
  await picker.locator('.table-picker-grid .table-cell').nth(cellIndex).click()
  await expect(editor.locator('.doc-page table.doc-table').first()).toBeVisible(POLL)
}

test.describe('REQ-008 Docs E2E Suite', () => {
  test.beforeAll(() => {
    ensureScreenshotDir()
  })

  // =========================================================================
  // TEST 1: P0 Core Fidelity & Formats (P0-01, P0-08, P2-02)
  // =========================================================================
  test('Test 1: nested table round-trip, RTF import, built-in templates, and WordNet Thesaurus', async () => {
    test.setTimeout(150_000)
    const tmpDir = mkdtempSync(join(tmpdir(), 'req008-docs-t1-'))
    const nestedDocxPath = join(tmpDir, 'nested-table.docx')
    const rtfPath = join(tmpDir, 'sample-rich.rtf')
    const convertedRtfDocxPath = join(tmpDir, 'sample-rich.docx')

    writeFileSync(nestedDocxPath, await buildNestedTableDocx())
    // RTF containing bold, italic, and Unicode CJK characters (\u20013?\u25991? = ZhongWen)
    const rtfContent =
      '{\\rtf1\\ansi\\ansicpg1252\\deff0{\\fonttbl{\\f0 Arial;}}' +
      '\\pard\\b BoldRTF\\b0  \\i ItalicRTF\\i0  \\u20013?\\u25991?\\par}'
    writeFileSync(rtfPath, rtfContent, 'utf8')

    const launched = await launchShell({
      onboardingSeen: true,
      openFile: nestedDocxPath,
      videoDir: 'req008-docs-t1',
      env: { GENOFFICE_E2E_SILENT: '1' },
    })
    const { app } = launched

    try {
      const editor = await waitForPageWithUrl(app, '://docs/')
      const errors = attachDiagnostics(editor, 't1')
      const docPage = editor.locator('.doc-page[contenteditable="true"]')
      await docPage.waitFor({ timeout: 25_000 })

      // 1a. Verify nested table rendered in ProseMirror
      await expect(docPage).toContainText('Outer A1', POLL)
      await expect(docPage).toContainText('Nested One', POLL)
      await expect(docPage).toContainText('Nested Four', POLL)
      await expect(docPage).toContainText('Outer B2', POLL)

      // Add a row to the outer table via keyboard Tab from the last outer cell
      await placeCaretInWord(editor, 'Outer B2', 8)
      await editor.keyboard.press('Tab')
      await editor.keyboard.type('Outer C1', { delay: 15 })
      await expect(docPage).toContainText('Outer C1', POLL)

      // Save with Ctrl+S and verify saved .docx zip preserves nested <w:tbl> and new row
      await editor.keyboard.press('Control+s')
      await expect
        .poll(async () => {
          const zip = await JSZip.loadAsync(readFileSync(nestedDocxPath))
          return (await zip.file('word/document.xml')?.async('string')) ?? ''
        }, POLL)
        .toContain('Outer C1')

      const savedXml =
        (await (
          await JSZip.loadAsync(readFileSync(nestedDocxPath))
        )
          .file('word/document.xml')
          ?.async('string')) ?? ''
      const tblCount = (savedXml.match(/<w:tbl[\s>]/g) ?? []).length
      expect(tblCount).toBeGreaterThanOrEqual(2)
      expect(savedXml).toContain('Nested One')
      expect(savedXml).toContain('Nested Four')
      expect(savedXml).toContain('Outer C1')

      // 1b. Built-in 5 starter templates via docs:list-templates & Template Gallery UI
      const templates = await editor.evaluate(async () => {
        return (await (window as unknown as AidocsWindow).desktop?.listTemplates()) ?? []
      })
      const templateNames = templates.map((t) => t.name)
      for (const expected of [
        'Blank Document.dotx',
        'Business Report.dotx',
        'Resume.dotx',
        'Meeting Minutes.dotx',
        'Project Proposal.dotx',
      ]) {
        expect(templateNames).toContain(expected)
      }

      // Open Template Gallery via Alt+Q Command Search Box -> "New from Template"
      await editor.keyboard.press('Alt+q')
      const cmdInput = editor.locator('.gs-cmd-search-input')
      await expect(cmdInput).toBeFocused()
      await cmdInput.fill('New from Template')
      const templateOption = editor.locator('.gs-cmd-search-item').first()
      await expect(templateOption).toBeVisible()
      await templateOption.click()
      const gallery = editor.locator('.template-gallery-dialog')
      await expect(gallery).toBeVisible(POLL)
      const galleryItems = gallery.locator('.template-gallery [role="option"]')
      await expect(galleryItems).toHaveCount(5, POLL)
      await editor.keyboard.press('Escape')
      await expect(gallery).toHaveCount(0)

      // 1c. Real .rtf open path via Ctrl+O with stubbed native Open/Confirm/Save dialogs
      await app.evaluate(
        ({ dialog }, paths: { rtf: string; outDocx: string }) => {
          dialog.showOpenDialog = (async () => ({
            canceled: false,
            filePaths: [paths.rtf],
          })) as typeof dialog.showOpenDialog
          dialog.showMessageBox = (async () => ({
            response: 0,
            checkboxChecked: false,
          })) as typeof dialog.showMessageBox
          dialog.showSaveDialog = (async () => ({
            canceled: false,
            filePath: paths.outDocx,
          })) as typeof dialog.showSaveDialog
        },
        { rtf: rtfPath, outDocx: convertedRtfDocxPath },
      )

      await docPage.click()
      await editor.keyboard.press('Control+o')
      await expect(docPage).toContainText('BoldRTF', POLL)
      await expect(docPage).toContainText('ItalicRTF', POLL)
      await expect(docPage).toContainText('\u4e2d\u6587', POLL)

      // Verify bold and italic marks survived RTF conversion in ProseMirror
      const rtfMarks = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) return { boldText: '', italicText: '' }
        let boldText = ''
        let italicText = ''
        ed.state.doc.descendants((node) => {
          if (!node.isText || !node.text) return
          if (node.marks.some((m) => m.type.name === 'bold')) boldText += node.text
          if (node.marks.some((m) => m.type.name === 'italic')) italicText += node.text
        })
        return { boldText, italicText }
      })
      expect(rtfMarks.boldText).toContain('BoldRTF')
      expect(rtfMarks.italicText).toContain('ItalicRTF')

      // 1d. Offline WordNet Thesaurus (Shift+F7) on "happy"
      await docPage.click()
      await editor.keyboard.press('Control+End')
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('I feel happy today.', { delay: 10 })
      await selectWordInEditor(editor, 'happy')
      await editor.keyboard.press('Shift+F7')

      const thesaurus = editor.locator('.thesaurus-pane')
      await expect(thesaurus).toBeVisible(POLL)
      const synBtns = thesaurus.locator('button[data-word]')
      await expect.poll(() => synBtns.count(), POLL).toBeGreaterThan(0)
      const firstSynonym = (await synBtns.first().getAttribute('data-word')) ?? ''
      expect(firstSynonym.length).toBeGreaterThan(0)

      await safeScreenshot(editor, 't1-thesaurus-and-formats.png')

      await synBtns.first().click()
      await expect(docPage).toContainText(firstSynonym, POLL)
      const finalText = await docPage.innerText()
      expect(finalText).not.toContain('I feel happy today.')

      if (errors.length > 0) {
        console.log('[Test 1 diagnostics]', errors)
      }
    } finally {
      await closeAndSaveVideo(launched, 'req008-docs-t1')
      rmSync(tmpDir, { recursive: true, force: true })
    }
  })

  // =========================================================================
  // TEST 2: P0 Windows Shortcuts, AutoCorrect/AutoLink Undo, Format Painter,
  //         Table CellSelection & Zoomed Ruler Tab Stop
  // =========================================================================
  test('Test 2: Windows shortcuts, AutoCorrect/AutoLink undo, Format Painter, CellSelection, zoomed Ruler', async () => {
    test.setTimeout(150_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'req008-docs-t2',
      env: { GENOFFICE_E2E_SILENT: '1' },
    })
    const { app, page } = launched

    try {
      const editor = await openBlankDocsEditor(app, page)
      const errors = attachDiagnostics(editor, 't2')
      const docPage = editor.locator('.doc-page[contenteditable="true"]')

      // 2a. Windows shortcuts: Ctrl+= (Subscript), Ctrl+Shift+L (Bullets),
      //     Ctrl+Shift+N (Normal), Shift+F3 (Change Case), F4 (Repeat),
      //     Ctrl+Alt+M (New Comment), F7 (Spelling Dialog)
      await docPage.click()
      await editor.keyboard.type('H2O sample', { delay: 10 })
      await selectWordInEditor(editor, '2')
      await editor.keyboard.press('Control+=')

      const isSubscript = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) return false
        let found = false
        ed.state.doc.descendants((node) => {
          if (node.isText && node.text === '2') {
            found = node.marks.some(
              (m) =>
                m.type.name === 'subscript' ||
                (m.type.name === 'docTextStyle' && m.attrs.vertAlign === 'subscript'),
            )
          }
        })
        return found
      })
      expect(isSubscript).toBe(true)

      // Shift+F3 (Change Case) on "sample" -> "SAMPLE" or "Sample"
      await selectWordInEditor(editor, 'sample')
      await editor.keyboard.press('Shift+F3')
      await expect.poll(() => docPage.innerText(), POLL).toMatch(/Sample|SAMPLE/)

      // Ctrl+Alt+1 (Heading 1) -> Ctrl+Shift+N (Normal style)
      await editor.keyboard.press('Control+End')
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Heading To Normal', { delay: 10 })
      await editor.keyboard.press('Control+Alt+1')
      await expect(docPage.locator('h1')).toContainText('Heading To Normal', POLL)
      await editor.keyboard.press('Control+Shift+N')
      await expect(docPage.locator('h1')).toHaveCount(0, POLL)

      // Ctrl+Shift+L (Bullets)
      await editor.keyboard.press('Control+End')
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Bullet item', { delay: 10 })
      await editor.keyboard.press('Control+Shift+L')
      await expect
        .poll(
          () =>
            editor.evaluate(() => {
              const ed = (window as unknown as AidocsWindow).__aidocs?.editor
              if (!ed) return ''
              const $p = ed.state.doc.resolve(ed.state.selection.from)
              return `${$p.parent.type.name}:${String($p.parent.attrs.kind ?? '')}`
            }),
          POLL,
        )
        .toBe('docListItem:bullet')

      // F4 (Repeat): apply Bold via Ctrl+B to "alpha", then select "beta" and press F4
      await editor.keyboard.press('Enter')
      await editor.keyboard.press('Enter') // exit bullet list
      await editor.keyboard.type('alpha beta gamma', { delay: 10 })
      await selectWordInEditor(editor, 'alpha')
      await editor.keyboard.press('Control+b')
      await selectWordInEditor(editor, 'beta')
      await editor.keyboard.press('F4')
      const repeatBoldWords = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) return ''
        let text = ''
        ed.state.doc.descendants((node) => {
          if (node.isText && node.marks.some((m) => m.type.name === 'bold')) text += node.text ?? ''
        })
        return text
      })
      expect(repeatBoldWords).toContain('alpha')
      expect(repeatBoldWords).toContain('beta')

      // Ctrl+Alt+M (New Comment)
      await selectWordInEditor(editor, 'alpha')
      await editor.keyboard.press('Control+Alt+m')
      const commentsPane = editor.locator('.comments-pane')
      await expect(commentsPane).toBeVisible(POLL)
      // Close comments pane cleanly so it does not crowd subsequent steps
      await commentsPane.locator('.comments-pane-close').click()

      // F7 (Spelling Dialog)
      await docPage.click()
      await editor.keyboard.press('F7')
      const spellingDialog = editor.locator('.spelling-dialog')
      await expect(spellingDialog).toBeVisible(POLL)
      await editor.keyboard.press('Escape')
      await expect(spellingDialog).toHaveCount(0)

      // 2b. AutoCorrect em-dash undo & AutoLink email undo
      await docPage.click()
      await editor.keyboard.press('Control+End')
      await editor.keyboard.press('Enter')
      // Word's em-dash rule: "word--word " -> "word—word "
      await editor.keyboard.type('hello--world ', { delay: 15 })
      await expect.poll(() => docPage.innerText(), POLL).toContain('hello\u2014world ')
      // Single Ctrl+Z reverts ONLY the em-dash back to "--", preserving "hello--world "
      await editor.keyboard.press('Control+z')
      await expect.poll(() => docPage.innerText(), POLL).toContain('hello--world ')

      // AutoLink: type "user@example.com " -> mailto: link created; Ctrl+Z removes link only
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('user@example.com ', { delay: 15 })
      await expect
        .poll(
          () =>
            editor.evaluate(() => {
              const ed = (window as unknown as AidocsWindow).__aidocs?.editor
              if (!ed) return null
              let href: string | null = null
              ed.state.doc.descendants((node) => {
                if (!node.isText || !node.text?.includes('user@example.com')) return
                const link = node.marks.find((m) => m.type.name === 'link')
                if (link) href = String(link.attrs.href ?? '')
              })
              return href
            }),
          POLL,
        )
        .toBe('mailto:user@example.com')

      await editor.keyboard.press('Control+z')
      const afterLinkUndo = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) return { hasText: false, hasLink: true }
        let hasText = false
        let hasLink = false
        ed.state.doc.descendants((node) => {
          if (!node.isText || !node.text?.includes('user@example.com')) return
          hasText = true
          if (node.marks.some((m) => m.type.name === 'link')) hasLink = true
        })
        return { hasText, hasLink }
      })
      expect(afterLinkUndo.hasText).toBe(true)
      expect(afterLinkUndo.hasLink).toBe(false)

      // 2c. Format Painter (P0-13b): partial bold word inside Heading 1 -> Normal paragraph word
      await editor.keyboard.press('Control+End')
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Title BoldWord Tail', { delay: 10 })
      await editor.keyboard.press('Control+Alt+1')
      await selectWordInEditor(editor, 'BoldWord')
      await editor.keyboard.press('Control+b')

      await editor.keyboard.press('Control+End')
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('plain target word', { delay: 10 })

      // Select ONLY "BoldWord" (partial selection inside Heading 1)
      await selectWordInEditor(editor, 'BoldWord')
      await clickRibbonTab(editor, 'Home')
      const painterBtn = editor.getByRole('button', { name: /^Format Painter/ }).first()
      await painterBtn.click()
      await expect(painterBtn).toHaveAttribute('aria-pressed', 'true')

      // Click inside "target" in the Normal paragraph
      const targetCoords = await wordCenterInPage(editor, 'target')
      await editor.mouse.click(targetCoords.x, targetCoords.y)

      await expect
        .poll(
          () =>
            editor.evaluate(() => {
              const ed = (window as unknown as AidocsWindow).__aidocs?.editor
              if (!ed) return { targetBold: false, parentType: '' }
              let targetBold = false
              let parentType = ''
              ed.state.doc.descendants((node, pos) => {
                if (node.isText && node.text?.includes('target')) {
                  targetBold = node.marks.some((m) => m.type.name === 'bold')
                  parentType = ed.state.doc.resolve(pos).parent.type.name
                }
              })
              return { targetBold, parentType }
            }),
          POLL,
        )
        .toEqual({ targetBold: true, parentType: 'docParagraph' })

      // 2d. Insert 3x2 table, drag mouse across two cells -> CellSelection + Merge Cells in context menu
      await moveCaretToDocEnd(editor)
      await editor.keyboard.press('Enter')
      await insertTableViaRibbon(editor, 3, 2)

      const firstTwoCells = editor.locator('.doc-page table.doc-table').last().locator('td')
      const c0Box = await firstTwoCells.nth(0).boundingBox()
      const c1Box = await firstTwoCells.nth(1).boundingBox()
      expect(c0Box).not.toBeNull()
      expect(c1Box).not.toBeNull()

      await editor.mouse.move(c0Box!.x + c0Box!.width / 2, c0Box!.y + c0Box!.height / 2)
      await editor.mouse.down()
      await editor.mouse.move(c1Box!.x + c1Box!.width / 2, c1Box!.y + c1Box!.height / 2, {
        steps: 8,
      })
      await editor.mouse.up()

      const isCellSelection = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) return false
        return Boolean(ed.state.selection.$anchorCell && ed.state.selection.$headCell)
      })
      expect(isCellSelection).toBe(true)

      await editor.mouse.click(c0Box!.x + c0Box!.width / 2, c0Box!.y + c0Box!.height / 2, {
        button: 'right',
      })
      const ctxMenu = editor.locator('.ctx-menu')
      await expect(ctxMenu).toBeVisible(POLL)
      await expect(ctxMenu).toContainText(/Merge Cells/i)
      await safeScreenshot(editor, 't2-cell-selection-context.png')
      await editor.keyboard.press('Escape')

      // 2e. Zoom to 150%, click horizontal Ruler to place tab stop -> lands at zoomed coordinate
      // Move caret back into a plain paragraph so body ruler (not table column markers) is active
      await placeCaretInWord(editor, 'plain', 2)
      await clickRibbonTab(editor, 'View')
      const rulerBtn = editor
        .locator('.ribbon-body button')
        .filter({ hasText: /^Ruler$/i })
        .first()
      const rulerAlreadyOn = await rulerBtn.evaluate((el) => el.classList.contains('active'))
      if (!rulerAlreadyOn) await rulerBtn.click()
      const ruler = editor.locator('.ruler')
      await expect(ruler).toBeVisible(POLL)

      // Set zoom to 150% via status bar ZoomDialog
      await editor.locator('.zoom-value').click()
      const zoomDialog = editor.locator('.zoom-dialog')
      await expect(zoomDialog).toBeVisible(POLL)
      await zoomDialog.locator('input[type="number"]').fill('150')
      await zoomDialog.locator('button[type="submit"]').click()
      await expect(editor.locator('.zoom-value')).toHaveText('150%', POLL)

      // Click at 50% of the zoomed ruler's bounding box width
      const rulerBox = await ruler.boundingBox()
      expect(rulerBox).not.toBeNull()
      await editor.mouse.click(
        rulerBox!.x + rulerBox!.width * 0.5,
        rulerBox!.y + rulerBox!.height / 2,
      )

      const stop = ruler.locator('.ruler-tab').first()
      await expect(stop).toBeVisible(POLL)
      const stopValTwips = Number(await stop.getAttribute('aria-valuenow'))
      const pageWidthTwips = Number(await stop.getAttribute('aria-valuemax'))
      const expectedMidTwips = pageWidthTwips * 0.5
      // Must land near 50% of pageWidth (not shifted by 1.5x to ~75%)
      expect(Math.abs(stopValTwips - expectedMidTwips)).toBeLessThan(240)

      await safeScreenshot(editor, 't2-zoomed-ruler-tabstop.png')

      if (errors.length > 0) {
        console.log('[Test 2 diagnostics]', errors)
      }
    } finally {
      await closeAndSaveVideo(launched, 'req008-docs-t2')
    }
  })

  // =========================================================================
  // TEST 3: P1 Suite Chrome, MiniToolbar, KeyTips, F6, QAT, Alt+Q,
  //         Peek Overlay, Dialog Launchers, ZoomDialog & PrintDialog
  // =========================================================================
  test('Test 3: MiniToolbar, KeyTips, Alt+Q, F6, QAT undo dropdown, Peek overlay, Launchers, Zoom & PrintDialog', async () => {
    test.setTimeout(150_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'req008-docs-t3',
      env: { GENOFFICE_E2E_SILENT: '1' },
    })
    const { app, page } = launched

    try {
      const editor = await openBlankDocsEditor(app, page)
      const errors = attachDiagnostics(editor, 't3')
      const docPage = editor.locator('.doc-page[contenteditable="true"]')

      await docPage.click()
      await editor.keyboard.type('First sentence here.', { delay: 10 })
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Second editable line.', { delay: 10 })

      // 3a. Mouse-drag selection -> MiniToolbar floats above selection and Bold works
      const dragCoords = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) throw new Error('no editor')
        let from = -1
        let to = -1
        ed.state.doc.descendants((node, pos) => {
          if (from >= 0 || !node.isText || !node.text) return
          const idx = node.text.indexOf('sentence')
          if (idx >= 0) {
            from = pos + idx
            to = pos + idx + 'sentence'.length
          }
        })
        const c1 = ed.view.coordsAtPos(from)
        const c2 = ed.view.coordsAtPos(to)
        return {
          x1: c1.left + 1,
          y1: (c1.top + c1.bottom) / 2,
          x2: c2.right - 1,
          y2: (c2.top + c2.bottom) / 2,
        }
      })
      await editor.mouse.move(dragCoords.x1, dragCoords.y1)
      await editor.mouse.down()
      await editor.mouse.move(dragCoords.x2, dragCoords.y2, { steps: 6 })
      await editor.mouse.up()

      const miniToolbar = editor.locator('.gs-mini-toolbar')
      await expect(miniToolbar).toBeVisible(POLL)
      await safeScreenshot(editor, 't3-mini-toolbar.png')
      await miniToolbar.locator('[data-action-id="bold"]').click()

      const sentenceBold = await editor.evaluate(() => {
        const ed = (window as unknown as AidocsWindow).__aidocs?.editor
        if (!ed) return false
        let bold = false
        ed.state.doc.descendants((node) => {
          if (node.isText && node.text?.includes('sentence')) {
            bold = node.marks.some((m) => m.type.name === 'bold')
          }
        })
        return bold
      })
      expect(sentenceBold).toBe(true)

      // 3b. Press & release standalone Alt -> KeyTipBadge badges appear on Ribbon tabs; Esc dismisses
      await docPage.click()
      await editor.keyboard.press('Alt')
      const keyTips = editor.locator('.gs-keytip-badge')
      await expect.poll(() => keyTips.count(), POLL).toBeGreaterThan(0)
      await safeScreenshot(editor, 't3-keytips.png')
      await editor.keyboard.press('Escape')
      await expect(keyTips).toHaveCount(0, POLL)

      // 3c. Press Alt+Q -> CommandSearchBox focuses & shows fuzzy results
      await editor.keyboard.press('Alt+q')
      const cmdInput = editor.locator('.gs-cmd-search-input')
      await expect(cmdInput).toBeFocused()
      await cmdInput.fill('bld')
      const fuzzyItems = editor.locator('.gs-cmd-search-item')
      await expect.poll(() => fuzzyItems.count(), POLL).toBeGreaterThan(0)
      await expect(editor.locator('.gs-cmd-search-popover')).toContainText(/Bold/i)
      await editor.keyboard.press('Escape')

      // 3d. Press F6 -> focus moves across landmark zones
      await docPage.click()
      const zoneOfActive = () =>
        editor.evaluate(() => {
          const el = document.activeElement
          if (!el) return 'none'
          if (el.closest('.ribbon')) return 'ribbon'
          if (el.closest('.ProseMirror')) return 'canvas'
          if (el.closest('.status-bar')) return 'status-bar'
          if (el.closest('.nav-pane')) return 'nav-pane'
          return el.className || el.tagName
        })
      const startZone = await zoneOfActive()
      const visitedZones = new Set<string>([startZone])
      for (let i = 0; i < 4; i++) {
        await editor.keyboard.press('F6')
        visitedZones.add(await zoneOfActive())
      }
      expect(visitedZones.size).toBeGreaterThanOrEqual(2)

      // 3e. QAT Undo dropdown opens and shows named undo steps
      const undoHistoryTrigger = editor.locator('[data-qat-history-trigger="undo"]')
      await expect(undoHistoryTrigger).toBeEnabled(POLL)
      await undoHistoryTrigger.click()
      const undoMenu = editor.locator('[data-qat-history-menu="undo"]')
      await expect(undoMenu).toBeVisible(POLL)
      await expect
        .poll(() => undoMenu.locator('.gs-qat-history-item').count(), POLL)
        .toBeGreaterThan(0)
      await editor.keyboard.press('Escape')
      await expect(undoMenu).toHaveCount(0)

      // 3f. Group Dialog Launchers exist on Font / Paragraph / Styles groups
      await clickRibbonTab(editor, 'Home')
      await expect(editor.locator('[data-dialog-launcher="format-font"]')).toBeVisible()
      await expect(editor.locator('[data-dialog-launcher="format-paragraph"]')).toBeVisible()
      await expect(editor.locator('[data-dialog-launcher="view-styles-pane"]')).toBeVisible()

      // 3g. Collapse ribbon (Ctrl+F1), click Insert tab -> .ribbon-peeking overlay opens without reflowing canvas
      await docPage.click()
      await editor.keyboard.press('Control+F1')
      const ribbon = editor.locator('.ribbon')
      await expect(ribbon).toHaveClass(/ribbon-collapsed/, POLL)
      const canvasTopBeforePeek = (await docPage.boundingBox())!.y

      await clickRibbonTab(editor, 'Insert')
      await expect(ribbon).toHaveClass(/ribbon-peeking/, POLL)
      const canvasTopDuringPeek = (await docPage.boundingBox())!.y
      // Canvas must not reflow downward while peeking
      expect(Math.abs(canvasTopDuringPeek - canvasTopBeforePeek)).toBeLessThan(3)
      await safeScreenshot(editor, 't3-ribbon-peek.png')

      // Restore ribbon back to expanded
      await editor.keyboard.press('Control+F1')
      await expect(ribbon).not.toHaveClass(/ribbon-collapsed/, POLL)

      // 3h. Single click on Status Bar Zoom % opens ZoomDialog
      await editor.locator('.zoom-value').click()
      const zoomDialog = editor.locator('.zoom-dialog')
      await expect(zoomDialog).toBeVisible(POLL)
      await editor.keyboard.press('Escape')
      await expect(zoomDialog).toHaveCount(0)

      // 3i. Open PrintDialog via Ctrl+P -> Settings on LEFT, Preview on RIGHT, all print controls present
      await docPage.click()
      await editor.keyboard.press('Control+p')
      const printDialog = editor.locator('.print-dialog')
      await expect(printDialog).toBeVisible(POLL)
      const optionsBox = await printDialog.locator('.print-options').boundingBox()
      const previewBox = await printDialog.locator('.print-preview-pane').boundingBox()
      expect(optionsBox).not.toBeNull()
      expect(previewBox).not.toBeNull()
      expect(optionsBox!.x).toBeLessThan(previewBox!.x)

      await expect(printDialog.locator('select[aria-label="Orientation"]')).toBeVisible()
      await expect(printDialog.locator('select[aria-label="Paper Size"]')).toBeVisible()
      await expect(printDialog.locator('select[aria-label="Margins"]')).toBeVisible()
      await expect(printDialog.locator('select[aria-label="Pages Per Sheet"]')).toBeVisible()
      await expect(printDialog.locator('select[aria-label="Page Subset"]')).toBeVisible()
      await safeScreenshot(editor, 't3-print-dialog.png')
      await editor.keyboard.press('Escape')

      if (errors.length > 0) {
        console.log('[Test 3 diagnostics]', errors)
      }
    } finally {
      await closeAndSaveVideo(launched, 'req008-docs-t3')
    }
  })

  // =========================================================================
  // TEST 4: P1/P2 Tables, Inline Notes, Format Find/Replace, EditableSplitPane,
  //         StyleDialog, RevealFormatting & AccessibilityChecker
  // =========================================================================
  test('Test 4: Table handles, ContextMenu Paste Options, InlineNoteEditor, Format Find, SplitPane, StyleDialog, RevealFormatting & Accessibility', async () => {
    test.setTimeout(180_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'req008-docs-t4',
      env: { GENOFFICE_E2E_SILENT: '1' },
    })
    const { app, page } = launched

    try {
      const editor = await openBlankDocsEditor(app, page)
      const errors = attachDiagnostics(editor, 't4')
      const docPage = editor.locator('.tiptap.ProseMirror.doc-page').first()

      // Seed document with H1 + skipped H3 (for AccessibilityChecker) + formatted text
      await docPage.click()
      await editor.keyboard.type('Chapter One Heading', { delay: 10 })
      await editor.keyboard.press('Control+Alt+1')
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Skipped Heading Three', { delay: 10 })
      await editor.keyboard.press('Control+Alt+3')
      await editor.keyboard.press('Enter')
      await editor.keyboard.type('Normal body with boldword and plainword.', { delay: 10 })
      await selectWordInEditor(editor, 'boldword')
      await editor.keyboard.press('Control+b')

      // Enable horizontal Ruler so table column markers can be verified
      await clickRibbonTab(editor, 'View')
      const rulerBtn = editor
        .locator('.ribbon-body button')
        .filter({ hasText: /^Ruler$/i })
        .first()
      if (!(await rulerBtn.evaluate((el) => el.classList.contains('active')))) {
        await rulerBtn.click()
      }

      // 4a. Table hover `+` insert handle AND ruler column markers, plus ContextMenu Paste Options & arrow-key nav
      await moveCaretToDocEnd(editor)
      await editor.keyboard.press('Enter')
      await insertTableViaRibbon(editor, 2, 2)

      const tableEl = editor.locator('.doc-page table.doc-table').first()
      const firstCell = tableEl.locator('td').first()
      await firstCell.click()
      // Verify ruler table column markers (⊞) appear when caret is in table
      await expect(editor.locator('[data-testid="ruler-table-col-0"]')).toBeVisible(POLL)

      // Hover near left edge between row 0 and row 1 to reveal `+` row insert handle
      const row0Box = await tableEl.locator('tr').nth(0).boundingBox()
      const tblBox = await tableEl.boundingBox()
      expect(row0Box).not.toBeNull()
      expect(tblBox).not.toBeNull()
      await editor.mouse.move(tblBox!.x - 2, row0Box!.y + row0Box!.height)
      await expect(editor.locator('[data-testid="table-insert-row-btn"]')).toBeVisible(POLL)

      // Right-click in table cell -> verify Paste Options icon row & arrow-key navigation
      const cellBox = await firstCell.boundingBox()
      await editor.mouse.click(cellBox!.x + cellBox!.width / 2, cellBox!.y + cellBox!.height / 2, {
        button: 'right',
      })
      const ctxMenu = editor.locator('.ctx-menu')
      await expect(ctxMenu).toBeVisible(POLL)
      const pasteRow = ctxMenu.locator('[data-testid="ctx-paste-options"]')
      await expect(pasteRow).toBeVisible()
      await expect(pasteRow.locator('.ctx-paste-btn')).toHaveCount(3)

      // Arrow-key navigation highlights an active item in the context menu
      await editor.keyboard.press('ArrowDown')
      await expect(ctxMenu.locator('.ctx-item.ctx-item-active')).toHaveCount(1, POLL)
      await editor.keyboard.press('Escape')
      await expect(ctxMenu).toHaveCount(0)

      // 4b. Insert footnote via Ctrl+Alt+F -> click into footnote area -> InlineNoteEditor opens in-place (not PromptModal) with rich formatting
      await placeCaretInWord(editor, 'plainword', 'plainword'.length)
      await editor.keyboard.press('Control+Alt+f')
      // Initial insertion may ask for note text via PromptModal; submit if shown
      const promptModal = editor.locator('.modal input[type="text"], .modal textarea').first()
      if (await promptModal.isVisible({ timeout: 2_000 }).catch(() => false)) {
        await promptModal.fill('Initial note')
        await editor
          .locator('.modal button.btn-primary, .modal button.primary, .modal button[type="submit"]')
          .first()
          .click()
      }
      const noteTextEl = editor.locator('.page-note-text-editable').first()
      await expect(noteTextEl).toBeVisible(POLL)
      await noteTextEl.click()

      const inlineNoteWrap = editor.locator('.inline-note-editor-wrap')
      await expect(inlineNoteWrap).toBeVisible(POLL)
      const noteSurface = inlineNoteWrap.locator('.inline-note-surface')
      await expect(noteSurface).toBeVisible()
      await noteSurface.click()
      await editor.keyboard.type('Rich note ', { delay: 10 })
      await inlineNoteWrap.locator('button[aria-label="Bold"]').click()
      await editor.keyboard.type('boldpart', { delay: 10 })
      const noteHtml = await noteSurface.innerHTML()
      expect(noteHtml).toMatch(/<(b|strong)>/i)
      await inlineNoteWrap.locator('button[aria-label="Done"]').click()
      await expect(inlineNoteWrap).toHaveCount(0, POLL)
      await expect(editor.locator('.page-note').first()).toContainText('boldpart', POLL)

      // 4c. FindPanel -> Format ▾ filter panel & Special ▾ picker + format-only search highlights formatted runs
      await docPage.click()
      await editor.keyboard.press('Control+f')
      const findPanel = editor.locator('.find-panel')
      await expect(findPanel).toBeVisible(POLL)

      const specialBtn = findPanel.locator('button', { hasText: 'Special ▾' }).first()
      await expect(specialBtn).toBeVisible()
      await specialBtn.click()
      await expect(findPanel.locator('.find-special-menu')).toBeVisible()
      await specialBtn.click()

      const formatBtn = findPanel.locator('button', { hasText: 'Format ▾' }).first()
      await expect(formatBtn).toBeVisible()
      await formatBtn.click()
      const formatPanel = findPanel.locator('.find-format-panel')
      await expect(formatPanel).toBeVisible()
      // Empty query + Bold format filter -> format-only search highlights boldword
      await findPanel.locator('.find-input').first().fill('')
      await formatPanel.locator('.find-format-chip', { hasText: /^Bold$/ }).click()
      await expect.poll(() => docPage.locator('.search-hit').count(), POLL).toBeGreaterThan(0)
      await findPanel.locator('.find-close').click()

      // 4d. Toggle Split View -> EditableSplitPane mounts live secondary ProseMirror & typing syncs to top pane
      await clickRibbonTab(editor, 'View')
      await editor
        .locator('.ribbon-body button.rb-big')
        .filter({ hasText: /^Split$/i })
        .first()
        .click()
      const splitPane = editor.locator('.editable-split-pane')
      await expect(splitPane).toBeVisible(POLL)
      const splitEditor = splitPane.locator('.editable-split-host .ProseMirror')
      await expect(splitEditor).toBeVisible(POLL)
      await expect(splitEditor).toHaveAttribute('contenteditable', 'true')

      // Verify mouse clicks work directly on EditableSplitPane (not blocked by pointer-events: none)
      const splitPointerEvents = await splitEditor.evaluate(
        (el) => window.getComputedStyle(el).pointerEvents,
      )
      expect(
        splitPointerEvents,
        'EditableSplitPane .ProseMirror must accept real mouse clicks (pointer-events !== none)',
      ).not.toBe('none')

      // Click bottom split editor with real mouse and type text; verify live sync to top primary editor
      const splitPara = splitEditor.locator('p').filter({ hasText: 'Normal body' }).first()
      await splitPara.click()
      await editor.keyboard.press('End')
      await editor.keyboard.type(' SYNCED_SPLIT_EDIT', { delay: 15 })
      await expect(docPage).toContainText('SYNCED_SPLIT_EDIT', POLL)
      await safeScreenshot(editor, 't4-editable-split-pane.png')

      // Close split pane cleanly
      await splitPane.locator('.editable-split-close').click()
      await expect(splitPane).toHaveCount(0)

      // 4e. Open StyleDialog -> 4 style types, next style, autoRedefine, expandable Format ▾ sections
      await clickRibbonTab(editor, 'Home')
      await editor.locator('[data-dialog-launcher="view-styles-pane"]').click()
      const stylesPane = editor.locator('.styles-pane')
      await expect(stylesPane).toBeVisible(POLL)
      await stylesPane.locator('.styles-pane-new').first().click()

      const styleDialog = editor
        .locator('.modal')
        .filter({ has: editor.locator('.style-dialog-format-btn') })
      await expect(styleDialog).toBeVisible(POLL)
      const typeOptions = await styleDialog
        .locator('select')
        .first()
        .locator('option')
        .evaluateAll((opts) => opts.map((o) => (o as HTMLOptionElement).value))
      expect(typeOptions).toEqual(
        expect.arrayContaining(['paragraph', 'character', 'linked', 'table']),
      )
      await expect(
        styleDialog.locator('select[aria-label="Style for following paragraph"]'),
      ).toBeVisible()
      await expect(styleDialog.locator('label', { hasText: /Automatically update/i })).toBeVisible()

      await styleDialog.locator('.style-dialog-format-btn').click()
      const formatMenu = styleDialog.locator('.style-dialog-format-menu')
      await expect(formatMenu).toBeVisible()
      await formatMenu.locator('button[role="tab"]', { hasText: /Tabs/i }).click()
      await expect(styleDialog.locator('[data-format-panel="tabs"]')).toBeVisible()
      await safeScreenshot(editor, 't4-style-dialog.png')
      await editor.keyboard.press('Escape')
      await expect(styleDialog).toHaveCount(0)
      await stylesPane
        .locator('.comments-pane-close, button[aria-label*="Close"]')
        .first()
        .click()
        .catch(() => {})

      // 4f. Open RevealFormattingDialog -> 4 distinct layers + clear buttons
      await placeCaretInWord(editor, 'boldword', 2)
      await editor.keyboard.press('Alt+q')
      await editor.locator('.gs-cmd-search-input').fill('Reveal Formatting')
      await editor.locator('.gs-cmd-search-item').first().click()

      const revealDialog = editor.locator('.reveal-formatting-dialog')
      await expect(revealDialog).toBeVisible(POLL)
      await expect(revealDialog.locator('[data-layer="paragraph-style"]')).toBeVisible()
      await expect(revealDialog.locator('[data-layer="direct-paragraph"]')).toBeVisible()
      await expect(revealDialog.locator('[data-layer="character-style"]')).toBeVisible()
      await expect(revealDialog.locator('[data-layer="direct-text"]')).toBeVisible()
      await expect(revealDialog.locator('.reveal-clear-btn')).toHaveCount(2)
      await safeScreenshot(editor, 't4-reveal-formatting.png')
      await editor.keyboard.press('Escape')
      await expect(revealDialog).toHaveCount(0)

      // 4g. Open AccessibilityCheckerPane (Review -> Check Accessibility) on doc with H1 -> H3 skipped heading
      await clickRibbonTab(editor, 'Review')
      await editor
        .locator('.ribbon-body button')
        .filter({ hasText: /Check Accessibility/i })
        .first()
        .click()

      const a11yPane = editor.locator('.a11y-pane')
      await expect(a11yPane).toBeVisible(POLL)
      const headingCard = a11yPane
        .locator('.a11y-card')
        .filter({ hasText: /heading/i })
        .first()
      await expect(headingCard).toBeVisible(POLL)
      const fixBtn = headingCard.locator('.a11y-fix-btn').first()
      await expect(fixBtn).toBeVisible()
      await safeScreenshot(editor, 't4-accessibility-checker.png')

      // Click 1-click quick fix and verify H3 is promoted to H2
      await fixBtn.click()
      await expect(docPage.locator('h2')).toContainText('Skipped Heading Three', POLL)

      if (errors.length > 0) {
        console.log('[Test 4 diagnostics]', errors)
      }
    } finally {
      await closeAndSaveVideo(launched, 'req008-docs-t4')
    }
  })
})
