/**
 * Wave 3B Docs host wiring verification tests (P2-01, P2-06, P2-08).
 *
 * Verifies live EditableSplitPane replacement, offline AccessibilityCheckerPane
 * command/menu/ribbon/App integration, InkOverlay palm rejection wiring, and
 * 4-layer RevealFormattingDialog clear/edit actions.
 */
// @vitest-environment jsdom
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { COMMANDS } from '../src/shared/commands'
import { DOCS_MENU } from '../src/shared/menu-layout'
import {
  MENU_COMMAND_HANDLERS,
  runMenuCommand,
  type CommandHost,
} from '../src/renderer/commands/menu-commands'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { applyA11yQuickFix, checkDocumentAccessibility } from '../src/renderer/editor/a11y-checker'

const SRC_ROOT = join(__dirname, '../src/renderer')
const appSource = readFileSync(join(SRC_ROOT, 'App.tsx'), 'utf8')
const ribbonSource = readFileSync(join(SRC_ROOT, 'components/Ribbon.tsx'), 'utf8')
const ribbonTabsSource = readFileSync(join(SRC_ROOT, 'components/ribbon-tabs.tsx'), 'utf8')

function createEditor(content: Record<string, unknown>): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content,
  })
}

describe('Wave 3B Docs wiring: P2-01 EditableSplitPane', () => {
  it('replaces the read-only splitHtml pane with live EditableSplitPane in App.tsx', () => {
    expect(appSource).toContain(
      "import { EditableSplitPane } from './components/EditableSplitPane'",
    )
    expect(appSource).toContain('<EditableSplitPane')
    expect(appSource).toContain('primaryEditor={editor}')
    expect(appSource).toContain('editable={!isProtected && !readMode}')
    // Old read-only HTML mirror and debounced timer must be gone
    expect(appSource).not.toContain('splitHtml')
    expect(appSource).not.toContain('setSplitHtml')
    expect(appSource).not.toContain('dangerouslySetInnerHTML={{ __html: splitHtml }}')
  })
})

describe('Wave 3B Docs wiring: P2-08 Accessibility Checker & InkOverlay palmRejection', () => {
  it('registers tools-accessibility in COMMANDS, DOCS_MENU Tools menu, and MENU_COMMAND_HANDLERS', () => {
    expect(COMMANDS).toHaveProperty('tools-accessibility')
    expect(COMMANDS['tools-accessibility']).toEqual({})
    expect(typeof MENU_COMMAND_HANDLERS['tools-accessibility']).toBe('function')

    const toolsMenu = DOCS_MENU.find((top) => top.label === 'menuTools')
    expect(toolsMenu).toBeDefined()
    expect(toolsMenu!.items).toContain('tools-accessibility')
  })

  it('routes tools-accessibility through CommandHost.toggleAccessibilityPane only when a doc is open', () => {
    const toggleAccessibilityPane = vi.fn()
    const openHost = {
      editor: null,
      hasDoc: true,
      toggleAccessibilityPane,
    } as unknown as CommandHost
    runMenuCommand(openHost, 'tools-accessibility')
    expect(toggleAccessibilityPane).toHaveBeenCalledTimes(1)

    const closedHost = {
      editor: null,
      hasDoc: false,
      toggleAccessibilityPane,
    } as unknown as CommandHost
    runMenuCommand(closedHost, 'tools-accessibility')
    expect(toggleAccessibilityPane).toHaveBeenCalledTimes(1)
  })

  it('wires Check Accessibility into ReviewTab and forwards showAccessibilityPane through Ribbon', () => {
    expect(ribbonSource).toContain('showAccessibilityPane')
    expect(ribbonTabsSource).toContain("runCommand('tools-accessibility')")
    expect(ribbonTabsSource).toContain('showAccessibilityPane')
  })

  it('mounts AccessibilityCheckerPane and passes palmRejection={true} to InkOverlay in App.tsx', () => {
    expect(appSource).toContain(
      "import { AccessibilityCheckerPane } from './components/AccessibilityCheckerPane'",
    )
    expect(appSource).toContain('<AccessibilityCheckerPane')
    expect(appSource).toContain('checkDocumentAccessibility(editor.state.doc')
    expect(appSource).toContain('applyA11yQuickFix(editor, issue, customValue)')
    expect(appSource).toContain('onSelectPos={handleSelectA11yPos}')
    expect(appSource).toContain('onQuickFix={handleA11yQuickFix}')
    expect(appSource).toContain('onRefresh={refreshA11yIssues}')

    // InkOverlay palm rejection must be explicitly enabled
    const inkBlockStart = appSource.indexOf('<InkOverlay')
    expect(inkBlockStart).toBeGreaterThan(-1)
    const inkBlock = appSource.slice(inkBlockStart, inkBlockStart + 450)
    expect(inkBlock).toContain('palmRejection={true}')
  })

  it('audits and quick-fixes a skipped heading issue on a live Tiptap editor', () => {
    const editor = createEditor({
      type: 'doc',
      content: [
        { type: 'docHeading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Title' }] },
        { type: 'docHeading', attrs: { level: 3 }, content: [{ type: 'text', text: 'Skipped' }] },
      ],
    })
    try {
      const issues = checkDocumentAccessibility(editor.state.doc)
      const headingIssue = issues.find((i) => i.ruleId === 'skipped-heading-level')
      expect(headingIssue).toBeDefined()
      expect(headingIssue!.quickFix?.targetLevel).toBe(2)

      const applied = applyA11yQuickFix(editor, headingIssue!)
      expect(applied).toBe(true)

      const remaining = checkDocumentAccessibility(editor.state.doc)
      expect(remaining.find((i) => i.ruleId === 'skipped-heading-level')).toBeUndefined()
    } finally {
      editor.destroy()
    }
  })
})

describe('Wave 3B Docs wiring: P2-06 RevealFormattingDialog 4-layer actions', () => {
  it('registers clear-para-formatting and clear-char-formatting commands and executes them on a live editor', () => {
    expect(COMMANDS).toHaveProperty('clear-para-formatting')
    expect(COMMANDS).toHaveProperty('clear-char-formatting')
    expect(typeof MENU_COMMAND_HANDLERS['clear-para-formatting']).toBe('function')
    expect(typeof MENU_COMMAND_HANDLERS['clear-char-formatting']).toBe('function')

    const editor = createEditor({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { align: 'right', indentLeft: 720, spaceBefore: 240 },
          content: [
            {
              type: 'text',
              text: 'Formatted text',
              marks: [{ type: 'bold' }, { type: 'italic' }],
            },
          ],
        },
      ],
    })
    try {
      editor.commands.setTextSelection({ from: 1, to: 15 })
      const host = { editor, hasDoc: true } as unknown as CommandHost

      // Clear direct paragraph formatting (Ctrl+Q equivalent)
      runMenuCommand(host, 'clear-para-formatting')
      const paraAttrs = editor.state.doc.child(0).attrs
      expect(paraAttrs.align).toBeNull()
      expect(paraAttrs.indentLeft).toBeNull()
      expect(paraAttrs.spaceBefore).toBeNull()
      // Text marks remain until clear-char-formatting runs
      expect(editor.isActive('bold')).toBe(true)

      // Clear direct character formatting (Ctrl+Space equivalent)
      editor.commands.setTextSelection({ from: 1, to: 15 })
      runMenuCommand(host, 'clear-char-formatting')
      expect(editor.isActive('bold')).toBe(false)
      expect(editor.isActive('italic')).toBe(false)
    } finally {
      editor.destroy()
    }
  })

  it('wires 4-layer style diffing and clear/edit callbacks to RevealFormattingDialog in App.tsx', () => {
    const dialogStart = appSource.indexOf('<RevealFormattingDialog')
    expect(dialogStart).toBeGreaterThan(-1)
    const dialogBlock = appSource.slice(dialogStart, dialogStart + 1400)
    expect(dialogBlock).toContain('styles={ribbonStyles}')
    expect(dialogBlock).toContain("runCommand('clear-para-formatting')")
    expect(dialogBlock).toContain("runCommand('clear-char-formatting')")
    expect(dialogBlock).toContain("runCommand('font-dialog')")
    expect(dialogBlock).toContain("runCommand('paragraph-dialog')")
    expect(dialogBlock).toContain('onClearDirectParagraph=')
    expect(dialogBlock).toContain('onClearDirectCharacter=')
    expect(dialogBlock).toContain('onEditFont=')
    expect(dialogBlock).toContain('onEditParagraph=')
    expect(dialogBlock).toContain('onModifyStyle=')
  })
})
