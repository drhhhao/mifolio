import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { moveCaret, wordDeleteBoundary } from '../src/renderer/editor/caret-keys'
import { applyCase, nextCaseMode, selectionText } from '../src/renderer/editor/case-transform'
import { unitRange } from '../src/renderer/editor/extend-selection'
import { alignSelectionOrTable } from '../src/renderer/editor/direction'
import { stepHangingIndent, stepParagraphIndent } from '../src/renderer/editor/indent'
import { compileFind, expandReplacement, findInDoc } from '../src/renderer/editor/find'
import { applyParagraphStyle } from '../src/renderer/components/ribbon-tabs'
import { insertNoteInline, type ReviewContext } from '../src/renderer/review-actions'
import {
  AUTOCORRECT_DEFAULTS,
  DEFAULT_FIRST_LETTER_EXCEPTIONS,
  DEFAULT_REPLACE_ENTRIES,
  resetAutocorrectPrefs,
} from '../src/renderer/autocorrect-pref'
import {
  documentKeyCommand,
  defaultChords,
  chordOwner,
} from '../src/renderer/keybindings'
import {
  recordCustomRepeat,
  recordTypedInput,
  repeatableAction,
} from '../src/renderer/commands/repeat'
import { runMenuCommand, type CommandHost } from '../src/renderer/commands/menu-commands'
import { SAVE_AS_EXPORT_FILTERS, saveAsExportFormat } from '../src/shared/save-as-format'
import { strings } from '../src/renderer/i18n/strings'

const editors: Editor[] = []

function makeEditor(paragraphs: string[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: paragraphs.map((text) => ({
        type: 'docParagraph',
        content: text ? [{ type: 'text', text }] : [],
      })),
    },
  })
  editors.push(editor)
  return editor
}

beforeEach(() => {
  resetAutocorrectPrefs()
})

afterEach(() => {
  while (editors.length > 0) editors.pop()!.destroy()
})

describe('Phase 2A Docs parity regressions', () => {
  it('E-H1: binds Ctrl+Up/Down and Ctrl+Shift+Up/Down to paragraph navigation on Windows', () => {
    expect(documentKeyCommand({}, 'Ctrl+Up', false)).toEqual({
      cmd: 'caret-move',
      payload: 'para-up',
    })
    expect(documentKeyCommand({}, 'Ctrl+Down', false)).toEqual({
      cmd: 'caret-move',
      payload: 'para-down',
    })
    expect(documentKeyCommand({}, 'Ctrl+Shift+Up', false)).toEqual({
      cmd: 'caret-move',
      payload: 'para-up-extend',
    })
    expect(documentKeyCommand({}, 'Ctrl+Shift+Down', false)).toEqual({
      cmd: 'caret-move',
      payload: 'para-down-extend',
    })

    const editor = makeEditor(['Alpha beta', 'Next paragraph'])
    // Caret in middle of P1 (after "Alpha") -> para-down lands at start of P2
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 6)))
    moveCaret(editor, 'para-down', false)
    expect(editor.state.selection.$head.parent.textContent).toBe('Next paragraph')
    expect(editor.state.selection.$head.parentOffset).toBe(0)

    // Caret in middle of P2 -> para-up lands at start of P2, second para-up lands at start of P1
    const p2Start = editor.state.selection.from
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, p2Start + 4)),
    )
    moveCaret(editor, 'para-up', false)
    expect(editor.state.selection.from).toBe(p2Start)
    moveCaret(editor, 'para-up', false)
    expect(editor.state.selection.from).toBe(1)
  })

  it('E-H2: Smart Cut & Paste collapses double spaces on delete and inserts word spaces on paste', () => {
    const editor = makeEditor(['Alpha beta gamma'])
    // Select "beta" (positions 7..11) and delete -> "Alpha gamma"
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 7, 11)))
    editor.commands.deleteSelection()
    expect(editor.state.doc.child(0).textContent).toBe('Alpha gamma')

    // Paste "beta" right before "Third" -> "beta Third"
    const e2 = makeEditor(['Third one'])
    e2.view.dispatch(e2.state.tr.setSelection(TextSelection.create(e2.state.doc, 1)))
    e2.view.dispatch(e2.state.tr.insertText('beta', 1, 1).setMeta('uiEvent', 'paste'))
    expect(e2.state.doc.child(0).textContent).toBe('beta Third one')

    // Paste "beta" between "Alpha" and "gamma" with no spaces -> "Alpha beta gamma"
    const e3 = makeEditor(['Alphagamma'])
    e3.view.dispatch(e3.state.tr.setSelection(TextSelection.create(e3.state.doc, 6)))
    e3.view.dispatch(e3.state.tr.insertText('beta', 6, 6).setMeta('uiEvent', 'paste'))
    expect(e3.state.doc.child(0).textContent).toBe('Alpha beta gamma')

    // Paste CJK text between CJK characters does not insert ASCII spaces
    const e4 = makeEditor(['你好世界'])
    e4.view.dispatch(e4.state.tr.setSelection(TextSelection.create(e4.state.doc, 3)))
    e4.view.dispatch(e4.state.tr.insertText('中国', 3, 3).setMeta('uiEvent', 'paste'))
    expect(e4.state.doc.child(0).textContent).toBe('你好中国世界')
  })

  it('E-M1 & E-M2: ships Word AutoCorrect defaults and enables sentence capitalization with exceptions', () => {
    const map = new Map(DEFAULT_REPLACE_ENTRIES.map(([from, to]) => [from, to]))
    expect(map.get('i')).toBe('I')
    expect(map.get('teh')).toBe('the')
    expect(map.get('adn')).toBe('and')
    expect(map.get('recieve')).toBe('receive')
    expect(map.get('seperate')).toBe('separate')
    expect(map.get('dont')).toBe("don't")
    expect(DEFAULT_REPLACE_ENTRIES.length).toBeGreaterThanOrEqual(80)

    expect(AUTOCORRECT_DEFAULTS.capitalize).toBe(true)
    for (const abbr of ['mr.', 'mrs.', 'ms.', 'dr.', 'prof.', 'e.g.', 'i.e.', 'etc.', 'fig.', 'vs.']) {
      expect(DEFAULT_FIRST_LETTER_EXCEPTIONS).toContain(abbr)
    }
  })

  it('E-M3: action-based undo grouping splits on Enter and caret jumps while keeping continuous typing grouped', () => {
    const editor = makeEditor([''])
    for (const ch of 'Hello') {
      editor.view.dispatch(editor.state.tr.insertText(ch))
    }
    // Split block (Enter) creates a history boundary
    editor.commands.splitBlock()
    for (const ch of 'world') {
      editor.view.dispatch(editor.state.tr.insertText(ch))
    }
    expect(editor.state.doc.childCount).toBe(2)
    expect(editor.state.doc.child(0).textContent).toBe('Hello')
    expect(editor.state.doc.child(1).textContent).toBe('world')

    // Single Undo removes only "world", keeping "Hello" on paragraph 1
    editor.commands.undo()
    expect(editor.state.doc.childCount).toBe(2)
    expect(editor.state.doc.child(0).textContent).toBe('Hello')
    expect(editor.state.doc.child(1).textContent).toBe('')

    // Caret jump splits typing into a new undo group
    const e2 = makeEditor([''])
    for (const ch of 'abc') e2.view.dispatch(e2.state.tr.insertText(ch))
    e2.view.dispatch(e2.state.tr.setSelection(TextSelection.create(e2.state.doc, 2)))
    e2.view.dispatch(e2.state.tr.setSelection(TextSelection.create(e2.state.doc, 4)))
    for (const ch of 'def') e2.view.dispatch(e2.state.tr.insertText(ch))
    e2.commands.undo()
    expect(e2.state.doc.child(0).textContent).toBe('abc')
  })

  it('E-M4 & E-M5: repeats custom keyboard actions and typing runs; binds Alt+Enter and Alt+Shift+Backspace', () => {
    expect(documentKeyCommand({}, 'Alt+Enter', false)).toEqual({ cmd: 'repeat' })
    expect(documentKeyCommand({}, 'F4', false)).toEqual({ cmd: 'repeat' })
    expect(documentKeyCommand({}, 'Alt+Shift+Backspace', false)).toEqual({ cmd: 'redo' })

    const editor = makeEditor(['Alpha', 'Beta'])
    let count = 0
    const action = () => {
      count++
      editor.commands.insertContent('!')
    }
    recordCustomRepeat(() => [editor], action, action)
    const act = repeatableAction([editor])
    expect(act?.kind).toBe('custom')
    if (act?.kind === 'custom') act.replay()
    expect(count).toBe(2)

    // Typing run repeat
    const e2 = makeEditor([''])
    e2.view.dispatch(e2.state.tr.insertText('a'))
    e2.view.dispatch(e2.state.tr.insertText('b'))
    e2.view.dispatch(e2.state.tr.insertText('c'))
    expect(repeatableAction([e2])).toEqual({ kind: 'typing', text: 'abc' })
    recordTypedInput(e2, 'd', 4, 5)
    expect(repeatableAction([e2])).toEqual({ kind: 'typing', text: 'abcd' })
  })

  it('E-M6: wordDeleteBoundary matches Word Ctrl+Backspace and Ctrl+Delete rules', () => {
    // D04: "Alpha beta| gamma" -> delete " beta" -> "Alpha| gamma"
    const s = 'Alpha beta gamma delta. Second'
    expect(wordDeleteBoundary(s, 10, -1)).toBe(5)
    // D05: "Alpha beta |gamma" -> delete "beta " -> "Alpha |gamma"
    expect(wordDeleteBoundary(s, 11, -1)).toBe(6)
    // D06: "Alpha be|ta gamma" -> delete "be" -> "Alpha |ta gamma"
    expect(wordDeleteBoundary(s, 8, -1)).toBe(6)
    // D10: "Alpha beta gamma delta.| Second" -> delete "."
    expect(wordDeleteBoundary(s, 23, -1)).toBe(22)
    // D07: "Alpha |beta gamma" -> delete "beta " -> "Alpha |gamma"
    expect(wordDeleteBoundary(s, 6, 1)).toBe(11)
    // D08: "Alpha be|ta gamma" -> delete "ta" (preserve trailing space)
    expect(wordDeleteBoundary(s, 8, 1)).toBe(10)
    // D09: "Alpha beta| gamma delta" -> delete " gamma" -> "Alpha beta| delta"
    expect(wordDeleteBoundary(s, 10, 1)).toBe(16)
    // D18: "Alpha beta gamma delta|. Second" -> delete ". " -> "Alpha beta gamma delta|Second"
    expect(wordDeleteBoundary(s, 22, 1)).toBe(24)

    expect(documentKeyCommand({}, 'Ctrl+Backspace', false)).toEqual({
      cmd: 'delete-word',
      payload: 'back',
    })
    expect(documentKeyCommand({}, 'Ctrl+Delete', false)).toEqual({
      cmd: 'delete-word',
      payload: 'forward',
    })
  })

  it('E-M9 / S-M1: insertNoteInline inserts a footnote/endnote directly without modal dialog', () => {
    const editor = makeEditor(['Body text'])
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 10)))
    let footnotes: Array<{ id: string; text: string }> = []
    let endnotes: Array<{ id: string; text: string }> = []
    let dirty = false
    const ctx = {
      editor,
      footnotes,
      endnotes,
      setFootnotes: (next: typeof footnotes) => {
        footnotes = next
      },
      setEndnotes: (next: typeof endnotes) => {
        endnotes = next
      },
      setNotesDirty: (v: boolean) => {
        dirty = v
      },
    } as unknown as ReviewContext

    const id = insertNoteInline(ctx, 'footnote')
    expect(id).toBeTruthy()
    expect(footnotes).toHaveLength(1)
    expect(footnotes[0]!.text).toBe('')
    expect(dirty).toBe(true)
    let foundRef = false
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'docNoteRef' && node.attrs.kind === 'footnote') foundRef = true
    })
    expect(foundRef).toBe(true)
  })

  it('E-M10: Shift+F3 follows lower -> Title -> UPPER -> lower and acts on enclosing word when collapsed', () => {
    const editor = makeEditor(['Alpha beta gamma'])
    // Collapsed caret inside "be|ta"
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 9)))
    expect(selectionText(editor)).toBe('beta')
    applyCase(editor, nextCaseMode(selectionText(editor)))
    expect(editor.state.doc.child(0).textContent).toBe('Alpha Beta gamma')
    expect(editor.state.selection.empty).toBe(true)
    expect(editor.state.selection.from).toBe(9)

    applyCase(editor, nextCaseMode(selectionText(editor)))
    expect(editor.state.doc.child(0).textContent).toBe('Alpha BETA gamma')

    applyCase(editor, nextCaseMode(selectionText(editor)))
    expect(editor.state.doc.child(0).textContent).toBe('Alpha beta gamma')
  })

  it('E-M12 & E-M13: F8 word selection includes trailing spaces and paragraph selection includes pilcrow', () => {
    const editor = makeEditor(['Alpha beta gamma', 'Second para'])
    // Word around "be|ta" (pos 9) includes trailing space: "beta "
    const [wFrom, wTo] = unitRange(editor.state.doc, 9, 1)
    expect(editor.state.doc.textBetween(wFrom, wTo)).toBe('beta ')

    // Paragraph unit around P1 extends to start of P2 (crossing the paragraph boundary)
    const [pFrom, pTo] = unitRange(editor.state.doc, 9, 3)
    expect(pFrom).toBe(1)
    expect(pTo).toBeGreaterThan(17)

    // Shift+End is bound on Windows
    expect(documentKeyCommand({}, 'Shift+End', false)).toEqual({
      cmd: 'caret-move',
      payload: 'line-end-extend',
    })
  })

  it('E-M14: applying Normal style (Ctrl+Shift+N) converts a list item back to docParagraph', () => {
    const editor = makeEditor(['List item text'])
    editor.chain().setNode('docListItem', { kind: 'bullet', numId: '1', ilvl: 0 }).run()
    expect(editor.state.doc.child(0).type.name).toBe('docListItem')
    applyParagraphStyle(editor, 'p')
    expect(editor.state.doc.child(0).type.name).toBe('docParagraph')
  })

  it('S-M2 & S-M3: indent and hanging indent step by defaultTabStop and Ctrl+T x2 increases hanging indent', () => {
    const editor = makeEditor(['Chinese default tab stop paragraph'])
    ;(editor.storage as { tabStops: { defaultTabStopTwips: number | null } }).tabStops.defaultTabStopTwips = 420
    stepParagraphIndent(editor, 1)
    expect(editor.state.doc.child(0).attrs.indentLeft).toBe(420)
    stepParagraphIndent(editor, 1)
    expect(editor.state.doc.child(0).attrs.indentLeft).toBe(840)
    stepParagraphIndent(editor, -1)
    expect(editor.state.doc.child(0).attrs.indentLeft).toBe(420)

    const e2 = makeEditor(['Hanging indent paragraph'])
    ;(e2.storage as { tabStops: { defaultTabStopTwips: number | null } }).tabStops.defaultTabStopTwips = 420
    stepHangingIndent(e2, 1)
    expect(e2.state.doc.child(0).attrs.indentLeft).toBe(420)
    expect(e2.state.doc.child(0).attrs.indentFirstLine).toBe(-420)
    stepHangingIndent(e2, 1)
    expect(e2.state.doc.child(0).attrs.indentLeft).toBe(840)
    expect(e2.state.doc.child(0).attrs.indentFirstLine).toBe(-840)
  })

  it('S-M9 & S-M10: case-insensitive Replace matches case and Wildcard search is case-sensitive', () => {
    const mk = (text: string) => ({
      from: 1,
      to: 1 + text.length,
      text,
      groups: null,
      blockText: text,
      offset: 0,
    })
    expect(expandReplacement('dog', mk('cat'), 'literal', { matchCase: false })).toEqual(['dog'])
    expect(expandReplacement('dog', mk('Cat'), 'literal', { matchCase: false })).toEqual(['Dog'])
    expect(expandReplacement('dog', mk('CAT'), 'literal', { matchCase: false })).toEqual(['DOG'])
    // Explicit matchCase or capitalized replacement stays verbatim
    expect(expandReplacement('dog', mk('CAT'), 'literal', { matchCase: true })).toEqual(['dog'])
    expect(expandReplacement('Dog', mk('CAT'), 'literal', { matchCase: false })).toEqual(['Dog'])

    // Wildcard search enforces case sensitivity even when matchCase is false
    const editor = makeEditor(['cat Cat CAT concat'])
    const compiled = compileFind('<[Cc]at>', {
      mode: 'wildcard',
      matchCase: false,
      wholeWord: false,
      matchWidth: false,
    })
    expect(compiled.ok).toBe(true)
    if (compiled.ok) {
      const hits = findInDoc(editor.state.doc, compiled.query, {
        mode: 'wildcard',
        matchCase: false,
        wholeWord: false,
        matchWidth: false,
      })
      expect(hits.map((h) => h.text)).toEqual(['cat', 'Cat'])
    }
  })

  it('S-M11: Ctrl+Shift+L applies ListBullet style via ensureListBulletStyle', () => {
    const editor = makeEditor(['Item one'])
    const ensureListBulletStyle = vi.fn(() => 'ListBullet')
    const host = {
      editor,
      hasDoc: true,
      listNumId: () => '1',
      ensureListBulletStyle,
    } as unknown as CommandHost
    runMenuCommand(host, 'bullets', 'on')
    expect(ensureListBulletStyle).toHaveBeenCalledWith('1')
    expect(editor.state.doc.child(0).type.name).toBe('docListItem')
    expect(editor.state.doc.child(0).attrs.styleId).toBe('ListBullet')
  })

  it('S-M12 & S-M13: alignment shortcuts toggle back to left and Ctrl+Shift+J binds align-distributed', () => {
    const editor = makeEditor(['Center me'])
    alignSelectionOrTable(editor, 'center')
    expect(editor.state.doc.child(0).attrs.align).toBe('center')
    alignSelectionOrTable(editor, 'center')
    expect(editor.state.doc.child(0).attrs.align).toBeNull()

    alignSelectionOrTable(editor, 'right')
    expect(editor.state.doc.child(0).attrs.align).toBe('right')
    alignSelectionOrTable(editor, 'right')
    expect(editor.state.doc.child(0).attrs.align).toBeNull()

    expect(documentKeyCommand({}, 'Ctrl+Shift+J', false)).toEqual({ cmd: 'align-distributed' })
  })

  it('S-M14 & C-M1 & C-M2: F12 family, Ctrl+Shift+S -> styles-pane, Ctrl+Tab released for Docs', () => {
    expect(documentKeyCommand({}, 'F12', false)).toEqual({ cmd: 'save-as' })
    expect(documentKeyCommand({}, 'Shift+F12', false)).toEqual({ cmd: 'save' })
    expect(documentKeyCommand({}, 'Ctrl+F12', false)).toEqual({ cmd: 'open' })
    expect(documentKeyCommand({}, 'Ctrl+Shift+F12', false)).toEqual({ cmd: 'print' })
    expect(documentKeyCommand({}, 'Ctrl+Shift+S', false)).toEqual({ cmd: 'styles-pane' })
    expect(defaultChords('save-as', false)).toEqual(['F12'])
    expect(chordOwner({}, 'Ctrl+Tab', false)).toMatchObject({ kind: 'fixed', row: { id: 'tab-char' } })
  })

  it('C-H5 / C-M11 / C-M16 / C-M17: Save As filters, close prompt template, and zh i18n cleanup', () => {
    expect(SAVE_AS_EXPORT_FILTERS.map((f) => f.extensions[0])).toEqual([
      'dotx',
      'pdf',
      'html',
      'md',
      'txt',
    ])
    expect(saveAsExportFormat('a.dotx')).toBe('dotx')
    expect(saveAsExportFormat('a.txt')).toBe('txt')

    // C-M11: closeUnsavedMsg includes {name} placeholder in docs-main.ts
    const mainSrc = readFileSync(join(__dirname, '../src/main/docs-main.ts'), 'utf8')
    expect(mainSrc).toContain("closeUnsavedMsg: '是否保存对“{name}”的更改？'")
    expect(mainSrc).toContain('closeUnsavedMsg: \'Do you want to save changes to "{name}"?\'')

    // C-M16 & C-M17: zh strings localized and contextual table tabs use Word zh names
    expect(strings.zh.ribbonTabTableDesign).toBe('表设计')
    expect(strings.zh.ribbonTabTableLayout).toBe('表布局')
    expect(strings.zh.ribbonCheckAccessibility).toBe('检查辅助功能')
    expect(strings.zh.ribbonGroupAccessibility).toBe('辅助功能')
    expect(strings.zh.ribbonAutoFit).toBe('自动调整')
    expect(strings.zh.ribbonRepeatHeaderRows).toBe('重复标题行')
    expect(strings.zh.appPrintRangeSelection).toBe('打印所选内容')
    expect(strings.zh.appPrintPagesPerSheet).toBe('每版页数')
  })
})
