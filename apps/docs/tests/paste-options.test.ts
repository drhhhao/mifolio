/**
 * Paste options for foreign HTML: the default-mode setting, the per-paste
 * handshake shared by the paste entry points, and the merge-formatting
 * transform (keep emphasis and structure, format text and paragraphs like
 * typing at the insertion point).
 */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import type { Mark, Node as PmNode } from '@tiptap/pm/model'
import { DOMParser as PmDOMParser, Fragment, Slice as PmSlice } from '@tiptap/pm/model'
import type { EditorState, Transaction } from '@tiptap/pm/state'
import { TextSelection } from '@tiptap/pm/state'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { LocaleProvider, setModuleLang } from '../src/renderer/i18n/locale'
import { PasteOptionsChip } from '../src/renderer/components/PasteOptionsChip'
import { insertTableAt } from '../src/renderer/components/ribbon-tabs'
import {
  applyTablePasteMode,
  armPlainPaste,
  beginForeignPaste,
  capturePasteRestore,
  caretParaFormat,
  caretStyleMark,
  consumeForeignPaste,
  defaultPasteMode,
  forceNextPasteMode,
  htmlContainsTable,
  isTablePasteContext,
  lastForeignPasteMode,
  mergeFormattingFragment,
  parseTableFromHtml,
  revertPaste,
  setDefaultPasteMode,
  stashPastePayload,
  takePastePayload,
  takePlainPaste,
  takeTextReroute,
  type PasteMode,
  type PasteRestore,
} from '../src/renderer/editor/paste-options'
import { pasteTextSlice } from '../src/renderer/editor/paste-text'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
Object.assign(window, { desktop: { onLanguageChanged: () => () => undefined } })
setModuleLang('en')

class FakeDataTransfer {
  private data = new Map<string, string>()
  setData(type: string, value: string) {
    this.data.set(type, value)
  }
  getData(type: string) {
    return this.data.get(type) ?? ''
  }
}
class FakeClipboardEvent extends Event {
  clipboardData: FakeDataTransfer | null
  constructor(type: string, init?: { clipboardData?: FakeDataTransfer }) {
    super(type)
    this.clipboardData = init?.clipboardData ?? null
  }
}
;(globalThis as Record<string, unknown>).DataTransfer = FakeDataTransfer
;(globalThis as Record<string, unknown>).ClipboardEvent = FakeClipboardEvent

const FOREIGN = `<meta charset='utf-8'><p style="font-family: Arial;">web text</p>`
const INTERNAL = `<div data-pm-slice="1 1 []"><p>ours</p></div>`

function makeEditor() {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { align: 'both', lineSpacing: 2, indentLeft: 240 },
          content: [
            {
              type: 'text',
              text: 'host',
              marks: [{ type: 'docTextStyle', attrs: { font: 'Calibri', fontAscii: 'Calibri' } }],
            },
          ],
        },
      ],
    },
  })
}

beforeEach(() => {
  localStorage.clear()
  beginForeignPaste('') // reset the handshake between tests
})

describe('default paste mode setting', () => {
  it('defaults to keep-source and persists changes', () => {
    expect(defaultPasteMode()).toBe('source')
    setDefaultPasteMode('merge')
    expect(defaultPasteMode()).toBe('merge')
    setDefaultPasteMode('source')
    expect(defaultPasteMode()).toBe('source')
  })

  it('ignores garbage stored values', () => {
    localStorage.setItem('aidocs.pasteFromOtherApps', 'banana')
    expect(defaultPasteMode()).toBe('source')
  })
})

describe('per-paste handshake', () => {
  it('arms for both foreign and internal rich HTML, keeping internal default runs intact', () => {
    expect(beginForeignPaste(FOREIGN)).toBe(true)
    expect(consumeForeignPaste()).toBe('source')
    // Internal rich paste arms the chip handshake too, defaulting to 'source'
    // (consumeForeignPaste returns null so transformPasted preserves internal runs)
    expect(beginForeignPaste(INTERNAL)).toBe(true)
    expect(consumeForeignPaste()).toBeNull()
    expect(lastForeignPasteMode()).toBe('source')
    // Explicit override modes apply to internal HTML as well
    forceNextPasteMode('merge')
    expect(beginForeignPaste(INTERNAL)).toBe(true)
    expect(consumeForeignPaste()).toBe('merge')
    forceNextPasteMode('text')
    expect(beginForeignPaste(INTERNAL)).toBe(true)
    expect(consumeForeignPaste()).toBe('text')
    expect(takeTextReroute()).toBe(true)
    expect(beginForeignPaste('')).toBe(false)
  })

  it('the armed mode follows the setting and a one-shot force wins once', () => {
    setDefaultPasteMode('merge')
    beginForeignPaste(FOREIGN)
    expect(consumeForeignPaste()).toBe('merge')
    forceNextPasteMode('text')
    beginForeignPaste(FOREIGN)
    expect(consumeForeignPaste()).toBe('text')
    beginForeignPaste(FOREIGN)
    expect(consumeForeignPaste()).toBe('merge')
  })

  it('text mode raises the reroute and records the consumed mode', () => {
    forceNextPasteMode('text')
    beginForeignPaste(FOREIGN)
    expect(takeTextReroute()).toBe(false)
    consumeForeignPaste()
    expect(lastForeignPasteMode()).toBe('text')
    expect(takeTextReroute()).toBe(true)
    expect(takeTextReroute()).toBe(false)
  })

  it('a new paste clears the previous paste state', () => {
    forceNextPasteMode('text')
    beginForeignPaste(FOREIGN)
    consumeForeignPaste()
    beginForeignPaste(FOREIGN)
    expect(lastForeignPasteMode()).toBeNull()
    expect(takeTextReroute()).toBe(false)
  })
})

describe('paste and match style flag (#2856)', () => {
  it('arms a one-shot plain paste for the next paste event', () => {
    armPlainPaste()
    expect(takePlainPaste()).toBe(true)
    expect(takePlainPaste()).toBe(false)
  })

  it('the armed flag expires, leaving a later paste to its own semantics', () => {
    vi.useFakeTimers()
    try {
      armPlainPaste()
      vi.advanceTimersByTime(501)
      expect(takePlainPaste()).toBe(false)
    } finally {
      vi.useRealTimers()
    }
  })
})

describe('chip payload stash', () => {
  it('stores prose payloads and consumes once', () => {
    stashPastePayload({ html: FOREIGN, text: 'web text', mode: 'source' })
    expect(takePastePayload()?.text).toBe('web text')
    expect(takePastePayload()).toBeNull()
  })

  it('never stores image-only payloads', () => {
    stashPastePayload({ html: '<img src="https://x/y.png">', text: '', mode: 'source' })
    expect(takePastePayload()).toBeNull()
  })
})

describe('mergeFormattingFragment', () => {
  it('replaces run styles with the caret style, keeps emphasis, clones paragraph format', () => {
    const editor = makeEditor()
    const schema = editor.state.schema
    const $host = editor.state.doc.resolve(2)
    const style = caretStyleMark($host.marks(), schema)
    const paraAttrs = caretParaFormat($host, schema)
    expect(style?.attrs.font).toBe('Calibri')
    expect(paraAttrs).toMatchObject({ align: 'both', lineSpacing: 2, indentLeft: 240 })

    const arial = schema.marks.docTextStyle!.create({
      font: 'Arial',
      fontAscii: 'Arial',
      sizeHalfPoints: 24,
      color: '222222',
    })
    const bold = schema.marks.bold!.create()
    const pasted = Fragment.from([
      schema.nodes.docParagraph!.create(null, [
        schema.text('plain ', [arial]),
        schema.text('strong', [arial, bold]),
      ]),
      schema.nodes.docParagraph!.create(null, [schema.text('second', [arial])]),
    ])

    const merged = mergeFormattingFragment(pasted, schema, style, paraAttrs)
    const runs: Array<{ text: string; marks: readonly Mark[] }> = []
    const paras: PmNode[] = []
    merged.forEach((node) => {
      paras.push(node)
      node.descendants((child) => {
        if (child.isText) runs.push({ text: child.text ?? '', marks: child.marks })
        return true
      })
    })
    for (const para of paras) {
      expect(para.attrs).toMatchObject({ align: 'both', lineSpacing: 2, indentLeft: 240 })
    }
    for (const run of runs) {
      const docStyle = run.marks.find((mark) => mark.type.name === 'docTextStyle')
      expect(docStyle?.attrs).toMatchObject({ font: 'Calibri', fontAscii: 'Calibri' })
      expect(docStyle?.attrs.color).toBeNull()
    }
    expect(
      runs.find((run) => run.text === 'strong')?.marks.some((mark) => mark.type.name === 'bold'),
    ).toBe(true)
    editor.destroy()
  })

  it('with no caret style the pasted text follows the document default', () => {
    const editor = makeEditor()
    const schema = editor.state.schema
    const arial = schema.marks.docTextStyle!.create({ font: 'Arial', fontAscii: 'Arial' })
    const pasted = Fragment.from(
      schema.nodes.docParagraph!.create(null, [schema.text('web', [arial])]),
    )
    const merged = mergeFormattingFragment(pasted, schema, null, null)
    let styleSeen = false
    merged.forEach((node) =>
      node.descendants((child) => {
        if (child.isText && child.marks.some((mark) => mark.type.name === 'docTextStyle')) {
          styleSeen = true
        }
        return true
      }),
    )
    expect(styleSeen).toBe(false)
    editor.destroy()
  })
})

// ── chip re-apply: undo the paste, restore the insertion point, paste again ─

const ARIAL_P = `<meta charset='utf-8'><p><span style="font-family: Arial;">web text</span></p>`
const H1 = `<meta charset='utf-8'><h1><span style="font-family: Arial;">Title</span></h1>`

/** An editor with the two App paste lanes a mode change depends on: the
 *  transformPasted merge branch and the empty-paragraph wholesale lane
 *  (plus the text-mode reroute), all reading the current insertion point. */
function makePasteEditor() {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          content: [
            {
              type: 'text',
              text: 'host',
              marks: [{ type: 'docTextStyle', attrs: { font: 'Calibri', fontAscii: 'Calibri' } }],
            },
          ],
        },
        { type: 'docParagraph' },
      ],
    },
    editorProps: {
      transformPasted: (slice, view) => {
        const mode = consumeForeignPaste()
        if (mode !== 'merge') return slice
        const schema = view.state.schema
        const marks = view.state.storedMarks ?? view.state.selection.$from.marks()
        return new PmSlice(
          mergeFormattingFragment(
            slice.content,
            schema,
            caretStyleMark(marks, schema),
            caretParaFormat(view.state.selection.$from, schema),
          ),
          slice.openStart,
          slice.openEnd,
        )
      },
      handlePaste: (view, event) => {
        const data = event.clipboardData!
        const html = data.getData('text/html')
        if (takeTextReroute()) {
          const slice = pasteTextSlice(data.getData('text/plain'), view.state.selection.$from, view)
          view.dispatch(view.state.tr.replaceSelection(slice))
          return true
        }
        const { $from, empty } = view.state.selection
        if (!(html && empty && $from.parent.isTextblock && $from.parent.content.size === 0)) {
          return false
        }
        const dom = new window.DOMParser().parseFromString(html, 'text/html')
        let content = PmDOMParser.fromSchema(view.state.schema).parse(dom.body).content
        if (lastForeignPasteMode() === 'merge') {
          const schema = view.state.schema
          const marks = view.state.storedMarks ?? $from.marks()
          content = mergeFormattingFragment(
            content,
            schema,
            caretStyleMark(marks, schema),
            caretParaFormat($from, schema),
          )
        }
        view.dispatch(view.state.tr.replaceWith($from.before(1), $from.after(1), content))
        return true
      },
    },
  })
}

function fakePasteEvent(html: string, text: string): ClipboardEvent {
  return {
    clipboardData: { getData: (type: string) => (type === 'text/html' ? html : text) },
  } as unknown as ClipboardEvent
}

/** The chip's handshake around a paste: remember the state the paste starts
 *  from, snapshot the restore when it lands. */
function pasteWithRestore(editor: Editor, html: string, text: string, mode: PasteMode) {
  let before: EditorState | null = null
  let restore: PasteRestore | null = null
  const onBefore = ({ transaction }: { transaction: Transaction }) => {
    if (transaction.docChanged) before = editor.state
  }
  const onTransaction = ({
    transaction,
    appendedTransactions,
  }: {
    transaction: Transaction
    appendedTransactions: Transaction[]
  }) => {
    if (transaction.docChanged && before) {
      restore = capturePasteRestore(before, [transaction, ...appendedTransactions])
    }
  }
  editor.on('beforeTransaction', onBefore)
  editor.on('transaction', onTransaction)
  forceNextPasteMode(mode)
  beginForeignPaste(html)
  editor.view.pasteHTML(html, fakePasteEvent(html, text))
  editor.off('beforeTransaction', onBefore)
  editor.off('transaction', onTransaction)
  return restore!
}

function reapply(
  editor: Editor,
  restore: PasteRestore,
  html: string,
  text: string,
  mode: PasteMode,
) {
  const revert = revertPaste(editor.state, restore)
  expect(revert).not.toBeNull()
  editor.view.dispatch(revert!)
  return pasteWithRestore(editor, html, text, mode)
}

function caretIntoEmptyParagraph(editor: Editor) {
  const calibri = editor.state.schema.marks.docTextStyle!.create({
    font: 'Calibri',
    fontAscii: 'Calibri',
  })
  const pos = editor.state.doc.content.size - 1
  editor.view.dispatch(
    editor.state.tr
      .setSelection(TextSelection.create(editor.state.doc, pos))
      .setStoredMarks([calibri]),
  )
}

function runFonts(editor: Editor): string[] {
  const out: string[] = []
  editor.state.doc.descendants((node) => {
    if (node.isText) {
      const style = node.marks.find((mark) => mark.type.name === 'docTextStyle')
      out.push(`${node.text}:${style?.attrs.font ?? '-'}`)
    }
    return true
  })
  return out
}

const blockTypes = (editor: Editor) =>
  editor.state.doc.content.content.map((node) => node.type.name)

describe('chip re-apply restores the insertion point', () => {
  it('merge and text after a keep-source paste into an empty paragraph adopt the caret style', () => {
    const editor = makePasteEditor()
    caretIntoEmptyParagraph(editor)
    const pre = editor.state.doc
    let restore = pasteWithRestore(editor, ARIAL_P, 'web text', 'source')
    expect(runFonts(editor)).toEqual(['host:Calibri', 'web text:Arial'])

    restore = reapply(editor, restore, ARIAL_P, 'web text', 'merge')
    expect(runFonts(editor)).toEqual(['host:Calibri', 'web text:Calibri'])

    restore = reapply(editor, restore, ARIAL_P, 'web text', 'text')
    expect(runFonts(editor)).toEqual(['host:Calibri', 'web text:Calibri'])

    restore = reapply(editor, restore, ARIAL_P, 'web text', 'source')
    expect(runFonts(editor)).toEqual(['host:Calibri', 'web text:Arial'])

    const revert = revertPaste(editor.state, restore)!
    expect(revert.doc.eq(pre)).toBe(true)
    expect(revert.selection.empty).toBe(true)
    expect(revert.selection.$from.parent.content.size).toBe(0)
    editor.destroy()
  })

  it('a heading pasted onto an empty paragraph keeps the wholesale lane on every mode change', () => {
    const editor = makePasteEditor()
    caretIntoEmptyParagraph(editor)
    let restore = pasteWithRestore(editor, H1, 'Title', 'text')
    expect(blockTypes(editor)).toEqual(['docParagraph', 'docParagraph'])

    restore = reapply(editor, restore, H1, 'Title', 'source')
    expect(blockTypes(editor)).toEqual(['docParagraph', 'docHeading'])
    expect(runFonts(editor)).toEqual(['host:Calibri', 'Title:Arial'])

    restore = reapply(editor, restore, H1, 'Title', 'text')
    expect(blockTypes(editor)).toEqual(['docParagraph', 'docParagraph'])
    expect(runFonts(editor)).toEqual(['host:Calibri', 'Title:Calibri'])

    reapply(editor, restore, H1, 'Title', 'source')
    expect(blockTypes(editor)).toEqual(['docParagraph', 'docHeading'])
    editor.destroy()
  })

  it('a mode change is one undo step back to the original paste and is not tracked as a deletion', () => {
    vi.useFakeTimers()
    try {
      const editor = makePasteEditor()
      caretIntoEmptyParagraph(editor)
      const restore = pasteWithRestore(editor, ARIAL_P, 'web text', 'source')
      const afterPaste = editor.state.doc
      vi.advanceTimersByTime(2000)
      const revert = revertPaste(editor.state, restore)!
      expect(revert.getMeta('trackIgnore')).toBe(true)
      reapply(editor, restore, ARIAL_P, 'web text', 'merge')
      expect(runFonts(editor)).toEqual(['host:Calibri', 'web text:Calibri'])
      expect(editor.commands.undo()).toBe(true)
      expect(editor.state.doc.eq(afterPaste)).toBe(true)
      expect(runFonts(editor)).toEqual(['host:Calibri', 'web text:Arial'])
      editor.destroy()
    } finally {
      vi.useRealTimers()
    }
  })

  it('revertPaste refuses a document the paste no longer fits', () => {
    const editor = makePasteEditor()
    caretIntoEmptyParagraph(editor)
    const restore = pasteWithRestore(editor, ARIAL_P, 'web text', 'source')
    editor.commands.setContent('<p>replaced</p>')
    expect(revertPaste(editor.state, restore)).toBeNull()
    editor.destroy()
  })
})

describe('PasteOptionsChip (Ctrl)+K/M/T trigger and internal rich paste', () => {
  it('appears on internal rich paste and switches mode via Ctrl then M / T / K hands-free', () => {
    const editor = makePasteEditor()
    caretIntoEmptyParagraph(editor)
    vi.spyOn(editor.view, 'coordsAtPos').mockReturnValue({
      left: 100,
      right: 120,
      top: 100,
      bottom: 120,
    })
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    act(() => {
      root.render(
        createElement(LocaleProvider, {
          initial: 'en',
          children: createElement(PasteOptionsChip, { editor }),
        }),
      )
    })

    // Simulate an internal rich paste (with data-pm-slice)
    const internalRich = `<div data-pm-slice="1 1 []"><p><span style="font-family: Arial;">internal text</span></p></div>`
    act(() => {
      expect(beginForeignPaste(internalRich)).toBe(true)
      stashPastePayload({ html: internalRich, text: 'internal text', mode: 'source' })
      editor.view.pasteHTML(internalRich, fakePasteEvent(internalRich, 'internal text'))
    })
    expect(host.querySelector('[data-testid="paste-options-chip"]')).not.toBeNull()
    expect(host.querySelector('.paste-chip-menu')).toBeNull()

    // Ctrl+Z (combo) must NOT open the paste options popover
    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Control', ctrlKey: true }))
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'z', ctrlKey: true }))
      window.dispatchEvent(new KeyboardEvent('keyup', { key: 'Control' }))
    })
    expect(host.querySelector('.paste-chip-menu')).toBeNull()

    // Standalone Ctrl opens the popover
    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Control', ctrlKey: true }))
      window.dispatchEvent(new KeyboardEvent('keyup', { key: 'Control' }))
    })
    expect(host.querySelector('.paste-chip-menu')).not.toBeNull()

    // Pressing M switches to Merge Formatting and dismisses the chip hands-free
    act(() => {
      window.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'm', bubbles: true, cancelable: true }),
      )
    })
    expect(host.querySelector('[data-testid="paste-options-chip"]')).toBeNull()
    expect(runFonts(editor)).toEqual(['host:Calibri', 'internal text:Calibri'])

    // Paste again, open with Ctrl, press T for Keep Text Only
    act(() => {
      caretIntoEmptyParagraph(editor)
      beginForeignPaste(ARIAL_P)
      stashPastePayload({ html: ARIAL_P, text: 'web text', mode: 'source' })
      editor.view.pasteHTML(ARIAL_P, fakePasteEvent(ARIAL_P, 'web text'))
    })
    expect(host.querySelector('[data-testid="paste-options-chip"]')).not.toBeNull()
    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Control', ctrlKey: true }))
      window.dispatchEvent(new KeyboardEvent('keyup', { key: 'Control' }))
    })
    act(() => {
      window.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'T', bubbles: true, cancelable: true }),
      )
    })
    expect(host.querySelector('[data-testid="paste-options-chip"]')).toBeNull()

    // Paste with merge, open with Ctrl, press K for Keep Source
    act(() => {
      caretIntoEmptyParagraph(editor)
      forceNextPasteMode('merge')
      beginForeignPaste(ARIAL_P)
      stashPastePayload({ html: ARIAL_P, text: 'web text', mode: 'merge' })
      editor.view.pasteHTML(ARIAL_P, fakePasteEvent(ARIAL_P, 'web text'))
    })
    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Control', ctrlKey: true }))
      window.dispatchEvent(new KeyboardEvent('keyup', { key: 'Control' }))
    })
    act(() => {
      window.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'k', bubbles: true, cancelable: true }),
      )
    })
    expect(host.querySelector('[data-testid="paste-options-chip"]')).toBeNull()
    expect(runFonts(editor).some((r) => r === 'web text:Arial')).toBe(true)

    act(() => root.unmount())
    host.remove()
    editor.destroy()
  })
})

describe('contextual table paste modes', () => {
  const PASTED_TABLE_HTML =
    '<table><tr><td><p>X1</p></td><td><p>X2</p></td></tr><tr><td><p>Y1</p></td><td><p>Y2</p></td></tr></table>'

  function makeTableDoc(): { editor: Editor; cellPositions: number[] } {
    const editor = makeEditor()
    insertTableAt(editor, 2, 2)
    const cellPositions: number[] = []
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'docTableCell') cellPositions.push(pos)
    })
    // Fill cells A1, A2, B1, B2
    const labels = ['A1', 'A2', 'B1', 'B2']
    let tr = editor.state.tr
    for (let i = cellPositions.length - 1; i >= 0; i--) {
      tr = tr.insertText(labels[i]!, cellPositions[i]! + 2)
    }
    editor.view.dispatch(tr)
    cellPositions.length = 0
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'docTableCell') cellPositions.push(pos)
    })
    return { editor, cellPositions }
  }

  function tableGridText(editor: Editor): string[][] {
    const rows: string[][] = []
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'docTableRow') {
        const row: string[] = []
        node.forEach((cell) => row.push(cell.textContent))
        rows.push(row)
        return false
      }
      return true
    })
    return rows
  }

  it('detects table paste context only when caret is inside a table and HTML has a table', () => {
    const { editor, cellPositions } = makeTableDoc()
    expect(htmlContainsTable(PASTED_TABLE_HTML)).toBe(true)
    expect(htmlContainsTable('<p>plain</p>')).toBe(false)
    editor.commands.setTextSelection(cellPositions[0]! + 2)
    expect(isTablePasteContext(editor.state, PASTED_TABLE_HTML)).toBe(true)
    expect(isTablePasteContext(editor.state, '<p>plain</p>')).toBe(false)
    editor.commands.setTextSelection(editor.state.doc.content.size - 1)
    expect(isTablePasteContext(editor.state, PASTED_TABLE_HTML)).toBe(false)
    editor.destroy()
  })

  it('overwrite replaces cells starting at the focused cell and expands grid as needed', () => {
    const { editor, cellPositions } = makeTableDoc()
    // Focus bottom-right cell (1, 1) -> pasting 2x2 expands table to 3x3
    editor.commands.setTextSelection(cellPositions[3]! + 2)
    const pasted = parseTableFromHtml(PASTED_TABLE_HTML, editor.state.schema)!
    const tr = applyTablePasteMode(editor.state, pasted, 'overwrite')
    expect(tr).not.toBeNull()
    editor.view.dispatch(tr!)
    expect(tableGridText(editor)).toEqual([
      ['A1', 'A2', ''],
      ['B1', 'X1', 'X2'],
      ['', 'Y1', 'Y2'],
    ])
    editor.destroy()
  })

  it('nest inserts a docNestedTable inside the focused cell', () => {
    const { editor, cellPositions } = makeTableDoc()
    editor.commands.setTextSelection(cellPositions[0]! + 2)
    const pasted = parseTableFromHtml(PASTED_TABLE_HTML, editor.state.schema)!
    const tr = applyTablePasteMode(editor.state, pasted, 'nest')
    expect(tr).not.toBeNull()
    editor.view.dispatch(tr!)
    let nestedFound = false
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'docNestedTable') {
        nestedFound = true
        expect(node.attrs.model.rows).toHaveLength(2)
      }
      return true
    })
    expect(nestedFound).toBe(true)
    editor.destroy()
  })

  it('merge appends pasted rows after the selected row', () => {
    const { editor, cellPositions } = makeTableDoc()
    editor.commands.setTextSelection(cellPositions[0]! + 2)
    const pasted = parseTableFromHtml(PASTED_TABLE_HTML, editor.state.schema)!
    const tr = applyTablePasteMode(editor.state, pasted, 'merge')
    expect(tr).not.toBeNull()
    editor.view.dispatch(tr!)
    expect(tableGridText(editor)).toEqual([
      ['A1', 'A2'],
      ['X1', 'X2'],
      ['Y1', 'Y2'],
      ['B1', 'B2'],
    ])
    editor.destroy()
  })

  it('insertRows inserts pasted rows above the focused row', () => {
    const { editor, cellPositions } = makeTableDoc()
    editor.commands.setTextSelection(cellPositions[2]! + 2) // row 1 (B1)
    const pasted = parseTableFromHtml(PASTED_TABLE_HTML, editor.state.schema)!
    const tr = applyTablePasteMode(editor.state, pasted, 'insertRows')
    expect(tr).not.toBeNull()
    editor.view.dispatch(tr!)
    expect(tableGridText(editor)).toEqual([
      ['A1', 'A2'],
      ['X1', 'X2'],
      ['Y1', 'Y2'],
      ['B1', 'B2'],
    ])
    editor.destroy()
  })
})
