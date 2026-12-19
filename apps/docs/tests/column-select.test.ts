import { afterEach, beforeAll, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  clearColumnSelect,
  collectRectSlices,
  columnSelectRanges,
  isColumnSelectModifier,
  normalizeRect,
  setColumnSelectRanges,
} from '../src/renderer/editor/column-select'

beforeAll(() => {
  document.caretRangeFromPoint = () => null
  document.elementsFromPoint = () => []
  document.elementFromPoint = () => null
})

const editors = new Set<Editor>()
afterEach(() => {
  for (const e of editors) {
    const host = e.options.element
    e.destroy()
    if (host instanceof HTMLElement) host.remove()
  }
  editors.clear()
})

function makeLinesEditor(lines = ['abcdef', 'ghijkl', 'mnopqr']): Editor {
  const host = document.createElement('div')
  document.body.appendChild(host)
  const editor = new Editor({
    element: host,
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: lines.map((text) => ({
        type: 'docParagraph',
        attrs: { docxIndex: null },
        content: [{ type: 'text', text }],
      })),
    },
  })
  editors.add(editor)
  return editor
}

/**
 * Stub a uniform monospace grid: 3 paragraphs at Y bands [0..20), [20..40), [40..60),
 * 10px per character starting at X = 0.
 */
function stubLineGrid(editor: Editor, lines: string[]): void {
  const starts: number[] = []
  let offset = 1
  for (const line of lines) {
    starts.push(offset)
    offset += line.length + 2
  }
  editor.view.posAtCoords = ({ left, top }) => {
    const row = Math.floor(top / 20)
    if (row < 0 || row >= lines.length) return null
    const line = lines[row]!
    const col = Math.max(0, Math.min(line.length, Math.round(left / 10)))
    return { pos: starts[row]! + col, inside: starts[row]! - 1 }
  }
  editor.view.coordsAtPos = (pos) => {
    for (let row = 0; row < lines.length; row++) {
      const start = starts[row]!
      const end = start + lines[row]!.length
      if (pos >= start && pos <= end) {
        const x = (pos - start) * 10
        return { left: x, right: x, top: row * 20, bottom: (row + 1) * 20 }
      }
    }
    return { left: 0, right: 0, top: 0, bottom: 0 }
  }
}

function fakeClipboardEvent(type: 'copy' | 'cut'): { event: Event; data: Map<string, string> } {
  const data = new Map<string, string>()
  const event = new Event(type, { bubbles: true, cancelable: true })
  Object.defineProperty(event, 'clipboardData', {
    value: {
      clearData: () => data.clear(),
      setData: (k: string, v: string) => data.set(k, v),
      getData: (k: string) => data.get(k) ?? '',
    },
  })
  return { event, data }
}

describe('ColumnSelect (Alt+Drag rectangular selection)', () => {
  it('recognizes Alt+left-click only and normalizes screen rectangles', () => {
    const ev = (init: Partial<MouseEvent>) =>
      ({
        button: 0,
        altKey: false,
        ctrlKey: false,
        metaKey: false,
        shiftKey: false,
        ...init,
      }) as MouseEvent
    expect(isColumnSelectModifier(ev({ altKey: true }))).toBe(true)
    expect(isColumnSelectModifier(ev({ altKey: true, ctrlKey: true }))).toBe(false)
    expect(isColumnSelectModifier(ev({ altKey: true, shiftKey: true }))).toBe(false)
    expect(isColumnSelectModifier(ev({ altKey: false }))).toBe(false)
    expect(normalizeRect(50, 40, 10, 10)).toEqual({ left: 10, top: 10, right: 50, bottom: 40 })
  })

  it('collects per-visual-line horizontal slices via Alt+Drag and paints decorations', () => {
    const lines = ['abcdef', 'ghijkl', 'mnopqr']
    const editor = makeLinesEditor(lines)
    stubLineGrid(editor, lines)

    // Drag rectangle from col 1 (x=10, y=5) to col 4 (x=40, y=50) -> slices "bcd", "hij", "nop"
    const direct = collectRectSlices(editor.view, { left: 10, top: 5, right: 40, bottom: 50 })
    expect(direct.map((r) => editor.state.doc.textBetween(r.from, r.to))).toEqual([
      'bcd',
      'hij',
      'nop',
    ])

    editor.view.dom.dispatchEvent(
      new MouseEvent('mousedown', {
        bubbles: true,
        cancelable: true,
        altKey: true,
        button: 0,
        clientX: 10,
        clientY: 5,
      }),
    )
    window.dispatchEvent(
      new MouseEvent('mousemove', {
        bubbles: true,
        altKey: true,
        button: 0,
        buttons: 1,
        clientX: 40,
        clientY: 50,
      }),
    )
    expect(document.querySelector('.doc-column-select-marquee')).not.toBeNull()
    window.dispatchEvent(
      new MouseEvent('mouseup', {
        bubbles: true,
        altKey: true,
        button: 0,
        buttons: 0,
        clientX: 40,
        clientY: 50,
      }),
    )
    expect(document.querySelector('.doc-column-select-marquee')).toBeNull()

    const ranges = columnSelectRanges(editor.view)
    expect(ranges.map((r) => editor.state.doc.textBetween(r.from, r.to))).toEqual([
      'bcd',
      'hij',
      'nop',
    ])
    const els = Array.from(editor.view.dom.querySelectorAll('.doc-column-select-range'))
    expect(els.map((el) => el.textContent)).toEqual(['bcd', 'hij', 'nop'])
  })

  it('Delete removes every rectangular slice in a single undoable step', () => {
    const lines = ['abcdef', 'ghijkl', 'mnopqr']
    const editor = makeLinesEditor(lines)
    stubLineGrid(editor, lines)
    const slices = collectRectSlices(editor.view, { left: 10, top: 5, right: 40, bottom: 50 })
    setColumnSelectRanges(editor.view, slices)

    editor.view.dom.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Delete', bubbles: true, cancelable: true }),
    )
    expect(columnSelectRanges(editor.view)).toEqual([])
    const texts: string[] = []
    editor.state.doc.forEach((p) => texts.push(p.textContent))
    expect(texts).toEqual(['aef', 'gkl', 'mqr'])

    // Single undo restores all three lines
    expect(editor.commands.undo()).toBe(true)
    const restored: string[] = []
    editor.state.doc.forEach((p) => restored.push(p.textContent))
    expect(restored).toEqual(lines)
  })

  it('Copy and Cut serialize every slice per line and Cut removes them', () => {
    const lines = ['abcdef', 'ghijkl', 'mnopqr']
    const editor = makeLinesEditor(lines)
    stubLineGrid(editor, lines)
    const slices = collectRectSlices(editor.view, { left: 10, top: 5, right: 40, bottom: 50 })
    setColumnSelectRanges(editor.view, slices)

    const copyEv = fakeClipboardEvent('copy')
    editor.view.dom.dispatchEvent(copyEv.event)
    expect(copyEv.event.defaultPrevented).toBe(true)
    expect(copyEv.data.get('text/plain')).toBe('bcd\nhij\nnop')
    expect(copyEv.data.get('text/html')).toMatch(/bcd.*hij.*nop/s)

    const cutEv = fakeClipboardEvent('cut')
    editor.view.dom.dispatchEvent(cutEv.event)
    expect(cutEv.data.get('text/plain')).toBe('bcd\nhij\nnop')
    const afterCut: string[] = []
    editor.state.doc.forEach((p) => afterCut.push(p.textContent))
    expect(afterCut).toEqual(['aef', 'gkl', 'mqr'])
    expect(columnSelectRanges(editor.view)).toEqual([])
  })

  it('character formatting (bold and docTextStyle) replays across every rectangular slice', () => {
    const lines = ['abcdef', 'ghijkl', 'mnopqr']
    const editor = makeLinesEditor(lines)
    stubLineGrid(editor, lines)
    const slices = collectRectSlices(editor.view, { left: 10, top: 5, right: 40, bottom: 50 })
    setColumnSelectRanges(editor.view, slices)

    editor.commands.toggleMark('bold')
    editor.commands.setMark('docTextStyle', { color: 'CC0000' })

    const boldTexts: string[] = []
    const redTexts: string[] = []
    editor.state.doc.descendants((node) => {
      if (!node.isText) return
      if (node.marks.some((m) => m.type.name === 'bold')) boldTexts.push(node.text!)
      if (node.marks.some((m) => m.type.name === 'docTextStyle' && m.attrs.color === 'CC0000')) {
        redTexts.push(node.text!)
      }
    })
    expect(boldTexts).toEqual(['bcd', 'hij', 'nop'])
    expect(redTexts).toEqual(['bcd', 'hij', 'nop'])

    // Escape clears the rectangular selection cleanly
    editor.view.dom.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }),
    )
    expect(columnSelectRanges(editor.view)).toEqual([])
    clearColumnSelect(editor.view)
  })
})
