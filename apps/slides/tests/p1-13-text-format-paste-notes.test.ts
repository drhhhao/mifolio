/**
 * Unit tests for P1-13:
 * - table-paste-parse.ts: HTML <table> & multi-row/multi-col TSV parsing into native table grid
 *   + clipboard-actions.ts native table paste integration.
 * - TextEditOverlay.tsx: Alt+Shift+Up/Down paragraph reorder, multi-column CSS editing,
 *   live autofit: 'shrink' font scaling, and live paragraph/line spacing preview.
 * - FormatPane.tsx: Text Options > Fill & Outline rendering and edit callbacks.
 * - FormatBackgroundPane.tsx: multi-stop gradient add/remove/reorder/transparency + arbitrary 0-360 angle.
 * - NotesText.tsx: lightweight rich notes formatting (Bold/Italic/Underline/Bullets) round-trip
 *   and backwards compatibility with plain-text notes & equations.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'

// react-konva's node entry requires the native 'canvas' package; stub Konva primitives for jsdom unit tests
vi.mock('react-konva', () => {
  const stub = () => null
  return {
    Stage: stub,
    Layer: stub,
    Rect: stub,
    Group: stub,
    Transformer: stub,
    Line: stub,
    Arrow: stub,
    Text: stub,
    Ellipse: stub,
    Image: stub,
    Path: stub,
    Circle: stub,
    Arc: stub,
  }
})

import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { flushSync } from 'react-dom'
import type { RenderSlide, ShapeRenderNode } from '@genoffice/pptx-render'
import {
  parseClipboardTable,
  parseHtmlTable,
  parseTsvTable,
} from '../src/renderer/table-paste-parse'
import { pasteClipboard, resetStepRepeat } from '../src/renderer/clipboard-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import {
  applyLiveAutofitShrink,
  applySelectionParagraphFormat,
  computeLiveAutofitScale,
  extractParagraphs,
  initEditorHistory,
  populateEditorDom,
  reorderEditorParagraphs,
  TextEditOverlay,
  undoEditor,
} from '../src/renderer/TextEditOverlay'
import { FormatPane } from '../src/renderer/components/FormatPane'
import {
  FormatBackgroundPane,
  insertBgGradientStop,
  normalizeBgAngle,
  removeBgGradientStop,
} from '../src/renderer/components/FormatBackgroundPane'
import {
  fillRichNotes,
  NotesText,
  serializeRichNotes,
  stripRichNotesFormatting,
  toggleNotesBullets,
} from '../src/renderer/components/NotesText'

let mounted: { root: Root; container: HTMLElement } | null = null

afterEach(() => {
  resetStepRepeat()
  mounted?.root.unmount()
  mounted?.container.remove()
  mounted = null
  vi.unstubAllGlobals()
  vi.restoreAllMocks()
})

function mountEl(el: React.ReactElement): HTMLElement {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  mounted = { root, container }
  flushSync(() => root.render(el))
  return container
}

function makeTextShape(extra: Partial<ShapeRenderNode['text']> = {}): ShapeRenderNode {
  return {
    id: 'tb1',
    sourceId: 'tb1',
    type: 'shape',
    box: {
      x: 40,
      y: 40,
      w: 320,
      h: 120,
      centerX: 200,
      centerY: 100,
      rotationDeg: 0,
      flipH: false,
      flipV: false,
    },
    fill: { kind: 'solid', color: '#ffffff' },
    text: {
      insets: { l: 8, t: 6, r: 8, b: 6 },
      anchor: 'top',
      fontScale: 1,
      contentHeight: 40,
      wrap: true,
      lines: [
        {
          paraStart: true,
          top: 6,
          height: 24,
          runs: [
            {
              text: 'Alpha',
              x: 8,
              baselineY: 22,
              fontFamily: 'Arial',
              fontSizePx: 24,
              color: '#112233',
              bold: false,
              italic: false,
              underline: false,
              widthPx: 60,
              srcRunIdx: 0,
            },
          ],
        },
        {
          paraStart: true,
          top: 32,
          height: 24,
          runs: [
            {
              text: 'Beta',
              x: 8,
              baselineY: 48,
              fontFamily: 'Arial',
              fontSizePx: 24,
              color: '#112233',
              bold: false,
              italic: false,
              underline: false,
              widthPx: 50,
              srcRunIdx: 0,
            },
          ],
        },
      ],
      ...extra,
    },
  }
}

describe('P1-13: table-paste-parse.ts & native PPTX table paste', () => {
  it('parses Excel/Sheets HTML <table> with headers, fills, bold, <br>, and colspan', () => {
    const html = `
      <table>
        <thead>
          <tr>
            <th style="background-color: #4472c4">Quarter</th>
            <th style="background-color: rgb(68, 114, 196)">Revenue</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td><b>Q1</b></td>
            <td>Line 1<br>Line 2</td>
          </tr>
          <tr>
            <td colspan="2">Total</td>
          </tr>
        </tbody>
      </table>
    `
    const parsed = parseHtmlTable(html)
    expect(parsed).not.toBeNull()
    expect(parsed!.source).toBe('html')
    expect(parsed!.rowCount).toBe(3)
    expect(parsed!.colCount).toBe(2)
    expect(parsed!.hasHeaderRow).toBe(true)
    expect(parsed!.rows[0]![0]).toMatchObject({
      text: 'Quarter',
      bold: true,
      fillColor: '#4472C4',
      header: true,
    })
    expect(parsed!.rows[0]![1]).toMatchObject({
      text: 'Revenue',
      bold: true,
      fillColor: '#4472C4',
      header: true,
    })
    expect(parsed!.rows[1]![0]).toMatchObject({ text: 'Q1', bold: true })
    expect(parsed!.rows[1]![1]!.text).toBe('Line 1\nLine 2')
    expect(parsed!.rows[2]![0]!.text).toBe('Total')
    expect(parsed!.rows[2]![1]!.text).toBe('')
  })

  it('parses multi-row/multi-col TSV and rejects plain prose without tabs', () => {
    const tsv = 'Name\tScore\tGrade\nAlice\t98\tA\nBob\t"85\nbonus"\tB\n'
    const parsed = parseTsvTable(tsv)
    expect(parsed).not.toBeNull()
    expect(parsed!.source).toBe('tsv')
    expect(parsed!.rowCount).toBe(3)
    expect(parsed!.colCount).toBe(3)
    expect(parsed!.rows[0]!.map((c) => c.text)).toEqual(['Name', 'Score', 'Grade'])
    expect(parsed!.rows[2]![1]!.text).toBe('85\nbonus')

    expect(parseClipboardTable({ text: 'Plain line 1\nPlain line 2' })).toBeNull()
    expect(parseClipboardTable({ text: 'Single\trow only' })).toBeNull()
  })

  it('pastes external TSV clipboard as a native PPTX table inside one history batch', async () => {
    const updatedSlide = { nodes: [], widthPx: 1280, heightPx: 720, scale: 1 }
    const api = {
      clipboardExternal: vi.fn(async () => ({
        kind: 'text' as const,
        text: 'Item\tQty\nApples\t4',
      })),
      beginHistoryBatch: vi.fn(async () => true),
      endHistoryBatch: vi.fn(async () => 1),
      addTable: vi.fn(async () => ({ slide: updatedSlide, sourceId: 'tbl_new' })),
      editTableCell: vi.fn(async () => updatedSlide),
      editTableStyle: vi.fn(async () => ({ slide: updatedSlide, sourceId: 'tbl_new' })),
      addElement: vi.fn(),
    }
    vi.stubGlobal('window', { slidesApi: api })
    const ctx = {
      current: 0,
      selectedIds: [],
      selectedSlides: [0],
      slide: updatedSlide,
      applySlide: vi.fn(),
      setSelectedIds: vi.fn(),
      setStatus: vi.fn(),
    } as unknown as ActionCtx

    await pasteClipboard(ctx)
    expect(api.beginHistoryBatch).toHaveBeenCalledTimes(1)
    expect(api.addTable).toHaveBeenCalledWith(
      expect.objectContaining({ slideIndex: 0, rows: 2, cols: 2 }),
    )
    expect(api.editTableCell).toHaveBeenCalledTimes(4)
    expect(api.editTableStyle).toHaveBeenCalledWith(
      expect.objectContaining({ sourceId: 'tbl_new', firstRow: true }),
    )
    expect(api.endHistoryBatch).toHaveBeenCalledTimes(1)
    expect(api.addElement).not.toHaveBeenCalled()
    expect(ctx.setSelectedIds).toHaveBeenCalledWith(['tbl_new'])
  })
})

describe('P1-13: TextEditOverlay multi-column, live shrink autofit, spacing preview & Alt+Shift reorder', () => {
  it('applies CSS column-count and column-gap when editing multi-column text boxes', () => {
    const node = makeTextShape({ columns: { count: 2, gapEmu: 228600 } })
    const el = mountEl(
      createElement(TextEditOverlay, {
        node,
        scale: 1,
        onCommit: vi.fn(),
        onCancel: vi.fn(),
      }),
    )
    const editor = el.querySelector<HTMLElement>('.slide-text-editor')!
    expect(editor.style.columnCount).toBe('2')
    expect(parseFloat(editor.style.columnGap)).toBeGreaterThan(0)
  })

  it('computes live autofit shrink scale and preserves unshrunk model pt on extractParagraphs', () => {
    expect(computeLiveAutofitScale(200, 100, 1)).toBeCloseTo(0.49, 2)
    expect(computeLiveAutofitScale(60, 100, 0.5)).toBeGreaterThan(0.5)

    const root = document.createElement('div')
    root.style.fontSize = '24px'
    root.dataset.norm = '1'
    root.dataset.liveShrink = '1'
    const p = document.createElement('div')
    p.dataset.srcPara = '0'
    const span = document.createElement('span')
    span.style.fontSize = '24px'
    span.textContent = 'Overflowing text'
    p.appendChild(span)
    root.appendChild(p)
    document.body.appendChild(root)

    // Simulate overflowing scrollHeight (240px inside a 120px box)
    Object.defineProperty(root, 'scrollHeight', { configurable: true, value: 240 })
    const scale = applyLiveAutofitShrink(root, 120, 1)
    expect(scale).toBeLessThan(0.6)
    expect(parseFloat(span.style.fontSize)).toBeLessThan(15)

    // Model pt extracted using updated dataset.norm still round-trips back to 18pt (24px at 96dpi)
    const paras = extractParagraphs(root, parseFloat(root.dataset.norm!))
    expect(paras[0]!.runs[0]!.fontSize).toBe(18)
    root.remove()
  })

  it('previews paragraph spacing (marginTop/marginBottom) and exact lineHeight live', () => {
    const root = document.createElement('div')
    root.contentEditable = 'true'
    root.dataset.norm = '1'
    const p = document.createElement('div')
    p.dataset.srcPara = '0'
    p.textContent = 'Hello spacing'
    root.appendChild(p)
    document.body.appendChild(root)

    const range = document.createRange()
    range.selectNodeContents(p)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)

    const ok = applySelectionParagraphFormat({
      spaceBeforePt: 12,
      spaceAfterPt: 6,
      lineSpacingPt: 24,
    })
    expect(ok).toBe(true)
    expect(p.style.marginTop).toBe('16px')
    expect(p.style.marginBottom).toBe('8px')
    expect(p.style.lineHeight).toBe('32px')
    root.remove()
  })

  it('reorders paragraphs up/down with Alt+Shift+Up/Down and supports in-editor undo', () => {
    const root = document.createElement('div')
    root.contentEditable = 'true'
    populateEditorDom(root, makeTextShape().text!.lines)
    document.body.appendChild(root)
    initEditorHistory(root)

    const second = root.children[1] as HTMLElement
    const range = document.createRange()
    range.setStart(second, 0)
    range.collapse(true)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)

    // Move "Beta" up above "Alpha"
    expect(reorderEditorParagraphs(root, range, -1)).toBe(true)
    expect(Array.from(root.children).map((c) => c.textContent)).toEqual(['Beta', 'Alpha'])

    // Move "Beta" back down below "Alpha"
    const curRange = sel.getRangeAt(0)
    expect(reorderEditorParagraphs(root, curRange, 1)).toBe(true)
    expect(Array.from(root.children).map((c) => c.textContent)).toEqual(['Alpha', 'Beta'])

    // In-editor undo restores previous order
    expect(undoEditor(root)).toBe(true)
    expect(Array.from(root.children).map((c) => c.textContent)).toEqual(['Beta', 'Alpha'])
    root.remove()
  })
})

describe('P1-13: FormatPane Text Options > Fill & Outline', () => {
  it('renders Text Fill & Text Outline controls and invokes onTextFillOutline', () => {
    const node = makeTextShape()
    const onTextFillOutline = vi.fn()
    const el = mountEl(
      createElement(FormatPane, {
        node,
        onTransform: vi.fn(),
        onFill: vi.fn(),
        onStroke: vi.fn(),
        onTextAnchor: vi.fn(),
        onTextFillOutline,
        onCollapse: vi.fn(),
      }),
    )

    // Switch to Text Options -> Fill & Outline
    const tabs = Array.from(el.querySelectorAll<HTMLButtonElement>('.fp-tab'))
    flushSync(() => tabs[1]!.click())
    const subtabs = Array.from(el.querySelectorAll<HTMLButtonElement>('.fp-subtab'))
    flushSync(() => subtabs[0]!.click())

    expect(el.querySelector('.fp-empty')).toBeNull()
    const radios = Array.from(el.querySelectorAll<HTMLInputElement>('input[type="radio"]'))
    // 2 Text Fill radios (No fill, Solid fill) + 2 Text Outline radios (No line, Solid line)
    expect(radios).toHaveLength(4)

    // Click "No Fill" for Text Fill
    flushSync(() => radios[0]!.click())
    expect(onTextFillOutline).toHaveBeenCalledWith('tb1', { color: '#00000000' })

    // Click "Solid line" for Text Outline
    flushSync(() => radios[3]!.click())
    expect(onTextFillOutline).toHaveBeenCalledWith('tb1', {
      outline: { color: '#000000', widthEmu: 9525 },
    })
  })
})

describe('P1-13: FormatBackgroundPane multi-stop gradient & arbitrary 0-360 angle', () => {
  it('adds, removes, and normalizes angles for multi-stop background gradients', () => {
    expect(normalizeBgAngle(-45)).toBe(315)
    expect(normalizeBgAngle(405)).toBe(45)

    const initial = [
      { pos: 0, color: '#112233' },
      { pos: 1, color: '#ffffff' },
    ]
    const added = insertBgGradientStop(initial, 0)
    expect(added.stops).toHaveLength(3)
    expect(added.stops[1]!.pos).toBe(0.5)
    expect(added.selectedIdx).toBe(1)

    const removed = removeBgGradientStop(added.stops, 1)
    expect(removed.stops).toHaveLength(2)
    expect(removeBgGradientStop(removed.stops, 0).stops).toHaveLength(2)
  })

  it('renders multi-stop UI and emits stops + arbitrary angle on edit', () => {
    const onApply = vi.fn()
    const slide: RenderSlide = {
      partPath: 'ppt/slides/slide1.xml',
      widthPx: 1280,
      heightPx: 720,
      scale: 1,
      background: {
        kind: 'gradient',
        angleDeg: 135,
        stops: [
          { pos: 0, color: '#112233' },
          { pos: 1, color: '#eeeeee' },
        ],
      },
      nodes: [],
    }
    const el = mountEl(
      createElement(FormatBackgroundPane, {
        slide,
        onApply,
        onCollapse: vi.fn(),
      }),
    )

    expect(el.querySelectorAll('.fp-gstop')).toHaveLength(2)

    // Add a 3rd gradient stop
    const addBtn = el.querySelector<HTMLButtonElement>('button[aria-label="Add gradient stop"]')!
    flushSync(() => addBtn.click())
    expect(el.querySelectorAll('.fp-gstop')).toHaveLength(3)
    expect(onApply).toHaveBeenCalledWith(
      expect.objectContaining({
        kind: 'gradient',
        angleDeg: 135,
        stops: expect.arrayContaining([expect.objectContaining({ pos: 0.5 })]),
      }),
    )

    // Adjust angle via +10° button -> 145°
    const plusAngle = el.querySelector<HTMLButtonElement>('button[aria-label="+10°"]')!
    flushSync(() => plusAngle.click())
    expect(onApply).toHaveBeenLastCalledWith(
      expect.objectContaining({ kind: 'gradient', angleDeg: 145 }),
    )
  })
})

describe('P1-13: Rich NotesText formatting & plain-text IPC round-trip', () => {
  it('round-trips plain text, bold, italic, underline, bullets, and equations cleanly', () => {
    const box = document.createElement('div')
    const sample = 'Plain line\n**Bold** and *italic* and __underlined__\n• Bullet item'
    fillRichNotes(box, sample, [])
    expect(box.querySelector('strong')?.textContent).toBe('Bold')
    expect(box.querySelector('em')?.textContent).toBe('italic')
    expect(box.querySelector('u')?.textContent).toBe('underlined')
    expect(box.querySelector('.notes-bullet')?.textContent).toBe('Bullet item')
    expect(serializeRichNotes(box)).toBe(sample)
    expect(stripRichNotesFormatting(sample)).toBe(
      'Plain line\nBold and italic and underlined\n• Bullet item',
    )
  })

  it('toggles bullets and renders the mini formatting toolbar while preserving equations', () => {
    const onChange = vi.fn()
    const el = mountEl(
      createElement(NotesText, {
        text: 'Intro\nRecall x=1',
        maths: [{ line: 1, reading: 'x=1', mathml: '<math><mi>x</mi><mo>=</mo><mn>1</mn></math>' }],
        label: 'Speaker notes',
        onChange,
      }),
    )

    expect(el.querySelector('.notes-rich-bar')).toBeTruthy()
    expect(el.querySelector('.notes-eq')).toBeTruthy()
    const editor = el.querySelector<HTMLElement>('.notes-rich')!
    expect(toggleNotesBullets(editor)).toBe(true)
    expect(serializeRichNotes(editor)).toBe('• Intro\nRecall x=1')
  })

  it('toggles bullets immediately via the toolbar button on freshly typed bare text nodes', () => {
    const onChange = vi.fn()
    const el = mountEl(
      createElement(NotesText, {
        text: '',
        label: 'Speaker notes',
        onChange,
      }),
    )

    const editor = el.querySelector<HTMLElement>('.notes-rich')!
    const bulletBtn = el.querySelector<HTMLButtonElement>('button[aria-label="Bullets"]')!

    // Simulate freshly typing plain text directly into an empty contentEditable box
    const textNode = document.createTextNode('Freshly typed note')
    editor.appendChild(textNode)
    const range = document.createRange()
    range.setStart(textNode, textNode.length)
    range.collapse(true)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)

    // Clicking the Bullets button wraps the bare text node into .notes-line and enables .notes-bullet
    flushSync(() => bulletBtn.click())
    const line = editor.querySelector<HTMLElement>('.notes-line')
    expect(line).toBeTruthy()
    expect(line!.classList.contains('notes-bullet')).toBe(true)
    expect(line!.dataset.bullet).toBe('1')
    expect(bulletBtn.getAttribute('aria-pressed')).toBe('true')
    expect(onChange).toHaveBeenLastCalledWith('• Freshly typed note')

    // Clicking again cleanly removes the bullet
    flushSync(() => bulletBtn.click())
    expect(line!.classList.contains('notes-bullet')).toBe(false)
    expect(onChange).toHaveBeenLastCalledWith('Freshly typed note')
  })

  it('falls back to active line when caret collapses onto container after wrapping and splits mixed lines', () => {
    const box = document.createElement('div')
    box.contentEditable = 'true'
    const firstText = document.createTextNode('First bare line')
    const secondDiv = document.createElement('div')
    secondDiv.textContent = 'Second block line'
    box.appendChild(firstText)
    box.appendChild(secondDiv)
    document.body.appendChild(box)

    // Place collapsed caret on box itself at offset 0 (as Chromium does when detaching a text node)
    const range = document.createRange()
    range.setStart(box, 0)
    range.collapse(true)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)

    expect(toggleNotesBullets(box)).toBe(true)
    expect(box.querySelectorAll('.notes-line')).toHaveLength(2)
    expect(serializeRichNotes(box)).toBe('• First bare line\nSecond block line')
    box.remove()
  })
})
