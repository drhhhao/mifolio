import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import type { SectionSettings } from '@genoffice/docx-engine'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { insertTableAt } from '../src/renderer/components/ribbon-tabs'
import {
  Ruler,
  applyIndentDrag,
  buildRulerAltSegments,
  clampMarginDrag,
  cssLengthToTwips,
  indentMarkerPositions,
  isTabDropDelete,
  snapIndentTwips,
  tableColumnBoundariesTwips,
  type BodyBounds,
  type ParagraphIndents,
} from '../src/renderer/components/Ruler'
import { VerticalRuler } from '../src/renderer/components/VerticalRuler'
import { getLang, setModuleLang } from '../src/renderer/i18n/locale'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const originalLang = getLang()
afterEach(() => {
  setModuleLang(originalLang)
  vi.restoreAllMocks()
})

const section: SectionSettings = {
  pageWidth: 12240,
  pageHeight: 15840,
  orientation: 'portrait',
  marginTop: 1440,
  marginRight: 1440,
  marginBottom: 1440,
  marginLeft: 1440,
  pageBorder: false,
  columns: 1,
}
const body: BodyBounds = { left: 1440, right: 10800, inCell: false }
const hanging: ParagraphIndents = { left: 720, right: 0, firstLine: -360 }

describe('indent marker math', () => {
  it('snaps to 1/16 inch unless disabled', () => {
    expect(snapIndentTwips(100)).toBe(90)
    expect(snapIndentTwips(135)).toBe(180)
    expect(snapIndentTwips(100, false)).toBe(100)
    expect(snapIndentTwips(Number.NaN)).toBe(0)
  })

  it('places the markers from the body edge', () => {
    expect(indentMarkerPositions(hanging, body)).toEqual({
      firstLine: 1800,
      hanging: 2160,
      left: 2160,
      right: 10800,
    })
  })

  it('first-line marker moves only the first line', () => {
    const r = applyIndentDrag('firstLine', hanging, 2880, body, 12240)
    expect(r.attrs).toEqual({ indentFirstLine: 720 })
    expect(r.indents).toEqual({ left: 720, right: 0, firstLine: 720 })
  })

  it('hanging marker keeps the first line where it is', () => {
    const r = applyIndentDrag('hanging', hanging, 2880, body, 12240)
    expect(r.attrs).toEqual({ indentLeft: 1440, indentFirstLine: -1080 })
    expect(indentMarkerPositions(r.indents, body).firstLine).toBe(1800)
  })

  it('left box moves first line and hanging together', () => {
    const r = applyIndentDrag('left', hanging, 2880, body, 12240)
    expect(r.attrs).toEqual({ indentLeft: 1440 })
    expect(indentMarkerPositions(r.indents, body)).toMatchObject({ firstLine: 2520, left: 2880 })
  })

  it('right marker writes the right indent', () => {
    expect(applyIndentDrag('right', hanging, 9360, body, 12240).attrs).toEqual({
      indentRight: 1440,
    })
    expect(applyIndentDrag('right', hanging, 11520, body, 12240).attrs).toEqual({
      indentRight: -720,
    })
  })

  it('markers never cross each other or leave the page', () => {
    expect(applyIndentDrag('right', hanging, 1000, body, 12240).attrs).toEqual({
      indentRight: 10800 - 2250,
    })
    expect(applyIndentDrag('firstLine', hanging, -500, body, 12240).attrs).toEqual({
      indentFirstLine: -2160,
    })
    expect(applyIndentDrag('left', hanging, 20000, body, 12240).attrs).toEqual({
      indentLeft: 10710 - 1440,
    })
    // the box carries the first-line marker: it stops where that marker would leave the page
    expect(applyIndentDrag('left', hanging, -500, body, 12240).attrs).toEqual({
      indentLeft: 360 - 1440,
    })
    const positive: ParagraphIndents = { left: 0, right: 0, firstLine: 720 }
    expect(applyIndentDrag('left', positive, 20000, body, 12240).attrs).toEqual({
      indentLeft: 10710 - 720 - 1440,
    })
  })

  it('measures from the cell in a table', () => {
    const cell: BodyBounds = { left: 3000, right: 6000, inCell: true }
    expect(indentMarkerPositions({ left: 0, right: 0, firstLine: 0 }, cell)).toMatchObject({
      left: 3000,
      right: 6000,
    })
    expect(
      applyIndentDrag('left', { left: 0, right: 0, firstLine: 0 }, 3360, cell, 12240).attrs,
    ).toEqual({ indentLeft: 360 })
  })
})

describe('clampMarginDrag', () => {
  const dims = { pageWidth: 12240, marginLeft: 1440, marginRight: 1440 }
  it('keeps half an inch of body', () => {
    expect(clampMarginDrag('left', 2000, dims)).toBe(2000)
    expect(clampMarginDrag('left', 12000, dims)).toBe(10080)
    expect(clampMarginDrag('left', -50, dims)).toBe(0)
    expect(clampMarginDrag('right', 10000, dims)).toBe(2240)
    expect(clampMarginDrag('right', 500, dims)).toBe(10080)
    expect(clampMarginDrag('right', 13000, dims)).toBe(0)
  })
})

describe('cssLengthToTwips', () => {
  it('converts computed px and custom-property units', () => {
    expect(cssLengthToTwips('96px')).toBe(1440)
    expect(cssLengthToTwips('18pt')).toBe(360)
    expect(cssLengthToTwips(' 0.25in ')).toBe(360)
    expect(cssLengthToTwips('2.54cm')).toBe(1440)
    expect(cssLengthToTwips('-12px')).toBe(-180)
    expect(cssLengthToTwips('')).toBeNull()
    expect(cssLengthToTwips('auto')).toBeNull()
    expect(cssLengthToTwips(undefined)).toBeNull()
  })
})

function mount(
  attrs: Record<string, unknown>,
  editorOver: Record<string, unknown> = {},
  props: { indents?: boolean; margins?: boolean } = { indents: true, margins: true },
) {
  const onIndentsChange = vi.fn()
  const onMarginsChange = vi.fn()
  const editor = {
    isActive: (name: string) => name === 'docParagraph',
    getAttributes: () => attrs,
    ...editorOver,
  } as unknown as Editor
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root: Root = createRoot(container)
  act(() => {
    root.render(
      createElement(Ruler, {
        section,
        editor,
        onTabStopsChange: vi.fn(),
        onIndentsChange: props.indents ? onIndentsChange : undefined,
        onMarginsChange: props.margins ? onMarginsChange : undefined,
      }),
    )
  })
  return {
    container,
    onIndentsChange,
    onMarginsChange,
    cleanup: () => {
      act(() => root.unmount())
      container.remove()
    },
  }
}

const marker = (container: HTMLElement, label: string) =>
  container.querySelector(`[aria-label="${label}"]`) as HTMLElement

function keydown(el: Element, key: string, shift = false): void {
  act(() => {
    el.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, shiftKey: shift }))
  })
}

function mouse(type: string, target: EventTarget, clientX: number, altKey = false): void {
  act(() => {
    target.dispatchEvent(
      new MouseEvent(type, { bubbles: true, cancelable: true, clientX, clientY: 10, altKey }),
    )
  })
}

describe('Ruler indent and margin handles', () => {
  it('renders the four markers at the paragraph indents and the margin handles', () => {
    setModuleLang('en')
    const m = mount({ indentLeft: 720, indentFirstLine: -360, indentRight: 0 })
    expect(marker(m.container, 'First Line Indent').getAttribute('aria-valuenow')).toBe('1800')
    expect(marker(m.container, 'Hanging Indent').getAttribute('aria-valuenow')).toBe('2160')
    expect(marker(m.container, 'Left Indent').getAttribute('aria-valuenow')).toBe('2160')
    expect(marker(m.container, 'Right Indent').getAttribute('aria-valuenow')).toBe('10800')
    expect(marker(m.container, 'Left Margin').getAttribute('aria-valuenow')).toBe('1440')
    expect(m.container.querySelectorAll('.ruler-margin-handle')).toHaveLength(2)
    m.cleanup()
  })

  it('arrow keys nudge markers on the 1/16 inch grid, Shift by half an inch', () => {
    setModuleLang('en')
    const m = mount({ indentLeft: 720, indentFirstLine: -360 })
    keydown(marker(m.container, 'First Line Indent'), 'ArrowRight')
    expect(m.onIndentsChange).toHaveBeenLastCalledWith({ indentFirstLine: -270 })
    keydown(marker(m.container, 'Hanging Indent'), 'ArrowRight', true)
    expect(m.onIndentsChange).toHaveBeenLastCalledWith({
      indentLeft: 1440,
      indentFirstLine: -1080,
    })
    keydown(marker(m.container, 'Left Indent'), 'ArrowLeft')
    expect(m.onIndentsChange).toHaveBeenLastCalledWith({ indentLeft: 630 })
    keydown(marker(m.container, 'Right Indent'), 'ArrowLeft', true)
    expect(m.onIndentsChange).toHaveBeenLastCalledWith({ indentRight: 720 })
    keydown(marker(m.container, 'Left Margin'), 'ArrowLeft')
    expect(m.onMarginsChange).toHaveBeenLastCalledWith({ left: 1350, right: 1440 })
    keydown(marker(m.container, 'Right Margin'), 'ArrowLeft', true)
    expect(m.onMarginsChange).toHaveBeenLastCalledWith({ left: 1440, right: 2160 })
    m.cleanup()
  })

  it('mouse drag commits once on release, snapped unless Option is held', () => {
    setModuleLang('en')
    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue({
      left: 0,
      top: 0,
      right: 816,
      bottom: 20,
      width: 816,
      height: 20,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    } as DOMRect)
    const m = mount({ indentLeft: 792, indentFirstLine: -360 })
    const box = marker(m.container, 'Left Indent')
    mouse('mousedown', box, 100)
    mouse('mouseup', document, 100)
    expect(m.onIndentsChange).not.toHaveBeenCalled()
    mouse('mousedown', box, 100)
    mouse('mousemove', document, 124)
    expect(document.querySelector('.ruler-drag-guide')).not.toBeNull()
    expect(m.onIndentsChange).not.toHaveBeenCalled()
    expect(box.style.left).toBe(`${(2610 / 1440) * 96}px`)
    mouse('mouseup', document, 148)
    expect(document.querySelector('.ruler-drag-guide')).toBeNull()
    expect(m.onIndentsChange).toHaveBeenCalledTimes(1)
    expect(m.onIndentsChange).toHaveBeenLastCalledWith({ indentLeft: 2970 - 1440 })

    const right = marker(m.container, 'Right Indent')
    mouse('mousedown', right, 600)
    mouse('mouseup', document, 593, true)
    expect(m.onIndentsChange).toHaveBeenLastCalledWith({ indentRight: 105 })

    const margin = marker(m.container, 'Left Margin')
    mouse('mousedown', margin, 96)
    mouse('mousemove', document, 144)
    expect((m.container.querySelector('.ruler-zone') as HTMLElement).style.width).toBe('144px')
    mouse('mouseup', document, 144)
    expect(m.onMarginsChange).toHaveBeenLastCalledWith({ left: 2160, right: 1440 })
    m.cleanup()
  })

  it('hides the margin handles and measures from the cell when the caret is in a table', () => {
    setModuleLang('en')
    const page = document.createElement('div')
    page.className = 'doc-page'
    const cell = document.createElement('td')
    cell.style.padding = '0'
    page.appendChild(cell)
    document.body.appendChild(page)
    const rect = (left: number, width: number) =>
      ({ left, right: left + width, width, top: 0, bottom: 10, height: 10 }) as DOMRect
    vi.spyOn(page, 'getBoundingClientRect').mockReturnValue(rect(0, 816))
    vi.spyOn(cell, 'getBoundingClientRect').mockReturnValue(rect(200, 100))
    const $from = {
      depth: 3,
      node: (d: number) => ({ type: { name: d === 2 ? 'docTableCell' : 'docParagraph' } }),
      before: () => 5,
    }
    const m = mount(
      { indentLeft: 0, indentFirstLine: 0, indentRight: 0 },
      { state: { selection: { $from } }, view: { nodeDOM: () => cell } },
    )
    expect(m.container.querySelectorAll('.ruler-margin-handle')).toHaveLength(0)
    expect(marker(m.container, 'Left Indent').getAttribute('aria-valuenow')).toBe('3000')
    expect(marker(m.container, 'Right Indent').getAttribute('aria-valuenow')).toBe('4500')
    m.cleanup()
    page.remove()
  })
})

describe('Ruler P1-05 & P1-08: downward tab delete, Alt readouts, double-click & table markers', () => {
  it('deletes a tab stop when dragged vertically downward off the ruler strip', () => {
    setModuleLang('en')
    const rulerRect = {
      left: 0,
      top: 0,
      right: 816,
      bottom: 20,
      width: 816,
      height: 20,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    } as DOMRect
    expect(
      isTabDropDelete(300, 45, rulerRect, {
        pageWidth: 12240,
        marginLeft: 1440,
        marginRight: 1440,
      }),
    ).toBe(true)
    expect(
      isTabDropDelete(300, 15, rulerRect, {
        pageWidth: 12240,
        marginLeft: 1440,
        marginRight: 1440,
      }),
    ).toBe(false)

    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue(rulerRect)
    const onTabStopsChange = vi.fn()
    const editor = {
      isActive: (name: string) => name === 'docParagraph',
      getAttributes: () => ({
        tabStops: JSON.stringify([{ pos: 2880, val: 'left' }]),
      }),
    } as unknown as Editor
    vi.spyOn(window, 'requestAnimationFrame').mockImplementation((cb) => {
      cb(0)
      return 1
    })
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    act(() => {
      root.render(createElement(Ruler, { section, editor, onTabStopsChange }))
    })
    const stop = container.querySelector('[data-ruler-stop="0"]') as HTMLElement
    // Drag straight down off the ruler strip (same clientX, clientY = 48 > bottom + 12)
    act(() => {
      stop.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, clientX: 192, clientY: 10 }))
    })
    act(() => {
      document.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, clientX: 192, clientY: 48 }),
      )
    })
    expect(stop.style.opacity).toBe('0.25')
    act(() => {
      document.dispatchEvent(
        new MouseEvent('mouseup', { bubbles: true, clientX: 192, clientY: 48 }),
      )
    })
    expect(onTabStopsChange).toHaveBeenCalledWith(null)
    act(() => root.unmount())
    container.remove()
  })

  it('shows live numeric segment readouts on the ruler while Alt is held during margin drag', () => {
    setModuleLang('en')
    const segs = buildRulerAltSegments(
      [0, 1440, 10800, 12240],
      (tw) => `${(tw / 1440).toFixed(2)} in`,
    )
    expect(segs.map((s) => s.label)).toEqual(['1.00 in', '6.50 in', '1.00 in'])

    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue({
      left: 0,
      top: 0,
      right: 816,
      bottom: 20,
      width: 816,
      height: 20,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    } as DOMRect)
    const m = mount({ indentLeft: 0, indentFirstLine: 0, indentRight: 0 })
    const margin = marker(m.container, 'Left Margin')
    mouse('mousedown', margin, 96, true)
    mouse('mousemove', document, 144, true)
    const readout = m.container.querySelector('[data-testid="ruler-alt-readout"]')
    expect(readout).not.toBeNull()
    expect(readout!.querySelectorAll('.ruler-alt-seg')).toHaveLength(3)
    mouse('mouseup', document, 144, true)
    expect(m.container.querySelector('[data-testid="ruler-alt-readout"]')).toBeNull()
    m.cleanup()
  })

  it('calls optional onEditTabs on tab stop dblclick and onOpenPageSetup on margin zone dblclick', () => {
    setModuleLang('en')
    const onEditTabs = vi.fn()
    const onOpenPageSetup = vi.fn()
    const editor = {
      isActive: (name: string) => name === 'docParagraph',
      getAttributes: () => ({
        tabStops: JSON.stringify([{ pos: 2880, val: 'left' }]),
      }),
    } as unknown as Editor
    vi.spyOn(window, 'requestAnimationFrame').mockImplementation((cb) => {
      cb(0)
      return 1
    })
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    act(() => {
      root.render(
        createElement(Ruler, {
          section,
          editor,
          onTabStopsChange: vi.fn(),
          onEditTabs,
          onOpenPageSetup,
        }),
      )
    })
    const stop = container.querySelector('[data-ruler-stop="0"]') as HTMLElement
    act(() => {
      stop.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))
    })
    expect(onEditTabs).toHaveBeenCalledTimes(1)

    const leftZone = container.querySelector('.ruler-zone') as HTMLElement
    act(() => {
      leftZone.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))
    })
    expect(onOpenPageSetup).toHaveBeenCalledTimes(1)
    act(() => root.unmount())
    container.remove()
  })

  it('VerticalRuler fires onOpenPageSetup on margin zone dblclick and shows Alt readouts during drag', () => {
    setModuleLang('en')
    const onOpenPageSetup = vi.fn()
    const onMarginsChange = vi.fn()
    const host = document.createElement('div')
    document.body.appendChild(host)
    const editor = new Editor({
      element: host,
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'hi' }] }],
      },
    })
    vi.spyOn(editor.view, 'coordsAtPos').mockReturnValue({ left: 0, right: 0, top: 10, bottom: 25 })
    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue({
      left: 0,
      top: 0,
      right: 20,
      bottom: 1056,
      width: 20,
      height: 1056,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    } as DOMRect)

    vi.spyOn(window, 'requestAnimationFrame').mockImplementation((cb) => {
      cb(0)
      return 1
    })
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    act(() => {
      root.render(
        createElement(VerticalRuler, {
          section,
          editor,
          onMarginsChange,
          onOpenPageSetup,
        }),
      )
    })
    const topZone = container.querySelector('.vruler-zone') as HTMLElement
    expect(topZone).not.toBeNull()
    act(() => {
      topZone.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))
    })
    expect(onOpenPageSetup).toHaveBeenCalledTimes(1)

    const topHandle = container.querySelector(
      '.vruler-margin-handle[data-side="top"]',
    ) as HTMLElement
    act(() => {
      topHandle.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, clientX: 10, clientY: 96, altKey: true }),
      )
    })
    act(() => {
      document.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, clientX: 10, clientY: 144, altKey: true }),
      )
    })
    const vReadout = container.querySelector('[data-testid="vruler-alt-readout"]')
    expect(vReadout).not.toBeNull()
    expect(vReadout!.querySelectorAll('.vruler-alt-seg')).toHaveLength(3)
    act(() => {
      document.dispatchEvent(
        new MouseEvent('mouseup', { bubbles: true, clientX: 10, clientY: 144, altKey: true }),
      )
    })
    expect(container.querySelector('[data-testid="vruler-alt-readout"]')).toBeNull()
    expect(onMarginsChange).toHaveBeenCalledTimes(1)

    act(() => root.unmount())
    container.remove()
    editor.destroy()
    host.remove()
  })

  it('renders draggable Move Table Column markers on the horizontal ruler when caret is in a table', () => {
    setModuleLang('en')
    expect(tableColumnBoundariesTwips(1440, [200, 200])).toEqual([4440, 7440])

    const host = document.createElement('div')
    host.className = 'doc-page'
    document.body.appendChild(host)
    const editor = new Editor({
      element: host,
      extensions: editorExtensions,
      content: { type: 'doc', content: [{ type: 'docParagraph' }] },
    })
    insertTableAt(editor, 2, 3)
    let firstCell = -1
    editor.state.doc.descendants((node, pos) => {
      if (firstCell < 0 && node.type.name === 'docTableCell') firstCell = pos
    })
    editor.commands.setTextSelection(firstCell + 2)

    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue({
      left: 0,
      top: 0,
      right: 816,
      bottom: 20,
      width: 816,
      height: 20,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    } as DOMRect)

    vi.spyOn(window, 'requestAnimationFrame').mockImplementation((cb) => {
      cb(0)
      return 1
    })
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    act(() => {
      root.render(
        createElement(Ruler, {
          section,
          editor,
          onTabStopsChange: vi.fn(),
          onIndentsChange: vi.fn(),
          onMarginsChange: vi.fn(),
        }),
      )
    })
    const colMarkers = container.querySelectorAll<HTMLElement>('.ruler-table-col-marker')
    expect(colMarkers).toHaveLength(3)
    expect(colMarkers[0]!.textContent).toBe('⊞')

    // Drag first column boundary 30px right and verify the table grid updates
    const beforePct = (editor.state.doc.firstChild!.attrs.colWidthsPct as number[] | null)?.slice()
    act(() => {
      colMarkers[0]!.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, clientX: 200, clientY: 10, altKey: true }),
      )
    })
    act(() => {
      document.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, clientX: 230, clientY: 10, altKey: true }),
      )
    })
    expect(container.querySelector('[data-testid="ruler-alt-readout"]')).not.toBeNull()
    act(() => {
      document.dispatchEvent(
        new MouseEvent('mouseup', { bubbles: true, clientX: 230, clientY: 10, altKey: true }),
      )
    })
    const afterPct = editor.state.doc.firstChild!.attrs.colWidthsPct as number[]
    expect(afterPct[0]!).toBeGreaterThan(beforePct?.[0] ?? 33)

    act(() => root.unmount())
    container.remove()
    editor.destroy()
    host.remove()
  })
})
