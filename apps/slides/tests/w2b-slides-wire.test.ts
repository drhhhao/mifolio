/**
 * @vitest-environment jsdom
 *
 * Wave 2B Slides wiring tests:
 * - Cross-slide Undo/Redo jump and selection preservation (`resolveHistoryNavigation`)
 * - Interactive Editable Outline View (`EditableOutlineView`: inline edits, Enter new paragraph,
 *   Ctrl+Enter new slide, Tab/Shift+Tab indent/outdent, drag-reorder)
 * - Contextual `mediaPlayback` tab routing (`context-tabs.ts`)
 * - 4K (2160p) option in `ExportVideoDialog`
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
import type { RenderNode, RenderSlide, ShapeRenderNode } from '@genoffice/pptx-render'
import {
  EditableOutlineView,
  extractOutlineBlocks,
  resolveHistoryNavigation,
} from '../src/renderer/App'
import { ExportVideoDialog } from '../src/renderer/components/ExportVideoDialog'
import {
  autoContextTabForElement,
  contextElementTypeForNode,
  contextTabForElement,
  contextTabsForElement,
} from '../src/renderer/components/context-tabs'

function makeTextNode(
  sourceId: string,
  y: number,
  fontSizePx: number,
  paragraphs: Array<{ text: string; level?: number }>,
): ShapeRenderNode {
  return {
    type: 'shape',
    sourceId,
    box: { x: 40, y, w: 600, h: 100, rotationDeg: 0 },
    fill: { kind: 'none' },
    text: {
      lines: paragraphs.map((p, idx) => ({
        runs: [
          {
            text: p.text,
            x: 0,
            widthPx: p.text.length * 8,
            fontSizePx,
            fontFamily: 'Calibri',
            bold: false,
            italic: false,
            underline: false,
            color: '#000000',
          },
        ],
        top: idx * 24,
        height: 24,
        paraStart: true,
        level: p.level ?? 0,
      })),
      contentHeight: paragraphs.length * 24,
      insets: { l: 4, t: 4, r: 4, b: 4 },
      wrap: true,
      anchor: 'top',
    },
  } as unknown as ShapeRenderNode
}

function makeSlide(partPath: string, nodes: RenderNode[], hidden = false): RenderSlide {
  return {
    partPath,
    widthPx: 960,
    heightPx: 540,
    scale: 1,
    hidden,
    background: { kind: 'solid', color: '#FFFFFF' },
    nodes,
  } as unknown as RenderSlide
}

let activeRoot: Root | null = null
let activeHost: HTMLElement | null = null

function mount(element: ReturnType<typeof createElement>): HTMLElement {
  activeHost = document.createElement('div')
  document.body.appendChild(activeHost)
  activeRoot = createRoot(activeHost)
  flushSync(() => {
    activeRoot!.render(element)
  })
  return activeHost
}

afterEach(() => {
  if (activeRoot) {
    flushSync(() => {
      activeRoot!.unmount()
    })
    activeRoot = null
  }
  if (activeHost) {
    activeHost.remove()
    activeHost = null
  }
})

describe('cross-slide Undo/Redo jump and selection preservation', () => {
  it('jumps to the modified slide when Undo alters a slide different from current', () => {
    const s0Before = makeSlide('ppt/slides/slide1.xml', [
      makeTextNode('s0-title', 40, 36, [{ text: 'Edited Title' }]),
    ])
    const s1 = makeSlide('ppt/slides/slide2.xml', [
      makeTextNode('s1-title', 40, 36, [{ text: 'Slide 2' }]),
    ])
    const s0AfterUndo = makeSlide('ppt/slides/slide1.xml', [
      makeTextNode('s0-title', 40, 36, [{ text: 'Original Title' }]),
    ])

    const nav = resolveHistoryNavigation(
      [s0Before, s1],
      [s0AfterUndo, s1],
      1,
      'ppt/slides/slide2.xml',
      ['s1-title'],
    )
    expect(nav.nextIndex).toBe(0)
    expect(nav.nextSelectedIds).toEqual([])
  })

  it('stays on current slide and preserves surviving selected element IDs', () => {
    const s0Before = makeSlide('ppt/slides/slide1.xml', [
      makeTextNode('el-keep', 40, 36, [{ text: 'Changed' }]),
      makeTextNode('el-removed', 180, 18, [{ text: 'Temp' }]),
    ])
    const s0After = makeSlide('ppt/slides/slide1.xml', [
      makeTextNode('el-keep', 40, 36, [{ text: 'Original' }]),
    ])

    const nav = resolveHistoryNavigation([s0Before], [s0After], 0, 'ppt/slides/slide1.xml', [
      'el-keep',
      'el-removed',
    ])
    expect(nav.nextIndex).toBe(0)
    expect(nav.nextSelectedIds).toEqual(['el-keep'])
  })

  it('jumps to the restored slide index when Undo restores a deleted slide', () => {
    const s0 = makeSlide('ppt/slides/slide1.xml', [makeTextNode('a', 40, 36, [{ text: 'A' }])])
    const s1 = makeSlide('ppt/slides/slide2.xml', [makeTextNode('b', 40, 36, [{ text: 'B' }])])
    const s2 = makeSlide('ppt/slides/slide3.xml', [makeTextNode('c', 40, 36, [{ text: 'C' }])])

    const nav = resolveHistoryNavigation([s0, s2], [s0, s1, s2], 0, 'ppt/slides/slide1.xml', ['a'])
    expect(nav.nextIndex).toBe(1)
  })
})

describe('EditableOutlineView wiring', () => {
  it('commits inline title edits, Enter inserts paragraph, Ctrl+Enter adds slide, Tab indents, drag reorders', () => {
    const s0 = makeSlide('ppt/slides/slide1.xml', [
      makeTextNode('title-0', 40, 36, [{ text: 'Agenda' }]),
      makeTextNode('body-0', 140, 18, [{ text: 'Intro', level: 0 }]),
    ])
    const s1 = makeSlide('ppt/slides/slide2.xml', [
      makeTextNode('title-1', 40, 36, [{ text: 'Summary' }]),
    ])

    expect(extractOutlineBlocks(s0).title?.sourceId).toBe('title-0')
    expect(extractOutlineBlocks(s0).bodies[0]?.sourceId).toBe('body-0')

    const onSelectSlide = vi.fn()
    const onCommitText = vi.fn()
    const onAddSlideAfter = vi.fn()
    const onMoveSlide = vi.fn()

    const host = mount(
      createElement(EditableOutlineView, {
        slides: [s0, s1],
        current: 0,
        noTextLabel: 'No text',
        onSelectSlide,
        onCommitText,
        onAddSlideAfter,
        onMoveSlide,
      }),
    )

    // 1. Inline title edit + blur commits via editText
    const titleInput = host.querySelector<HTMLInputElement>(
      '[data-outline-slide="0"] [data-outline-role="title"]',
    )!
    expect(titleInput.value).toBe('Agenda')
    flushSync(() => {
      titleInput.focus()
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
      setter.call(titleInput, 'Updated Agenda')
      titleInput.dispatchEvent(new Event('input', { bubbles: true }))
    })
    flushSync(() => {
      titleInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })
    expect(onCommitText).toHaveBeenCalledWith(
      0,
      'title-0',
      [{ runs: [{ text: 'Updated Agenda' }], level: 0, srcPara: 0 }],
      undefined,
    )

    // 2. Enter on body paragraph inserts a new paragraph
    onCommitText.mockClear()
    const bodyInput = host.querySelector<HTMLInputElement>(
      '[data-outline-slide="0"] [data-outline-role="line"]',
    )!
    flushSync(() => {
      bodyInput.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    expect(onCommitText).toHaveBeenCalledWith(
      0,
      'body-0',
      [
        { runs: [{ text: 'Intro' }], level: 0, srcPara: 0 },
        { runs: [{ text: '' }], level: 0, srcPara: 0 },
      ],
      undefined,
    )

    // 3. Tab indents outline level
    onCommitText.mockClear()
    flushSync(() => {
      bodyInput.dispatchEvent(new KeyboardEvent('keydown', { key: 'Tab', bubbles: true }))
    })
    expect(onCommitText).toHaveBeenCalledWith(
      0,
      'body-0',
      [{ runs: [{ text: 'Intro' }], level: 1, srcPara: 0 }],
      undefined,
    )

    // 4. Ctrl+Enter adds a new slide after slide 0
    flushSync(() => {
      bodyInput.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }),
      )
    })
    expect(onAddSlideAfter).toHaveBeenCalledWith(0)

    // 5. Drag slide 0 onto slide 1 triggers onMoveSlide(0, 1)
    const row0 = host.querySelector<HTMLElement>('[data-outline-slide="0"]')!
    const row1 = host.querySelector<HTMLElement>('[data-outline-slide="1"]')!
    const dataTransfer = { effectAllowed: '', setData: vi.fn() }
    flushSync(() => {
      const startEvt = new Event('dragstart', { bubbles: true, cancelable: true })
      Object.defineProperty(startEvt, 'dataTransfer', { value: dataTransfer })
      row0.dispatchEvent(startEvt)
    })
    flushSync(() => {
      row1.dispatchEvent(new Event('dragover', { bubbles: true, cancelable: true }))
      row1.dispatchEvent(new Event('drop', { bubbles: true, cancelable: true }))
    })
    expect(onMoveSlide).toHaveBeenCalledWith(0, 1)
  })
})

describe('context-tabs mediaPlayback wiring', () => {
  it('routes audio and video picture nodes to mediaPlayback contextual tab', () => {
    const videoNode = { type: 'picture', media: 'video' } as unknown as RenderNode
    const audioNode = { type: 'picture', media: 'audio' } as unknown as RenderNode

    expect(contextElementTypeForNode(videoNode)).toBe('media')
    expect(contextElementTypeForNode(audioNode)).toBe('media')
    expect(contextTabForElement('media')).toBe('mediaPlayback')
    expect(autoContextTabForElement('media')).toBe('mediaPlayback')
    expect(contextTabsForElement('media')).toEqual(['pictureFormat', 'mediaPlayback'])
  })
})

describe('ExportVideoDialog 4K resolution wiring', () => {
  it('offers Ultra HD 4K (2160p) and passes height 2160 to run()', async () => {
    ;(window as unknown as { slidesApi: unknown }).slidesApi = {
      getShowTiming: vi.fn().mockResolvedValue({ advanceMs: null, narrationIds: [] }),
    }
    const run = vi.fn().mockResolvedValue({ ok: true, path: '/tmp/out.mp4' })
    const onClose = vi.fn()

    const host = mount(createElement(ExportVideoDialog, { slideCount: 1, run, onClose }))
    const select = host.querySelector<HTMLSelectElement>('select')!
    const values = Array.from(select.options).map((o) => Number(o.value))
    expect(values).toEqual([2160, 1080, 720])
    expect(select.options[0]!.textContent).toBe('Ultra HD 4K (2160p)')

    flushSync(() => {
      select.value = '2160'
      select.dispatchEvent(new Event('change', { bubbles: true }))
    })

    const primaryBtn = host.querySelector<HTMLButtonElement>('button.primary')!
    primaryBtn.click()
    await Promise.resolve()

    expect(run).toHaveBeenCalledTimes(1)
    expect(run.mock.calls[0]![0]).toMatchObject({ height: 2160 })
  })
})
