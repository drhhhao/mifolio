// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { buildShapeParagraphXml, parseDocx } from '@genoffice/docx-engine'
import {
  buildChartDocx,
  buildDocx,
  IMAGE_PARAGRAPH_XML,
} from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import {
  applyLayoutWrapToView,
  closeLayoutOptionsPopover,
  editorExtensions,
  enterCanvasCropMode,
  exitCanvasCropMode,
  pickVerticalParagraphAnchor,
} from '../src/renderer/editor/extensions'
import {
  clearAlignmentGuides,
  computeAlignmentSnap,
  computeModifiedResize,
  pageAlignmentTargets,
  renderAlignmentGuides,
  setSnapsToGuides,
  setSnapsToObjects,
  snappedDragPointer,
} from '../src/renderer/editor/drawing-grid'
import {
  computeOnCanvasCropDrag,
  toCropEdges,
  toSrcRectCrop,
} from '../src/renderer/components/CanvasCropOverlay'
import {
  LayoutOptionsPopover,
  normalizeActiveWrap,
} from '../src/renderer/components/LayoutOptionsPopover'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

afterEach(() => {
  clearAlignmentGuides()
  closeLayoutOptionsPopover()
  exitCanvasCropMode()
  setSnapsToGuides(true)
  setSnapsToObjects(false)
  document.body.innerHTML = ''
  vi.restoreAllMocks()
})

describe('P1-06: Green dynamic alignment guides', () => {
  it('snaps to page center (H & V), page margins (L/R/T/B), sibling edges, and sibling centers', () => {
    document.body.innerHTML =
      '<div class="doc-zoom"><div class="doc-page"><div id="target" class="doc-img-wrap"></div><div id="sibling" class="doc-img-wrap"></div></div></div>'
    const page = document.querySelector('.doc-page') as HTMLElement
    page.style.padding = '96px'
    page.getBoundingClientRect = () => new DOMRect(0, 0, 800, 1000)

    const target = document.getElementById('target')!
    const sibling = document.getElementById('sibling')!
    sibling.getBoundingClientRect = () => new DOMRect(200, 300, 100, 80)

    const targets = pageAlignmentTargets(target, 300)
    // Page margins (96, 704 on X; 96, 904 on Y), page center (400, 500), sibling edges & centers (200, 250, 300 on X; 300, 340, 380 on Y)
    expect(targets.x.some((t) => t.kind === 'page-margin' && t.pos === 96)).toBe(true)
    expect(targets.x.some((t) => t.kind === 'page-margin' && t.pos === 704)).toBe(true)
    expect(targets.x.some((t) => t.kind === 'page-center' && t.pos === 400)).toBe(true)
    expect(targets.y.some((t) => t.kind === 'page-center' && t.pos === 500)).toBe(true)
    expect(targets.x.some((t) => t.kind === 'sibling-center' && t.pos === 250)).toBe(true)
    expect(targets.y.some((t) => t.kind === 'sibling-center' && t.pos === 340)).toBe(true)

    // Snap moving box center to page center (400, 500)
    const centered = computeAlignmentSnap({ left: 348, top: 453, width: 100, height: 100 }, targets)
    expect(centered.left).toBe(350)
    expect(centered.top).toBe(450)
    expect(centered.guides.map((g) => g.kind)).toEqual(['page-center', 'page-center'])

    // Snap moving box left edge to left page margin (96)
    const leftMargin = computeAlignmentSnap({ left: 99, top: 200, width: 80, height: 60 }, targets)
    expect(leftMargin.left).toBe(96)
    expect(leftMargin.guides[0]?.kind).toBe('page-margin')

    // Snap moving box center to sibling center (250, 340)
    const sibCenter = computeAlignmentSnap({ left: 218, top: 317, width: 60, height: 40 }, targets)
    expect(sibCenter.left).toBe(220)
    expect(sibCenter.top).toBe(320)
    expect(sibCenter.guides.map((g) => g.kind)).toEqual(['sibling-center', 'sibling-center'])
  })

  it('paints crisp green guide lines with var(--success) during drag and removes them on clear', () => {
    document.body.innerHTML =
      '<div class="doc-zoom"><div class="doc-page"><div id="target" class="doc-img-wrap"></div></div></div>'
    const page = document.querySelector('.doc-page') as HTMLElement
    page.style.padding = '96px'
    page.getBoundingClientRect = () => new DOMRect(0, 0, 800, 1000)
    const target = document.getElementById('target')!

    snappedDragPointer(
      target,
      { x: 100, y: 100 },
      { left: 348, top: 452, width: 100, height: 100 },
      { clientX: 100, clientY: 100 },
    )
    const lines = document.querySelectorAll<HTMLElement>('.doc-align-guide-line')
    expect(lines.length).toBe(2)
    expect(lines[0].style.background).toBe('var(--success)')

    clearAlignmentGuides()
    expect(document.querySelector('.doc-align-guide-layer')).toBeNull()

    // Explicit renderAlignmentGuides([]) also cleans up
    renderAlignmentGuides([{ axis: 'x', pos: 400, start: 0, end: 1000, kind: 'page-center' }])
    expect(document.querySelectorAll('.doc-align-guide-line').length).toBe(1)
    renderAlignmentGuides([])
    expect(document.querySelector('.doc-align-guide-layer')).toBeNull()
  })
})

describe('P1-06: Non-destructive on-canvas crop math', () => {
  it('computes a:srcRect fractions inward and supports re-cropping outward without losing source', () => {
    const inward = computeOnCanvasCropDrag({
      handle: 'nw',
      startCrop: { l: 0, t: 0, r: 0, b: 0 },
      startWidthPx: 200,
      startHeightPx: 100,
      dxPx: 40,
      dyPx: 25,
    })
    expect(inward.crop).toEqual({ l: 0.2, t: 0.25, r: 0, b: 0 })
    expect(inward.edges).toEqual({ cropLeft: 0.2, cropTop: 0.25, cropRight: 0, cropBottom: 0 })
    expect(inward.widthPx).toBeCloseTo(160)
    expect(inward.heightPx).toBeCloseTo(75)
    expect(inward.shiftXPx).toBeCloseTo(40)
    expect(inward.shiftYPx).toBeCloseTo(25)

    // Drag left edge back outward by 20px -> restores 0.1 of original source width
    const restored = computeOnCanvasCropDrag({
      handle: 'w',
      startCrop: inward.crop,
      startWidthPx: inward.widthPx,
      startHeightPx: inward.heightPx,
      dxPx: -20,
      dyPx: 0,
    })
    expect(restored.crop.l).toBeCloseTo(0.1)
    expect(restored.widthPx).toBeCloseTo(180)
    expect(restored.shiftXPx).toBeCloseTo(-20)

    // Round-trip helper conversion
    expect(toSrcRectCrop(toCropEdges(restored.crop))).toEqual(restored.crop)
  })

  it('clamps crop so a minimum visible fraction remains', () => {
    const extreme = computeOnCanvasCropDrag({
      handle: 'e',
      startCrop: { l: 0.5, t: 0, r: 0, b: 0 },
      startWidthPx: 100,
      startHeightPx: 100,
      dxPx: -500,
      dyPx: 0,
      minVisibleFraction: 0.1,
    })
    expect(extreme.crop.l + extreme.crop.r).toBeCloseTo(0.9)
    expect(extreme.widthPx).toBeCloseTo(20)
  })
})

describe('P1-06: 8-handle + modifier resize math', () => {
  it('supports Shift aspect-ratio lock toggle on both shapes and images', () => {
    // Shape corner: free by default, locked with Shift
    const shapeFree = computeModifiedResize({
      handle: 'se',
      startW: 200,
      startH: 100,
      dx: 100,
      dy: 0,
      defaultLockAspect: false,
      shiftKey: false,
      ctrlKey: false,
    })
    expect(shapeFree.w).toBe(300)
    expect(shapeFree.h).toBe(100)
    expect(shapeFree.aspectLocked).toBe(false)

    const shapeLocked = computeModifiedResize({
      handle: 'se',
      startW: 200,
      startH: 100,
      dx: 100,
      dy: 50,
      defaultLockAspect: false,
      shiftKey: true,
      ctrlKey: false,
    })
    expect(shapeLocked.aspectLocked).toBe(true)
    expect(shapeLocked.w / shapeLocked.h).toBeCloseTo(2)

    // Image corner: locked by default, Shift unlocks free aspect ratio
    const imgUnlocked = computeModifiedResize({
      handle: 'se',
      startW: 200,
      startH: 100,
      dx: 80,
      dy: 10,
      defaultLockAspect: true,
      shiftKey: true,
      ctrlKey: false,
    })
    expect(imgUnlocked.aspectLocked).toBe(false)
    expect(imgUnlocked.w).toBe(280)
    expect(imgUnlocked.h).toBe(110)
  })

  it('supports Ctrl center-symmetric scaling on both edges and corners', () => {
    const symEdge = computeModifiedResize({
      handle: 'e',
      startW: 100,
      startH: 80,
      dx: 20,
      dy: 0,
      defaultLockAspect: false,
      shiftKey: false,
      ctrlKey: true,
    })
    expect(symEdge.symmetric).toBe(true)
    expect(symEdge.w).toBe(140)
    expect(symEdge.shiftX).toBe(-20)
    expect(symEdge.h).toBe(80)
    expect(symEdge.shiftY).toBe(0)

    const symCorner = computeModifiedResize({
      handle: 'nw',
      startW: 100,
      startH: 100,
      dx: -15,
      dy: -15,
      defaultLockAspect: true,
      shiftKey: false,
      ctrlKey: true,
    })
    expect(symCorner.w).toBeCloseTo(130)
    expect(symCorner.h).toBeCloseTo(130)
    expect(symCorner.shiftX).toBeCloseTo(-15)
    expect(symCorner.shiftY).toBeCloseTo(-15)
  })
})

describe('P1-06: Editor integration (Layout Options, 8-handle shapes, image rotation, crop, anchor drag)', () => {
  it('renders 8 resize handles on shapes and charts plus Layout Options trigger', async () => {
    const shapeXml = buildShapeParagraphXml({ prst: 'roundRect', withTextbox: true, id: 10 })
    const parsed = await parseDocx(await buildDocx({ bodyXml: shapeXml }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const rotator = editor.view.dom.querySelector('.box-rotator') as HTMLElement
    expect(rotator.querySelectorAll('.box-resize-handle')).toHaveLength(8)
    expect(rotator.querySelector('.doc-layout-options-trigger')?.textContent).toBe('⌸')
    editor.destroy()

    const chartParsed = await parseDocx(await buildChartDocx())
    const chartEditor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(chartParsed.blocks) as never,
    })
    const chart = chartEditor.view.dom.querySelector('.doc-protected-chart') as HTMLElement
    expect(chart.querySelectorAll(':scope > .box-resize-handle')).toHaveLength(8)
    chartEditor.destroy()
  })

  it('rotates a selected block image via .doc-img-rotate-handle with Shift 15-degree snap', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let pos = -1
    editor.state.doc.descendants((node, p) => {
      if (pos === -1 && node.type.name === 'docProtected' && node.attrs.blockType === 'image')
        pos = p
      return true
    })
    expect(pos).toBeGreaterThanOrEqual(0)
    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const img = wrapper.querySelector('img.doc-protected-img') as HTMLElement
    const rotHandle = wrapper.querySelector('.doc-img-rotate-handle') as HTMLElement
    expect(rotHandle).not.toBeNull()
    img.getBoundingClientRect = () => new DOMRect(100, 100, 100, 100)

    // 0 deg -> 40 deg with Shift held -> snaps to 45 deg
    rotHandle.dispatchEvent(
      new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 200, clientY: 150 }),
    )
    const rad = (40 * Math.PI) / 180
    window.dispatchEvent(
      new MouseEvent('mousemove', {
        clientX: 150 + Math.cos(rad) * 100,
        clientY: 150 + Math.sin(rad) * 100,
        shiftKey: true,
      }),
    )
    window.dispatchEvent(
      new MouseEvent('mouseup', {
        clientX: 150 + Math.cos(rad) * 100,
        clientY: 150 + Math.sin(rad) * 100,
        shiftKey: true,
      }),
    )
    expect(editor.state.doc.nodeAt(pos)?.attrs.imageRotDeg).toBe(45)
    editor.destroy()
  })

  it('switches wrap modes cleanly via applyLayoutWrapToView and LayoutOptionsPopover', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let pos = -1
    editor.state.doc.descendants((node, p) => {
      if (pos === -1 && node.type.name === 'docProtected') pos = p
      return true
    })
    expect(applyLayoutWrapToView(editor.view, pos, 'square')).toBe(true)
    expect(editor.state.doc.nodeAt(pos)?.attrs.imageWrap).toBe('square-left')
    expect(normalizeActiveWrap('square-left')).toBe('square')

    expect(applyLayoutWrapToView(editor.view, pos, 'behind')).toBe(true)
    expect(editor.state.doc.nodeAt(pos)?.attrs.imageWrap).toBe('behind')

    expect(applyLayoutWrapToView(editor.view, pos, 'inline')).toBe(true)
    expect(editor.state.doc.nodeAt(pos)?.attrs.imageWrap).toBeNull()

    // Popover UI smoke check
    const onSelectWrap = vi.fn()
    const onClose = vi.fn()
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    act(() => {
      root.render(
        createElement(LayoutOptionsPopover, {
          anchorRect: { left: 100, top: 100, right: 124, bottom: 124 },
          activeWrap: 'square',
          canCrop: true,
          onSelectWrap,
          onClose,
        }),
      )
    })
    const frontBtn = host.querySelector<HTMLButtonElement>('[data-wrap-mode="front"]')!
    act(() => frontBtn.click())
    expect(onSelectWrap).toHaveBeenCalledWith('front')
    expect(onClose).toHaveBeenCalled()
    act(() => root.unmount())
    editor.destroy()
  })

  it('commits non-destructive crop attributes via enterCanvasCropMode without replacing bitmap', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let pos = -1
    editor.state.doc.descendants((node, p) => {
      if (pos === -1 && node.type.name === 'docProtected' && node.attrs.blockType === 'image')
        pos = p
      return true
    })
    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const imgWrap = wrapper.querySelector('.doc-img-wrap') as HTMLElement
    imgWrap.getBoundingClientRect = () => new DOMRect(50, 50, 200, 100)
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))

    act(() => {
      expect(enterCanvasCropMode(editor.view, pos)).toBe(true)
    })
    const overlay = document.querySelector('.doc-canvas-crop-overlay') as HTMLElement
    expect(overlay).not.toBeNull()
    const wHandle = overlay.querySelector('[data-crop-handle="w"]') as HTMLElement
    act(() => {
      wHandle.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 50, clientY: 100 }),
      )
      window.dispatchEvent(new MouseEvent('mousemove', { clientX: 70, clientY: 100 }))
      window.dispatchEvent(new MouseEvent('mouseup', { clientX: 70, clientY: 100 }))
    })
    const applyBtn = overlay.querySelector<HTMLButtonElement>('button.primary')!
    act(() => applyBtn.click())

    const updated = editor.state.doc.nodeAt(pos)!
    expect(updated.attrs.imageReplace).toBeNull()
    expect(updated.attrs.imageCrop?.l).toBeGreaterThan(0)
    expect(updated.attrs.cropLeft).toBeGreaterThan(0)
    editor.destroy()
  })

  it('re-anchors a floating image vertically when dragging its anchor marker across paragraphs', async () => {
    const bodyXml =
      IMAGE_PARAGRAPH_XML +
      '<w:p><w:r><w:t>First paragraph</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Second paragraph</w:t></w:r></w:p>'
    const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let imgPos = -1
    const paraPositions: number[] = []
    editor.state.doc.forEach((node, pos) => {
      if (node.type.name === 'docProtected' && node.attrs.blockType === 'image') imgPos = pos
      if (node.type.name === 'docParagraph') paraPositions.push(pos)
    })
    // Make image floating so anchor marker is rendered
    applyLayoutWrapToView(editor.view, imgPos, 'square')
    const wrapper = editor.view.nodeDOM(imgPos) as HTMLElement
    const anchorMarker = wrapper.querySelector('.doc-image-anchor-marker') as HTMLElement
    expect(anchorMarker).not.toBeNull()

    // Pin synthetic geometry for the paragraphs
    wrapper.getBoundingClientRect = () => new DOMRect(50, 100, 100, 80)
    const p1Dom = editor.view.nodeDOM(paraPositions[0]) as HTMLElement
    const p2Dom = editor.view.nodeDOM(paraPositions[1]) as HTMLElement
    p1Dom.getBoundingClientRect = () => new DOMRect(50, 100, 400, 24)
    p2Dom.getBoundingClientRect = () => new DOMRect(50, 220, 400, 24)

    // Pure vertical anchor selector check
    const picked = pickVerticalParagraphAnchor(
      [
        {
          pos: paraPositions[0],
          node: editor.state.doc.nodeAt(paraPositions[0])!,
          dom: p1Dom,
          rect: p1Dom.getBoundingClientRect(),
        },
        {
          pos: paraPositions[1],
          node: editor.state.doc.nodeAt(paraPositions[1])!,
          dom: p2Dom,
          rect: p2Dom.getBoundingClientRect(),
        },
      ],
      225,
    )
    expect(picked?.pos).toBe(paraPositions[1])

    // Drag anchor marker down to second paragraph
    anchorMarker.dispatchEvent(
      new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 20, clientY: 100 }),
    )
    window.dispatchEvent(new MouseEvent('mousemove', { clientX: 20, clientY: 225 }))
    window.dispatchEvent(new MouseEvent('mouseup', { clientX: 20, clientY: 225 }))

    // The floating image node should now sit AFTER First paragraph (immediately before Second paragraph)
    const order: string[] = []
    editor.state.doc.forEach((n) => {
      order.push(n.type.name === 'docProtected' ? 'IMAGE' : n.textContent)
    })
    expect(order).toEqual(['First paragraph', 'IMAGE', 'Second paragraph'])
    editor.destroy()
  })
})
