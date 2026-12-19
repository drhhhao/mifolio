/**
 * Unit tests for P1-12:
 * - SlideCanvas: in-group Smart Guides & grid snapping, rotation magnetism (free 1 deg vs Shift 15 deg),
 *   Live Transform HUD formatting, Space+drag / middle-mouse scroll container detection.
 * - CropOverlay: 4 outer white corner image-scale handles, Ctrl symmetrical center crop,
 *   Shift aspect-locked crop.
 * - Eyedropper helper + ColorWell Eyedropper button (native EyeDropper API + canvas getImageData fallback).
 * - MasterView snapshot Undo/Redo stack, toolbar buttons, and Ctrl/Cmd+Z / Ctrl+Y / Ctrl+Shift+Z shortcuts.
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
import type { GroupRenderNode, RenderSlide, ShapeRenderNode } from '@genoffice/pptx-render'
import {
  buildGroupSnapContext,
  computeSnap,
  findScrollContainer,
  formatTransformHud,
  rotationSnapConfig,
} from '../src/renderer/SlideCanvas'
import { computeCropFrameResize, CropOverlay, scaleImageBox } from '../src/renderer/CropOverlay'
import {
  isNativeEyeDropperSupported,
  normalizeHexColor,
  pickColorWithEyedropper,
  sampleCanvasPixel,
} from '../src/renderer/eyedropper'
import { ColorWell } from '../src/renderer/components/ColorWell'
import {
  MasterView,
  popMasterRedo,
  popMasterUndo,
  pushMasterHistory,
  type MasterHistoryState,
} from '../src/renderer/MasterView'
import type { MasterPartItem } from '../src/shared/ipc'

let mounted: { root: Root; container: HTMLElement } | null = null

afterEach(() => {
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

function makeShape(id: string, x: number, y: number, w: number, h: number): ShapeRenderNode {
  return {
    id,
    sourceId: id,
    type: 'shape',
    box: {
      x,
      y,
      w,
      h,
      centerX: x + w / 2,
      centerY: y + h / 2,
      rotationDeg: 0,
      flipH: false,
      flipV: false,
    },
    fill: { kind: 'solid', color: '#4472c4' },
  }
}

describe('P1-12: SlideCanvas rotation magnetism, Live HUD, in-group snapping & panning', () => {
  it('uses smooth free rotation without Shift and 15-deg snaps with Shift', () => {
    expect(rotationSnapConfig(false)).toEqual({ snaps: [], tolerance: 0 })
    const fine = rotationSnapConfig(true)
    expect(fine.tolerance).toBe(7.5)
    expect(fine.snaps).toHaveLength(24)
    expect(fine.snaps[0]).toBe(0)
    expect(fine.snaps[1]).toBe(15)
    expect(fine.snaps[6]).toBe(90)
    expect(fine.snaps[23]).toBe(345)
  })

  it('formats Live Transform HUD strings for drag, resize, and rotate', () => {
    expect(formatTransformHud({ kind: 'drag', x: 120.4, y: 84.6, clientX: 0, clientY: 0 })).toBe(
      '120, 85 px',
    )
    expect(formatTransformHud({ kind: 'resize', w: 320.2, h: 179.9, clientX: 0, clientY: 0 })).toBe(
      '320 × 180 px',
    )
    expect(formatTransformHud({ kind: 'rotate', deg: -45, clientX: 0, clientY: 0 })).toBe('315°')
    expect(formatTransformHud({ kind: 'rotate', deg: 360, clientX: 0, clientY: 0 })).toBe('0°')
  })

  it('snaps entered-group child nodes against siblings, slide center/edges, and grid in parent coords', () => {
    const childA = makeShape('c1', 10, 20, 80, 40)
    const childB = makeShape('c2', 150, 20, 80, 40)
    const group: GroupRenderNode = {
      id: 'g1',
      sourceId: 'g1',
      type: 'group',
      box: {
        x: 100,
        y: 50,
        w: 300,
        h: 200,
        centerX: 250,
        centerY: 150,
        rotationDeg: 0,
        flipH: false,
        flipV: false,
      },
      children: [childA, childB],
    }

    const ctx = buildGroupSnapContext(
      [group],
      group.children,
      ['c1'],
      { w: 1280, h: 720 },
      {
        smart: true,
        gridStep: 20,
        guideV: [400],
        guideH: [],
      },
    )

    // Drag c1 near c2's left edge (x=150 in group-local coords, x=250 in slide coords)
    const sibSnap = computeSnap({ x: 148, y: 20, w: 80, h: 40 }, ctx.targets, 5)
    expect(sibSnap.x).toBe(150)
    expect(sibSnap.guides.map(ctx.toSlideGuide)).toContainEqual({ axis: 'v', pos: 250 })

    // Drag c1 near slide horizontal center (640 in slide coords => 540 in group-local coords)
    const centerSnap = computeSnap({ x: 499, y: 100, w: 80, h: 40 }, ctx.targets, 5)
    expect(centerSnap.x).toBe(500) // centerX = 500 + 40 = 540 local = 640 slide
    expect(centerSnap.guides.map(ctx.toSlideGuide)).toContainEqual({ axis: 'v', pos: 640 })

    // Grid snapping projects local -> slide (100 + 13 = 113 -> snaps to 120 slide -> 20 local)
    expect(ctx.snapGridLocal(13, 'x', 20)).toBe(20)
  })

  it('finds .stage-wrap or .master-stage scroll container for panning', () => {
    const wrap = document.createElement('div')
    wrap.className = 'stage-wrap'
    const inner = document.createElement('div')
    const canvasHost = document.createElement('div')
    inner.appendChild(canvasHost)
    wrap.appendChild(inner)
    document.body.appendChild(wrap)

    expect(findScrollContainer(canvasHost)).toBe(wrap)
    wrap.remove()
  })
})

describe('P1-12: CropOverlay outer image scale handles, Ctrl center crop & Shift aspect lock', () => {
  const start = { x: 100, y: 50, w: 200, h: 100 }

  it('supports Ctrl symmetrical center crop keeping center fixed', () => {
    const next = computeCropFrameResize('e', start, -20, 0, { ctrl: true })
    expect(next.w).toBe(160)
    expect(next.x).toBe(120)
    expect(next.x + next.w / 2).toBe(start.x + start.w / 2)
    expect(next.h).toBe(100)
  })

  it('supports Shift aspect-locked crop preserving aspect ratio', () => {
    const next = computeCropFrameResize('se', start, 40, 5, { shift: true })
    expect(next.w).toBeCloseTo(240, 6)
    expect(next.h).toBeCloseTo(120, 6)
    expect(next.w / next.h).toBeCloseTo(start.w / start.h, 6)
  })

  it('scales outer ghost image proportionally via corner white handle', () => {
    const scaled = scaleImageBox('se', start, 200, 50)
    expect(scaled.x).toBe(100)
    expect(scaled.y).toBe(50)
    expect(scaled.w).toBeCloseTo(400, 6)
    expect(scaled.h).toBeCloseTo(200, 6)
  })

  it('renders 4 white outer image scale handles simultaneously with 8 crop handles and zooms image inside crop window', () => {
    const onConfirm = vi.fn()
    const el = mountEl(
      createElement(CropOverlay, {
        box: start,
        fullBox: start,
        onConfirm,
        onCancel: vi.fn(),
      }),
    )

    expect(el.querySelectorAll('.crop-handle')).toHaveLength(8)
    const imgHandles = el.querySelectorAll<HTMLElement>('.crop-img-handle')
    expect(imgHandles).toHaveLength(4)

    // Drag the SE white image handle outward by +200px horizontally (doubles image size while crop frame stays 200x100)
    const se = el.querySelector<HTMLElement>('[data-img-handle="se"]')!
    flushSync(() => {
      se.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 300, clientY: 150 }),
      )
    })
    flushSync(() => {
      window.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, clientX: 500, clientY: 250 }),
      )
    })
    flushSync(() => {
      window.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, clientX: 500, clientY: 250 }))
    })
    flushSync(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', cancelable: true }))
    })

    expect(onConfirm).toHaveBeenCalledTimes(1)
    const [rect, frame] = onConfirm.mock.calls[0] as [
      { l: number; t: number; r: number; b: number },
      typeof start,
    ]
    expect(frame).toEqual(start)
    expect(rect.l).toBeCloseTo(0, 6)
    expect(rect.t).toBeCloseTo(0, 6)
    expect(rect.r).toBeCloseTo(0.5, 6)
    expect(rect.b).toBeCloseTo(0.5, 6)
  })
})

describe('P1-12: Eyedropper helper & ColorWell Eyedropper button', () => {
  it('normalizes hex and rgb strings cleanly', () => {
    expect(normalizeHexColor('#3aF')).toBe('#33aaff')
    expect(normalizeHexColor('#112233')).toBe('#112233')
    expect(normalizeHexColor('rgb(255, 128, 0)')).toBe('#ff8000')
    expect(normalizeHexColor('rgba(0, 0, 0, 0)')).toBeNull()
  })

  it('uses native window.EyeDropper when available', async () => {
    const open = vi.fn(async () => ({ sRGBHex: '#2A7FFF' }))
    class FakeEyeDropper {
      open = open
    }
    Object.defineProperty(window, 'EyeDropper', {
      configurable: true,
      writable: true,
      value: FakeEyeDropper,
    })

    expect(isNativeEyeDropperSupported()).toBe(true)
    const picked = await pickColorWithEyedropper()
    expect(open).toHaveBeenCalledTimes(1)
    expect(picked).toBe('#2a7fff')

    delete (window as unknown as { EyeDropper?: unknown }).EyeDropper
  })

  it('falls back to canvas getImageData pixel sampling when window.EyeDropper is absent', async () => {
    delete (window as unknown as { EyeDropper?: unknown }).EyeDropper
    expect(isNativeEyeDropperSupported()).toBe(false)

    const fakeCanvas = {
      width: 200,
      height: 100,
      getBoundingClientRect: () => ({
        left: 10,
        top: 20,
        right: 210,
        bottom: 120,
        width: 200,
        height: 100,
      }),
      getContext: () => ({
        getImageData: () => ({ data: new Uint8ClampedArray([18, 52, 86, 255]) }),
      }),
    } as unknown as HTMLCanvasElement

    expect(sampleCanvasPixel(fakeCanvas, 50, 50)).toBe('#123456')

    const promise = pickColorWithEyedropper({ getStageCanvas: () => fakeCanvas })
    const overlay = document.querySelector<HTMLElement>('[data-eyedropper-overlay="true"]')!
    expect(overlay).toBeTruthy()
    overlay.dispatchEvent(
      new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 50, clientY: 50 }),
    )
    expect(await promise).toBe('#123456')
    expect(document.querySelector('[data-eyedropper-overlay="true"]')).toBeNull()
  })

  it('renders Eyedropper button inside ColorWell popover and calls onPick with sampled hex', async () => {
    class FakeEyeDropper {
      async open() {
        return { sRGBHex: '#00cc88' }
      }
    }
    Object.defineProperty(window, 'EyeDropper', {
      configurable: true,
      writable: true,
      value: FakeEyeDropper,
    })

    const onPick = vi.fn()
    const el = mountEl(createElement(ColorWell, { value: '#ff0000', label: 'Fill', onPick }))
    const trigger = el.querySelector<HTMLButtonElement>('.fp-color-well')!
    flushSync(() => trigger.click())

    const eyeBtn = el.querySelector<HTMLButtonElement>('.fp-eyedropper-btn')!
    expect(eyeBtn).toBeTruthy()
    eyeBtn.click()
    await vi.waitFor(() => expect(onPick).toHaveBeenCalledWith('#00cc88'))

    delete (window as unknown as { EyeDropper?: unknown }).EyeDropper
  })
})

describe('P1-12: MasterView Undo/Redo stack, toolbar buttons & shortcuts', () => {
  it('pushes, pops undo, and pops redo entries cleanly', () => {
    let state: MasterHistoryState = { undoStack: [], redoStack: [] }
    const e1 = { partPath: 'master1', undo: vi.fn(async () => null), redo: vi.fn(async () => null) }
    const e2 = { partPath: 'layout1', undo: vi.fn(async () => null), redo: vi.fn(async () => null) }
    state = pushMasterHistory(state, e1)
    state = pushMasterHistory(state, e2)
    expect(state.undoStack).toHaveLength(2)
    expect(state.redoStack).toHaveLength(0)

    const u1 = popMasterUndo(state)!
    expect(u1.entry).toBe(e2)
    expect(u1.next.undoStack).toHaveLength(1)
    expect(u1.next.redoStack).toEqual([e2])

    const r1 = popMasterRedo(u1.next)!
    expect(r1.entry).toBe(e2)
    expect(r1.next.undoStack).toHaveLength(2)
    expect(r1.next.redoStack).toHaveLength(0)
  })

  it('enables Undo/Redo buttons and replays Ctrl+Z / Ctrl+Y on placeholder toggle in MasterView', async () => {
    const baseSlide: RenderSlide = {
      widthPx: 540,
      heightPx: 720,
      scale: 1,
      background: { kind: 'solid', color: '#ffffff' },
      nodes: [
        {
          id: 'ph_hdr',
          sourceId: 'ph_hdr',
          type: 'shape',
          placeholder: 'hdr',
          box: {
            x: 20,
            y: 20,
            w: 120,
            h: 30,
            centerX: 80,
            centerY: 35,
            rotationDeg: 0,
            flipH: false,
            flipV: false,
          },
          fill: { kind: 'none' },
        },
      ],
    }
    const withoutHdr: RenderSlide = { ...baseSlide, nodes: [] }

    const masterSetPlaceholder = vi.fn(async (op: { placeholder: string; visible: boolean }) =>
      op.visible ? baseSlide : withoutHdr,
    )

    Object.defineProperty(window, 'slidesApi', {
      configurable: true,
      writable: true,
      value: {
        masterSetPlaceholder,
        masterGuides: vi.fn(async () => []),
        inheritedGuides: vi.fn(async () => ({ master: [], layout: [] })),
        masterOpen: vi.fn(async () => baseSlide),
      },
    })

    const initialItems: MasterPartItem[] = [
      {
        partPath: 'ppt/notesMasters/notesMaster1.xml',
        kind: 'master',
        name: 'Notes Master',
        slide: baseSlide,
      },
    ]

    const el = mountEl(
      createElement(MasterView, {
        view: 'notes',
        slideRatio: 16 / 9,
        slidesPerPage: 6,
        onSlidesPerPage: vi.fn(),
        initialItems,
        onClose: vi.fn(),
        showGuides: false,
        guideActions: { current: null },
        runCommand: vi.fn(),
      }),
    )

    const undoBtn = el.querySelector<HTMLButtonElement>('[data-testid="master-undo"]')!
    const redoBtn = el.querySelector<HTMLButtonElement>('[data-testid="master-redo"]')!
    expect(undoBtn.disabled).toBe(true)
    expect(redoBtn.disabled).toBe(true)

    // Toggle Header placeholder off
    const checkbox = el.querySelector<HTMLInputElement>(
      '.master-placeholder input[type="checkbox"]',
    )!
    flushSync(() => checkbox.click())
    await vi.waitFor(() =>
      expect(masterSetPlaceholder).toHaveBeenCalledWith({ placeholder: 'hdr', visible: false }),
    )
    await vi.waitFor(() => expect(undoBtn.disabled).toBe(false))

    // Ctrl+Z undoes the placeholder toggle
    window.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true }),
    )
    await vi.waitFor(() =>
      expect(masterSetPlaceholder).toHaveBeenCalledWith({ placeholder: 'hdr', visible: true }),
    )
    await vi.waitFor(() => expect(redoBtn.disabled).toBe(false))

    // Ctrl+Y redoes it
    window.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'y', ctrlKey: true, bubbles: true, cancelable: true }),
    )
    await vi.waitFor(() => expect(masterSetPlaceholder).toHaveBeenCalledTimes(3))
    expect(masterSetPlaceholder.mock.calls[2]![0]).toEqual({ placeholder: 'hdr', visible: false })
  })
})
