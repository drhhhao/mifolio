import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import {
  InkOverlay,
  buildPressureSegments,
  normalizePenPressure,
  pressureToStrokeWidth,
  shouldRejectInkPointer,
  smoothPenPressures,
} from '../src/renderer/components/InkOverlay'
import type { InkAnnotation } from '../src/renderer/editor/ink'

const mounted: Array<{ root: Root; host: HTMLElement }> = []

afterEach(async () => {
  for (const { root, host } of mounted.splice(0)) {
    await act(async () => root.unmount())
    host.remove()
  }
})

function makePointerEvent(
  type: 'pointerdown' | 'pointermove' | 'pointerup' | 'pointercancel',
  init: {
    pointerType: 'pen' | 'touch' | 'mouse'
    pressure?: number
    pointerId?: number
    button?: number
    clientX?: number
    clientY?: number
  },
): Event {
  const ev = new Event(type, { bubbles: true, cancelable: true })
  Object.defineProperties(ev, {
    pointerType: { value: init.pointerType },
    pressure: { value: init.pressure ?? 0.5 },
    pointerId: { value: init.pointerId ?? 1 },
    button: { value: init.button ?? 0 },
    clientX: { value: init.clientX ?? 0 },
    clientY: { value: init.clientY ?? 0 },
  })
  return ev
}

async function mountOverlay(options?: {
  palmRejection?: boolean
  width?: number
  onAdd?: (ann: InkAnnotation) => void
}) {
  const host = document.createElement('div')
  document.body.appendChild(host)

  const onAdd = options?.onAdd ?? vi.fn()
  const onRemove = vi.fn()
  const root = createRoot(host)
  mounted.push({ root, host })

  // Render .ProseMirror and InkOverlay as siblings inside .page-wrap, matching App.tsx
  await act(async () => {
    root.render(
      createElement(
        'div',
        { className: 'page-wrap' },
        createElement(
          'div',
          { className: 'ProseMirror' },
          createElement('p', { 'data-idx': '0' }, 'Anchor paragraph'),
        ),
        createElement(InkOverlay, {
          tool: 'pen',
          color: '156082',
          width: options?.width ?? 4,
          zoom: 100,
          annotations: [],
          onAdd,
          onRemove,
          palmRejection: options?.palmRejection,
        }),
      ),
    )
  })

  const overlay = host.querySelector<HTMLDivElement>('.ink-overlay')!
  overlay.getBoundingClientRect = () =>
    ({
      left: 0,
      top: 0,
      right: 600,
      bottom: 800,
      width: 600,
      height: 800,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    }) as DOMRect
  overlay.setPointerCapture = vi.fn()

  return { overlay, onAdd, onRemove, page: host }
}

describe('InkOverlay pressure & palm rejection helpers', () => {
  it('rejects touch pointers when palmRejection is on or after a stylus is detected', () => {
    expect(shouldRejectInkPointer('touch', false, false)).toBe(false)
    expect(shouldRejectInkPointer('touch', true, false)).toBe(true)
    expect(shouldRejectInkPointer('touch', false, true)).toBe(true)
    expect(shouldRejectInkPointer('pen', true, true)).toBe(false)
    expect(shouldRejectInkPointer('mouse', true, true)).toBe(false)
  })

  it('maps pen pressure smoothly to variable stroke widths and leaves mouse uniform', () => {
    expect(normalizePenPressure(0.8, 'pen')).toBe(0.8)
    expect(normalizePenPressure(0, 'pen')).toBe(0.5)
    expect(normalizePenPressure(0.9, 'mouse')).toBe(0.5)

    const light = pressureToStrokeWidth(4, 0.1, 'pen')
    const heavy = pressureToStrokeWidth(4, 0.95, 'pen')
    expect(light).toBeLessThan(4)
    expect(heavy).toBeGreaterThan(4)
    expect(heavy).toBeGreaterThan(light * 2)
    expect(pressureToStrokeWidth(4, 0.95, 'mouse')).toBe(4)

    const smoothed = smoothPenPressures([0.2, 0.9, 0.9, 0.2])
    expect(smoothed[0]).toBe(0.2)
    expect(smoothed[1]).toBeGreaterThan(0.2)
    expect(smoothed[1]).toBeLessThan(0.9)

    const segments = buildPressureSegments(
      [
        { x: 0, y: 0 },
        { x: 10, y: 5 },
        { x: 25, y: 12 },
      ],
      [0.1, 0.5, 0.95],
      4,
    )
    expect(segments).toHaveLength(2)
    expect(segments[1]!.width).toBeGreaterThan(segments[0]!.width)
  })
})

describe('InkOverlay DOM interaction', () => {
  it('ignores touch strokes when palmRejection is enabled', async () => {
    const onAdd = vi.fn()
    const { overlay } = await mountOverlay({ palmRejection: true, onAdd })

    await act(async () => {
      overlay.dispatchEvent(
        makePointerEvent('pointerdown', { pointerType: 'touch', clientX: 20, clientY: 20 }),
      )
      overlay.dispatchEvent(
        makePointerEvent('pointermove', { pointerType: 'touch', clientX: 60, clientY: 40 }),
      )
      overlay.dispatchEvent(
        makePointerEvent('pointerup', { pointerType: 'touch', clientX: 60, clientY: 40 }),
      )
    })

    expect(onAdd).not.toHaveBeenCalled()
  })

  it('renders variable-width pressure segments for pen strokes and auto-rejects subsequent touch strokes', async () => {
    const onAdd = vi.fn()
    const { overlay } = await mountOverlay({ palmRejection: false, width: 4, onAdd })

    // Draw a pen stroke with increasing pressure
    await act(async () => {
      overlay.dispatchEvent(
        makePointerEvent('pointerdown', {
          pointerType: 'pen',
          pressure: 0.15,
          pointerId: 10,
          clientX: 10,
          clientY: 10,
        }),
      )
      overlay.dispatchEvent(
        makePointerEvent('pointermove', {
          pointerType: 'pen',
          pressure: 0.5,
          pointerId: 10,
          clientX: 30,
          clientY: 20,
        }),
      )
      overlay.dispatchEvent(
        makePointerEvent('pointermove', {
          pointerType: 'pen',
          pressure: 0.95,
          pointerId: 10,
          clientX: 60,
          clientY: 35,
        }),
      )
    })

    const liveSegments = Array.from(
      overlay.querySelectorAll<SVGPathElement>('path[data-pressure-segment="1"]'),
    )
    expect(liveSegments).toHaveLength(2)
    const w0 = Number(liveSegments[0]?.getAttribute('stroke-width'))
    const w1 = Number(liveSegments[1]?.getAttribute('stroke-width'))
    expect(w1).toBeGreaterThan(w0)

    await act(async () => {
      overlay.dispatchEvent(
        makePointerEvent('pointerup', {
          pointerType: 'pen',
          pressure: 0.95,
          pointerId: 10,
          clientX: 60,
          clientY: 35,
        }),
      )
    })
    expect(onAdd).toHaveBeenCalledTimes(1)

    // Subsequent palm/finger touch is automatically rejected because a stylus was used
    await act(async () => {
      overlay.dispatchEvent(
        makePointerEvent('pointerdown', {
          pointerType: 'touch',
          pointerId: 11,
          clientX: 100,
          clientY: 100,
        }),
      )
      overlay.dispatchEvent(
        makePointerEvent('pointermove', {
          pointerType: 'touch',
          pointerId: 11,
          clientX: 140,
          clientY: 120,
        }),
      )
      overlay.dispatchEvent(
        makePointerEvent('pointerup', {
          pointerType: 'touch',
          pointerId: 11,
          clientX: 140,
          clientY: 120,
        }),
      )
    })
    expect(onAdd).toHaveBeenCalledTimes(1)
  })
})
