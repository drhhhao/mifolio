/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  MiniToolbar,
  computeMiniToolbarOpacity,
  computeMiniToolbarPosition,
  distanceToRect,
  type MiniToolbarAction,
} from '../src/MiniToolbar'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>

function rect(left: number, top: number, width: number, height: number): DOMRect {
  return {
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
    x: left,
    y: top,
    toJSON: () => ({}),
  } as DOMRect
}

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  Object.defineProperty(window, 'innerWidth', { configurable: true, value: 1200 })
  Object.defineProperty(window, 'innerHeight', { configurable: true, value: 800 })
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
  vi.restoreAllMocks()
})

describe('MiniToolbar positioning & opacity helpers', () => {
  it('places the toolbar centered above the anchor when space permits', () => {
    const pos = computeMiniToolbarPosition(
      { left: 400, top: 300, right: 500, bottom: 320, width: 100, height: 20 },
      { width: 200, height: 40 },
      { width: 1200, height: 800 },
    )
    expect(pos).toEqual({ left: 350, top: 252, placement: 'above' })
  })

  it('auto-flips below the anchor near the top viewport edge', () => {
    const pos = computeMiniToolbarPosition(
      { left: 400, top: 10, right: 500, bottom: 30, width: 100, height: 20 },
      { width: 200, height: 40 },
      { width: 1200, height: 800 },
    )
    expect(pos).toEqual({ left: 350, top: 38, placement: 'below' })
  })

  it('clamps horizontally inside viewport margins', () => {
    const leftEdge = computeMiniToolbarPosition(
      { left: 5, top: 200, right: 25, bottom: 220 },
      { width: 240, height: 36 },
      { width: 1000, height: 800 },
    )
    expect(leftEdge.left).toBe(8)

    const rightEdge = computeMiniToolbarPosition(
      { left: 970, top: 200, right: 995, bottom: 220 },
      { width: 240, height: 36 },
      { width: 1000, height: 800 },
    )
    expect(rightEdge.left).toBe(752)
  })

  it('computes distance and fades opacity smoothly as pointer moves away', () => {
    const box = { left: 100, top: 100, right: 300, bottom: 140 }
    expect(distanceToRect({ x: 150, y: 120 }, box)).toBe(0)
    expect(computeMiniToolbarOpacity({ x: 150, y: 120 }, box)).toBe(1)
    expect(computeMiniToolbarOpacity({ x: 310, y: 120 }, box)).toBe(1)

    const mid = computeMiniToolbarOpacity({ x: 388, y: 120 }, box)
    expect(mid).toBeGreaterThan(0.18)
    expect(mid).toBeLessThan(1)

    expect(computeMiniToolbarOpacity({ x: 600, y: 120 }, box)).toBe(0.18)
  })
})

describe('MiniToolbar component', () => {
  it('renders 2-row layout with buttons, active toggles, separators, color/dropdown triggers, and custom slots', () => {
    const onBold = vi.fn()
    const onColor = vi.fn()
    const onDismiss = vi.fn()
    const rows: ReadonlyArray<readonly MiniToolbarAction[]> = [
      [
        {
          kind: 'custom',
          id: 'font',
          render: () => createElement('span', { 'data-font': '1' }, 'Arial'),
        },
        { kind: 'separator' },
        { kind: 'dropdown', id: 'size', label: 'Font Size', text: '12', onClick: vi.fn() },
      ],
      [
        { id: 'bold', label: 'Bold', text: 'B', active: true, shortcut: 'Ctrl+B', onClick: onBold },
        { kind: 'separator' },
        {
          kind: 'color',
          id: 'font-color',
          label: 'Font Color',
          text: 'A',
          swatchColor: 'red',
          onClick: onColor,
        },
      ],
    ]

    act(() => {
      root.render(
        createElement(MiniToolbar, {
          open: true,
          anchorRect: { left: 200, top: 200, right: 300, bottom: 220 },
          rows,
          onDismiss,
        }),
      )
    })

    const toolbar = host.querySelector<HTMLElement>('[role="toolbar"]')!
    expect(toolbar).not.toBeNull()
    expect(toolbar.querySelectorAll('.gs-mini-toolbar-row')).toHaveLength(2)
    expect(toolbar.querySelectorAll('[role="separator"]')).toHaveLength(2)
    expect(toolbar.querySelector('[data-font="1"]')?.textContent).toBe('Arial')

    const boldBtn = toolbar.querySelector<HTMLButtonElement>('[data-action-id="bold"]')!
    expect(boldBtn.getAttribute('aria-pressed')).toBe('true')
    expect(boldBtn.classList.contains('is-active')).toBe(true)
    act(() => boldBtn.click())
    expect(onBold).toHaveBeenCalledTimes(1)

    const colorBtn = toolbar.querySelector<HTMLButtonElement>('[data-action-id="font-color"]')!
    act(() => colorBtn.click())
    expect(onColor).toHaveBeenCalledWith(colorBtn)
  })

  it('fades on mousemove away and solidifies instantly on mouseenter', () => {
    vi.spyOn(HTMLDivElement.prototype, 'getBoundingClientRect').mockImplementation(function (
      this: HTMLDivElement,
    ) {
      return this.getAttribute('role') === 'toolbar' ? rect(100, 100, 200, 40) : rect(0, 0, 0, 0)
    })

    act(() => {
      root.render(
        createElement(MiniToolbar, {
          open: true,
          anchorRect: { left: 150, top: 160, right: 250, bottom: 180 },
          actions: [{ id: 'bold', label: 'Bold', text: 'B', onClick: vi.fn() }],
          onDismiss: vi.fn(),
        }),
      )
    })

    const toolbar = host.querySelector<HTMLElement>('[role="toolbar"]')!
    expect(toolbar.style.opacity).toBe('1')

    act(() => {
      window.dispatchEvent(new MouseEvent('mousemove', { clientX: 500, clientY: 120 }))
    })
    expect(Number(toolbar.style.opacity)).toBeLessThan(0.3)

    act(() => {
      toolbar.dispatchEvent(new MouseEvent('mouseover', { bubbles: true }))
    })
    expect(toolbar.style.opacity).toBe('1')
  })

  it('dismisses on Escape, outside pointerdown, and optional dismissDistance', () => {
    const onDismiss = vi.fn()
    vi.spyOn(HTMLDivElement.prototype, 'getBoundingClientRect').mockImplementation(function (
      this: HTMLDivElement,
    ) {
      return this.getAttribute('role') === 'toolbar' ? rect(100, 100, 200, 40) : rect(0, 0, 0, 0)
    })

    act(() => {
      root.render(
        createElement(MiniToolbar, {
          open: true,
          anchorRect: { left: 150, top: 160, right: 250, bottom: 180 },
          actions: [{ id: 'italic', label: 'Italic', text: 'I', onClick: vi.fn() }],
          onDismiss,
          dismissDistance: 220,
        }),
      )
    })

    act(() => {
      document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(onDismiss).toHaveBeenCalledTimes(1)

    act(() => {
      document.body.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    })
    expect(onDismiss).toHaveBeenCalledTimes(2)

    act(() => {
      window.dispatchEvent(new MouseEvent('mousemove', { clientX: 700, clientY: 500 }))
    })
    expect(onDismiss).toHaveBeenCalledTimes(3)
  })
})
