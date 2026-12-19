/** @vitest-environment jsdom */
import { act, createElement, useRef } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { usePaneCycle, type UsePaneCycleResult } from '../src/pane-cycle'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>
let api: UsePaneCycleResult

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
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

function pressF6(shiftKey = false) {
  const event = new KeyboardEvent('keydown', {
    key: 'F6',
    shiftKey,
    bubbles: true,
    cancelable: true,
  })
  act(() => {
    window.dispatchEvent(event)
  })
  return event
}

function Workspace({
  hideSidebar = false,
  emptyRightPane = false,
  onZoneChange,
  customCanvasFocus,
}: {
  hideSidebar?: boolean
  emptyRightPane?: boolean
  onZoneChange?: (id: string) => void
  customCanvasFocus?: (el: HTMLElement) => void
}) {
  const ribbonRef = useRef<HTMLDivElement>(null)
  const sidebarRef = useRef<HTMLDivElement>(null)
  const canvasRef = useRef<HTMLDivElement>(null)
  const rightRef = useRef<HTMLDivElement>(null)
  const statusRef = useRef<HTMLDivElement>(null)

  api = usePaneCycle({
    zones: [
      { id: 'ribbon', ref: ribbonRef },
      { id: 'sidebar', ref: sidebarRef },
      { id: 'canvas', ref: canvasRef, focus: customCanvasFocus },
      { id: 'right-pane', ref: rightRef },
      { id: 'statusbar', ref: statusRef },
    ],
    onZoneChange,
  })

  return createElement(
    'div',
    null,
    createElement(
      'div',
      { ref: ribbonRef, 'data-zone': 'ribbon' },
      createElement('button', { id: 'ribbon-btn', type: 'button' }, 'Home'),
    ),
    createElement(
      'div',
      {
        ref: sidebarRef,
        'data-zone': 'sidebar',
        style: hideSidebar ? { display: 'none' } : undefined,
      },
      createElement('button', { id: 'sidebar-btn', type: 'button' }, 'Nav'),
    ),
    createElement(
      'div',
      { ref: canvasRef, 'data-zone': 'canvas', tabIndex: 0, id: 'canvas-el' },
      'Canvas',
    ),
    createElement(
      'div',
      { ref: rightRef, 'data-zone': 'right-pane' },
      emptyRightPane
        ? createElement('span', null, 'Empty pane')
        : createElement('input', { id: 'right-input', type: 'text' }),
    ),
    createElement(
      'div',
      { ref: statusRef, 'data-zone': 'statusbar' },
      createElement('button', { id: 'status-btn', type: 'button' }, '100%'),
    ),
  )
}

describe('usePaneCycle (F6 / Shift+F6)', () => {
  it('cycles forward with F6 and backward with Shift+F6, wrapping cleanly', () => {
    const changes: string[] = []
    act(() => root.render(createElement(Workspace, { onZoneChange: (id) => changes.push(id) })))

    const ev1 = pressF6(false)
    expect(ev1.defaultPrevented).toBe(true)
    expect(document.activeElement?.id).toBe('ribbon-btn')

    pressF6(false)
    expect(document.activeElement?.id).toBe('sidebar-btn')

    pressF6(false)
    expect(document.activeElement?.id).toBe('canvas-el')

    pressF6(false)
    expect(document.activeElement?.id).toBe('right-input')

    pressF6(false)
    expect(document.activeElement?.id).toBe('status-btn')

    // Wraps to start
    pressF6(false)
    expect(document.activeElement?.id).toBe('ribbon-btn')

    // Shift+F6 wraps backward to statusbar
    pressF6(true)
    expect(document.activeElement?.id).toBe('status-btn')

    pressF6(true)
    expect(document.activeElement?.id).toBe('right-input')

    expect(changes).toEqual([
      'ribbon',
      'sidebar',
      'canvas',
      'right-pane',
      'statusbar',
      'ribbon',
      'statusbar',
      'right-pane',
    ])
  })

  it('skips hidden and empty zones cleanly', () => {
    act(() => root.render(createElement(Workspace, { hideSidebar: true, emptyRightPane: true })))

    pressF6(false)
    expect(document.activeElement?.id).toBe('ribbon-btn')

    pressF6(false)
    expect(document.activeElement?.id).toBe('canvas-el')

    pressF6(false)
    expect(document.activeElement?.id).toBe('status-btn')

    pressF6(true)
    expect(document.activeElement?.id).toBe('canvas-el')
  })

  it('supports custom focus callbacks and programmatic focusZone', () => {
    const customFocus = vi.fn((el: HTMLElement) => el.focus())
    act(() => root.render(createElement(Workspace, { customCanvasFocus: customFocus })))

    let ok = false
    act(() => {
      ok = api.focusZone('canvas')
    })
    expect(ok).toBe(true)
    expect(customFocus).toHaveBeenCalledTimes(1)
    expect(document.activeElement?.id).toBe('canvas-el')
  })
})
