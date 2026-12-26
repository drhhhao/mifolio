/** @vitest-environment jsdom */
import { act, createElement, useState } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { RibbonToggleButton, useRibbonCollapse, type RibbonCollapse } from '../src/ribbon-collapse'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>
let latestCollapse: RibbonCollapse
let latestTab: string

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  localStorage.clear()
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  localStorage.clear()
  vi.unstubAllGlobals()
  vi.restoreAllMocks()
})

function RibbonHarness({
  storageKey = 'test.ribbon.peek',
  onBold = vi.fn(),
}: {
  storageKey?: string
  onBold?: () => void
}) {
  const [tab, setTab] = useState<'home' | 'insert'>('home')
  const collapse = useRibbonCollapse(storageKey, {
    collapse: 'Collapse ribbon',
    expand: 'Expand ribbon',
  })
  latestCollapse = collapse
  latestTab = tab

  return createElement(
    'div',
    null,
    createElement(
      'div',
      { ref: collapse.rootRef, className: collapse.rootClass, 'data-ribbon-root': '1' },
      createElement(
        'div',
        { className: 'tabs', onDoubleClick: collapse.onTabsDoubleClick },
        createElement(
          'button',
          {
            type: 'button',
            'data-tab': 'home',
            className: collapse.tabClass(tab === 'home'),
            onClick: () => collapse.onTabClick('home', tab, setTab),
          },
          'Home',
        ),
        createElement(
          'button',
          {
            type: 'button',
            'data-tab': 'insert',
            className: collapse.tabClass(tab === 'insert'),
            onClick: () => collapse.onTabClick('insert', tab, setTab),
          },
          'Insert',
        ),
      ),
      createElement(
        'div',
        { 'data-ribbon-body': '1' },
        createElement('button', { type: 'button', 'data-cmd': 'bold', onClick: onBold }, 'Bold'),
        createElement(
          'button',
          { type: 'button', 'data-cmd': 'font-menu', 'aria-haspopup': 'listbox' },
          'Font',
        ),
        createElement('button', { type: 'button', role: 'menuitem', 'data-cmd': 'pick' }, 'Arial'),
      ),
    ),
    createElement('div', { 'data-canvas': '1' }, 'Document canvas'),
  )
}

describe('useRibbonCollapse Peek Overlay', () => {
  it('opens a floating peek overlay on tab click while collapsed and closes on command click', () => {
    localStorage.setItem('test.ribbon.peek', '1')
    const onBold = vi.fn()
    act(() => root.render(createElement(RibbonHarness, { onBold })))

    const rootEl = host.querySelector<HTMLElement>('[data-ribbon-root="1"]')!
    expect(latestCollapse.collapsed).toBe(true)
    expect(latestCollapse.peeking).toBe(false)
    expect(rootEl.classList.contains('ribbon-collapsed')).toBe(true)
    expect(rootEl.classList.contains('ribbon-peeking')).toBe(false)

    // Clicking Insert peeks that tab without permanently expanding.
    const insertBtn = host.querySelector<HTMLButtonElement>('[data-tab="insert"]')!
    act(() => insertBtn.click())
    expect(latestCollapse.collapsed).toBe(true)
    expect(latestCollapse.peeking).toBe(true)
    expect(latestTab).toBe('insert')
    expect(rootEl.classList.contains('ribbon-peeking')).toBe(true)
    expect(insertBtn.classList.contains('active')).toBe(true)

    // Clicking a dropdown trigger keeps peek open.
    const fontMenuBtn = host.querySelector<HTMLButtonElement>('[data-cmd="font-menu"]')!
    act(() => fontMenuBtn.click())
    expect(latestCollapse.peeking).toBe(true)

    // Clicking a command button runs the command and closes peek automatically.
    const boldBtn = host.querySelector<HTMLButtonElement>('[data-cmd="bold"]')!
    act(() => boldBtn.click())
    expect(onBold).toHaveBeenCalledTimes(1)
    expect(latestCollapse.peeking).toBe(false)
    expect(latestCollapse.collapsed).toBe(true)
  })

  it('closes peek on Escape, outside click, or re-clicking the active peeking tab', () => {
    localStorage.setItem('test.ribbon.peek', '1')
    act(() => root.render(createElement(RibbonHarness)))

    const homeBtn = host.querySelector<HTMLButtonElement>('[data-tab="home"]')!
    act(() => homeBtn.click())
    expect(latestCollapse.peeking).toBe(true)

    // Escape closes peek
    act(() => {
      document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(latestCollapse.peeking).toBe(false)

    // Outside pointerdown closes peek
    act(() => homeBtn.click())
    expect(latestCollapse.peeking).toBe(true)
    const canvas = host.querySelector<HTMLElement>('[data-canvas="1"]')!
    act(() => {
      canvas.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    })
    expect(latestCollapse.peeking).toBe(false)

    // Clicking the already-peeking tab closes peek
    act(() => homeBtn.click())
    expect(latestCollapse.peeking).toBe(true)
    act(() => homeBtn.click())
    expect(latestCollapse.peeking).toBe(false)
  })

  it('permanently collapses and expands on tab double-click', () => {
    act(() => root.render(createElement(RibbonHarness)))
    const homeBtn = host.querySelector<HTMLButtonElement>('[data-tab="home"]')!
    expect(latestCollapse.collapsed).toBe(false)

    // Double-click while expanded -> permanently collapsed (not peeking)
    act(() => {
      homeBtn.click()
      homeBtn.click()
      homeBtn.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))
    })
    expect(latestCollapse.collapsed).toBe(true)
    expect(latestCollapse.peeking).toBe(false)

    // Double-click while collapsed -> permanently expanded
    act(() => {
      homeBtn.click()
      homeBtn.click()
      homeBtn.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))
    })
    expect(latestCollapse.collapsed).toBe(false)
    expect(latestCollapse.peeking).toBe(false)
  })

  it('adds ribbon-peek-closing during exit and toggles RibbonToggleButton aria-expanded', () => {
    vi.useFakeTimers()
    localStorage.setItem('test.ribbon.peek', '1')
    function ToggleHarness() {
      const [tab, setTab] = useState<'home' | 'insert'>('home')
      const collapse = useRibbonCollapse('test.ribbon.peek', {
        collapse: 'Collapse ribbon',
        expand: 'Expand ribbon',
      })
      latestCollapse = collapse
      return createElement(
        'div',
        { ref: collapse.rootRef, className: collapse.rootClass, 'data-ribbon-root': '1' },
        createElement(
          'button',
          {
            type: 'button',
            'data-tab': 'home',
            onClick: () => collapse.onTabClick('home', tab, setTab),
          },
          'Home',
        ),
        createElement(RibbonToggleButton, {
          state: collapse,
          collapseLabel: 'Collapse ribbon',
          expandLabel: 'Expand ribbon',
        }),
        createElement('div', { 'data-ribbon-body': '1' }, 'Body'),
      )
    }

    act(() => root.render(createElement(ToggleHarness)))
    const rootEl = host.querySelector<HTMLElement>('[data-ribbon-root="1"]')!
    const toggleBtn = host.querySelector<HTMLButtonElement>('.ribbon-toggle-btn')!
    expect(toggleBtn.getAttribute('aria-expanded')).toBe('false')
    expect(toggleBtn.classList.contains('is-collapsed')).toBe(true)

    act(() => host.querySelector<HTMLButtonElement>('[data-tab="home"]')!.click())
    expect(rootEl.classList.contains('ribbon-peeking')).toBe(true)

    act(() => host.querySelector<HTMLButtonElement>('[data-tab="home"]')!.click())
    expect(rootEl.classList.contains('ribbon-peeking')).toBe(false)
    expect(rootEl.classList.contains('ribbon-peek-closing')).toBe(true)

    act(() => {
      vi.advanceTimersByTime(140)
    })
    expect(rootEl.classList.contains('ribbon-peek-closing')).toBe(false)

    act(() => toggleBtn.click())
    expect(toggleBtn.getAttribute('aria-expanded')).toBe('true')
    expect(toggleBtn.classList.contains('is-collapsed')).toBe(false)
    vi.useRealTimers()
  })
})
