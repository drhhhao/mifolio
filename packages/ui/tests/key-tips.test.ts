/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { KeyTipBadge, useKeyTips, type KeyTipItem, type UseKeyTipsResult } from '../src/KeyTips'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>
let latest: UseKeyTipsResult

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

function keyDown(key: string, init: KeyboardEventInit = {}) {
  act(() => {
    window.dispatchEvent(
      new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init }),
    )
  })
}

function keyUp(key: string, init: KeyboardEventInit = {}) {
  act(() => {
    window.dispatchEvent(
      new KeyboardEvent('keyup', { key, bubbles: true, cancelable: true, ...init }),
    )
  })
}

function tapAlt() {
  keyDown('Alt', { altKey: true })
  keyUp('Alt', { altKey: false })
}

function Harness({
  items,
  enabled = true,
  onSelect,
}: {
  items: readonly KeyTipItem[]
  enabled?: boolean
  onSelect?: (item: KeyTipItem) => void
}) {
  const tips = useKeyTips({ enabled, items, onSelect })
  latest = tips
  return createElement(
    'div',
    null,
    createElement(KeyTipBadge, {
      tip: 'H',
      visible: tips.isTipVisible('root', 'H'),
      prefix: tips.prefix,
    }),
    createElement(KeyTipBadge, {
      tip: 'FS',
      visible: tips.isTipVisible('home'),
      prefix: tips.prefix,
    }),
    createElement(KeyTipBadge, {
      tip: 'FF',
      visible: tips.isTipVisible('home'),
      prefix: tips.prefix,
    }),
  )
}

describe('useKeyTips & KeyTipBadge', () => {
  const onHome = vi.fn()
  const onSave = vi.fn()
  const onFontSize = vi.fn()
  const onFontFamily = vi.fn()

  const ITEMS: KeyTipItem[] = [
    { id: 'save', tip: '1', scope: 'root', onSelect: onSave },
    { id: 'tab-home', tip: 'H', scope: 'root', targetScope: 'home', onSelect: onHome },
    { id: 'font-size', tip: 'FS', scope: 'home', onSelect: onFontSize },
    { id: 'font-family', tip: 'FF', scope: 'home', onSelect: onFontFamily },
    { id: 'disabled-cmd', tip: 'X', scope: 'home', disabled: true, onSelect: vi.fn() },
  ]

  beforeEach(() => {
    onHome.mockReset()
    onSave.mockReset()
    onFontSize.mockReset()
    onFontFamily.mockReset()
  })

  it('activates level 0 on standalone Alt press/release and dismisses on second Alt tap', () => {
    act(() => root.render(createElement(Harness, { items: ITEMS })))
    expect(latest.active).toBe(false)
    expect(host.querySelector('[data-keytip="H"]')).toBeNull()

    tapAlt()
    expect(latest.active).toBe(true)
    expect(latest.level).toBe(0)
    expect(latest.scope).toBe('root')
    expect(host.querySelector('[data-keytip="H"]')).not.toBeNull()

    tapAlt()
    expect(latest.active).toBe(false)
    expect(latest.level).toBeNull()
  })

  it('ignores Alt combinations like Alt+Tab, Alt+F4, Alt+Q, and Alt+click', () => {
    act(() => root.render(createElement(Harness, { items: ITEMS })))

    // Alt+F4
    keyDown('Alt', { altKey: true })
    keyDown('F4', { altKey: true })
    keyUp('F4', { altKey: true })
    keyUp('Alt', { altKey: false })
    expect(latest.active).toBe(false)

    // Alt+Q
    keyDown('Alt', { altKey: true })
    keyDown('q', { altKey: true })
    keyUp('Alt', { altKey: false })
    expect(latest.active).toBe(false)

    // Alt+Tab causing window blur
    keyDown('Alt', { altKey: true })
    act(() => window.dispatchEvent(new Event('blur')))
    keyUp('Alt', { altKey: false })
    expect(latest.active).toBe(false)

    // Alt+click
    keyDown('Alt', { altKey: true })
    act(() => window.dispatchEvent(new Event('pointerdown')))
    keyUp('Alt', { altKey: false })
    expect(latest.active).toBe(false)
  })

  it('navigates level 0 -> level 1, handles multi-character tips, and dismisses after leaf command', () => {
    const onSelect = vi.fn()
    act(() => root.render(createElement(Harness, { items: ITEMS, onSelect })))

    tapAlt()
    keyDown('h')
    expect(latest.level).toBe(1)
    expect(latest.scope).toBe('home')
    expect(onHome).toHaveBeenCalledTimes(1)
    expect(onSelect).toHaveBeenCalledWith(expect.objectContaining({ id: 'tab-home' }))

    // First char 'f' matches prefix of both FF and FS
    keyDown('f')
    expect(latest.level).toBe(1)
    expect(latest.prefix).toBe('F')
    expect(onFontSize).not.toHaveBeenCalled()

    // Backspace clears prefix
    keyDown('Backspace')
    expect(latest.prefix).toBe('')

    // Type FS to invoke font-size and dismiss
    keyDown('f')
    keyDown('s')
    expect(onFontSize).toHaveBeenCalledTimes(1)
    expect(latest.active).toBe(false)
    expect(latest.level).toBeNull()
  })

  it('invokes a level-0 QAT command immediately and dismisses', () => {
    act(() => root.render(createElement(Harness, { items: ITEMS })))
    tapAlt()
    keyDown('1')
    expect(onSave).toHaveBeenCalledTimes(1)
    expect(latest.active).toBe(false)
  })

  it('steps back with Escape (level 1 -> level 0 -> dismissed) and dismisses on pointer click', () => {
    act(() => root.render(createElement(Harness, { items: ITEMS })))
    tapAlt()
    keyDown('h')
    expect(latest.level).toBe(1)

    keyDown('Escape')
    expect(latest.level).toBe(0)
    expect(latest.scope).toBe('root')

    keyDown('Escape')
    expect(latest.level).toBeNull()
    expect(latest.active).toBe(false)

    // Click anywhere dismisses
    tapAlt()
    expect(latest.active).toBe(true)
    act(() => document.body.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })))
    expect(latest.active).toBe(false)
  })

  it('dims non-matching badges when prefix does not match', () => {
    act(() =>
      root.render(
        createElement(
          'div',
          null,
          createElement(KeyTipBadge, { tip: 'FS', visible: true, prefix: 'F' }),
          createElement(KeyTipBadge, { tip: 'B', visible: true, prefix: 'F' }),
        ),
      ),
    )
    const fsBadge = host.querySelector('[data-keytip="FS"]')!
    const bBadge = host.querySelector('[data-keytip="B"]')!
    expect(fsBadge.classList.contains('gs-keytip-badge--dimmed')).toBe(false)
    expect(fsBadge.querySelector('.gs-keytip-matched')?.textContent).toBe('F')
    expect(bBadge.classList.contains('gs-keytip-badge--dimmed')).toBe(true)
  })
})
