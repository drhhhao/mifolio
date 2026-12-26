/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { QAT_HISTORY_MAX_ITEMS, QatBar, useQatPrefs, type QatCommand } from '../src/QatBar'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>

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

function Harness({
  commands,
  defaultIds = ['save'],
  undoStack = ['Type "world"', 'Bold', 'Insert table'],
  redoStack = ['Italic', 'Underline'],
  onUndo = vi.fn(),
  onRedo = vi.fn(),
  showKeyTips = false,
}: {
  commands: readonly QatCommand[]
  defaultIds?: readonly string[]
  undoStack?: readonly string[]
  redoStack?: readonly string[]
  onUndo?: (steps: number) => void
  onRedo?: (steps: number) => void
  showKeyTips?: boolean
}) {
  const prefs = useQatPrefs('test.qat.prefs', defaultIds)
  return createElement(QatBar, {
    commands,
    pinnedIds: prefs.pinnedIds,
    onTogglePin: prefs.togglePinned,
    onResetPins: prefs.reset,
    undoStack,
    redoStack,
    onUndo,
    onRedo,
    undoKeyTip: '2',
    redoKeyTip: '3',
    showKeyTips,
  })
}

describe('QatBar & useQatPrefs', () => {
  const makeCommands = () => [
    {
      id: 'save',
      label: 'Save',
      icon: createElement('span', null, 'S'),
      keyTip: '1',
      onClick: vi.fn(),
    },
    { id: 'print', label: 'Print', icon: createElement('span', null, 'P'), onClick: vi.fn() },
    { id: 'new', label: 'New', icon: createElement('span', null, 'N'), onClick: vi.fn() },
  ]

  it('invokes single-step and multi-step undo/redo with cumulative hover highlight', () => {
    vi.useFakeTimers()
    const onUndo = vi.fn()
    const onRedo = vi.fn()
    const longUndo = Array.from({ length: 25 }, (_, i) => `Action ${i + 1}`)
    act(() =>
      root.render(
        createElement(Harness, {
          commands: makeCommands(),
          undoStack: longUndo,
          onUndo,
          onRedo,
        }),
      ),
    )

    // Primary button triggers 1 step
    act(() => {
      host.querySelector<HTMLButtonElement>('[data-qat-action="undo"]')!.click()
    })
    expect(onUndo).toHaveBeenCalledWith(1)

    // Open undo history dropdown -> capped at 20 items
    act(() => {
      host.querySelector<HTMLButtonElement>('[data-qat-history-trigger="undo"]')!.click()
    })
    const items = [...host.querySelectorAll<HTMLButtonElement>('.gs-qat-history-item')]
    expect(items).toHaveLength(QAT_HISTORY_MAX_ITEMS)

    // Hovering item index 2 cumulatively highlights items 0, 1, 2 and displays "Undo 3 actions"
    act(() => {
      items[2]!.dispatchEvent(new MouseEvent('mouseover', { bubbles: true }))
    })
    expect(items[0]!.classList.contains('is-cumulative')).toBe(true)
    expect(items[1]!.classList.contains('is-cumulative')).toBe(true)
    expect(items[2]!.classList.contains('is-cumulative')).toBe(true)
    expect(items[3]!.classList.contains('is-cumulative')).toBe(false)
    expect(host.querySelector('.gs-qat-history-footer')?.textContent).toBe('Undo 3 actions')

    // Clicking item index 2 invokes onUndo(3), enters closing state, then unmounts after 140ms
    act(() => items[2]!.click())
    expect(onUndo).toHaveBeenCalledWith(3)
    expect(host.querySelector('[data-qat-history-menu="undo"]')?.getAttribute('data-state')).toBe(
      'closing',
    )
    act(() => {
      vi.advanceTimersByTime(140)
    })
    expect(host.querySelector('[data-qat-history-menu="undo"]')).toBeNull()

    // Redo dropdown keyboard selection: ArrowDown + ArrowDown + Enter -> onRedo(2)
    const redoTrigger = host.querySelector<HTMLButtonElement>('[data-qat-history-trigger="redo"]')!
    act(() => {
      redoTrigger.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true }))
    })
    act(() => {
      redoTrigger.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true }))
    })
    expect(host.querySelector('.gs-qat-history-footer')?.textContent).toBe('Redo 2 actions')
    act(() => {
      redoTrigger.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    expect(onRedo).toHaveBeenCalledWith(2)
    vi.useRealTimers()
  })

  it('persists pinned commands in localStorage via customize menu and supports reset', () => {
    const commands = makeCommands()
    act(() => root.render(createElement(Harness, { commands, defaultIds: ['save'] })))

    expect(host.querySelector('[data-qat-id="save"]')).not.toBeNull()
    expect(host.querySelector('[data-qat-id="print"]')).toBeNull()

    // Open customize menu and toggle 'print' on
    act(() => {
      host.querySelector<HTMLButtonElement>('[data-qat-customize-trigger]')!.click()
    })
    const printToggle = host.querySelector<HTMLButtonElement>('[data-qat-toggle="print"]')!
    expect(printToggle.getAttribute('aria-checked')).toBe('false')
    act(() => printToggle.click())
    expect(printToggle.getAttribute('aria-checked')).toBe('true')
    expect(host.querySelector('[data-qat-id="print"]')).not.toBeNull()
    expect(JSON.parse(localStorage.getItem('test.qat.prefs') ?? '[]')).toEqual(['save', 'print'])

    // Reset restores defaultIds
    act(() => {
      host.querySelector<HTMLButtonElement>('[data-qat-reset]')!.click()
    })
    expect(host.querySelector('[data-qat-id="print"]')).toBeNull()
    expect(JSON.parse(localStorage.getItem('test.qat.prefs') ?? '[]')).toEqual(['save'])
  })

  it('shows KeyTip badges when showKeyTips is enabled', () => {
    act(() => root.render(createElement(Harness, { commands: makeCommands(), showKeyTips: true })))
    expect(host.querySelector('[data-keytip="1"]')).not.toBeNull()
    expect(host.querySelector('[data-keytip="2"]')).not.toBeNull()
    expect(host.querySelector('[data-keytip="3"]')).not.toBeNull()
  })

  it('retains history items during the closing animation even when undo empties the stack', () => {
    vi.useFakeTimers()
    const commands = makeCommands()
    const onUndo = vi.fn()
    act(() =>
      root.render(
        createElement(Harness, {
          commands,
          undoStack: ['Edit heading'],
          onUndo,
        }),
      ),
    )

    act(() => {
      host.querySelector<HTMLButtonElement>('[data-qat-history-trigger="undo"]')!.click()
    })
    const item = host.querySelector<HTMLButtonElement>('.gs-qat-history-item')!
    act(() => {
      item.click()
      // Parent immediately clears undoStack upon commit while exit animation runs
      root.render(
        createElement(Harness, {
          commands,
          undoStack: [],
          onUndo,
        }),
      )
    })

    const menu = host.querySelector('[data-qat-history-menu="undo"]')!
    expect(menu.getAttribute('data-state')).toBe('closing')
    expect(menu.querySelectorAll('.gs-qat-history-item')).toHaveLength(1)
    expect(menu.querySelector('.gs-qat-history-footer')?.textContent).toBe('Undo 1 action')

    act(() => {
      vi.advanceTimersByTime(140)
    })
    expect(host.querySelector('[data-qat-history-menu="undo"]')).toBeNull()
    vi.useRealTimers()
  })
})
