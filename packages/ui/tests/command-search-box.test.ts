/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { CommandSearchBox, searchCommands, type CommandSearchItem } from '../src/CommandSearchBox'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>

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

describe('searchCommands fuzzy matching', () => {
  const noop = () => {}
  const registry: CommandSearchItem[] = [
    {
      id: 'bold',
      label: 'Bold',
      keywords: ['strong', 'weight'],
      category: 'Font',
      shortcut: 'Ctrl+B',
      run: noop,
    },
    {
      id: 'table',
      label: 'Insert Table',
      keywords: ['grid', 'rows'],
      category: 'Insert',
      run: noop,
    },
    {
      id: 'pdf',
      label: 'Export as PDF',
      keywords: ['print', 'document'],
      category: 'File',
      run: noop,
    },
    { id: 'border', label: 'Bottom Border', category: 'Borders', run: noop },
  ]

  it('ranks exact and prefix matches above fuzzy subsequence matches', () => {
    const res = searchCommands(registry, 'bold')
    expect(res[0]?.item.id).toBe('bold')
  })

  it('matches by keywords, category, multi-term queries, and subsequences', () => {
    expect(searchCommands(registry, 'grid')[0]?.item.id).toBe('table')
    expect(searchCommands(registry, 'ins tbl')[0]?.item.id).toBe('table')
    expect(searchCommands(registry, 'file pdf')[0]?.item.id).toBe('pdf')
    expect(searchCommands(registry, 'bld')[0]?.item.id).toBe('bold')
  })

  it('prioritizes recentIds when the query is empty', () => {
    const res = searchCommands(registry, '', 10, ['pdf', 'table'])
    expect(res.slice(0, 2).map((m) => m.item.id)).toEqual(['pdf', 'table'])
  })
})

describe('CommandSearchBox component', () => {
  it('opens on Alt+Q, filters commands, navigates with arrows skipping disabled items, and executes on Enter', () => {
    vi.useFakeTimers()
    const runBold = vi.fn()
    const runTable = vi.fn()
    const runDisabled = vi.fn()
    const onExecute = vi.fn()

    const commands: CommandSearchItem[] = [
      { id: 'bold', label: 'Bold', shortcut: 'Ctrl+B', run: runBold },
      { id: 'broken', label: 'Bold Disabled', disabled: true, run: runDisabled },
      { id: 'table', label: 'Insert Table', keywords: ['grid'], run: runTable },
    ]

    act(() => {
      root.render(createElement(CommandSearchBox, { commands, onExecute }))
    })

    const input = host.querySelector<HTMLInputElement>('.gs-cmd-search-input')!
    expect(host.querySelector('[role="listbox"]')).toBeNull()

    // Alt+Q focuses input and opens popover
    act(() => {
      window.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'q',
          code: 'KeyQ',
          altKey: true,
          bubbles: true,
          cancelable: true,
        }),
      )
    })
    expect(document.activeElement).toBe(input)
    expect(host.querySelector('[role="listbox"]')).not.toBeNull()

    // ArrowDown skips the disabled item and lands on Insert Table
    act(() => {
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true }))
    })
    const active = host.querySelector<HTMLElement>('.gs-cmd-search-item.is-active')!
    expect(active.getAttribute('data-command-id')).toBe('table')

    // Enter executes Insert Table, clears query, enters closing state, then unmounts after 140ms
    act(() => {
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    expect(runTable).toHaveBeenCalledTimes(1)
    expect(runDisabled).not.toHaveBeenCalled()
    expect(onExecute).toHaveBeenCalledWith(expect.objectContaining({ id: 'table' }))
    expect(host.querySelector('[role="listbox"]')?.getAttribute('data-state')).toBe('closing')
    act(() => {
      vi.advanceTimersByTime(140)
    })
    expect(host.querySelector('[role="listbox"]')).toBeNull()
    vi.useRealTimers()
  })

  it('closes on Escape and shows empty message when nothing matches', () => {
    vi.useFakeTimers()
    const commands: CommandSearchItem[] = [{ id: 'bold', label: 'Bold', run: vi.fn() }]
    act(() => {
      root.render(
        createElement(CommandSearchBox, {
          commands,
          emptyMessage: 'Nothing found',
        }),
      )
    })

    const input = host.querySelector<HTMLInputElement>('.gs-cmd-search-input')!
    act(() => {
      input.focus()
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
      setter.call(input, 'zzzzz')
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })

    expect(host.querySelector('.gs-cmd-search-empty')?.textContent).toBe('Nothing found')

    act(() => {
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(host.querySelector('[role="listbox"]')?.getAttribute('data-state')).toBe('closing')
    act(() => {
      vi.advanceTimersByTime(140)
    })
    expect(host.querySelector('[role="listbox"]')).toBeNull()
    vi.useRealTimers()
  })
})
