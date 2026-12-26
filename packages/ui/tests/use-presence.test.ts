/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { DEFAULT_EXIT_MS, usePresence, type PresenceResult } from '../src/use-presence'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>
let latest: PresenceResult

beforeEach(() => {
  vi.useFakeTimers()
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
  vi.useRealTimers()
})

function Harness({ open, exitMs }: { open: boolean; exitMs?: number }) {
  latest = usePresence(open, exitMs)
  if (!latest.present) return null
  return createElement('div', { 'data-testid': 'overlay', 'data-state': latest.dataState }, 'Hi')
}

describe('usePresence', () => {
  it('stays unmounted initially when closed, then keeps closing state for DEFAULT_EXIT_MS on close', () => {
    act(() => root.render(createElement(Harness, { open: false })))
    expect(latest).toEqual({
      present: false,
      state: 'closed',
      dataState: 'closing',
      closing: false,
    })
    expect(host.querySelector('[data-testid="overlay"]')).toBeNull()

    act(() => root.render(createElement(Harness, { open: true })))
    expect(latest).toEqual({ present: true, state: 'open', dataState: 'open', closing: false })
    expect(host.querySelector('[data-testid="overlay"]')?.getAttribute('data-state')).toBe('open')

    act(() => root.render(createElement(Harness, { open: false })))
    expect(latest).toEqual({ present: true, state: 'closing', dataState: 'closing', closing: true })
    expect(host.querySelector('[data-testid="overlay"]')?.getAttribute('data-state')).toBe(
      'closing',
    )

    act(() => {
      vi.advanceTimersByTime(DEFAULT_EXIT_MS - 1)
    })
    expect(latest.present).toBe(true)

    act(() => {
      vi.advanceTimersByTime(1)
    })
    expect(latest).toEqual({
      present: false,
      state: 'closed',
      dataState: 'closing',
      closing: false,
    })
    expect(host.querySelector('[data-testid="overlay"]')).toBeNull()
  })

  it('cancels pending unmount when reopened mid-exit', () => {
    act(() => root.render(createElement(Harness, { open: true })))
    act(() => root.render(createElement(Harness, { open: false })))
    expect(latest.state).toBe('closing')

    act(() => {
      vi.advanceTimersByTime(70)
    })
    act(() => root.render(createElement(Harness, { open: true })))
    expect(latest.state).toBe('open')

    act(() => {
      vi.advanceTimersByTime(200)
    })
    expect(latest.present).toBe(true)
    expect(latest.state).toBe('open')
  })

  it('unmounts immediately when prefers-reduced-motion: reduce is active', () => {
    const prev = Object.getOwnPropertyDescriptor(window, 'matchMedia')
    Object.defineProperty(window, 'matchMedia', {
      configurable: true,
      writable: true,
      value: vi.fn().mockImplementation((query: string) => ({
        matches: query === '(prefers-reduced-motion: reduce)',
        media: query,
        addEventListener: vi.fn(),
        removeEventListener: vi.fn(),
      })),
    })
    try {
      act(() => root.render(createElement(Harness, { open: true })))
      expect(latest.present).toBe(true)

      act(() => root.render(createElement(Harness, { open: false })))
      expect(latest).toEqual({
        present: false,
        state: 'closed',
        dataState: 'closing',
        closing: false,
      })
      expect(host.querySelector('[data-testid="overlay"]')).toBeNull()
    } finally {
      if (prev) Object.defineProperty(window, 'matchMedia', prev)
      else delete (window as { matchMedia?: unknown }).matchMedia
    }
  })

  it('respects custom exitMs and immediate exit when exitMs <= 0', () => {
    act(() => root.render(createElement(Harness, { open: true, exitMs: 220 })))
    act(() => root.render(createElement(Harness, { open: false, exitMs: 220 })))
    act(() => {
      vi.advanceTimersByTime(140)
    })
    expect(latest.present).toBe(true)
    act(() => {
      vi.advanceTimersByTime(80)
    })
    expect(latest.present).toBe(false)

    act(() => root.render(createElement(Harness, { open: true, exitMs: 0 })))
    act(() => root.render(createElement(Harness, { open: false, exitMs: 0 })))
    expect(latest.present).toBe(false)
  })
})
