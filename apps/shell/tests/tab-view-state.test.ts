import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { WebContents } from 'electron'

import {
  captureViewState,
  dropViewState,
  holdViewState,
  restoreViewState,
} from '../src/main/tab-view-state'

const timing = { intervalMs: 100, timeoutMs: 1000 }

function fakeContents() {
  return {
    isDestroyed: vi.fn(() => false),
    isCrashed: vi.fn(() => false),
    isLoading: vi.fn(() => false),
    executeJavaScript: vi.fn(async (_script: string): Promise<unknown> => null),
  }
}

let fake: ReturnType<typeof fakeContents>
let wc: WebContents

beforeEach(() => {
  vi.useFakeTimers()
  fake = fakeContents()
  wc = fake as unknown as WebContents
})

afterEach(() => vi.useRealTimers())

describe('captureViewState', () => {
  it('asks the editor hook for the position', async () => {
    fake.executeJavaScript.mockResolvedValue({ scrollTop: 40 })
    expect(await captureViewState(wc)).toEqual({ scrollTop: 40 })
    expect(fake.executeJavaScript.mock.calls[0]![0]).toContain('hook.capture()')
  })

  it('has nothing to keep for a page without the hook, or one that throws', async () => {
    expect(await captureViewState(wc)).toBeUndefined()
    fake.executeJavaScript.mockRejectedValue(new Error('gone'))
    expect(await captureViewState(wc)).toBeUndefined()
  })

  it('does not wait on a hung renderer', async () => {
    fake.executeJavaScript.mockReturnValue(new Promise(() => {}))
    const captured = captureViewState(wc)
    await vi.advanceTimersByTimeAsync(2000)
    expect(await captured).toBeUndefined()
  })

  it('keeps a position that is still waiting to be restored', async () => {
    holdViewState(wc, { scrollTop: 40 })
    expect(await captureViewState(wc)).toEqual({ scrollTop: 40 })
    expect(fake.executeJavaScript).not.toHaveBeenCalled()
  })
})

describe('restoreViewState', () => {
  it('does nothing without a held position', async () => {
    await restoreViewState(wc, timing)
    expect(fake.executeJavaScript).not.toHaveBeenCalled()
  })

  it('waits for the page, then asks until the editor says it is there', async () => {
    fake.isLoading.mockReturnValueOnce(true)
    fake.executeJavaScript
      .mockResolvedValueOnce(null)
      .mockResolvedValueOnce(false)
      .mockResolvedValueOnce(true)
    holdViewState(wc, { scrollTop: 40 })
    const done = restoreViewState(wc, timing)
    await vi.advanceTimersByTimeAsync(timing.timeoutMs)
    await done
    expect(fake.executeJavaScript).toHaveBeenCalledTimes(3)
    expect(fake.executeJavaScript.mock.calls[0]![0]).toContain(
      'hook.restore({"scrollTop":40}, false)',
    )
    // the position is spent: the next capture reads the page again
    fake.executeJavaScript.mockResolvedValue({ scrollTop: 90 })
    expect(await captureViewState(wc)).toEqual({ scrollTop: 90 })
  })

  it('tells the editor which try is the last, then lets go', async () => {
    fake.executeJavaScript.mockResolvedValue(false)
    holdViewState(wc, { scrollTop: 40 })
    const done = restoreViewState(wc, timing)
    await vi.advanceTimersByTimeAsync(timing.timeoutMs + timing.intervalMs)
    await done
    const calls = fake.executeJavaScript.mock.calls.map(([script]) => script)
    expect(calls.at(-1)).toContain(', true)')
    expect(calls.slice(0, -1).every((script) => script.includes(', false)'))).toBe(true)
  })

  it('stops as soon as the position is dropped', async () => {
    fake.executeJavaScript.mockResolvedValue(false)
    holdViewState(wc, { scrollTop: 40 })
    const done = restoreViewState(wc, timing)
    await vi.advanceTimersByTimeAsync(timing.intervalMs)
    dropViewState(wc)
    const asked = fake.executeJavaScript.mock.calls.length
    await vi.advanceTimersByTimeAsync(timing.timeoutMs)
    await done
    expect(fake.executeJavaScript).toHaveBeenCalledTimes(asked)
  })

  it('runs one restore at a time', async () => {
    fake.executeJavaScript.mockResolvedValue(true)
    holdViewState(wc, { scrollTop: 40 })
    await Promise.all([restoreViewState(wc, timing), restoreViewState(wc, timing)])
    expect(fake.executeJavaScript).toHaveBeenCalledTimes(1)
  })
})
