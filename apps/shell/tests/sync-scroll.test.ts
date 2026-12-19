import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const ipcHandlers = new Map<string, (...args: unknown[]) => unknown>()
const ipcListeners = new Map<string, Set<(...args: unknown[]) => void>>()

vi.mock('electron', () => ({
  ipcMain: {
    handle: vi.fn((channel: string, handler: (...args: unknown[]) => unknown) => {
      ipcHandlers.set(channel, handler)
    }),
    removeHandler: vi.fn((channel: string) => {
      ipcHandlers.delete(channel)
    }),
    on: vi.fn((channel: string, listener: (...args: unknown[]) => void) => {
      let set = ipcListeners.get(channel)
      if (!set) {
        set = new Set()
        ipcListeners.set(channel, set)
      }
      set.add(listener)
    }),
    removeListener: vi.fn((channel: string, listener: (...args: unknown[]) => void) => {
      ipcListeners.get(channel)?.delete(listener)
    }),
  },
}))

import {
  DEFAULT_ECHO_SUPPRESS_MS,
  SYNC_SCROLL_CHANNELS,
  installSyncScroll,
  sanitizeSyncScrollDelta,
} from '../src/main/sync-scroll'

interface FakeWebContents {
  id: number
  destroyed: boolean
  isDestroyed: () => boolean
  send: ReturnType<typeof vi.fn>
  once: ReturnType<typeof vi.fn>
  emitDestroyed: () => void
}

function makeFakeWebContents(id: number): FakeWebContents {
  const destroyHandlers: Array<() => void> = []
  const wc: FakeWebContents = {
    id,
    destroyed: false,
    isDestroyed: () => wc.destroyed,
    send: vi.fn(),
    once: vi.fn((event: string, fn: () => void) => {
      if (event === 'destroyed') destroyHandlers.push(fn)
    }),
    emitDestroyed: () => {
      wc.destroyed = true
      for (const fn of destroyHandlers.splice(0)) fn()
    },
  }
  return wc
}

describe('sync-scroll IPC hub', () => {
  beforeEach(() => {
    ipcHandlers.clear()
    ipcListeners.clear()
  })

  afterEach(() => {
    vi.clearAllMocks()
  })

  it('pairs two side-by-side windows, broadcasts proportional deltas, and suppresses echo loops', () => {
    let clock = 10_000
    const hub = installSyncScroll({
      echoSuppressMs: DEFAULT_ECHO_SUPPRESS_MS,
      now: () => clock,
    })
    const left = makeFakeWebContents(11)
    const right = makeFakeWebContents(22)

    expect(hub.pair(left as never, right as never)).toBe(true)
    expect(hub.getState(11)).toEqual({ paired: true, enabled: true, peerWcId: 22 })
    expect(hub.getState(22)).toEqual({ paired: true, enabled: true, peerWcId: 11 })
    expect(left.send).toHaveBeenCalledWith(SYNC_SCROLL_CHANNELS.state, {
      paired: true,
      enabled: true,
      peerWcId: 22,
    })

    // Left window scrolls -> forwarded to right window
    const onDelta = [...ipcListeners.get(SYNC_SCROLL_CHANNELS.delta)!][0]!
    onDelta({ sender: { id: 11 } }, { scrollRatio: 0.42 })
    expect(right.send).toHaveBeenCalledWith(SYNC_SCROLL_CHANNELS.delta, {
      scrollRatio: 0.42,
      timestamp: 10_000,
    })

    // Right window fires an echoed scroll event 20ms later -> suppressed (no bounce back to left!)
    clock += 20
    left.send.mockClear()
    expect(hub.handleDelta(22, { scrollRatio: 0.42 })).toBe(false)
    expect(left.send).not.toHaveBeenCalled()

    // Once the echo suppression window passes, right window can drive left cleanly
    clock += DEFAULT_ECHO_SUPPRESS_MS
    expect(hub.handleDelta(22, { scrollRatio: 0.75, deltaY: 120 })).toBe(true)
    expect(left.send).toHaveBeenCalledWith(SYNC_SCROLL_CHANNELS.delta, {
      scrollRatio: 0.75,
      deltaY: 120,
      timestamp: clock,
    })

    // Immediate echo from left is now suppressed
    clock += 10
    right.send.mockClear()
    expect(hub.handleDelta(11, { scrollRatio: 0.75 })).toBe(false)
    expect(right.send).not.toHaveBeenCalled()

    hub.dispose()
  })

  it('supports 1-click toggle and cleans up automatically when either peer is destroyed', async () => {
    const hub = installSyncScroll({ now: () => 5000 })
    const a = makeFakeWebContents(1)
    const b = makeFakeWebContents(2)
    hub.pair(a as never, b as never)

    const toggleHandler = ipcHandlers.get(SYNC_SCROLL_CHANNELS.toggle)!
    const stateHandler = ipcHandlers.get(SYNC_SCROLL_CHANNELS.state)!

    // Toggle off via IPC from window A -> both peers see enabled: false
    const offState = await toggleHandler({ sender: { id: 1 } })
    expect(offState).toEqual({ paired: true, enabled: false, peerWcId: 2 })
    expect(await stateHandler({ sender: { id: 2 } })).toEqual({
      paired: true,
      enabled: false,
      peerWcId: 1,
    })
    expect(hub.handleDelta(1, { scrollRatio: 0.5 })).toBe(false)

    // Toggle back on via IPC from window B
    const onState = await toggleHandler({ sender: { id: 2 } })
    expect(onState).toEqual({ paired: true, enabled: true, peerWcId: 1 })
    expect(hub.handleDelta(1, { scrollRatio: 0.5 })).toBe(true)

    // Destroying peer B automatically unpairs A and notifies it
    a.send.mockClear()
    b.emitDestroyed()
    expect(hub.getState(1)).toEqual({ paired: false, enabled: false, peerWcId: null })
    expect(a.send).toHaveBeenCalledWith(SYNC_SCROLL_CHANNELS.state, {
      paired: false,
      enabled: false,
      peerWcId: null,
    })

    hub.dispose()
    expect(ipcHandlers.size).toBe(0)
  })

  it('clamps out-of-range ratios and rejects invalid delta payloads', () => {
    expect(sanitizeSyncScrollDelta(null)).toBeNull()
    expect(sanitizeSyncScrollDelta({})).toBeNull()
    expect(sanitizeSyncScrollDelta({ scrollRatio: NaN })).toBeNull()
    expect(sanitizeSyncScrollDelta({ scrollRatio: 1.8, scrollRatioX: -0.4 })).toEqual({
      scrollRatio: 1,
      scrollRatioX: 0,
    })
  })
})
