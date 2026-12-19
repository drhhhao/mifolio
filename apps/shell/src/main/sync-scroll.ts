import { ipcMain } from 'electron'
import type { IpcMainEvent, IpcMainInvokeEvent, WebContents } from 'electron'

/**
 * Lightweight main-process IPC hub for side-by-side synchronous scrolling.
 *
 * When a user tiles two windows side by side (`splitBeside`), pairing their
 * two editor WebContents broadcasts proportional scroll deltas from whichever
 * window is scrolling to its paired peer, with time-bounded echo-loop
 * suppression so the peer's programmatic scroll event never bounces back.
 */

export const SYNC_SCROLL_CHANNELS = {
  toggle: 'shell:sync-scroll-toggle',
  delta: 'shell:sync-scroll-delta',
  state: 'shell:sync-scroll-state',
} as const

/** Default suppression window (ms) to absorb echoed scroll events on the peer. */
export const DEFAULT_ECHO_SUPPRESS_MS = 120

export interface SyncScrollDelta {
  /** Normalized vertical scroll position in [0, 1]. */
  scrollRatio?: number
  /** Normalized horizontal scroll position in [0, 1]. */
  scrollRatioX?: number
  /** Fallback vertical pixel delta when scrollRatio is omitted. */
  deltaY?: number
  /** Fallback horizontal pixel delta when scrollRatioX is omitted. */
  deltaX?: number
  /** Optional sender timestamp (ms). */
  timestamp?: number
}

export interface SyncScrollState {
  paired: boolean
  enabled: boolean
  peerWcId: number | null
}

export interface SyncScrollOptions {
  /** Window (ms) to ignore scroll deltas bounced back from a peer after forwarding. */
  echoSuppressMs?: number
  /** Clock override for deterministic unit tests. */
  now?: () => number
}

export interface SyncScrollController {
  /** Link two live WebContents into a synchronized scrolling pair. */
  pair(wcA: WebContents, wcB: WebContents, opts?: { enabled?: boolean }): boolean
  /** Break any sync-scroll pairing involving `wcId`. */
  unpair(wcId: number): boolean
  /** Toggle (or explicitly set) synchronous scrolling for `wcId`'s active pair. */
  toggle(wcId: number, enabled?: boolean): SyncScrollState
  /** Read current pairing and enabled state for `wcId`. */
  getState(wcId: number): SyncScrollState
  /** Process an incoming scroll delta from `senderWcId`; returns true if forwarded to peer. */
  handleDelta(senderWcId: number, rawDelta: unknown): boolean
  /** Tear down all IPC listeners and clear active pairings. */
  dispose(): void
}

interface SyncPair {
  a: WebContents
  b: WebContents
  enabled: boolean
}

function clampUnit(value: unknown): number | undefined {
  if (typeof value !== 'number' || !Number.isFinite(value)) return undefined
  return Math.min(1, Math.max(0, value))
}

function finiteNumber(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isFinite(value) ? value : undefined
}

export function sanitizeSyncScrollDelta(raw: unknown): SyncScrollDelta | null {
  if (!raw || typeof raw !== 'object') return null
  const input = raw as Record<string, unknown>
  const scrollRatio = clampUnit(input.scrollRatio)
  const scrollRatioX = clampUnit(input.scrollRatioX)
  const deltaY = finiteNumber(input.deltaY)
  const deltaX = finiteNumber(input.deltaX)
  if (
    scrollRatio === undefined &&
    scrollRatioX === undefined &&
    deltaY === undefined &&
    deltaX === undefined
  ) {
    return null
  }
  const timestamp = finiteNumber(input.timestamp)
  return {
    ...(scrollRatio !== undefined ? { scrollRatio } : {}),
    ...(scrollRatioX !== undefined ? { scrollRatioX } : {}),
    ...(deltaY !== undefined ? { deltaY } : {}),
    ...(deltaX !== undefined ? { deltaX } : {}),
    ...(timestamp !== undefined ? { timestamp } : {}),
  }
}

export function installSyncScroll(options?: SyncScrollOptions): SyncScrollController {
  const echoSuppressMs = Math.max(0, options?.echoSuppressMs ?? DEFAULT_ECHO_SUPPRESS_MS)
  const now = options?.now ?? (() => Date.now())

  const pairByWcId = new Map<number, SyncPair>()
  const suppressUntilByWcId = new Map<number, number>()
  let disposed = false

  const peerOf = (pair: SyncPair, wcId: number): WebContents =>
    pair.a.id === wcId ? pair.b : pair.a

  const stateFor = (wcId: number): SyncScrollState => {
    const pair = pairByWcId.get(wcId)
    if (!pair) return { paired: false, enabled: false, peerWcId: null }
    const peer = peerOf(pair, wcId)
    if (peer.isDestroyed()) return { paired: false, enabled: false, peerWcId: null }
    return { paired: true, enabled: pair.enabled, peerWcId: peer.id }
  }

  const sendState = (wc: WebContents, state: SyncScrollState): void => {
    if (wc.isDestroyed()) return
    const target = wc as WebContents & { send?: (channel: string, ...args: unknown[]) => void }
    if (typeof target.send === 'function') {
      target.send(SYNC_SCROLL_CHANNELS.state, state)
    }
  }

  const unpair = (wcId: number): boolean => {
    const pair = pairByWcId.get(wcId)
    if (!pair) return false
    pairByWcId.delete(pair.a.id)
    pairByWcId.delete(pair.b.id)
    suppressUntilByWcId.delete(pair.a.id)
    suppressUntilByWcId.delete(pair.b.id)
    const cleared: SyncScrollState = { paired: false, enabled: false, peerWcId: null }
    sendState(pair.a, cleared)
    sendState(pair.b, cleared)
    return true
  }

  const pair = (wcA: WebContents, wcB: WebContents, opts?: { enabled?: boolean }): boolean => {
    if (disposed || wcA.id === wcB.id || wcA.isDestroyed() || wcB.isDestroyed()) return false
    unpair(wcA.id)
    unpair(wcB.id)
    const entry: SyncPair = {
      a: wcA,
      b: wcB,
      enabled: opts?.enabled !== false,
    }
    pairByWcId.set(wcA.id, entry)
    pairByWcId.set(wcB.id, entry)

    const onDestroy = (id: number) => () => {
      if (pairByWcId.get(id) === entry) unpair(id)
    }
    wcA.once?.('destroyed', onDestroy(wcA.id))
    wcB.once?.('destroyed', onDestroy(wcB.id))

    sendState(wcA, stateFor(wcA.id))
    sendState(wcB, stateFor(wcB.id))
    return true
  }

  const toggle = (wcId: number, enabled?: boolean): SyncScrollState => {
    const entry = pairByWcId.get(wcId)
    if (!entry) return { paired: false, enabled: false, peerWcId: null }
    if (entry.a.isDestroyed() || entry.b.isDestroyed()) {
      unpair(wcId)
      return { paired: false, enabled: false, peerWcId: null }
    }
    entry.enabled = typeof enabled === 'boolean' ? enabled : !entry.enabled
    suppressUntilByWcId.delete(entry.a.id)
    suppressUntilByWcId.delete(entry.b.id)
    const stateA = stateFor(entry.a.id)
    const stateB = stateFor(entry.b.id)
    sendState(entry.a, stateA)
    sendState(entry.b, stateB)
    return wcId === entry.a.id ? stateA : stateB
  }

  const handleDelta = (senderWcId: number, rawDelta: unknown): boolean => {
    if (disposed) return false
    const entry = pairByWcId.get(senderWcId)
    if (!entry || !entry.enabled) return false

    const peer = peerOf(entry, senderWcId)
    if (peer.isDestroyed()) {
      unpair(senderWcId)
      return false
    }

    const ts = now()
    const suppressedUntil = suppressUntilByWcId.get(senderWcId) ?? 0
    if (ts < suppressedUntil) {
      // Drop echoed scroll notifications caused by programmatic peer scrolling.
      return false
    }

    const delta = sanitizeSyncScrollDelta(rawDelta)
    if (!delta) return false

    suppressUntilByWcId.set(peer.id, ts + echoSuppressMs)
    const target = peer as WebContents & { send?: (channel: string, ...args: unknown[]) => void }
    if (typeof target.send !== 'function') return false
    target.send(SYNC_SCROLL_CHANNELS.delta, {
      ...delta,
      timestamp: delta.timestamp ?? ts,
    })
    return true
  }

  ipcMain.removeHandler(SYNC_SCROLL_CHANNELS.toggle)
  ipcMain.removeHandler(SYNC_SCROLL_CHANNELS.state)

  ipcMain.handle(
    SYNC_SCROLL_CHANNELS.toggle,
    (event: IpcMainInvokeEvent, enabled?: unknown): SyncScrollState =>
      toggle(event.sender.id, typeof enabled === 'boolean' ? enabled : undefined),
  )

  ipcMain.handle(SYNC_SCROLL_CHANNELS.state, (event: IpcMainInvokeEvent): SyncScrollState =>
    stateFor(event.sender.id),
  )

  const onDelta = (event: IpcMainEvent, rawDelta: unknown): void => {
    handleDelta(event.sender.id, rawDelta)
  }
  ipcMain.on(SYNC_SCROLL_CHANNELS.delta, onDelta)

  const dispose = (): void => {
    if (disposed) return
    disposed = true
    pairByWcId.clear()
    suppressUntilByWcId.clear()
    ipcMain.removeHandler(SYNC_SCROLL_CHANNELS.toggle)
    ipcMain.removeHandler(SYNC_SCROLL_CHANNELS.state)
    ipcMain.removeListener(SYNC_SCROLL_CHANNELS.delta, onDelta)
  }

  return {
    pair,
    unpair,
    toggle,
    getState: stateFor,
    handleDelta,
    dispose,
  }
}
