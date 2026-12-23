import { realpathSync } from 'node:fs'
import { resolve } from 'node:path'
import { ipcMain } from 'electron'
import type { BrowserWindow, WebContents } from 'electron'
import {
  invokeExternalSyncKeepMine,
  invokeExternalSyncReload,
  onDocumentDirtyChanged,
  onExternalSyncEvent,
  type ExternalSyncEvent,
} from '@mifolio/electron-utils'
import {
  AI_PULSE_DURATION_MS,
  EXTERNAL_SYNC_CHANNELS,
  computeTopBannerHeightPx,
  type ActiveExternalSyncBanner,
  type ExternalFilePulse,
  type ExternalSyncBannerStatus,
  type ExternalSyncSnapshot,
} from '../shared/external-sync-api'
import type { TabKind } from '../shared/tabs-api'

/** Retention window (ms) for recent external file update pulses before expiry. */
export const EXTERNAL_PULSE_TTL_MS = 5 * 60_000

const DEFAULT_DIRTY_REPUBLISH_DEBOUNCE_MS = 50

interface TabConflictState {
  filePath: string
  status: ExternalSyncBannerStatus
  updatedAt: number
}

export interface ExternalSyncTabHost {
  getActiveTab():
    { id: string; kind: TabKind; filePath?: string; webContentsId?: number } | undefined
  findTabByWebContentsId(
    wcId: number,
  ): { id: string; kind: TabKind; filePath?: string; webContents?: WebContents } | undefined
  webContentsForTab(id: string): WebContents | undefined
  list(): ReadonlyArray<{ id: string }>
  layout(): void
}

export interface ExternalSyncDetachedHost {
  findByWebContentsId(wcId: number):
    | {
        id: string
        kind: TabKind
        filePath?: string
        webContents: WebContents
        window?: BrowserWindow
      }
    | undefined
  webContentsFor?(id: string): WebContents | undefined
  listIds?(): ReadonlyArray<string>
  notifyBanner?(wcId: number, banner: ActiveExternalSyncBanner | null, heightPx: number): void
}

export interface ExternalSyncDeps {
  shellWindow: BrowserWindow
  tabManager: ExternalSyncTabHost
  detached?: ExternalSyncDetachedHost
  uiScale: () => number
  republishOpenDocuments: () => void
  now?: () => number
  dirtyRepublishDebounceMs?: number
}

export interface ExternalSyncController {
  getTopBannerHeightPx: () => number
  getSnapshot: () => ExternalSyncSnapshot
  getDirtyWcIds: () => ReadonlySet<number>
  recordFolderChangeFiles: (paths: readonly string[]) => void
  onTabActivated: () => void
  onTabClosed: (tabId: string) => void
  dispose: () => void
}

export function normalizeSyncPath(filePath: string): string {
  let canonical: string
  try {
    canonical = realpathSync.native(filePath)
  } catch {
    canonical = resolve(filePath)
  }
  return process.platform === 'win32' ? canonical.toLowerCase() : canonical
}

function sameBanner(
  a: ActiveExternalSyncBanner | null,
  b: ActiveExternalSyncBanner | null,
): boolean {
  if (a === b) return true
  if (!a || !b) return false
  return (
    a.tabId === b.tabId &&
    a.filePath === b.filePath &&
    a.status === b.status &&
    a.updatedAt === b.updatedAt
  )
}

export function installExternalSync(deps: ExternalSyncDeps): ExternalSyncController {
  const {
    shellWindow,
    tabManager,
    detached,
    uiScale,
    republishOpenDocuments,
    now = () => Date.now(),
    dirtyRepublishDebounceMs = DEFAULT_DIRTY_REPUBLISH_DEBOUNCE_MS,
  } = deps

  const conflictsByTabId = new Map<string, TabConflictState>()
  const recentlyReloadedByTabId = new Map<string, number>()
  const pulsesByPath = new Map<string, ExternalFilePulse>()
  const dirtyWcIds = new Set<number>()

  let lastBanner: ActiveExternalSyncBanner | null = null
  let dirtyRepublishTimer: ReturnType<typeof setTimeout> | null = null
  let reloadDecayTimer: ReturnType<typeof setTimeout> | null = null
  let disposed = false

  const pruneExpired = (): boolean => {
    const cutoffPulse = now() - EXTERNAL_PULSE_TTL_MS
    const cutoffReload = now() - AI_PULSE_DURATION_MS
    let changed = false

    for (const [key, pulse] of pulsesByPath) {
      if (pulse.state === 'updated' && pulse.updatedAt < cutoffPulse) {
        pulsesByPath.delete(key)
        changed = true
      }
    }
    for (const [tabId, ts] of recentlyReloadedByTabId) {
      if (ts <= cutoffReload) {
        recentlyReloadedByTabId.delete(tabId)
        changed = true
      }
    }
    return changed
  }

  const scheduleReloadDecay = (): void => {
    if (reloadDecayTimer) {
      clearTimeout(reloadDecayTimer)
      reloadDecayTimer = null
    }
    if (disposed || recentlyReloadedByTabId.size === 0) return
    let earliest = Infinity
    for (const ts of recentlyReloadedByTabId.values()) {
      if (ts < earliest) earliest = ts
    }
    const delay = Math.max(0, earliest + AI_PULSE_DURATION_MS - now()) + 5
    reloadDecayTimer = setTimeout(() => {
      reloadDecayTimer = null
      if (disposed) return
      if (pruneExpired()) broadcastSnapshot()
      scheduleReloadDecay()
    }, delay)
    reloadDecayTimer.unref?.()
  }

  const computeActiveBanner = (): ActiveExternalSyncBanner | null => {
    const active = tabManager.getActiveTab()
    if (!active || active.kind === 'home') return null
    const conflict = conflictsByTabId.get(active.id)
    if (!conflict) return null
    return {
      tabId: active.id,
      filePath: conflict.filePath,
      status: conflict.status,
      updatedAt: conflict.updatedAt,
    }
  }

  const getTopBannerHeightPx = (): number => {
    return computeTopBannerHeightPx(computeActiveBanner(), uiScale())
  }

  const getSnapshot = (): ExternalSyncSnapshot => {
    pruneExpired()
    return {
      activeBanner: computeActiveBanner(),
      pulses: [...pulsesByPath.values()].sort((a, b) => b.updatedAt - a.updatedAt),
      conflictTabIds: [...conflictsByTabId.keys()],
      recentlyReloadedTabIds: [...recentlyReloadedByTabId.keys()],
    }
  }

  const broadcastSnapshot = (): void => {
    if (disposed || shellWindow.isDestroyed()) return
    const snapshot = getSnapshot()
    lastBanner = snapshot.activeBanner
    shellWindow.webContents.send(EXTERNAL_SYNC_CHANNELS.snapshotChanged, snapshot)
  }

  const hasOtherConflictOnPath = (pathKey: string, excludeTabId?: string): boolean => {
    for (const [tabId, entry] of conflictsByTabId) {
      if (tabId !== excludeTabId && normalizeSyncPath(entry.filePath) === pathKey) {
        return true
      }
    }
    return false
  }

  const clearConflictForTab = (tabId: string, clearConflictPulse: boolean): boolean => {
    const existing = conflictsByTabId.get(tabId)
    if (!existing) return false
    conflictsByTabId.delete(tabId)
    if (clearConflictPulse) {
      const key = normalizeSyncPath(existing.filePath)
      const pulse = pulsesByPath.get(key)
      if (pulse?.state === 'conflict' && !hasOtherConflictOnPath(key, tabId)) {
        pulsesByPath.delete(key)
      }
    }
    return true
  }

  const syncLayoutAndBroadcast = (): void => {
    const nextBanner = computeActiveBanner()
    const bannerChanged = !sameBanner(lastBanner, nextBanner)
    lastBanner = nextBanner
    if (bannerChanged) {
      tabManager.layout()
    }
    broadcastSnapshot()
  }

  const handleExternalSyncEvent = (event: ExternalSyncEvent): void => {
    if (disposed) return
    const tab = tabManager.findTabByWebContentsId(event.wcId)
    const detachedTab = tab ? undefined : detached?.findByWebContentsId(event.wcId)
    const target = tab ?? detachedTab
    const timestamp = Number.isFinite(event.timestamp) ? event.timestamp : now()
    const pathKey = normalizeSyncPath(event.filePath)

    if (event.kind === 'conflict' || event.kind === 'deleted') {
      if (target) {
        conflictsByTabId.set(target.id, {
          filePath: event.filePath,
          status: event.kind,
          updatedAt: timestamp,
        })
        recentlyReloadedByTabId.delete(target.id)
        if (detachedTab) {
          const banner: ActiveExternalSyncBanner = {
            tabId: detachedTab.id,
            filePath: event.filePath,
            status: event.kind,
            updatedAt: timestamp,
          }
          detached?.notifyBanner?.(event.wcId, banner, computeTopBannerHeightPx(banner, uiScale()))
        }
      }
      pulsesByPath.set(pathKey, {
        filePath: event.filePath,
        updatedAt: timestamp,
        state: 'conflict',
      })
      syncLayoutAndBroadcast()
      return
    }

    if (event.kind === 'reloaded') {
      if (target) {
        conflictsByTabId.delete(target.id)
        recentlyReloadedByTabId.set(target.id, timestamp)
        scheduleReloadDecay()
        if (detachedTab) {
          detached?.notifyBanner?.(event.wcId, null, 0)
        }
      }
      pulsesByPath.set(pathKey, {
        filePath: event.filePath,
        updatedAt: timestamp,
        state: 'updated',
      })
      syncLayoutAndBroadcast()
      return
    }

    if (event.kind === 'resolved') {
      if (target) {
        clearConflictForTab(target.id, true)
        if (detachedTab) {
          detached?.notifyBanner?.(event.wcId, null, 0)
        }
      } else {
        const existingPulse = pulsesByPath.get(pathKey)
        if (existingPulse?.state === 'conflict' && !hasOtherConflictOnPath(pathKey)) {
          pulsesByPath.delete(pathKey)
        }
      }
      syncLayoutAndBroadcast()
    }
  }

  const scheduleDirtyRepublish = (): void => {
    if (disposed) return
    if (dirtyRepublishTimer) clearTimeout(dirtyRepublishTimer)
    if (dirtyRepublishDebounceMs <= 0) {
      republishOpenDocuments()
      return
    }
    dirtyRepublishTimer = setTimeout(() => {
      dirtyRepublishTimer = null
      if (!disposed) republishOpenDocuments()
    }, dirtyRepublishDebounceMs)
    dirtyRepublishTimer.unref?.()
  }

  const handleDirtyChanged = (wcId: number, dirty: boolean): void => {
    if (disposed) return
    const had = dirtyWcIds.has(wcId)
    if (dirty) {
      dirtyWcIds.add(wcId)
    } else {
      dirtyWcIds.delete(wcId)
    }
    if (had !== dirty) {
      scheduleDirtyRepublish()
    }
  }

  const unsubscribeSync = onExternalSyncEvent(handleExternalSyncEvent)
  const unsubscribeDirty = onDocumentDirtyChanged(handleDirtyChanged)

  const recordFolderChangeFiles = (paths: readonly string[]): void => {
    if (disposed || paths.length === 0) return
    const ts = now()
    let changed = false
    for (const filePath of paths) {
      if (typeof filePath !== 'string' || !filePath) continue
      const key = normalizeSyncPath(filePath)
      const existing = pulsesByPath.get(key)
      // Do not downgrade an active unsaved-conflict badge to a plain update pulse.
      if (existing?.state === 'conflict') continue
      pulsesByPath.set(key, {
        filePath,
        updatedAt: ts,
        state: 'updated',
      })
      changed = true
    }
    if (pruneExpired()) changed = true
    if (changed) broadcastSnapshot()
  }

  const onTabActivated = (): void => {
    if (disposed) return
    const liveIds = new Set([
      ...tabManager.list().map((t) => t.id),
      ...(detached?.listIds?.() ?? []),
    ])
    let pruned = false

    for (const tabId of [...conflictsByTabId.keys()]) {
      if (!liveIds.has(tabId)) {
        clearConflictForTab(tabId, true)
        pruned = true
      }
    }
    for (const tabId of [...recentlyReloadedByTabId.keys()]) {
      if (!liveIds.has(tabId)) {
        recentlyReloadedByTabId.delete(tabId)
        pruned = true
      }
    }

    const nextBanner = computeActiveBanner()
    const bannerChanged = !sameBanner(lastBanner, nextBanner)
    lastBanner = nextBanner
    if (bannerChanged) {
      tabManager.layout()
    }
    if (bannerChanged || pruned) {
      broadcastSnapshot()
    }
  }

  const onTabClosed = (tabId: string): void => {
    if (disposed) return
    const clearedConflict = clearConflictForTab(tabId, true)
    const clearedReload = recentlyReloadedByTabId.delete(tabId)
    if (clearedConflict || clearedReload) {
      syncLayoutAndBroadcast()
    }
  }

  const channels = [
    EXTERNAL_SYNC_CHANNELS.getSnapshot,
    EXTERNAL_SYNC_CHANNELS.reloadTab,
    EXTERNAL_SYNC_CHANNELS.keepMine,
    EXTERNAL_SYNC_CHANNELS.ackPulse,
  ] as const

  for (const channel of channels) {
    ipcMain.removeHandler(channel)
  }

  ipcMain.handle(EXTERNAL_SYNC_CHANNELS.getSnapshot, () => getSnapshot())

  ipcMain.handle(EXTERNAL_SYNC_CHANNELS.reloadTab, async (_event, tabId: unknown) => {
    if (typeof tabId !== 'string' || !tabId) return false
    const tabWc = tabManager.webContentsForTab(tabId)
    const wc = tabWc ?? detached?.webContentsFor?.(tabId)
    if (!wc || wc.isDestroyed()) return false
    const conflict = conflictsByTabId.get(tabId)
    let ok = await invokeExternalSyncReload(wc.id, { force: true })
    if (!ok && !wc.isDestroyed()) {
      // One short retry absorbs transient Windows file locks or renderer-boot races.
      await new Promise((resolveRetry) => setTimeout(resolveRetry, 300))
      if (!wc.isDestroyed()) ok = await invokeExternalSyncReload(wc.id, { force: true })
    }
    if (!ok) {
      console.warn(`[external-sync] reloadTab failed for tab=${tabId} wcId=${wc.id}`)
    }
    if (ok) {
      const ts = now()
      conflictsByTabId.delete(tabId)
      recentlyReloadedByTabId.set(tabId, ts)
      scheduleReloadDecay()
      if (!tabWc) {
        detached?.notifyBanner?.(wc.id, null, 0)
      }
      if (conflict?.filePath) {
        const key = normalizeSyncPath(conflict.filePath)
        pulsesByPath.set(key, {
          filePath: conflict.filePath,
          updatedAt: ts,
          state: 'updated',
        })
      }
      tabManager.layout()
      broadcastSnapshot()
    }
    return ok
  })

  ipcMain.handle(EXTERNAL_SYNC_CHANNELS.keepMine, async (_event, tabId: unknown) => {
    if (typeof tabId !== 'string' || !tabId) return
    const tabWc = tabManager.webContentsForTab(tabId)
    const wc = tabWc ?? detached?.webContentsFor?.(tabId)
    if (wc && !wc.isDestroyed()) {
      await invokeExternalSyncKeepMine(wc.id)
      if (!tabWc) {
        detached?.notifyBanner?.(wc.id, null, 0)
      }
    }
    clearConflictForTab(tabId, true)
    tabManager.layout()
    broadcastSnapshot()
  })

  ipcMain.handle(EXTERNAL_SYNC_CHANNELS.ackPulse, (_event, filePath: unknown) => {
    if (typeof filePath !== 'string' || !filePath) return
    const key = normalizeSyncPath(filePath)
    // Clicking a conflicted file in the sidebar focuses the tab without erasing its unresolved conflict badge.
    const existing = pulsesByPath.get(key)
    if (!existing || existing.state === 'conflict') return
    if (pulsesByPath.delete(key)) {
      broadcastSnapshot()
    }
  })

  const dispose = (): void => {
    if (disposed) return
    disposed = true
    unsubscribeSync()
    unsubscribeDirty()
    if (dirtyRepublishTimer) {
      clearTimeout(dirtyRepublishTimer)
      dirtyRepublishTimer = null
    }
    if (reloadDecayTimer) {
      clearTimeout(reloadDecayTimer)
      reloadDecayTimer = null
    }
    for (const channel of channels) {
      ipcMain.removeHandler(channel)
    }
  }

  return {
    getTopBannerHeightPx,
    getSnapshot,
    getDirtyWcIds: () => dirtyWcIds,
    recordFolderChangeFiles,
    onTabActivated,
    onTabClosed,
    dispose,
  }
}
