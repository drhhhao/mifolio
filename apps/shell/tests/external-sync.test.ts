import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  emitDocumentDirtyChanged,
  emitExternalSyncEvent,
  registerExternalSyncHandlers,
} from '@mifolio/electron-utils'
import {
  AI_PULSE_DURATION_MS,
  CONFLICT_BANNER_HEIGHT_PX,
  EXTERNAL_SYNC_CHANNELS,
  type ExternalSyncSnapshot,
} from '../src/shared/external-sync-api'

const ipcHandlers = new Map<string, (...args: unknown[]) => unknown>()

vi.mock('electron', () => ({
  ipcMain: {
    handle: vi.fn((channel: string, handler: (...args: unknown[]) => unknown) => {
      ipcHandlers.set(channel, handler)
    }),
    removeHandler: vi.fn((channel: string) => {
      ipcHandlers.delete(channel)
    }),
  },
}))

import { EXTERNAL_PULSE_TTL_MS, installExternalSync } from '../src/main/external-sync'

interface FakeTab {
  id: string
  kind: 'home' | 'docs' | 'markdown' | 'sheets'
  filePath?: string
  webContents?: { id: number; isDestroyed: () => boolean }
}

describe('installExternalSync controller', () => {
  beforeEach(() => {
    ipcHandlers.clear()
    vi.useFakeTimers()
  })

  afterEach(() => {
    vi.useRealTimers()
    vi.clearAllMocks()
  })

  function setupHarness() {
    let clock = 1_000_000
    let scale = 1
    let activeId = 't1'
    const tabs: FakeTab[] = [
      { id: 'home', kind: 'home' },
      {
        id: 't1',
        kind: 'markdown',
        filePath: '/vault/notes.md',
        webContents: { id: 101, isDestroyed: () => false },
      },
      {
        id: 't2',
        kind: 'docs',
        filePath: '/vault/report.docx',
        webContents: { id: 102, isDestroyed: () => false },
      },
    ]

    const send = vi.fn()
    const shellWindow = {
      isDestroyed: vi.fn(() => false),
      webContents: { send },
    }
    const layout = vi.fn()
    const republishOpenDocuments = vi.fn()

    const tabManager = {
      getActiveTab: () => {
        const tab = tabs.find((t) => t.id === activeId)
        if (!tab) return undefined
        return {
          id: tab.id,
          kind: tab.kind,
          ...(tab.filePath ? { filePath: tab.filePath } : {}),
          ...(tab.webContents ? { webContentsId: tab.webContents.id } : {}),
        }
      },
      findTabByWebContentsId: (wcId: number) => {
        const tab = tabs.find((t) => t.webContents?.id === wcId)
        if (!tab) return undefined
        return {
          id: tab.id,
          kind: tab.kind,
          ...(tab.filePath ? { filePath: tab.filePath } : {}),
          ...(tab.webContents ? { webContents: tab.webContents as never } : {}),
        }
      },
      webContentsForTab: (id: string) =>
        tabs.find((t) => t.id === id)?.webContents as never | undefined,
      list: () => tabs.map((t) => ({ id: t.id })),
      layout,
    }

    const controller = installExternalSync({
      shellWindow: shellWindow as never,
      tabManager,
      uiScale: () => scale,
      republishOpenDocuments,
      now: () => clock,
      dirtyRepublishDebounceMs: 50,
    })

    return {
      controller,
      tabs,
      send,
      layout,
      republishOpenDocuments,
      setActive: (id: string) => {
        activeId = id
        controller.onTabActivated()
      },
      setScale: (s: number) => {
        scale = s
      },
      advance: (ms: number) => {
        clock += ms
        vi.advanceTimersByTime(ms)
      },
    }
  }

  it('tracks conflict/deleted banners per tab, shifts layout on tab switch, and restores on Home', () => {
    const h = setupHarness()
    expect(h.controller.getTopBannerHeightPx()).toBe(0)

    // Conflict arrives for active tab t1
    emitExternalSyncEvent({
      wcId: 101,
      filePath: '/vault/notes.md',
      kind: 'conflict',
      timestamp: 1_000_010,
    })

    expect(h.controller.getTopBannerHeightPx()).toBe(CONFLICT_BANNER_HEIGHT_PX)
    expect(h.layout).toHaveBeenCalledTimes(1)
    expect(h.controller.getSnapshot()).toMatchObject({
      activeBanner: {
        tabId: 't1',
        filePath: '/vault/notes.md',
        status: 'conflict',
        updatedAt: 1_000_010,
      },
      conflictTabIds: ['t1'],
    })
    expect(h.controller.getSnapshot().pulses[0]).toMatchObject({
      filePath: '/vault/notes.md',
      state: 'conflict',
    })

    // Switching to clean tab t2 removes banner and re-lays out
    h.setActive('t2')
    expect(h.controller.getTopBannerHeightPx()).toBe(0)
    expect(h.layout).toHaveBeenCalledTimes(2)

    // Deleted event on t2 shows deleted banner at scaled height
    h.setScale(1.25)
    emitExternalSyncEvent({
      wcId: 102,
      filePath: '/vault/report.docx',
      kind: 'deleted',
      timestamp: 1_000_020,
    })
    expect(h.controller.getTopBannerHeightPx()).toBe(Math.round(CONFLICT_BANNER_HEIGHT_PX * 1.25))

    // Switching to Home hides banner
    h.setActive('home')
    expect(h.controller.getTopBannerHeightPx()).toBe(0)

    h.controller.dispose()
  })

  it('handles reloadTab, keepMine, and ackPulse IPC commands cleanly', async () => {
    const h = setupHarness()
    const reloadFromDisk = vi.fn(async () => true)
    const keepMine = vi.fn(async () => {})
    const unregister = registerExternalSyncHandlers(101, { reloadFromDisk, keepMine })

    try {
      emitExternalSyncEvent({
        wcId: 101,
        filePath: '/vault/notes.md',
        kind: 'conflict',
        timestamp: 1_000_050,
      })
      expect(h.controller.getSnapshot().conflictTabIds).toEqual(['t1'])

      // Force reload from disk via IPC
      const ok = await ipcHandlers.get(EXTERNAL_SYNC_CHANNELS.reloadTab)!({}, 't1')
      expect(ok).toBe(true)
      expect(reloadFromDisk).toHaveBeenCalledWith({ force: true })
      const afterReload = (await ipcHandlers.get(EXTERNAL_SYNC_CHANNELS.getSnapshot)!(
        {},
      )) as ExternalSyncSnapshot
      expect(afterReload.activeBanner).toBeNull()
      expect(afterReload.conflictTabIds).toEqual([])
      expect(afterReload.recentlyReloadedTabIds).toEqual(['t1'])
      expect(afterReload.pulses[0]).toMatchObject({
        filePath: '/vault/notes.md',
        state: 'updated',
      })

      // Another conflict resolved with keepMine
      emitExternalSyncEvent({
        wcId: 101,
        filePath: '/vault/notes.md',
        kind: 'conflict',
        timestamp: 1_000_100,
      })
      await ipcHandlers.get(EXTERNAL_SYNC_CHANNELS.keepMine)!({}, 't1')
      expect(keepMine).toHaveBeenCalledTimes(1)
      expect(h.controller.getSnapshot().activeBanner).toBeNull()
      expect(h.controller.getSnapshot().conflictTabIds).toEqual([])

      // Record folder file pulse and acknowledge it
      h.controller.recordFolderChangeFiles(['/vault/generated.xlsx'])
      expect(h.controller.getSnapshot().pulses.map((p) => p.filePath)).toContain(
        '/vault/generated.xlsx',
      )
      await ipcHandlers.get(EXTERNAL_SYNC_CHANNELS.ackPulse)!({}, '/vault/generated.xlsx')
      expect(h.controller.getSnapshot().pulses.map((p) => p.filePath)).not.toContain(
        '/vault/generated.xlsx',
      )
    } finally {
      unregister()
      h.controller.dispose()
    }
  })

  it('tracks dirty wcIds with debounced republish, preserves conflict pulses, and expires stale pulses', () => {
    const h = setupHarness()

    emitDocumentDirtyChanged(102, true)
    emitDocumentDirtyChanged(102, true)
    expect(h.controller.getDirtyWcIds().has(102)).toBe(true)
    expect(h.republishOpenDocuments).not.toHaveBeenCalled()
    h.advance(50)
    expect(h.republishOpenDocuments).toHaveBeenCalledTimes(1)

    emitDocumentDirtyChanged(102, false)
    expect(h.controller.getDirtyWcIds().has(102)).toBe(false)
    h.advance(50)
    expect(h.republishOpenDocuments).toHaveBeenCalledTimes(2)

    // Conflict pulse is not downgraded by folder change
    emitExternalSyncEvent({
      wcId: 101,
      filePath: '/vault/notes.md',
      kind: 'conflict',
      timestamp: 1_000_200,
    })
    h.controller.recordFolderChangeFiles(['/vault/notes.md', '/vault/other.md'])
    const pulses = h.controller.getSnapshot().pulses
    expect(pulses.find((p) => p.filePath === '/vault/notes.md')?.state).toBe('conflict')
    expect(pulses.find((p) => p.filePath === '/vault/other.md')?.state).toBe('updated')

    // Silent reload decays after AI_PULSE_DURATION_MS, updated pulses expire after EXTERNAL_PULSE_TTL_MS
    emitExternalSyncEvent({
      wcId: 102,
      filePath: '/vault/report.docx',
      kind: 'reloaded',
      timestamp: 1_000_100,
    })
    expect(h.controller.getSnapshot().recentlyReloadedTabIds).toEqual(['t2'])
    h.advance(AI_PULSE_DURATION_MS + 10)
    expect(h.controller.getSnapshot().recentlyReloadedTabIds).toEqual([])

    h.advance(EXTERNAL_PULSE_TTL_MS + 10)
    // Updated pulses expired, active conflict pulse remains
    expect(h.controller.getSnapshot().pulses.map((p) => p.filePath)).toEqual(['/vault/notes.md'])

    // Closing the tab clears its conflict and conflict pulse
    h.controller.onTabClosed('t1')
    expect(h.controller.getSnapshot().conflictTabIds).toEqual([])
    expect(h.controller.getSnapshot().pulses).toEqual([])

    h.controller.dispose()
    expect(ipcHandlers.size).toBe(0)
  })

  it('propagates external conflicts, reloads, and IPC resolution to detached editor windows', async () => {
    const h = setupHarness()
    h.controller.dispose()
    ipcHandlers.clear()

    const detachedWc = { id: 505, isDestroyed: () => false, send: vi.fn() }
    const notifyBanner = vi.fn()
    const reloadFromDisk = vi.fn(async () => true)
    const keepMine = vi.fn(async () => {})
    const unregister = registerExternalSyncHandlers(505, { reloadFromDisk, keepMine })

    const tabManager = {
      getActiveTab: () => ({ id: 't1', kind: 'markdown' as const, filePath: '/vault/notes.md' }),
      findTabByWebContentsId: () => undefined,
      webContentsForTab: () => undefined,
      list: () => [{ id: 'home' }, { id: 't1' }],
      layout: vi.fn(),
    }
    const shellWindow = {
      isDestroyed: vi.fn(() => false),
      webContents: { send: vi.fn() },
    }
    const controller = installExternalSync({
      shellWindow: shellWindow as never,
      tabManager,
      detached: {
        findByWebContentsId: (wcId) =>
          wcId === 505
            ? {
                id: 'detached:505',
                kind: 'docs',
                filePath: '/vault/detached.docx',
                webContents: detachedWc as never,
              }
            : undefined,
        webContentsFor: (id) => (id === 'detached:505' ? (detachedWc as never) : undefined),
        listIds: () => ['detached:505'],
        notifyBanner,
      },
      uiScale: () => 1.5,
      republishOpenDocuments: vi.fn(),
      now: () => 2_000_000,
    })

    try {
      emitExternalSyncEvent({
        wcId: 505,
        filePath: '/vault/detached.docx',
        kind: 'conflict',
        timestamp: 2_000_010,
      })
      expect(controller.getSnapshot().conflictTabIds).toContain('detached:505')
      expect(notifyBanner).toHaveBeenLastCalledWith(
        505,
        {
          tabId: 'detached:505',
          filePath: '/vault/detached.docx',
          status: 'conflict',
          updatedAt: 2_000_010,
        },
        Math.round(CONFLICT_BANNER_HEIGHT_PX * 1.5),
      )

      // Switching tabs in the shell window must not prune the detached window's conflict
      controller.onTabActivated()
      expect(controller.getSnapshot().conflictTabIds).toContain('detached:505')

      // Reloading via IPC resolves the detached window's webContents and clears its banner
      const ok = await ipcHandlers.get(EXTERNAL_SYNC_CHANNELS.reloadTab)!({}, 'detached:505')
      expect(ok).toBe(true)
      expect(reloadFromDisk).toHaveBeenCalledWith({ force: true })
      expect(notifyBanner).toHaveBeenLastCalledWith(505, null, 0)
      expect(controller.getSnapshot().conflictTabIds).toEqual([])

      // Keep Mine also resolves detached windows
      emitExternalSyncEvent({
        wcId: 505,
        filePath: '/vault/detached.docx',
        kind: 'deleted',
        timestamp: 2_000_020,
      })
      await ipcHandlers.get(EXTERNAL_SYNC_CHANNELS.keepMine)!({}, 'detached:505')
      expect(keepMine).toHaveBeenCalledTimes(1)
      expect(notifyBanner).toHaveBeenLastCalledWith(505, null, 0)
    } finally {
      unregister()
      controller.dispose()
    }
  })

  it('preserves conflict pulses on ackPulse and retries reloadTab once on transient failure', async () => {
    const h = setupHarness()
    let calls = 0
    const reloadFromDisk = vi.fn(async () => {
      calls += 1
      return calls >= 2
    })
    const unregister = registerExternalSyncHandlers(101, {
      reloadFromDisk,
      keepMine: vi.fn(async () => {}),
    })

    try {
      emitExternalSyncEvent({
        wcId: 101,
        filePath: '/vault/notes.md',
        kind: 'conflict',
        timestamp: 1_000_050,
      })
      // Clicking the conflicted file in the sidebar must not erase its conflict badge
      await ipcHandlers.get(EXTERNAL_SYNC_CHANNELS.ackPulse)!({}, '/vault/notes.md')
      expect(h.controller.getSnapshot().pulses[0]).toMatchObject({
        filePath: '/vault/notes.md',
        state: 'conflict',
      })

      // First reload attempt returns false -> automatic retry after 300ms succeeds
      const reloadPromise = ipcHandlers.get(EXTERNAL_SYNC_CHANNELS.reloadTab)!({}, 't1')
      await vi.advanceTimersByTimeAsync(350)
      expect(await reloadPromise).toBe(true)
      expect(reloadFromDisk).toHaveBeenCalledTimes(2)
      expect(h.controller.getSnapshot().activeBanner).toBeNull()
      expect(h.controller.getSnapshot().conflictTabIds).toEqual([])
    } finally {
      unregister()
      h.controller.dispose()
    }
  })
})
