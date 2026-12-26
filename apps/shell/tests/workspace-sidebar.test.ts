import { mkdtempSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  DEFAULT_SIDEBAR_STATE,
  RIBBON_WIDTH_PX,
  SIDEBAR_CHANNELS,
  SIDEBAR_COLLAPSE_MS,
  SIDEBAR_EASING,
  SIDEBAR_EXPAND_MS,
  SIDEBAR_MAX_WIDTH_PX,
  SIDEBAR_MIN_WIDTH_PX,
  sidebarTransitionDurationMs,
  type SidebarMenuAction,
} from '../src/shared/sidebar-api'
import { computeMotionFrame, easeDamped, evaluateCubicBezier } from '../src/main/sidebar-motion'

type EventHandler = (...args: unknown[]) => void

const ipcHandlers = new Map<string, (...args: unknown[]) => unknown>()
const ipcListeners = new Map<string, Set<EventHandler>>()
const appListeners = new Map<string, Set<EventHandler>>()
const builtMenus: Array<{ template: unknown[]; popup: ReturnType<typeof vi.fn> }> = []
const createdOverlayWins: Array<{
  options: Record<string, unknown>
  bounds: unknown
  shape: unknown[]
  visible: boolean
  opacity: number
  destroyed: boolean
  setBounds: ReturnType<typeof vi.fn>
  setShape: ReturnType<typeof vi.fn>
  setOpacity: ReturnType<typeof vi.fn>
  setIgnoreMouseEvents: ReturnType<typeof vi.fn>
  setBackgroundColor: ReturnType<typeof vi.fn>
  showInactive: ReturnType<typeof vi.fn>
  show: ReturnType<typeof vi.fn>
  hide: ReturnType<typeof vi.fn>
  destroy: ReturnType<typeof vi.fn>
  isDestroyed: ReturnType<typeof vi.fn>
  contentView: { addChildView: ReturnType<typeof vi.fn> }
}> = []
const createdOverlayViews: Array<{
  sentCmds: Array<Record<string, unknown>>
  setBounds: ReturnType<typeof vi.fn>
  setBackgroundColor: ReturnType<typeof vi.fn>
  webContents: {
    isDestroyed: ReturnType<typeof vi.fn>
    once: ReturnType<typeof vi.fn>
    loadURL: ReturnType<typeof vi.fn>
    send: ReturnType<typeof vi.fn>
    close: ReturnType<typeof vi.fn>
  }
}> = []

vi.mock('electron', () => {
  class MockBaseWindow {
    options: Record<string, unknown>
    bounds: unknown = { x: 0, y: 0, width: 0, height: 0 }
    shape: unknown[] = []
    visible = false
    opacity = 0
    destroyed = false
    setBounds = vi.fn((b: unknown) => {
      this.bounds = b
    })
    setShape = vi.fn((rects: unknown[]) => {
      this.shape = rects
    })
    setOpacity = vi.fn((o: number) => {
      this.opacity = o
    })
    setIgnoreMouseEvents = vi.fn()
    setBackgroundColor = vi.fn()
    showInactive = vi.fn(() => {
      this.visible = true
    })
    show = vi.fn(() => {
      this.visible = true
    })
    hide = vi.fn(() => {
      this.visible = false
    })
    destroy = vi.fn(() => {
      this.visible = false
      this.destroyed = true
    })
    isDestroyed = vi.fn(() => this.destroyed)
    contentView = { addChildView: vi.fn() }
    constructor(options: Record<string, unknown> = {}) {
      this.options = options
      if (typeof options.opacity === 'number') this.opacity = options.opacity
      if (typeof options.x === 'number' && typeof options.y === 'number') {
        this.bounds = {
          x: options.x,
          y: options.y,
          width: (options.width as number) ?? 0,
          height: (options.height as number) ?? 0,
        }
      }
      createdOverlayWins.push(this)
    }
  }
  class MockWebContentsView {
    sentCmds: Array<Record<string, unknown>> = []
    setBounds = vi.fn()
    setBackgroundColor = vi.fn()
    webContents = (() => {
      const onceMap = new Map<string, Set<EventHandler>>()
      return {
        isDestroyed: vi.fn(() => false),
        once: vi.fn((ev: string, fn: EventHandler) => {
          if (!onceMap.has(ev)) onceMap.set(ev, new Set())
          onceMap.get(ev)!.add(fn)
        }),
        loadURL: vi.fn(async () => {
          for (const fn of [...(onceMap.get('did-finish-load') ?? [])]) fn()
          onceMap.get('did-finish-load')?.clear()
        }),
        send: vi.fn((channel: string, payload: Record<string, unknown>) => {
          if (channel === 'sidebar-curtain:cmd') {
            this.sentCmds.push(payload)
            const res =
              payload.type === 'retarget' ? { curTx: -100, targetTx: 0, durationMs: 90 } : true
            queueMicrotask(() => {
              for (const fn of ipcListeners.get('sidebar-curtain:ack') ?? []) {
                fn({}, { id: payload.id, result: res })
              }
            })
          }
        }),
        close: vi.fn(),
      }
    })()
    constructor() {
      createdOverlayViews.push(this)
    }
  }
  return {
    app: {
      on: vi.fn((event: string, listener: EventHandler) => {
        if (!appListeners.has(event)) appListeners.set(event, new Set())
        appListeners.get(event)!.add(listener)
      }),
      removeListener: vi.fn((event: string, listener: EventHandler) => {
        appListeners.get(event)?.delete(listener)
      }),
    },
    ipcMain: {
      handle: vi.fn((channel: string, handler: (...args: unknown[]) => unknown) => {
        ipcHandlers.set(channel, handler)
      }),
      removeHandler: vi.fn((channel: string) => {
        ipcHandlers.delete(channel)
      }),
      on: vi.fn((channel: string, listener: EventHandler) => {
        if (!ipcListeners.has(channel)) ipcListeners.set(channel, new Set())
        ipcListeners.get(channel)!.add(listener)
      }),
      removeListener: vi.fn((channel: string, listener: EventHandler) => {
        ipcListeners.get(channel)?.delete(listener)
      }),
    },
    Menu: {
      buildFromTemplate: vi.fn((template: unknown[]) => {
        const popup = vi.fn()
        builtMenus.push({ template, popup })
        return { popup }
      }),
    },
    BaseWindow: MockBaseWindow,
    WebContentsView: MockWebContentsView,
    screen: { on: vi.fn(), removeListener: vi.fn() },
  }
})

import {
  buildBookmarkMenuTemplate,
  buildEntryMenuTemplate,
  buildNewFileMenuTemplate,
  buildSortMenuTemplate,
  buildVaultContextMenuTemplate,
  buildVaultMenuData,
  buildVaultMenuTemplate,
  installWorkspaceSidebar,
  mergeSidebarState,
  readSidebarState,
  sidebarShortcutCommand,
  writeSidebarState,
} from '../src/main/workspace-sidebar'

interface MockWebContents {
  id: number
  isDestroyed: ReturnType<typeof vi.fn>
  send: ReturnType<typeof vi.fn>
  focus: ReturnType<typeof vi.fn>
  on: ReturnType<typeof vi.fn>
  once: ReturnType<typeof vi.fn>
  removeListener: ReturnType<typeof vi.fn>
  emit: (event: string, ...args: unknown[]) => void
}

function makeMockWebContents(id: number): MockWebContents {
  const listeners = new Map<string, Set<EventHandler>>()
  return {
    id,
    isDestroyed: vi.fn(() => false),
    send: vi.fn(),
    focus: vi.fn(),
    on: vi.fn((event: string, fn: EventHandler) => {
      if (!listeners.has(event)) listeners.set(event, new Set())
      listeners.get(event)!.add(fn)
    }),
    once: vi.fn((event: string, fn: EventHandler) => {
      if (!listeners.has(event)) listeners.set(event, new Set())
      const wrapped: EventHandler = (...args) => {
        listeners.get(event)?.delete(wrapped)
        fn(...args)
      }
      listeners.get(event)!.add(wrapped)
    }),
    removeListener: vi.fn((event: string, fn: EventHandler) => {
      listeners.get(event)?.delete(fn)
    }),
    emit(event: string, ...args: unknown[]) {
      for (const fn of [...(listeners.get(event) ?? [])]) fn(...args)
    },
  }
}

describe('sidebar-motion damped cubic-bezier', () => {
  it('evaluates exact cubic-bezier(0.22, 1, 0.36, 1) matching CSS --ease-damped and 240/200ms durations', () => {
    expect(SIDEBAR_EXPAND_MS).toBe(240)
    expect(SIDEBAR_COLLAPSE_MS).toBe(200)
    expect(SIDEBAR_EASING).toBe('cubic-bezier(0.22, 1, 0.36, 1)')
    expect(sidebarTransitionDurationMs(true)).toBe(240)
    expect(sidebarTransitionDurationMs(false)).toBe(200)

    expect(easeDamped(0)).toBe(0)
    expect(easeDamped(1)).toBe(1)
    expect(easeDamped(-0.5)).toBe(0)
    expect(easeDamped(1.5)).toBe(1)

    // Strictly monotonic and strongly front-loaded (cubic-bezier(0.22, 1, 0.36, 1)
    // reaches ~0.95 at u=0.5, matching CSS --ease-damped)
    const samples = [0, 0.1, 0.25, 0.5, 0.75, 0.9, 1].map(easeDamped)
    for (let i = 1; i < samples.length; i++) {
      expect(samples[i]!).toBeGreaterThan(samples[i - 1]!)
    }
    expect(samples[3]!).toBeGreaterThan(0.92)
    expect(samples[3]!).toBeLessThan(0.98)

    // Linear control curve sanity check
    expect(evaluateCubicBezier(0, 0, 1, 1, 0.37)).toBeCloseTo(0.37, 5)

    // computeMotionFrame uses exact damped curve and snaps cleanly at end
    const mid = computeMotionFrame({
      fromInset: 44,
      toInset: 304,
      elapsedMs: 120,
      durationMs: SIDEBAR_EXPAND_MS,
      constantWidthPx: 1236,
    })
    expect(mid.done).toBe(false)
    expect(mid.insetPx).toBe(Math.round(44 + 260 * easeDamped(0.5)))
    expect(mid.constantWidthPx).toBe(1236)

    const end = computeMotionFrame({
      fromInset: 44,
      toInset: 304,
      elapsedMs: SIDEBAR_EXPAND_MS,
      durationMs: SIDEBAR_EXPAND_MS,
    })
    expect(end.done).toBe(true)
    expect(end.insetPx).toBe(304)
  })
})

describe('workspace-sidebar pure helpers', () => {
  it('reads defaults when settings file is missing and persists sanitized state', () => {
    const dir = mkdtempSync(join(tmpdir(), 'sidebar-settings-'))
    const file = join(dir, 'app-settings.json')
    expect(readSidebarState(file)).toEqual(DEFAULT_SIDEBAR_STATE)

    const merged = mergeSidebarState(DEFAULT_SIDEBAR_STATE, {
      open: false,
      width: 9999,
      activePanel: 'bookmarks',
      activeRootPath: '/vault/docs',
      sortMode: 'mtime-desc',
    })
    expect(merged).toEqual({
      open: false,
      width: SIDEBAR_MAX_WIDTH_PX,
      activePanel: 'bookmarks',
      activeRootPath: '/vault/docs',
      sortMode: 'mtime-desc',
    })

    expect(writeSidebarState(file, merged)).toBe(true)
    expect(readSidebarState(file)).toEqual(merged)
  })

  it('clamps narrow sidebar widths and resolves shortcuts per platform', () => {
    expect(mergeSidebarState(DEFAULT_SIDEBAR_STATE, { width: 50 }).width).toBe(SIDEBAR_MIN_WIDTH_PX)

    const base = {
      type: 'keyDown',
      key: '',
      code: '',
      control: false,
      meta: false,
      shift: false,
      alt: false,
    }
    expect(
      sidebarShortcutCommand({ ...base, key: '\\', code: 'Backslash', meta: true }, true),
    ).toBe('toggle-sidebar')
    expect(
      sidebarShortcutCommand({ ...base, key: '\\', code: 'Backslash', control: true }, false),
    ).toBe('toggle-sidebar')
    expect(
      sidebarShortcutCommand({ ...base, key: 'F', code: 'KeyF', meta: true, shift: true }, true),
    ).toBe('focus-search')
    expect(
      sidebarShortcutCommand(
        { ...base, key: 'o', code: 'KeyO', control: true, shift: true },
        false,
      ),
    ).toBe('open-quick-switcher')
    // Ignore keyUp, alt modifier, and mismatched platform modifier.
    expect(
      sidebarShortcutCommand({ ...base, type: 'keyUp', key: '\\', control: true }, false),
    ).toBeNull()
    expect(
      sidebarShortcutCommand({ ...base, key: '\\', control: true, alt: true }, false),
    ).toBeNull()
    expect(sidebarShortcutCommand({ ...base, key: '\\', control: true }, true)).toBeNull()
  })

  it('builds native menu templates and emits typed actions on click', () => {
    const actions: SidebarMenuAction[] = []
    const emit = (a: SidebarMenuAction) => actions.push(a)

    const fileMenu = buildEntryMenuTemplate(
      {
        path: '/vault/note.md',
        name: 'note.md',
        isDir: false,
        starred: true,
        x: 10,
        y: 20,
      },
      emit,
      'win32',
    )
    const labels = fileMenu.map((item) => item.label).filter(Boolean)
    expect(labels).toContain('Open')
    expect(labels).toContain('Open in New Window')
    expect(labels).toContain('Remove Bookmark')
    expect(labels).toContain('New File')
    expect(labels).toContain('Duplicate')
    expect(labels).toContain('Reveal in Explorer')
    expect(labels).toContain('Delete')

    fileMenu
      .find((i) => i.label === 'Open')
      ?.click?.(undefined as never, undefined as never, undefined as never)
    fileMenu
      .find((i) => i.label === 'Remove Bookmark')
      ?.click?.(undefined as never, undefined as never, undefined as never)
    expect(actions).toEqual([
      { type: 'open', path: '/vault/note.md' },
      { type: 'toggle-star', path: '/vault/note.md' },
    ])

    const rootMenu = buildEntryMenuTemplate(
      {
        path: '/vault',
        name: 'vault',
        isDir: true,
        starred: false,
        isRoot: true,
        removableRoot: true,
        x: 0,
        y: 0,
      },
      emit,
      'darwin',
    )
    const rootLabels = rootMenu.map((i) => i.label).filter(Boolean)
    expect(rootLabels[0]).toBe('Workspace: vault')
    expect(rootMenu[0]?.enabled).toBe(false)
    expect(rootLabels).toContain('Refresh Workspace')
    expect(rootLabels).toContain('Remove "vault"')
    expect(rootLabels).toContain('Reveal in Finder')
    expect(rootLabels).not.toContain('Change Default Workspace...')
    expect(rootLabels).not.toContain('Delete')
    expect(rootLabels).not.toContain('Rename')
    rootMenu
      .find((i) => i.label === 'Refresh Workspace')
      ?.click?.(undefined as never, undefined as never, undefined as never)
    expect(actions.at(-1)).toEqual({ type: 'refresh-root', rootPath: '/vault' })

    const defaultRootMenu = buildEntryMenuTemplate(
      {
        path: '/default-vault',
        name: 'Default',
        isDir: true,
        starred: false,
        isRoot: true,
        removableRoot: false,
        x: 0,
        y: 0,
      },
      emit,
      'win32',
    )
    const defaultRootLabels = defaultRootMenu.map((i) => i.label).filter(Boolean)
    expect(defaultRootLabels[0]).toBe('Workspace: Default')
    expect(defaultRootLabels).toContain('Refresh Workspace')
    expect(defaultRootLabels).toContain('Change Default Workspace...')
    expect(defaultRootLabels).not.toContain('Delete')
    defaultRootMenu
      .find((i) => i.label === 'Change Default Workspace...')
      ?.click?.(undefined as never, undefined as never, undefined as never)
    expect(actions.at(-1)).toEqual({ type: 'change-default-root' })

    const rootsList = [
      { path: '/a', name: 'A', usable: true, readable: true, removable: false },
      { path: '/b', name: 'B', usable: true, readable: true, removable: true },
    ]
    // Vault switcher dropdown stays focused on switching + adding workspaces
    const vaultMenu = buildVaultMenuTemplate(rootsList, '/b', emit, 'win32', 'en')
    expect(vaultMenu.find((i) => i.label === 'B')?.checked).toBe(true)
    expect(vaultMenu.find((i) => i.label === 'A (Default)')?.checked).toBe(false)
    expect(vaultMenu.find((i) => i.label === 'All Workspaces')?.checked).toBe(false)
    const vaultLabels = vaultMenu.map((i) => i.label).filter(Boolean)
    expect(vaultLabels).toEqual(['All Workspaces', 'A (Default)', 'B', 'Add Local Folder...'])

    // Vault context / three-dot menu for a removable workspace names it explicitly
    const ctxRemovable = buildVaultContextMenuTemplate(rootsList, '/b', null, emit, 'win32', 'en')
    const ctxRemovableLabels = ctxRemovable.map((i) => i.label).filter(Boolean)
    expect(ctxRemovableLabels).toEqual([
      'Workspace: B',
      'Reveal in Explorer',
      'Refresh Workspace',
      'New Folder',
      'Remove "B"',
      'Add Local Folder...',
    ])
    expect(ctxRemovable[0]?.enabled).toBe(false)
    ctxRemovable
      .find((i) => i.label === 'Remove "B"')
      ?.click?.(undefined as never, undefined as never, undefined as never)
    expect(actions.at(-1)).toEqual({ type: 'remove-root', rootPath: '/b' })

    // Vault context / three-dot menu for default workspace in Chinese follows UI language
    const ctxDefaultZh = buildVaultContextMenuTemplate(
      [rootsList[0]],
      null,
      null,
      emit,
      'win32',
      'zh',
    )
    const ctxDefaultZhLabels = ctxDefaultZh.map((i) => i.label).filter(Boolean)
    expect(ctxDefaultZhLabels).toEqual([
      '工作区：A',
      '在资源管理器中显示',
      '刷新工作区',
      '新建文件夹',
      '更换默认工作区…',
      '添加本地文件夹…',
    ])

    // Vault context / three-dot menu in All Workspaces gives one submenu per workspace
    const ctxAll = buildVaultContextMenuTemplate(rootsList, null, null, emit, 'linux', 'zh')
    const ctxAllLabels = ctxAll.map((i) => i.label).filter(Boolean)
    expect(ctxAllLabels).toEqual([
      '管理工作区（2 个）',
      'A (默认)',
      'B',
      '刷新全部工作区',
      '添加本地文件夹…',
    ])
    const subB = ctxAll.find((i) => i.label === 'B')?.submenu as Array<{
      label?: string
      click?: (...args: unknown[]) => void
    }>
    expect(subB.map((i) => i.label).filter(Boolean)).toContain('移除「B」')
    subB.find((i) => i.label === '移除「B」')?.click?.()
    expect(actions.at(-1)).toEqual({ type: 'remove-root', rootPath: '/b' })

    const newFileMenu = buildNewFileMenuTemplate('/vault', emit)
    expect(newFileMenu).toHaveLength(6)

    const sortMenu = buildSortMenuTemplate('mtime-asc', emit)
    expect(sortMenu.find((i) => i.label === 'Modified (Oldest)')?.checked).toBe(true)

    const bookmarkMenu = buildBookmarkMenuTemplate(
      { path: '/vault/a.docx', groups: ['Work', 'Specs'], currentGroup: 'Specs', x: 5, y: 5 },
      emit,
      'linux',
    )
    const moveSub = bookmarkMenu.find((i) => i.label === 'Move to Group')?.submenu as Array<{
      label?: string
      checked?: boolean
      click?: (...args: unknown[]) => void
    }>
    expect(moveSub.find((i) => i.label === 'Specs')?.checked).toBe(true)
    moveSub.find((i) => i.label === 'Work')?.click?.()
    expect(actions.at(-1)).toEqual({
      type: 'bookmark-move-group',
      path: '/vault/a.docx',
      group: 'Work',
    })
  })
})

describe('installWorkspaceSidebar controller', () => {
  beforeEach(() => {
    ipcHandlers.clear()
    ipcListeners.clear()
    appListeners.clear()
    builtMenus.length = 0
    createdOverlayWins.length = 0
    createdOverlayViews.length = 0
  })

  afterEach(() => {
    vi.clearAllMocks()
  })

  it('manages state, insets, IPC handlers, native popups, global shortcuts, and cleanup', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sidebar-ctrl-'))
    const settingsFile = join(dir, 'app-settings.json')
    const shellWc = makeMockWebContents(1)
    let windowWidth = 1280
    const shellWindow = {
      isDestroyed: vi.fn(() => false),
      getContentBounds: vi.fn(() => ({ x: 0, y: 0, width: windowWidth, height: 800 })),
      webContents: shellWc,
    }
    const tabWcIds = new Set<number>([10])
    const tabManager = {
      layout: vi.fn(),
      setInputFocusLocked: vi.fn(),
      tabIdForWebContents: vi.fn((id: number) => (tabWcIds.has(id) ? `t${id}` : undefined)),
    }
    const openSettings = vi.fn()
    const openHome = vi.fn()
    const openInNewWindow = vi.fn()
    let scale = 1

    const controller = installWorkspaceSidebar({
      shellWindow: shellWindow as never,
      tabManager,
      settingsPath: () => settingsFile,
      uiScale: () => scale,
      getFolderRoots: () => [
        { path: '/ws', name: 'Workspace', usable: true, readable: true, removable: false },
      ],
      openSettings,
      openHome,
      openInNewWindow,
      platform: 'win32',
    })

    // Default open state: 44 + 260 = 304
    expect(controller.getLeftInsetPx()).toBe(RIBBON_WIDTH_PX + DEFAULT_SIDEBAR_STATE.width)

    // Scale 1.25 -> round(304 * 1.25) = 380
    scale = 1.25
    expect(controller.getLeftInsetPx()).toBe(380)

    // Narrow window preserves at least 240px for document view
    scale = 1
    windowWidth = 400
    expect(controller.getLeftInsetPx()).toBe(160)
    windowWidth = 1280

    // IPC getState / updateState
    const initial = await ipcHandlers.get(SIDEBAR_CHANNELS.getState)!({})
    expect(initial).toEqual(DEFAULT_SIDEBAR_STATE)

    const updated = await ipcHandlers.get(SIDEBAR_CHANNELS.updateState)!(
      {},
      { open: false, width: 320 },
    )
    expect(updated).toMatchObject({ open: false, width: 320 })
    expect(tabManager.setInputFocusLocked).toHaveBeenCalledWith(false)
    expect(tabManager.layout).toHaveBeenCalledTimes(1)
    expect(shellWc.send).toHaveBeenCalledWith(SIDEBAR_CHANNELS.stateChanged, updated)
    expect(controller.getLeftInsetPx()).toBe(RIBBON_WIDTH_PX)

    // IPC focus lock
    for (const listener of ipcListeners.get(SIDEBAR_CHANNELS.setInputFocusLock) ?? []) {
      listener({}, true)
    }
    expect(tabManager.setInputFocusLocked).toHaveBeenCalledWith(true)

    // IPC delegation
    await ipcHandlers.get(SIDEBAR_CHANNELS.openSettings)!({})
    await ipcHandlers.get(SIDEBAR_CHANNELS.openHome)!({})
    await ipcHandlers.get(SIDEBAR_CHANNELS.openInNewWindow)!({}, '/ws/report.docx')
    expect(openSettings).toHaveBeenCalledTimes(1)
    expect(openHome).toHaveBeenCalledTimes(1)
    expect(openInNewWindow).toHaveBeenCalledWith('/ws/report.docx')

    // Native popup menus
    await ipcHandlers.get(SIDEBAR_CHANNELS.showSortMenu)!({}, { x: 42.6, y: 18.2 })
    expect(builtMenus).toHaveLength(1)
    expect(builtMenus[0]!.popup).toHaveBeenCalledWith({
      window: shellWindow,
      x: 43,
      y: 18,
    })

    await ipcHandlers.get(SIDEBAR_CHANNELS.showVaultContextMenu)!(
      {},
      { rootPath: '/ws', x: 15.4, y: 28.9 },
    )
    expect(builtMenus).toHaveLength(2)
    expect(builtMenus[1]!.popup).toHaveBeenCalledWith({
      window: shellWindow,
      x: 15,
      y: 29,
    })

    // Transient 'quick' panel stays in live state but persists as 'files' on disk
    const quickState = await ipcHandlers.get(SIDEBAR_CHANNELS.updateState)!(
      {},
      { open: true, activePanel: 'quick' },
    )
    expect(quickState).toMatchObject({ open: true, activePanel: 'quick' })
    controller.flushPersist()
    expect(readSidebarState(settingsFile).activePanel).toBe('files')

    // Global shortcut from a document WebContentsView created via web-contents-created
    const docWc = makeMockWebContents(10)
    for (const listener of appListeners.get('web-contents-created') ?? []) {
      listener({}, docWc)
    }
    const preventDefault = vi.fn()
    docWc.emit(
      'before-input-event',
      { preventDefault },
      {
        type: 'keyDown',
        key: 'F',
        code: 'KeyF',
        control: true,
        meta: false,
        shift: true,
        alt: false,
      },
    )
    expect(preventDefault).toHaveBeenCalledTimes(1)
    expect(shellWc.focus).toHaveBeenCalledTimes(1)
    expect(shellWc.send).toHaveBeenCalledWith(SIDEBAR_CHANNELS.shortcut, 'focus-search')

    // Unrelated webContents (e.g. detached window) is ignored
    const otherWc = makeMockWebContents(99)
    for (const listener of appListeners.get('web-contents-created') ?? []) {
      listener({}, otherWc)
    }
    const otherPrevent = vi.fn()
    otherWc.emit(
      'before-input-event',
      { preventDefault: otherPrevent },
      {
        type: 'keyDown',
        key: '\\',
        code: 'Backslash',
        control: true,
        meta: false,
        shift: false,
        alt: false,
      },
    )
    expect(otherPrevent).not.toHaveBeenCalled()

    controller.dispose()
    expect(ipcHandlers.size).toBe(0)
    expect(ipcListeners.get(SIDEBAR_CHANNELS.setInputFocusLock)?.size ?? 0).toBe(0)
    expect(appListeners.get('web-contents-created')?.size ?? 0).toBe(0)
  })

  it('routes showVaultMenu to openVaultPopup and builds per-workspace right-click context actions', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sidebar-vault-'))
    const settingsFile = join(dir, 'app-settings.json')
    const shellWc = makeMockWebContents(1)
    const shellWindow = {
      isDestroyed: vi.fn(() => false),
      getContentBounds: vi.fn(() => ({ x: 0, y: 0, width: 1200, height: 800 })),
      webContents: shellWc,
    }
    const tabManager = {
      layout: vi.fn(),
      setInputFocusLocked: vi.fn(),
      tabIdForWebContents: vi.fn(() => undefined),
    }

    const rootsList = [
      { path: '/a', name: 'DefaultWS', usable: true, readable: true, removable: false },
      { path: '/b', name: 'ProjectB', usable: true, readable: true, removable: true },
    ]
    const dataZh = buildVaultMenuData(rootsList, '/b', 'win32', 'zh')
    expect(dataZh.allLabel).toBe('全部工作区')
    expect(dataZh.allChecked).toBe(false)
    expect(dataZh.addLabel).toBe('添加本地文件夹…')
    expect(dataZh.items).toEqual([
      {
        id: '/a',
        rootPath: '/a',
        label: 'DefaultWS',
        badge: '默认',
        checked: false,
        removable: false,
      },
      {
        id: '/b',
        rootPath: '/b',
        label: 'ProjectB',
        badge: undefined,
        checked: true,
        removable: true,
      },
    ])

    const openVaultPopup = vi.fn()
    const controller = installWorkspaceSidebar({
      shellWindow: shellWindow as never,
      tabManager,
      settingsPath: () => settingsFile,
      uiScale: () => 1,
      getFolderRoots: () => rootsList,
      openSettings: vi.fn(),
      openHome: vi.fn(),
      openInNewWindow: vi.fn(),
      getLang: () => 'zh',
      openVaultPopup,
      platform: 'win32',
    })

    await ipcHandlers.get(SIDEBAR_CHANNELS.showVaultMenu)!({}, { x: 20, y: 40 })
    expect(openVaultPopup).toHaveBeenCalledTimes(1)
    const call = openVaultPopup.mock.calls[0]![0]
    expect(call.x).toBe(20)
    expect(call.y).toBe(40)

    const onActionDispatched = vi.fn()
    const ctxItems = call.buildContextMenu('/b', onActionDispatched) as Array<{
      label?: string
      click?: () => void
    }>
    expect(ctxItems.map((i) => i.label).filter(Boolean)).toEqual([
      '工作区：ProjectB',
      '在资源管理器中显示',
      '刷新工作区',
      '新建文件夹',
      '移除「ProjectB」',
      '添加本地文件夹…',
    ])

    ctxItems.find((i) => i.label === '移除「ProjectB」')?.click?.()
    expect(onActionDispatched).toHaveBeenCalledTimes(1)
    expect(shellWc.send).toHaveBeenCalledWith(SIDEBAR_CHANNELS.menuAction, {
      type: 'remove-root',
      rootPath: '/b',
    })

    const allItems = call.buildContextMenu(null, vi.fn()) as Array<{ label?: string }>
    expect(allItems.map((i) => i.label).filter(Boolean)).toContain('管理工作区（2 个）')

    controller.dispose()
  })

  it('animates document-tab toggle via native VSync WebContentsView motion (zero BaseWindow, constw + page-flip on Docs, constw on Sheets, retarget, reduced-motion, display-scale)', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sidebar-motion-'))
    const settingsFile = join(dir, 'app-settings.json')
    const shellWc = makeMockWebContents(1)
    const docWc = {
      ...makeMockWebContents(2),
      executeJavaScript: vi.fn(async () => true),
    }
    const winListeners = new Map<string, Set<EventHandler>>()
    const shellWindow = {
      isDestroyed: vi.fn(() => false),
      getBounds: vi.fn(() => ({ x: 0, y: 0, width: 1280, height: 800 })),
      getContentBounds: vi.fn(() => ({ x: 0, y: 0, width: 1280, height: 800 })),
      on: vi.fn((ev: string, fn: EventHandler) => {
        if (!winListeners.has(ev)) winListeners.set(ev, new Set())
        winListeners.get(ev)!.add(fn)
      }),
      removeListener: vi.fn((ev: string, fn: EventHandler) => {
        winListeners.get(ev)?.delete(fn)
      }),
      webContents: shellWc,
    }

    let activeKind: 'docs' | 'sheets' = 'docs'
    let side: 'left' | 'right' = 'left'
    const motionFrames: Array<{ insetPx: number; constantWidthPx?: number }> = []
    const tabManager = {
      layout: vi.fn(),
      setInputFocusLocked: vi.fn(),
      tabIdForWebContents: vi.fn(() => undefined),
      hasVisibleDocumentView: vi.fn(() => true),
      getActiveDocumentKind: vi.fn(() => activeKind),
      getActiveDocumentWebContents: vi.fn(() => docWc as never),
      getActiveDocumentBounds: vi.fn(() => ({ x: 304, y: 40, width: 976, height: 760 })),
      applySidebarMotionFrame: vi.fn((insetPx: number, constantWidthPx?: number) => {
        motionFrames.push({ insetPx, constantWidthPx })
      }),
    }

    const controller = installWorkspaceSidebar({
      shellWindow: shellWindow as never,
      tabManager,
      settingsPath: () => settingsFile,
      uiScale: () => 1,
      sidebarSide: () => side,
      getFolderRoots: () => [],
      openSettings: vi.fn(),
      openHome: vi.fn(),
      openInNewWindow: vi.fn(),
      platform: 'win32',
    })

    // Zero extra BaseWindow / WebContentsView overlay created!
    expect(createdOverlayWins).toHaveLength(0)
    expect(createdOverlayViews).toHaveLength(0)

    // 1. Docs Collapse (LTR constant-width + synchronous ResizeObserver FLIP):
    //    suppresses ribbon-fit, arms collapse page FLIP, glides monotonically 304 -> 44
    //    at constant closedWidth so toolbar/layout never reflows mid-glide.
    controller.updateState({ open: false })
    await vi.waitFor(() => {
      expect(shellWc.send.mock.calls.some(([ch]) => ch === SIDEBAR_CHANNELS.motionStart)).toBe(true)
    })
    const startCall = shellWc.send.mock.calls.find(([ch]) => ch === SIDEBAR_CHANNELS.motionStart)
    const token1 = (startCall![1] as { token: number }).token
    expect(docWc.executeJavaScript).toHaveBeenCalledWith(
      expect.stringContaining("setAttribute('data-mifolio-curtain-resize'"),
    )
    expect(docWc.executeJavaScript).toHaveBeenCalledWith(
      expect.stringContaining('.armCollapseLock('),
    )

    // Pump simulated VSync ticks until motion completes (200ms collapse)
    for (let i = 0; i < 32; i++) {
      await new Promise((r) => setTimeout(r, 12))
      for (const fn of ipcListeners.get(SIDEBAR_CHANNELS.motionTick) ?? []) {
        fn({}, token1)
      }
      if (
        shellWc.send.mock.calls.some(
          ([ch, p]) =>
            ch === SIDEBAR_CHANNELS.motionStop && (p as { token: number }).token === token1,
        )
      ) {
        break
      }
    }
    await vi.waitFor(() => {
      expect(tabManager.layout).toHaveBeenCalledTimes(1)
    })
    expect(motionFrames.length).toBeGreaterThanOrEqual(3)
    for (const f of motionFrames) {
      expect(f.constantWidthPx).toBe(1280 - RIBBON_WIDTH_PX)
    }
    // Strictly monotonic decreasing insets during collapse
    for (let i = 1; i < motionFrames.length; i++) {
      expect(motionFrames[i]!.insetPx).toBeLessThan(motionFrames[i - 1]!.insetPx)
    }
    expect(controller.getLeftInsetPx()).toBe(RIBBON_WIDTH_PX)
    expect(createdOverlayWins).toHaveLength(0)

    // 2. Sheets Expand (constw in LTR, no centered FLIP target): keeps
    //    constantWidthPx === winWidth - closedInset (1236) during glide and
    //    commits final layout at settle.
    activeKind = 'sheets'
    docWc.executeJavaScript.mockImplementation(async () => false)
    motionFrames.length = 0
    shellWc.send.mockClear()
    tabManager.layout.mockClear()
    controller.updateState({ open: true })
    const startCall2 = shellWc.send.mock.calls.find(([ch]) => ch === SIDEBAR_CHANNELS.motionStart)
    expect(startCall2).toBeTruthy()
    const token2 = (startCall2![1] as { token: number }).token
    await new Promise((r) => setTimeout(r, 40))
    for (const fn of ipcListeners.get(SIDEBAR_CHANNELS.motionTick) ?? []) {
      fn({}, token2)
    }
    expect(motionFrames.length).toBeGreaterThanOrEqual(1)
    expect(motionFrames[0]!.constantWidthPx).toBe(1280 - RIBBON_WIDTH_PX)

    // 3. Mid-flight reverse (Sheets Expand -> Collapse): smoothly reverses from live inset!
    const midInset = controller.getLeftInsetPx()
    expect(midInset).toBeGreaterThan(RIBBON_WIDTH_PX)
    expect(midInset).toBeLessThan(RIBBON_WIDTH_PX + DEFAULT_SIDEBAR_STATE.width)
    controller.updateState({ open: false })
    await vi.waitFor(() => {
      expect(controller.getLeftInsetPx()).toBe(RIBBON_WIDTH_PX)
    })

    // 4. RTL Docs Expand: x stays pinned at 0, uses variable width (constantWidthPx === undefined)
    activeKind = 'docs'
    side = 'right'
    motionFrames.length = 0
    controller.updateState({ open: true })
    await new Promise((r) => setTimeout(r, 30))
    expect(motionFrames.every((f) => f.constantWidthPx === undefined)).toBe(true)
    controller.cancelTransition()
    expect(controller.getLeftInsetPx()).toBe(RIBBON_WIDTH_PX + DEFAULT_SIDEBAR_STATE.width)

    // 5. Reduced motion skips motionStart and commits layout synchronously.
    shellWc.send.mockClear()
    tabManager.layout.mockClear()
    for (const listener of ipcListeners.get(SIDEBAR_CHANNELS.setReducedMotion) ?? []) {
      listener({}, true)
    }
    controller.updateState({ open: false })
    expect(shellWc.send.mock.calls.some(([ch]) => ch === SIDEBAR_CHANNELS.motionStart)).toBe(false)
    expect(tabManager.layout).toHaveBeenCalledTimes(1)

    // 6. Debounced persistence flushes cleanly on dispose; vetoed 'close' never tears down motion.
    expect(winListeners.has('close')).toBe(false)
    controller.updateState({ open: true, width: 300 })
    controller.updateState({ width: 340 })
    controller.dispose()
    expect(readSidebarState(settingsFile).width).toBe(340)
    expect(createdOverlayWins).toHaveLength(0)
  })
})
