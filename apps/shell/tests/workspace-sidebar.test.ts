import { mkdtempSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  DEFAULT_SIDEBAR_STATE,
  RIBBON_WIDTH_PX,
  SIDEBAR_CHANNELS,
  SIDEBAR_MAX_WIDTH_PX,
  SIDEBAR_MIN_WIDTH_PX,
  type SidebarMenuAction,
} from '../src/shared/sidebar-api'

type EventHandler = (...args: unknown[]) => void

const ipcHandlers = new Map<string, (...args: unknown[]) => unknown>()
const ipcListeners = new Map<string, Set<EventHandler>>()
const appListeners = new Map<string, Set<EventHandler>>()
const builtMenus: Array<{ template: unknown[]; popup: ReturnType<typeof vi.fn> }> = []

vi.mock('electron', () => ({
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
}))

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
})
