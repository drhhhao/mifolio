import { dirname } from 'node:path'
import { app, ipcMain, Menu } from 'electron'
import type {
  BrowserWindow,
  Event as ElectronEvent,
  Input,
  IpcMainEvent,
  MenuItemConstructorOptions,
  WebContents,
} from 'electron'
import type { FolderRoot } from '../shared/home-api'
import {
  SIDEBAR_CHANNELS,
  computeSidebarInsetPx,
  sanitizeSidebarState,
  type SidebarBookmarkMenuPayload,
  type SidebarEntryMenuPayload,
  type SidebarMenuAction,
  type SidebarNewFileMenuPayload,
  type SidebarShortcutCommand,
  type SidebarSortMenuPayload,
  type SidebarSortMode,
  type SidebarState,
  type SidebarVaultContextMenuPayload,
  type SidebarVaultMenuPayload,
} from '../shared/sidebar-api'
import { readAppSettings, writeAppSetting } from './app-settings'

export const SIDEBAR_SETTINGS_KEY = 'workspaceSidebar'

export interface SidebarKeyInput {
  type: string
  key: string
  code: string
  control: boolean
  meta: boolean
  shift: boolean
  alt: boolean
}

export interface WorkspaceSidebarTabHost {
  layout(): void
  setInputFocusLocked(locked: boolean): void
  tabIdForWebContents(webContentsId: number): string | undefined
}

export interface WorkspaceSidebarDeps {
  shellWindow: BrowserWindow
  tabManager: WorkspaceSidebarTabHost
  settingsPath: () => string
  uiScale: () => number
  getFolderRoots: () => FolderRoot[]
  openSettings: () => void
  openHome: () => void
  openInNewWindow: (filePath: string) => void
  platform?: NodeJS.Platform
}

export interface WorkspaceSidebarController {
  getLeftInsetPx: () => number
  getState: () => SidebarState
  updateState: (patch: Partial<SidebarState>) => SidebarState
  dispose: () => void
}

export function readSidebarState(settingsPath: string): SidebarState {
  return sanitizeSidebarState(readAppSettings(settingsPath)[SIDEBAR_SETTINGS_KEY])
}

export function writeSidebarState(settingsPath: string, state: SidebarState): boolean {
  try {
    // Sanitize on disk write so transient panels like 'quick' do not stick across restarts.
    writeAppSetting(settingsPath, SIDEBAR_SETTINGS_KEY, sanitizeSidebarState(state))
    return true
  } catch (err) {
    console.warn('[shell] sidebar state write failed:', err)
    return false
  }
}

export function mergeSidebarState(
  current: SidebarState,
  patch: Partial<SidebarState> | null | undefined,
): SidebarState {
  if (!patch || typeof patch !== 'object') return { ...current }
  const merged = { ...current, ...patch }
  const sanitized = sanitizeSidebarState(merged)
  // Preserve transient 'quick' switcher panel in live state while sanitizing other fields.
  if (merged.activePanel === 'quick') {
    sanitized.activePanel = 'quick'
  }
  return sanitized
}

/**
 * Resolve global workspace sidebar shortcuts.
 * - Cmd/Ctrl + \         -> toggle-sidebar
 * - Cmd/Ctrl + Shift + F -> focus-search
 * - Cmd/Ctrl + Shift + O -> open-quick-switcher
 */
export function sidebarShortcutCommand(
  input: SidebarKeyInput,
  isMac: boolean,
): SidebarShortcutCommand | null {
  if (input.type !== 'keyDown' || input.alt) return null
  const primary = isMac ? input.meta && !input.control : input.control && !input.meta
  if (!primary) return null
  if (!input.shift && (input.key === '\\' || input.code === 'Backslash')) {
    return 'toggle-sidebar'
  }
  if (input.shift) {
    const lower = input.key.toLowerCase()
    if (lower === 'f' || input.code === 'KeyF') return 'focus-search'
    if (lower === 'o' || input.code === 'KeyO') return 'open-quick-switcher'
  }
  return null
}

function revealLabel(platform: NodeJS.Platform): string {
  if (platform === 'darwin') return 'Reveal in Finder'
  if (platform === 'win32') return 'Reveal in Explorer'
  return 'Show in File Manager'
}

function findRootByPath(
  roots: readonly FolderRoot[],
  targetPath: string | null | undefined,
  platform: NodeJS.Platform,
): FolderRoot | null {
  if (!targetPath) return null
  const exact = roots.find((r) => r.path === targetPath)
  if (exact) return exact
  if (platform === 'win32') {
    const norm = (p: string) => p.replace(/\\/g, '/').replace(/\/+$/, '').toLowerCase()
    const key = norm(targetPath)
    return roots.find((r) => norm(r.path) === key) ?? null
  }
  return null
}

export function buildNewFileMenuTemplate(
  dir: string,
  emit: (action: SidebarMenuAction) => void,
): MenuItemConstructorOptions[] {
  return [
    {
      label: 'Markdown (.md)',
      click: () => emit({ type: 'new-file', dir, kind: 'markdown' }),
    },
    {
      label: 'Document (.docx)',
      click: () => emit({ type: 'new-file', dir, kind: 'docs' }),
    },
    {
      label: 'Spreadsheet (.xlsx)',
      click: () => emit({ type: 'new-file', dir, kind: 'sheets' }),
    },
    {
      label: 'Presentation (.pptx)',
      click: () => emit({ type: 'new-file', dir, kind: 'slides' }),
    },
    {
      label: 'HTML (.html)',
      click: () => emit({ type: 'new-file', dir, kind: 'html' }),
    },
    {
      label: 'Whiteboard',
      click: () => emit({ type: 'new-file', dir, kind: 'whiteboard' }),
    },
  ]
}

export function buildEntryMenuTemplate(
  payload: SidebarEntryMenuPayload,
  emit: (action: SidebarMenuAction) => void,
  platform: NodeJS.Platform = process.platform,
): MenuItemConstructorOptions[] {
  const targetDir = payload.isDir ? payload.path : dirname(payload.path)
  const items: MenuItemConstructorOptions[] = []

  if (!payload.isDir) {
    items.push(
      { label: 'Open', click: () => emit({ type: 'open', path: payload.path }) },
      {
        label: 'Open in New Window',
        click: () => emit({ type: 'open-new-window', path: payload.path }),
      },
      { type: 'separator' },
      {
        label: payload.starred ? 'Remove Bookmark' : 'Bookmark',
        click: () => emit({ type: 'toggle-star', path: payload.path }),
      },
      { type: 'separator' },
    )
  }

  items.push(
    { label: 'New File', submenu: buildNewFileMenuTemplate(targetDir, emit) },
    {
      label: 'New Folder',
      click: () => emit({ type: 'start-new-folder', dir: targetDir }),
    },
    { type: 'separator' },
  )

  if (!payload.isRoot) {
    items.push({
      label: 'Rename',
      click: () => emit({ type: 'start-rename', path: payload.path, isDir: payload.isDir }),
    })
    if (!payload.isDir) {
      items.push({
        label: 'Duplicate',
        click: () => emit({ type: 'duplicate', path: payload.path }),
      })
    }
  }

  items.push({
    label: revealLabel(platform),
    click: () => emit({ type: 'reveal', path: payload.path }),
  })

  if (payload.isRoot) {
    items.push({
      label: 'Refresh Workspace',
      click: () => emit({ type: 'refresh-root', rootPath: payload.path }),
    })
  }

  if (payload.removableRoot) {
    items.push(
      { type: 'separator' },
      {
        label: 'Remove Workspace',
        click: () => emit({ type: 'remove-root', rootPath: payload.path }),
      },
    )
  } else if (payload.isRoot) {
    items.push(
      { type: 'separator' },
      {
        label: 'Change Default Folder...',
        click: () => emit({ type: 'change-default-root' }),
      },
    )
  } else {
    items.push(
      { type: 'separator' },
      {
        label: 'Delete',
        click: () => emit({ type: 'delete', path: payload.path, isDir: payload.isDir }),
      },
    )
  }

  return items
}

export function buildVaultMenuTemplate(
  roots: readonly FolderRoot[],
  activeRootPath: string | null,
  emit: (action: SidebarMenuAction) => void,
  platform: NodeJS.Platform = process.platform,
): MenuItemConstructorOptions[] {
  const items: MenuItemConstructorOptions[] = [
    {
      label: 'All Workspaces',
      type: 'radio',
      checked: activeRootPath === null,
      click: () => emit({ type: 'select-root', rootPath: null }),
    },
  ]

  if (roots.length > 0) {
    items.push({ type: 'separator' })
    for (const root of roots) {
      items.push({
        label: root.name || root.path,
        type: 'radio',
        checked: activeRootPath === root.path,
        click: () => emit({ type: 'select-root', rootPath: root.path }),
      })
    }
  }

  const targetRoot =
    findRootByPath(roots, activeRootPath, platform) ?? (roots.length === 1 ? roots[0] : null)

  if (targetRoot) {
    items.push(
      { type: 'separator' },
      {
        label: revealLabel(platform),
        click: () => emit({ type: 'reveal', path: targetRoot.path }),
      },
      {
        label: 'Refresh Workspace',
        click: () => emit({ type: 'refresh-root', rootPath: targetRoot.path }),
      },
    )
    if (targetRoot.removable) {
      items.push({
        label: 'Remove Workspace',
        click: () => emit({ type: 'remove-root', rootPath: targetRoot.path }),
      })
    } else {
      items.push({
        label: 'Change Default Folder...',
        click: () => emit({ type: 'change-default-root' }),
      })
    }
  } else if (roots.length > 0) {
    items.push(
      { type: 'separator' },
      {
        label: 'Refresh Workspace',
        click: () => emit({ type: 'refresh-root', rootPath: null }),
      },
    )
    const removableRoots = roots.filter((r) => r.removable)
    if (removableRoots.length > 0) {
      items.push({
        label: 'Remove Workspace',
        submenu: removableRoots.map((root) => ({
          label: root.name || root.path,
          click: () => emit({ type: 'remove-root', rootPath: root.path }),
        })),
      })
    }
    if (roots.some((r) => !r.removable)) {
      items.push({
        label: 'Change Default Folder...',
        click: () => emit({ type: 'change-default-root' }),
      })
    }
  }

  items.push(
    { type: 'separator' },
    {
      label: 'Add Local Folder...',
      click: () => emit({ type: 'add-root' }),
    },
  )

  return items
}

export function buildVaultContextMenuTemplate(
  roots: readonly FolderRoot[],
  requestedRootPath: string | null,
  activeRootPath: string | null,
  emit: (action: SidebarMenuAction) => void,
  platform: NodeJS.Platform = process.platform,
): MenuItemConstructorOptions[] {
  const targetRoot =
    findRootByPath(roots, requestedRootPath, platform) ??
    findRootByPath(roots, activeRootPath, platform) ??
    (roots.length === 1 ? roots[0] : null)

  const items: MenuItemConstructorOptions[] = []

  if (targetRoot) {
    items.push(
      {
        label: revealLabel(platform),
        click: () => emit({ type: 'reveal', path: targetRoot.path }),
      },
      {
        label: 'Refresh Workspace',
        click: () => emit({ type: 'refresh-root', rootPath: targetRoot.path }),
      },
      {
        label: 'New Folder',
        click: () => emit({ type: 'start-new-folder', dir: targetRoot.path }),
      },
      { type: 'separator' },
      {
        label: 'Add Local Folder...',
        click: () => emit({ type: 'add-root' }),
      },
    )
    if (targetRoot.removable) {
      items.push({
        label: 'Remove Workspace',
        click: () => emit({ type: 'remove-root', rootPath: targetRoot.path }),
      })
    } else {
      items.push({
        label: 'Change Default Folder...',
        click: () => emit({ type: 'change-default-root' }),
      })
    }
    return items
  }

  items.push(
    {
      label: 'Refresh Workspace',
      click: () => emit({ type: 'refresh-root', rootPath: null }),
    },
    { type: 'separator' },
    {
      label: 'Add Local Folder...',
      click: () => emit({ type: 'add-root' }),
    },
  )
  const removableRoots = roots.filter((r) => r.removable)
  if (removableRoots.length > 0) {
    items.push({
      label: 'Remove Workspace',
      submenu: removableRoots.map((root) => ({
        label: root.name || root.path,
        click: () => emit({ type: 'remove-root', rootPath: root.path }),
      })),
    })
  }
  if (roots.some((r) => !r.removable)) {
    items.push({
      label: 'Change Default Folder...',
      click: () => emit({ type: 'change-default-root' }),
    })
  }
  return items
}

export function buildSortMenuTemplate(
  currentSort: SidebarSortMode,
  emit: (action: SidebarMenuAction) => void,
): MenuItemConstructorOptions[] {
  const options: Array<{ label: string; mode: SidebarSortMode }> = [
    { label: 'Name (A-Z)', mode: 'name-asc' },
    { label: 'Name (Z-A)', mode: 'name-desc' },
    { label: 'Modified (Newest)', mode: 'mtime-desc' },
    { label: 'Modified (Oldest)', mode: 'mtime-asc' },
  ]
  return options.map((opt) => ({
    label: opt.label,
    type: 'radio',
    checked: currentSort === opt.mode,
    click: () => emit({ type: 'set-sort', sortMode: opt.mode }),
  }))
}

export function buildBookmarkMenuTemplate(
  payload: SidebarBookmarkMenuPayload,
  emit: (action: SidebarMenuAction) => void,
  platform: NodeJS.Platform = process.platform,
): MenuItemConstructorOptions[] {
  const groupItems: MenuItemConstructorOptions[] = [
    {
      label: 'Default',
      type: 'radio',
      checked: !payload.currentGroup,
      click: () => emit({ type: 'bookmark-move-group', path: payload.path, group: null }),
    },
  ]

  if (payload.groups.length > 0) {
    groupItems.push({ type: 'separator' })
    for (const group of payload.groups) {
      groupItems.push({
        label: group,
        type: 'radio',
        checked: payload.currentGroup === group,
        click: () => emit({ type: 'bookmark-move-group', path: payload.path, group }),
      })
    }
  }

  return [
    { label: 'Open', click: () => emit({ type: 'open', path: payload.path }) },
    { label: 'Move to Group', submenu: groupItems },
    { type: 'separator' },
    {
      label: 'Remove Bookmark',
      click: () => emit({ type: 'toggle-star', path: payload.path }),
    },
    {
      label: revealLabel(platform),
      click: () => emit({ type: 'reveal', path: payload.path }),
    },
  ]
}

function popupCoordinates(x: unknown, y: unknown): { x?: number; y?: number } {
  if (typeof x === 'number' && typeof y === 'number' && Number.isFinite(x) && Number.isFinite(y)) {
    return { x: Math.round(x), y: Math.round(y) }
  }
  return {}
}

export function installWorkspaceSidebar(deps: WorkspaceSidebarDeps): WorkspaceSidebarController {
  const {
    shellWindow,
    tabManager,
    settingsPath,
    uiScale,
    getFolderRoots,
    openSettings,
    openHome,
    openInNewWindow,
    platform = process.platform,
  } = deps
  const isMac = platform === 'darwin'

  let state: SidebarState = readSidebarState(settingsPath())
  let disposed = false

  const emitMenuAction = (action: SidebarMenuAction): void => {
    if (!shellWindow.isDestroyed()) {
      shellWindow.webContents.send(SIDEBAR_CHANNELS.menuAction, action)
    }
  }

  const updateState = (patch: Partial<SidebarState>): SidebarState => {
    const prevOpen = state.open
    state = mergeSidebarState(state, patch)
    if (prevOpen && !state.open) {
      tabManager.setInputFocusLocked(false)
    }
    writeSidebarState(settingsPath(), state)
    tabManager.layout()
    if (!shellWindow.isDestroyed()) {
      shellWindow.webContents.send(SIDEBAR_CHANNELS.stateChanged, state)
    }
    return state
  }

  const getLeftInsetPx = (): number => {
    if (shellWindow.isDestroyed()) return 0
    const { width } = shellWindow.getContentBounds()
    return computeSidebarInsetPx(state, uiScale(), width)
  }

  const dispatchShortcut = (cmd: SidebarShortcutCommand): void => {
    if (shellWindow.isDestroyed()) return
    if (cmd === 'focus-search' || cmd === 'open-quick-switcher') {
      shellWindow.webContents.focus()
    }
    shellWindow.webContents.send(SIDEBAR_CHANNELS.shortcut, cmd)
  }

  const trackedContents = new Map<WebContents, (event: ElectronEvent, input: Input) => void>()

  const attachShortcutListener = (contents: WebContents): void => {
    if (trackedContents.has(contents)) return
    const onInput = (event: ElectronEvent, input: Input): void => {
      if (disposed || shellWindow.isDestroyed()) return
      const inShell =
        contents === shellWindow.webContents ||
        tabManager.tabIdForWebContents(contents.id) !== undefined
      if (!inShell) return
      const cmd = sidebarShortcutCommand(input, isMac)
      if (!cmd) return
      event.preventDefault()
      dispatchShortcut(cmd)
    }
    contents.on('before-input-event', onInput)
    trackedContents.set(contents, onInput)
    contents.once('destroyed', () => {
      trackedContents.delete(contents)
    })
  }

  attachShortcutListener(shellWindow.webContents)

  const onWebContentsCreated = (_event: ElectronEvent, contents: WebContents): void => {
    if (disposed) return
    attachShortcutListener(contents)
  }
  app.on('web-contents-created', onWebContentsCreated)

  const handleChannels = [
    SIDEBAR_CHANNELS.getState,
    SIDEBAR_CHANNELS.updateState,
    SIDEBAR_CHANNELS.openSettings,
    SIDEBAR_CHANNELS.openHome,
    SIDEBAR_CHANNELS.openInNewWindow,
    SIDEBAR_CHANNELS.showEntryMenu,
    SIDEBAR_CHANNELS.showVaultMenu,
    SIDEBAR_CHANNELS.showVaultContextMenu,
    SIDEBAR_CHANNELS.showNewFileMenu,
    SIDEBAR_CHANNELS.showSortMenu,
    SIDEBAR_CHANNELS.showBookmarkMenu,
  ] as const

  for (const channel of handleChannels) {
    ipcMain.removeHandler(channel)
  }

  ipcMain.handle(SIDEBAR_CHANNELS.getState, () => ({ ...state }))

  ipcMain.handle(SIDEBAR_CHANNELS.updateState, (_event, patch: unknown) => {
    if (!patch || typeof patch !== 'object') return { ...state }
    return updateState(patch as Partial<SidebarState>)
  })

  const onSetInputFocusLock = (_event: IpcMainEvent, locked: unknown): void => {
    tabManager.setInputFocusLocked(locked === true)
  }
  ipcMain.on(SIDEBAR_CHANNELS.setInputFocusLock, onSetInputFocusLock)

  ipcMain.handle(SIDEBAR_CHANNELS.openSettings, () => {
    openSettings()
  })

  ipcMain.handle(SIDEBAR_CHANNELS.openHome, () => {
    openHome()
  })

  ipcMain.handle(SIDEBAR_CHANNELS.openInNewWindow, (_event, filePath: unknown) => {
    if (typeof filePath !== 'string' || !filePath) return
    openInNewWindow(filePath)
  })

  ipcMain.handle(SIDEBAR_CHANNELS.showEntryMenu, (_event, raw: unknown) => {
    if (shellWindow.isDestroyed() || !raw || typeof raw !== 'object') return
    const payload = raw as SidebarEntryMenuPayload
    if (typeof payload.path !== 'string' || !payload.path) return
    const template = buildEntryMenuTemplate(payload, emitMenuAction, platform)
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...popupCoordinates(payload.x, payload.y),
    })
  })

  ipcMain.handle(SIDEBAR_CHANNELS.showVaultMenu, (_event, raw: unknown) => {
    if (shellWindow.isDestroyed() || !raw || typeof raw !== 'object') return
    const payload = raw as SidebarVaultMenuPayload
    const template = buildVaultMenuTemplate(
      getFolderRoots(),
      state.activeRootPath,
      emitMenuAction,
      platform,
    )
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...popupCoordinates(payload.x, payload.y),
    })
  })

  ipcMain.handle(SIDEBAR_CHANNELS.showVaultContextMenu, (_event, raw: unknown) => {
    if (shellWindow.isDestroyed() || !raw || typeof raw !== 'object') return
    const payload = raw as SidebarVaultContextMenuPayload
    const requestedRoot =
      typeof payload.rootPath === 'string' && payload.rootPath ? payload.rootPath : null
    const template = buildVaultContextMenuTemplate(
      getFolderRoots(),
      requestedRoot,
      state.activeRootPath,
      emitMenuAction,
      platform,
    )
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...popupCoordinates(payload.x, payload.y),
    })
  })

  ipcMain.handle(SIDEBAR_CHANNELS.showNewFileMenu, (_event, raw: unknown) => {
    if (shellWindow.isDestroyed() || !raw || typeof raw !== 'object') return
    const payload = raw as SidebarNewFileMenuPayload
    if (typeof payload.dir !== 'string' || !payload.dir) return
    const template = buildNewFileMenuTemplate(payload.dir, emitMenuAction)
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...popupCoordinates(payload.x, payload.y),
    })
  })

  ipcMain.handle(SIDEBAR_CHANNELS.showSortMenu, (_event, raw: unknown) => {
    if (shellWindow.isDestroyed() || !raw || typeof raw !== 'object') return
    const payload = raw as SidebarSortMenuPayload
    const template = buildSortMenuTemplate(state.sortMode, emitMenuAction)
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...popupCoordinates(payload.x, payload.y),
    })
  })

  ipcMain.handle(SIDEBAR_CHANNELS.showBookmarkMenu, (_event, raw: unknown) => {
    if (shellWindow.isDestroyed() || !raw || typeof raw !== 'object') return
    const payload = raw as SidebarBookmarkMenuPayload
    if (typeof payload.path !== 'string' || !payload.path) return
    const safePayload: SidebarBookmarkMenuPayload = {
      path: payload.path,
      groups: Array.isArray(payload.groups)
        ? payload.groups.filter((g): g is string => typeof g === 'string')
        : [],
      ...(typeof payload.currentGroup === 'string' ? { currentGroup: payload.currentGroup } : {}),
      x: payload.x,
      y: payload.y,
    }
    const template = buildBookmarkMenuTemplate(safePayload, emitMenuAction, platform)
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...popupCoordinates(payload.x, payload.y),
    })
  })

  const dispose = (): void => {
    if (disposed) return
    disposed = true
    app.removeListener('web-contents-created', onWebContentsCreated)
    for (const [contents, listener] of trackedContents) {
      if (!contents.isDestroyed()) {
        contents.removeListener('before-input-event', listener)
      }
    }
    trackedContents.clear()
    for (const channel of handleChannels) {
      ipcMain.removeHandler(channel)
    }
    ipcMain.removeListener(SIDEBAR_CHANNELS.setInputFocusLock, onSetInputFocusLock)
  }

  return {
    getLeftInsetPx,
    getState: () => ({ ...state }),
    updateState,
    dispose,
  }
}
