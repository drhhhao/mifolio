import { dirname } from 'node:path'
import { app, ipcMain, Menu } from 'electron'
import { getUiLang, type Lang } from '@mifolio/i18n'
import type {
  BrowserWindow,
  Event as ElectronEvent,
  Input,
  IpcMainEvent,
  MenuItemConstructorOptions,
  NativeImage,
  Rectangle,
  WebContents,
} from 'electron'
import type { FolderRoot } from '../shared/home-api'
import type { VaultMenuItem } from '../shared/vault-menu-api'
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
import type { TabKind } from '../shared/tabs-api'
import { readAppSettings, writeAppSetting } from './app-settings'
import { createSidebarMotion } from './sidebar-motion'

export const SIDEBAR_SETTINGS_KEY = 'workspaceSidebar'
const PERSIST_DEBOUNCE_MS = 250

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
  hasVisibleDocumentView?: () => boolean
  getActiveDocumentKind?: () => TabKind | null
  getActiveDocumentWebContents?: () => WebContents | null
  getActiveDocumentBounds?: () => Rectangle | null
  applySidebarMotionFrame?: (insetPx: number, constantWidthPx?: number) => void
}

export interface SidebarMenuIcons {
  docx?: NativeImage
  xlsx?: NativeImage
  pptx?: NativeImage
  pdf?: NativeImage
  md?: NativeImage
  html?: NativeImage
  whiteboard?: NativeImage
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
  getLang?: () => Lang
  getMenuIcons?: () => SidebarMenuIcons
  openNewFilePopup?: (payload: {
    dir: string
    x?: number
    y?: number
    emit: (action: SidebarMenuAction) => void
  }) => void
  openVaultPopup?: (payload: {
    roots: readonly FolderRoot[]
    activeRootPath: string | null
    x?: number
    y?: number
    emit: (action: SidebarMenuAction) => void
    buildContextMenu: (
      rootPath: string | null,
      onActionDispatched: () => void,
    ) => MenuItemConstructorOptions[]
  }) => void
  onStateChanged?: (state: SidebarState) => void
  sidebarSide?: () => 'left' | 'right'
  platform?: NodeJS.Platform
}

export interface WorkspaceSidebarController {
  getLeftInsetPx: () => number
  getState: () => SidebarState
  updateState: (patch: Partial<SidebarState>) => SidebarState
  cancelTransition: () => void
  onTabActivated: () => void
  flushPersist: () => void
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

interface SidebarMenuStrings {
  allWorkspaces: string
  addLocalFolder: string
  defaultTag: string
  workspaceHeader: (name: string) => string
  manageAllHeader: (count: number) => string
  switchToWorkspace: string
  open: string
  openInNewWindow: string
  bookmark: string
  removeBookmark: string
  newFile: string
  newFolder: string
  newMarkdown: string
  newDoc: string
  newSheet: string
  newSlide: string
  newHtml: string
  newWhiteboard: string
  rename: string
  duplicate: string
  revealMac: string
  revealWin: string
  revealLinux: string
  refreshWorkspace: string
  refreshAllWorkspaces: string
  removeWorkspace: (name: string) => string
  changeDefaultFolder: string
  deleteItem: string
  sortNameAsc: string
  sortNameDesc: string
  sortMtimeDesc: string
  sortMtimeAsc: string
  moveToGroup: string
  defaultGroup: string
}

const EN_MENU: SidebarMenuStrings = {
  allWorkspaces: 'All Workspaces',
  addLocalFolder: 'Add Local Folder...',
  defaultTag: 'Default',
  workspaceHeader: (name) => `Workspace: ${name}`,
  manageAllHeader: (count) => `Manage Workspaces (${count})`,
  switchToWorkspace: 'Switch to This Workspace',
  open: 'Open',
  openInNewWindow: 'Open in New Window',
  bookmark: 'Bookmark',
  removeBookmark: 'Remove Bookmark',
  newFile: 'New File',
  newFolder: 'New Folder',
  newMarkdown: 'Markdown (.md)',
  newDoc: 'Document (.docx)',
  newSheet: 'Spreadsheet (.xlsx)',
  newSlide: 'Presentation (.pptx)',
  newHtml: 'HTML (.html)',
  newWhiteboard: 'Whiteboard',
  rename: 'Rename',
  duplicate: 'Duplicate',
  revealMac: 'Reveal in Finder',
  revealWin: 'Reveal in Explorer',
  revealLinux: 'Show in File Manager',
  refreshWorkspace: 'Refresh Workspace',
  refreshAllWorkspaces: 'Refresh All Workspaces',
  removeWorkspace: (name) => `Remove "${name}"`,
  changeDefaultFolder: 'Change Default Workspace...',
  deleteItem: 'Delete',
  sortNameAsc: 'Name (A-Z)',
  sortNameDesc: 'Name (Z-A)',
  sortMtimeDesc: 'Modified (Newest)',
  sortMtimeAsc: 'Modified (Oldest)',
  moveToGroup: 'Move to Group',
  defaultGroup: 'Default',
}

const ZH_MENU: SidebarMenuStrings = {
  allWorkspaces: '全部工作区',
  addLocalFolder: '添加本地文件夹…',
  defaultTag: '默认',
  workspaceHeader: (name) => `工作区：${name}`,
  manageAllHeader: (count) => `管理工作区（${count} 个）`,
  switchToWorkspace: '切换到此工作区',
  open: '打开',
  openInNewWindow: '在新窗口中打开',
  bookmark: '加入书签',
  removeBookmark: '取消书签',
  newFile: '新建文件',
  newFolder: '新建文件夹',
  newMarkdown: 'Markdown (.md)',
  newDoc: '文档 (.docx)',
  newSheet: '表格 (.xlsx)',
  newSlide: '演示 (.pptx)',
  newHtml: 'HTML (.html)',
  newWhiteboard: '白板 (.whiteboard)',
  rename: '重命名',
  duplicate: '创建副本',
  revealMac: '在访达中显示',
  revealWin: '在资源管理器中显示',
  revealLinux: '在文件夹中显示',
  refreshWorkspace: '刷新工作区',
  refreshAllWorkspaces: '刷新全部工作区',
  removeWorkspace: (name) => `移除「${name}」`,
  changeDefaultFolder: '更换默认工作区…',
  deleteItem: '删除',
  sortNameAsc: '名称 (A→Z)',
  sortNameDesc: '名称 (Z→A)',
  sortMtimeDesc: '修改时间 (新→旧)',
  sortMtimeAsc: '修改时间 (旧→新)',
  moveToGroup: '移动到分组',
  defaultGroup: '默认分组',
}

const ZH_TW_MENU: SidebarMenuStrings = {
  allWorkspaces: '全部工作區',
  addLocalFolder: '新增本機資料夾…',
  defaultTag: '預設',
  workspaceHeader: (name) => `工作區：${name}`,
  manageAllHeader: (count) => `管理工作區（${count} 個）`,
  switchToWorkspace: '切換到此工作區',
  open: '開啟',
  openInNewWindow: '在新視窗中開啟',
  bookmark: '加入書籤',
  removeBookmark: '取消書籤',
  newFile: '新增檔案',
  newFolder: '新增資料夾',
  newMarkdown: 'Markdown (.md)',
  newDoc: '文件 (.docx)',
  newSheet: '試算表 (.xlsx)',
  newSlide: '簡報 (.pptx)',
  newHtml: 'HTML (.html)',
  newWhiteboard: '白板 (.whiteboard)',
  rename: '重新命名',
  duplicate: '建立副本',
  revealMac: '在 Finder 中顯示',
  revealWin: '在檔案總管中顯示',
  revealLinux: '在資料夾中顯示',
  refreshWorkspace: '重新整理工作區',
  refreshAllWorkspaces: '重新整理全部工作區',
  removeWorkspace: (name) => `移除「${name}」`,
  changeDefaultFolder: '更換預設工作區…',
  deleteItem: '刪除',
  sortNameAsc: '名稱 (A→Z)',
  sortNameDesc: '名稱 (Z→A)',
  sortMtimeDesc: '修改時間 (新→舊)',
  sortMtimeAsc: '修改時間 (舊→新)',
  moveToGroup: '移至群組',
  defaultGroup: '預設群組',
}

const JA_MENU: SidebarMenuStrings = {
  allWorkspaces: 'すべてのワークスペース',
  addLocalFolder: 'ローカルフォルダを追加…',
  defaultTag: '既定',
  workspaceHeader: (name) => `ワークスペース: ${name}`,
  manageAllHeader: (count) => `ワークスペース管理 (${count})`,
  switchToWorkspace: 'このワークスペースに切替',
  open: '開く',
  openInNewWindow: '新しいウィンドウで開く',
  bookmark: 'ブックマーク',
  removeBookmark: 'ブックマーク解除',
  newFile: '新規ファイル',
  newFolder: '新規フォルダ',
  newMarkdown: 'Markdown (.md)',
  newDoc: 'ドキュメント (.docx)',
  newSheet: 'スプレッドシート (.xlsx)',
  newSlide: 'プレゼンテーション (.pptx)',
  newHtml: 'HTML (.html)',
  newWhiteboard: 'ホワイトボード',
  rename: '名前を変更',
  duplicate: '複製',
  revealMac: 'Finder で表示',
  revealWin: 'エクスプローラーで表示',
  revealLinux: 'フォルダで表示',
  refreshWorkspace: 'ワークスペースを更新',
  refreshAllWorkspaces: 'すべて更新',
  removeWorkspace: (name) => `「${name}」を削除`,
  changeDefaultFolder: '既定フォルダを変更…',
  deleteItem: '削除',
  sortNameAsc: '名前 (A-Z)',
  sortNameDesc: '名前 (Z-A)',
  sortMtimeDesc: '更新日時 (新しい順)',
  sortMtimeAsc: '更新日時 (古い順)',
  moveToGroup: 'グループへ移動',
  defaultGroup: '既定',
}

function menuStrings(lang: Lang): SidebarMenuStrings {
  if (lang === 'zh') return ZH_MENU
  if (lang === 'zh-TW') return ZH_TW_MENU
  if (lang === 'ja') return JA_MENU
  return EN_MENU
}

function revealLabel(platform: NodeJS.Platform, s: SidebarMenuStrings): string {
  if (platform === 'darwin') return s.revealMac
  if (platform === 'win32') return s.revealWin
  return s.revealLinux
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
  lang: Lang = 'en',
  icons?: SidebarMenuIcons,
): MenuItemConstructorOptions[] {
  const s = menuStrings(lang)
  return [
    {
      label: s.newMarkdown,
      ...(icons?.md ? { icon: icons.md } : {}),
      click: () => emit({ type: 'new-file', dir, kind: 'markdown' }),
    },
    {
      label: s.newDoc,
      ...(icons?.docx ? { icon: icons.docx } : {}),
      click: () => emit({ type: 'new-file', dir, kind: 'docs' }),
    },
    {
      label: s.newSheet,
      ...(icons?.xlsx ? { icon: icons.xlsx } : {}),
      click: () => emit({ type: 'new-file', dir, kind: 'sheets' }),
    },
    {
      label: s.newSlide,
      ...(icons?.pptx ? { icon: icons.pptx } : {}),
      click: () => emit({ type: 'new-file', dir, kind: 'slides' }),
    },
    {
      label: s.newHtml,
      ...(icons?.html ? { icon: icons.html } : {}),
      click: () => emit({ type: 'new-file', dir, kind: 'html' }),
    },
    {
      label: s.newWhiteboard,
      ...(icons?.whiteboard ? { icon: icons.whiteboard } : {}),
      click: () => emit({ type: 'new-file', dir, kind: 'whiteboard' }),
    },
  ]
}

export function buildEntryMenuTemplate(
  payload: SidebarEntryMenuPayload,
  emit: (action: SidebarMenuAction) => void,
  platform: NodeJS.Platform = process.platform,
  lang: Lang = 'en',
  icons?: SidebarMenuIcons,
): MenuItemConstructorOptions[] {
  const s = menuStrings(lang)
  const targetDir = payload.isDir ? payload.path : dirname(payload.path)
  const rootTitle = payload.name || payload.path
  const items: MenuItemConstructorOptions[] = []

  if (payload.isRoot) {
    items.push({ label: s.workspaceHeader(rootTitle), enabled: false }, { type: 'separator' })
  }

  if (!payload.isDir) {
    items.push(
      { label: s.open, click: () => emit({ type: 'open', path: payload.path }) },
      {
        label: s.openInNewWindow,
        click: () => emit({ type: 'open-new-window', path: payload.path }),
      },
      { type: 'separator' },
      {
        label: payload.starred ? s.removeBookmark : s.bookmark,
        click: () => emit({ type: 'toggle-star', path: payload.path }),
      },
      { type: 'separator' },
    )
  }

  items.push(
    { label: s.newFile, submenu: buildNewFileMenuTemplate(targetDir, emit, lang, icons) },
    {
      label: s.newFolder,
      click: () => emit({ type: 'start-new-folder', dir: targetDir }),
    },
    { type: 'separator' },
  )

  if (!payload.isRoot) {
    items.push({
      label: s.rename,
      click: () => emit({ type: 'start-rename', path: payload.path, isDir: payload.isDir }),
    })
    if (!payload.isDir) {
      items.push({
        label: s.duplicate,
        click: () => emit({ type: 'duplicate', path: payload.path }),
      })
    }
  }

  items.push({
    label: revealLabel(platform, s),
    click: () => emit({ type: 'reveal', path: payload.path }),
  })

  if (payload.isRoot) {
    items.push({
      label: s.refreshWorkspace,
      click: () => emit({ type: 'refresh-root', rootPath: payload.path }),
    })
  }

  if (payload.removableRoot) {
    items.push(
      { type: 'separator' },
      {
        label: s.removeWorkspace(rootTitle),
        click: () => emit({ type: 'remove-root', rootPath: payload.path }),
      },
    )
  } else if (payload.isRoot) {
    items.push(
      { type: 'separator' },
      {
        label: s.changeDefaultFolder,
        click: () => emit({ type: 'change-default-root' }),
      },
    )
  } else {
    items.push(
      { type: 'separator' },
      {
        label: s.deleteItem,
        click: () => emit({ type: 'delete', path: payload.path, isDir: payload.isDir }),
      },
    )
  }

  return items
}

export function buildVaultMenuData(
  roots: readonly FolderRoot[],
  activeRootPath: string | null,
  platform: NodeJS.Platform = process.platform,
  lang: Lang = 'en',
): {
  allLabel: string
  allChecked: boolean
  addLabel: string
  moreTooltip: string
  items: VaultMenuItem[]
} {
  const s = menuStrings(lang)
  const moreTooltip =
    lang === 'zh'
      ? '工作区操作'
      : lang === 'zh-TW'
        ? '工作區操作'
        : lang === 'ja'
          ? 'ワークスペース操作'
          : 'Workspace Actions'
  return {
    allLabel: s.allWorkspaces,
    allChecked: activeRootPath === null,
    addLabel: s.addLocalFolder,
    moreTooltip,
    items: roots.map((root) => ({
      id: root.path,
      rootPath: root.path,
      label: root.name || root.path,
      badge: root.removable ? undefined : s.defaultTag,
      checked: findRootByPath([root], activeRootPath, platform) !== null,
      removable: root.removable,
    })),
  }
}

export function buildVaultMenuTemplate(
  roots: readonly FolderRoot[],
  activeRootPath: string | null,
  emit: (action: SidebarMenuAction) => void,
  platform: NodeJS.Platform = process.platform,
  lang: Lang = 'en',
): MenuItemConstructorOptions[] {
  const s = menuStrings(lang)
  const items: MenuItemConstructorOptions[] = [
    {
      label: s.allWorkspaces,
      type: 'radio',
      checked: activeRootPath === null,
      click: () => emit({ type: 'select-root', rootPath: null }),
    },
  ]

  if (roots.length > 0) {
    items.push({ type: 'separator' })
    for (const root of roots) {
      const base = root.name || root.path
      const label = root.removable ? base : `${base} (${s.defaultTag})`
      const activeMatch = findRootByPath([root], activeRootPath, platform) !== null
      items.push({
        label,
        type: 'radio',
        checked: activeMatch,
        click: () => emit({ type: 'select-root', rootPath: root.path }),
      })
    }
  }

  items.push(
    { type: 'separator' },
    {
      label: s.addLocalFolder,
      click: () => emit({ type: 'add-root' }),
    },
  )

  return items
}

function buildSingleWorkspaceManageItems(
  root: FolderRoot,
  emit: (action: SidebarMenuAction) => void,
  platform: NodeJS.Platform,
  s: SidebarMenuStrings,
  includeSwitch: boolean,
): MenuItemConstructorOptions[] {
  const rootTitle = root.name || root.path
  const items: MenuItemConstructorOptions[] = []
  if (includeSwitch) {
    items.push(
      {
        label: s.switchToWorkspace,
        click: () => emit({ type: 'select-root', rootPath: root.path }),
      },
      { type: 'separator' },
    )
  }
  items.push(
    {
      label: revealLabel(platform, s),
      click: () => emit({ type: 'reveal', path: root.path }),
    },
    {
      label: s.refreshWorkspace,
      click: () => emit({ type: 'refresh-root', rootPath: root.path }),
    },
    {
      label: s.newFolder,
      click: () => emit({ type: 'start-new-folder', dir: root.path }),
    },
    { type: 'separator' },
  )
  if (root.removable) {
    items.push({
      label: s.removeWorkspace(rootTitle),
      click: () => emit({ type: 'remove-root', rootPath: root.path }),
    })
  } else {
    items.push({
      label: s.changeDefaultFolder,
      click: () => emit({ type: 'change-default-root' }),
    })
  }
  return items
}

export function buildVaultContextMenuTemplate(
  roots: readonly FolderRoot[],
  requestedRootPath: string | null,
  activeRootPath: string | null,
  emit: (action: SidebarMenuAction) => void,
  platform: NodeJS.Platform = process.platform,
  lang: Lang = 'en',
): MenuItemConstructorOptions[] {
  const s = menuStrings(lang)
  const targetRoot =
    findRootByPath(roots, requestedRootPath, platform) ??
    findRootByPath(roots, activeRootPath, platform) ??
    (roots.length === 1 ? roots[0] : null)

  if (targetRoot) {
    const rootTitle = targetRoot.name || targetRoot.path
    return [
      { label: s.workspaceHeader(rootTitle), enabled: false },
      { type: 'separator' },
      ...buildSingleWorkspaceManageItems(targetRoot, emit, platform, s, false),
      { type: 'separator' },
      {
        label: s.addLocalFolder,
        click: () => emit({ type: 'add-root' }),
      },
    ]
  }

  const items: MenuItemConstructorOptions[] = [
    { label: s.manageAllHeader(roots.length), enabled: false },
    { type: 'separator' },
  ]
  for (const root of roots) {
    const base = root.name || root.path
    const label = root.removable ? base : `${base} (${s.defaultTag})`
    items.push({
      label,
      submenu: buildSingleWorkspaceManageItems(root, emit, platform, s, true),
    })
  }
  items.push(
    { type: 'separator' },
    {
      label: s.refreshAllWorkspaces,
      click: () => emit({ type: 'refresh-root', rootPath: null }),
    },
    {
      label: s.addLocalFolder,
      click: () => emit({ type: 'add-root' }),
    },
  )
  return items
}

export function buildSortMenuTemplate(
  currentSort: SidebarSortMode,
  emit: (action: SidebarMenuAction) => void,
  lang: Lang = 'en',
): MenuItemConstructorOptions[] {
  const s = menuStrings(lang)
  const options: Array<{ label: string; mode: SidebarSortMode }> = [
    { label: s.sortNameAsc, mode: 'name-asc' },
    { label: s.sortNameDesc, mode: 'name-desc' },
    { label: s.sortMtimeDesc, mode: 'mtime-desc' },
    { label: s.sortMtimeAsc, mode: 'mtime-asc' },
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
  lang: Lang = 'en',
): MenuItemConstructorOptions[] {
  const s = menuStrings(lang)
  const groupItems: MenuItemConstructorOptions[] = [
    {
      label: s.defaultGroup,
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
    { label: s.open, click: () => emit({ type: 'open', path: payload.path }) },
    { label: s.moveToGroup, submenu: groupItems },
    { type: 'separator' },
    {
      label: s.removeBookmark,
      click: () => emit({ type: 'toggle-star', path: payload.path }),
    },
    {
      label: revealLabel(platform, s),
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
    getLang = getUiLang,
    getMenuIcons,
    openNewFilePopup,
    openVaultPopup,
    sidebarSide = () => 'left',
    platform = process.platform,
  } = deps
  const isMac = platform === 'darwin'

  let state: SidebarState = readSidebarState(settingsPath())
  let disposed = false
  let reducedMotion = false
  let resizing = false
  let persistTimer: ReturnType<typeof setTimeout> | null = null
  let dirtyPersist = false

  const flushPersist = (): void => {
    if (persistTimer) {
      clearTimeout(persistTimer)
      persistTimer = null
    }
    if (!dirtyPersist) return
    dirtyPersist = false
    writeSidebarState(settingsPath(), state)
  }

  const schedulePersist = (): void => {
    dirtyPersist = true
    if (persistTimer) clearTimeout(persistTimer)
    persistTimer = setTimeout(() => {
      persistTimer = null
      if (!dirtyPersist) return
      dirtyPersist = false
      writeSidebarState(settingsPath(), state)
    }, PERSIST_DEBOUNCE_MS)
  }

  const motion = createSidebarMotion({
    shellWindow,
    uiScale,
    sidebarSide,
    hasVisibleDocumentView: () => tabManager.hasVisibleDocumentView?.() ?? false,
    getActiveDocumentKind: () => tabManager.getActiveDocumentKind?.() ?? null,
    getActiveDocumentWebContents: () => tabManager.getActiveDocumentWebContents?.() ?? null,
    applyMotionFrame: (insetPx, constantWidthPx) => {
      if (typeof tabManager.applySidebarMotionFrame === 'function') {
        tabManager.applySidebarMotionFrame(insetPx, constantWidthPx)
      } else {
        tabManager.layout()
      }
    },
    commitLayout: () => {
      tabManager.layout()
    },
  })

  const emitMenuAction = (action: SidebarMenuAction): void => {
    if (!shellWindow.isDestroyed()) {
      shellWindow.webContents.send(SIDEBAR_CHANNELS.menuAction, action)
    }
  }

  const updateState = (patch: Partial<SidebarState>): SidebarState => {
    const prev = state
    state = mergeSidebarState(state, patch)
    if (prev.open && !state.open) {
      tabManager.setInputFocusLocked(false)
    }
    const openChanged = prev.open !== state.open
    const widthChanged = prev.width !== state.width

    if (!shellWindow.isDestroyed()) {
      shellWindow.webContents.send(SIDEBAR_CHANNELS.stateChanged, state)
    }

    if (openChanged && !resizing) {
      if (tabManager.hasVisibleDocumentView?.()) {
        motion.transition(state.open, state.width, reducedMotion)
      } else {
        if (motion.isActive()) motion.cancel()
        else tabManager.layout()
      }
    } else if (widthChanged || openChanged) {
      if (motion.isActive()) motion.cancel()
      else tabManager.layout()
    }

    schedulePersist()
    deps.onStateChanged?.(state)
    return state
  }

  const getLeftInsetPx = (): number => {
    if (shellWindow.isDestroyed()) return 0
    const animated = motion.getAnimatedInsetPx()
    if (animated !== null) return animated
    const { width } = shellWindow.getContentBounds()
    return computeSidebarInsetPx(state, uiScale(), width)
  }

  const cancelTransition = (): void => {
    motion.cancel()
  }

  const onTabActivated = (): void => {
    if (motion.isActive()) motion.cancel()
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

  const onMotionTick = (_event: IpcMainEvent, token: unknown): void => {
    if (typeof token === 'number' && Number.isFinite(token)) {
      motion.handleTick(token)
    }
  }
  ipcMain.on(SIDEBAR_CHANNELS.motionTick, onMotionTick)

  const onSetReducedMotion = (_event: IpcMainEvent, value: unknown): void => {
    reducedMotion = value === true
    if (reducedMotion && motion.isActive()) {
      motion.cancel()
    }
  }
  ipcMain.on(SIDEBAR_CHANNELS.setReducedMotion, onSetReducedMotion)

  const onSetResizing = (_event: IpcMainEvent, value: unknown): void => {
    resizing = value === true
    if (resizing && motion.isActive()) {
      motion.cancel()
    }
  }
  ipcMain.on(SIDEBAR_CHANNELS.setResizing, onSetResizing)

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
    const template = buildEntryMenuTemplate(
      payload,
      emitMenuAction,
      platform,
      getLang(),
      getMenuIcons?.(),
    )
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...popupCoordinates(payload.x, payload.y),
    })
  })

  ipcMain.handle(SIDEBAR_CHANNELS.showVaultMenu, (_event, raw: unknown) => {
    if (shellWindow.isDestroyed() || !raw || typeof raw !== 'object') return
    const payload = raw as SidebarVaultMenuPayload
    const coords = popupCoordinates(payload.x, payload.y)
    const roots = getFolderRoots()
    if (openVaultPopup) {
      openVaultPopup({
        roots,
        activeRootPath: state.activeRootPath,
        ...coords,
        emit: emitMenuAction,
        buildContextMenu: (rootPath, onActionDispatched) => {
          const wrappedEmit = (action: SidebarMenuAction) => {
            onActionDispatched()
            emitMenuAction(action)
          }
          return buildVaultContextMenuTemplate(
            getFolderRoots(),
            rootPath,
            rootPath === null ? null : state.activeRootPath,
            wrappedEmit,
            platform,
            getLang(),
          )
        },
      })
      return
    }
    const template = buildVaultMenuTemplate(
      roots,
      state.activeRootPath,
      emitMenuAction,
      platform,
      getLang(),
    )
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...coords,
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
      getLang(),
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
    const coords = popupCoordinates(payload.x, payload.y)
    if (openNewFilePopup) {
      openNewFilePopup({
        dir: payload.dir,
        ...coords,
        emit: emitMenuAction,
      })
      return
    }
    const template = buildNewFileMenuTemplate(
      payload.dir,
      emitMenuAction,
      getLang(),
      getMenuIcons?.(),
    )
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...coords,
    })
  })

  ipcMain.handle(SIDEBAR_CHANNELS.showSortMenu, (_event, raw: unknown) => {
    if (shellWindow.isDestroyed() || !raw || typeof raw !== 'object') return
    const payload = raw as SidebarSortMenuPayload
    const template = buildSortMenuTemplate(state.sortMode, emitMenuAction, getLang())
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
    const template = buildBookmarkMenuTemplate(safePayload, emitMenuAction, platform, getLang())
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...popupCoordinates(payload.x, payload.y),
    })
  })

  const dispose = (): void => {
    if (disposed) return
    disposed = true
    flushPersist()
    motion.dispose()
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
    ipcMain.removeListener(SIDEBAR_CHANNELS.motionTick, onMotionTick)
    ipcMain.removeListener(SIDEBAR_CHANNELS.setReducedMotion, onSetReducedMotion)
    ipcMain.removeListener(SIDEBAR_CHANNELS.setResizing, onSetResizing)
  }

  return {
    getLeftInsetPx,
    getState: () => ({ ...state }),
    updateState,
    cancelTransition,
    onTabActivated,
    flushPersist,
    dispose,
  }
}
