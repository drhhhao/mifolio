/**
 * Shared contract, geometry constants, and pure layout helpers for the
 * persistent Obsidian-style workspace sidebar in apps/shell.
 */

export const RIBBON_WIDTH_PX = 44
export const SIDEBAR_DEFAULT_WIDTH_PX = 260
export const SIDEBAR_MIN_WIDTH_PX = 200
export const SIDEBAR_MAX_WIDTH_PX = 480
export const SIDEBAR_EXPAND_MS = 240
export const SIDEBAR_COLLAPSE_MS = 200
export const SIDEBAR_TRANSITION_MS = SIDEBAR_EXPAND_MS
export const SIDEBAR_EASING = 'cubic-bezier(0.22, 1, 0.36, 1)'

export function sidebarTransitionDurationMs(open: boolean): number {
  return open ? SIDEBAR_EXPAND_MS : SIDEBAR_COLLAPSE_MS
}

export type SidebarPanel = 'files' | 'search' | 'bookmarks' | 'quick'

export type SidebarSortMode = 'name-asc' | 'name-desc' | 'mtime-desc' | 'mtime-asc'

export interface SidebarState {
  /** Whether the 200-480px panel next to the 44px ribbon is expanded. */
  open: boolean
  /** Width of the panel alone (excluding the 44px ribbon), in unscaled CSS px. */
  width: number
  /** Active view rendered inside the sidebar panel. */
  activePanel: SidebarPanel
  /** Selected vault root path, or null to show all mounted workspaces. */
  activeRootPath: string | null
  /** File tree sort order. */
  sortMode: SidebarSortMode
}

export const DEFAULT_SIDEBAR_STATE: SidebarState = {
  open: true,
  width: SIDEBAR_DEFAULT_WIDTH_PX,
  activePanel: 'files',
  activeRootPath: null,
  sortMode: 'name-asc',
}

export function clampSidebarWidth(width: number): number {
  if (!Number.isFinite(width)) return SIDEBAR_DEFAULT_WIDTH_PX
  return Math.round(Math.min(SIDEBAR_MAX_WIDTH_PX, Math.max(SIDEBAR_MIN_WIDTH_PX, width)))
}

/**
 * Total unscaled CSS pixels occupied on the left edge of the shell window by
 * the persistent workspace chrome (44px ribbon + optional panel width).
 */
export function computeSidebarTotalWidth(state: Pick<SidebarState, 'open' | 'width'>): number {
  return RIBBON_WIDTH_PX + (state.open ? clampSidebarWidth(state.width) : 0)
}

/**
 * Physical left inset in BrowserWindow content pixels at the given UI scale.
 */
export function computeSidebarInsetPx(
  state: Pick<SidebarState, 'open' | 'width'>,
  uiScale: number,
  maxWindowWidth?: number,
): number {
  const safeScale = Number.isFinite(uiScale) && uiScale > 0 ? uiScale : 1
  const raw = Math.round(computeSidebarTotalWidth(state) * safeScale)
  if (typeof maxWindowWidth === 'number' && maxWindowWidth > 0) {
    // Never leave the active document WebContentsView narrower than 240px.
    const maxInset = Math.max(Math.round(RIBBON_WIDTH_PX * safeScale), maxWindowWidth - 240)
    return Math.min(raw, maxInset)
  }
  return raw
}

export function sanitizeSidebarState(raw: unknown): SidebarState {
  if (!raw || typeof raw !== 'object') return { ...DEFAULT_SIDEBAR_STATE }
  const obj = raw as Record<string, unknown>
  const panel = obj.activePanel
  const activePanel: SidebarPanel =
    panel === 'files' || panel === 'search' || panel === 'bookmarks' ? panel : 'files'
  const sort = obj.sortMode
  const sortMode: SidebarSortMode =
    sort === 'name-asc' || sort === 'name-desc' || sort === 'mtime-desc' || sort === 'mtime-asc'
      ? sort
      : 'name-asc'
  return {
    open: typeof obj.open === 'boolean' ? obj.open : DEFAULT_SIDEBAR_STATE.open,
    width:
      typeof obj.width === 'number' ? clampSidebarWidth(obj.width) : DEFAULT_SIDEBAR_STATE.width,
    activePanel,
    activeRootPath:
      typeof obj.activeRootPath === 'string' && obj.activeRootPath.length > 0
        ? obj.activeRootPath
        : null,
    sortMode,
  }
}

export type SidebarMenuAction =
  | { type: 'open'; path: string }
  | { type: 'open-new-window'; path: string }
  | { type: 'toggle-star'; path: string }
  | { type: 'start-rename'; path: string; isDir: boolean }
  | { type: 'start-new-folder'; dir: string }
  | {
      type: 'new-file'
      dir: string
      kind: 'markdown' | 'docs' | 'sheets' | 'slides' | 'html' | 'whiteboard'
    }
  | { type: 'duplicate'; path: string }
  | { type: 'reveal'; path: string }
  | { type: 'delete'; path: string; isDir: boolean }
  | { type: 'select-root'; rootPath: string | null }
  | { type: 'add-root' }
  | { type: 'remove-root'; rootPath: string }
  | { type: 'change-default-root' }
  | { type: 'refresh-root'; rootPath: string | null }
  | { type: 'set-sort'; sortMode: SidebarSortMode }
  | { type: 'bookmark-move-group'; path: string; group: string | null }

export interface SidebarEntryMenuPayload {
  path: string
  name: string
  isDir: boolean
  starred: boolean
  isRoot?: boolean
  removableRoot?: boolean
  x: number
  y: number
}

export interface SidebarVaultMenuPayload {
  x: number
  y: number
}

export interface SidebarVaultContextMenuPayload {
  rootPath: string | null
  x: number
  y: number
}

export interface SidebarNewFileMenuPayload {
  dir: string
  x: number
  y: number
}

export interface SidebarSortMenuPayload {
  x: number
  y: number
}

export interface SidebarBookmarkMenuPayload {
  path: string
  groups: string[]
  currentGroup?: string
  x: number
  y: number
}

export type SidebarShortcutCommand = 'toggle-sidebar' | 'focus-search' | 'open-quick-switcher'

export interface SidebarMotionPayload {
  token: number
}

export interface SidebarApi {
  getState(): Promise<SidebarState>
  updateState(patch: Partial<SidebarState>): Promise<SidebarState>
  onStateChanged(handler: (state: SidebarState) => void): () => void
  onShortcut(handler: (cmd: SidebarShortcutCommand) => void): () => void
  onMenuAction(handler: (action: SidebarMenuAction) => void): () => void
  showEntryMenu(payload: SidebarEntryMenuPayload): Promise<void>
  showVaultMenu(payload: SidebarVaultMenuPayload): Promise<void>
  showVaultContextMenu(payload: SidebarVaultContextMenuPayload): Promise<void>
  showNewFileMenu(payload: SidebarNewFileMenuPayload): Promise<void>
  showSortMenu(payload: SidebarSortMenuPayload): Promise<void>
  showBookmarkMenu(payload: SidebarBookmarkMenuPayload): Promise<void>
  openSettings(): Promise<void>
  openHome(): Promise<void>
  openInNewWindow(filePath: string): Promise<void>
  setInputFocusLock(locked: boolean): void
  onMotionStart?(handler: (payload: SidebarMotionPayload) => void): () => void
  sendMotionTick?(token: number): void
  onMotionStop?(handler: (payload: SidebarMotionPayload) => void): () => void
  setReducedMotion?(reduced: boolean): void
  setResizing?(resizing: boolean): void
}

export const SIDEBAR_CHANNELS = {
  getState: 'sidebar:get-state',
  updateState: 'sidebar:update-state',
  stateChanged: 'sidebar:state-changed',
  shortcut: 'sidebar:shortcut',
  menuAction: 'sidebar:menu-action',
  showEntryMenu: 'sidebar:show-entry-menu',
  showVaultMenu: 'sidebar:show-vault-menu',
  showVaultContextMenu: 'sidebar:show-vault-context-menu',
  showNewFileMenu: 'sidebar:show-new-file-menu',
  showSortMenu: 'sidebar:show-sort-menu',
  showBookmarkMenu: 'sidebar:show-bookmark-menu',
  openSettings: 'sidebar:open-settings',
  openHome: 'sidebar:open-home',
  openInNewWindow: 'sidebar:open-in-new-window',
  setInputFocusLock: 'sidebar:set-input-focus-lock',
  motionStart: 'sidebar:motion-start',
  motionTick: 'sidebar:motion-tick',
  motionStop: 'sidebar:motion-stop',
  setReducedMotion: 'sidebar:set-reduced-motion',
  setResizing: 'sidebar:set-resizing',
} as const
