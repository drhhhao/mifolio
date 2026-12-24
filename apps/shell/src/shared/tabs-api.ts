import type { DockZone } from './tab-drag-geometry'

export type TabKind =
  'home' | 'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown' | 'html' | 'whiteboard' | 'help'

/** a tab that holds a document — every kind except the Home screen and the in-app manual */
export type DocumentTabKind = Exclude<TabKind, 'home' | 'help'>

/** one open tab in the top tab strip; Home is always id 'home' and not closable */
export interface TabSummary {
  id: string
  kind: TabKind
  title: string
  closable: boolean
  active: boolean
  /** absolute path behind the tab; absent while the document is untitled */
  filePath?: string
  /** renderer released to free memory; reopens its file when shown */
  dormant?: boolean
  /** excluded from sleeping (tab context menu) */
  pinned?: boolean
}

/**
 * One document open in an editor tab, as reported to the MCP `open_documents`
 * tool. Unlike `TabSummary` this excludes Home and chrome-free Present tabs (no
 * file, nothing an agent could read or close) and carries the unsaved-changes
 * state, which the shell resolves per family.
 */
export interface OpenDocumentTab {
  id: string
  kind: DocumentTabKind
  title: string
  filePath?: string
  active: boolean
  dirty: boolean
}

export interface TabsApi {
  list(): Promise<TabSummary[]>
  activate(id: string): Promise<void>
  close(id: string): Promise<void>
  /**
   * pop up the native "all tabs" list menu at (x, y) in window CSS coordinates.
   * Native because the content area below the strip is a WebContentsView that
   * would cover any DOM dropdown rendered by the shell.
   */
  showMenu(x: number, y: number): Promise<void>
  /**
   * pop up the native "+" new-file menu (new doc/sheet/slides, open local
   * file) at (x, y) in window CSS coordinates. Native for the same reason
   * as showMenu.
   */
  showNewMenu(x: number, y: number): Promise<void>
  /**
   * pop up the native per-tab context menu (Open in New Window / Close) at
   * (x, y) in window CSS coordinates. Native for the same reason as showMenu.
   */
  showTabMenu(id: string, x: number, y: number): Promise<void>
  /** detach a document tab into its own window ("Open in New Window") */
  detach(id: string): Promise<void>
  /**
   * Tear a tab off mid-drag: the tab leaves the strip and its live view lands
   * in a new window placed so that (screenX, screenY) — the pointer — sits in
   * the window's title bar. The window is shown without taking focus so the
   * shell keeps receiving the held pointer's moves. False when the tab cannot
   * be torn off (Home, Present tabs, a tab mid close-prompt).
   */
  tearOff(id: string, screenX: number, screenY: number): Promise<boolean>
  /** move the torn-off window to follow the still-held pointer; `zone` is
   *  where the strip sees the pointer (the window fades as a dock comes into reach) */
  dragTornWindow(screenX: number, screenY: number, zone: DockZone | null): void
  /**
   * the held pointer came back over the strip: put the torn-off tab back at
   * `index` (Home stays pinned at 0) and end the tear-off
   */
  dockTornWindow(index: number): Promise<void>
  /** the pointer was released: the torn-off window becomes a normal detached window */
  endTornDrag(): Promise<void>
  /**
   * A detached window is being dragged natively near or over the strip (or
   * left it: null). `x` is in window CSS coordinates; the strip opens an
   * insertion slot there and answers with reportDockIndex.
   */
  onDockPreview(handler: (preview: DockPreview | null) => void): () => void
  /** the insertion slot the strip computed for the last dock preview */
  reportDockIndex(index: number): void
  /**
   * pop up the application menu (File / Edit / View …) at (x, y). Windows and
   * Linux hide the native menu bar under the tab strip; macOS keeps the
   * system menu bar and never shows the button.
   */
  showAppMenu(x: number, y: number): Promise<void>
  /** native menu of interface-size presets at (x, y) */
  showScaleMenu(x: number, y: number): Promise<void>
  /** move a tab to a new index in the strip; Home stays pinned at index 0 */
  reorder(id: string, toIndex: number): Promise<void>
  /** subscribe to tab list changes (open/close/activate/title updates); returns unsubscribe */
  onChanged(handler: (tabs: TabSummary[]) => void): () => void
  /**
   * fire-and-forget: a pointerdown landed on the shell chrome (tab strip).
   * Document tabs are sibling WebContentsViews that see neither the event nor
   * a focus change, so the shell relays it for them to dismiss popovers.
   */
  notifyChromePressed(): void
  /** the main-process broadcast that notifyChromePressed (and a window drag)
   * triggers; the shell's own popovers subscribe so a title-bar drag — which
   * produces no DOM event — still dismisses them */
  onChromePressed(handler: () => void): () => void
  /** subscribe to main process requesting inline rename of a tab */
  onStartRename?(handler: (id: string) => void): () => void
  /** detached window strip: the one document this window holds (null elsewhere) */
  detachedInfo(): Promise<DetachedStripInfo | null>
  /** detached window strip: the document was renamed, saved as, or hit a conflict */
  onDetachedInfo(handler: (info: DetachedStripInfo) => void): () => void
  /** detached window strip: put the document back into the shell window as a tab */
  dockDetached(): Promise<void>
  /** detached window strip: close the window (asks about unsaved changes) */
  closeDetached(): Promise<void>
}

/** What a detached window's strip shows for its document. */
export interface DetachedStripInfo {
  kind: TabKind
  title: string
  filePath?: string
  /** an external-sync conflict is up for this document */
  conflict: boolean
  /** the window is being dragged near or onto the shell's strip */
  dockArmed?: boolean
}

/** A detached window dragged near (approach zone) or onto the shell's strip. */
export interface DockPreview {
  /** the pointer's x in the shell window (CSS px) */
  x: number
  zone: DockZone
  kind: TabKind
  title: string
}

export const TABS_CHANNELS = {
  list: 'tabs:list',
  activate: 'tabs:activate',
  close: 'tabs:close',
  showMenu: 'tabs:show-menu',
  showNewMenu: 'tabs:show-new-menu',
  showTabMenu: 'tabs:show-tab-menu',
  detach: 'tabs:detach',
  tearOff: 'tabs:tear-off',
  dragTornWindow: 'tabs:drag-torn-window',
  dockTornWindow: 'tabs:dock-torn-window',
  endTornDrag: 'tabs:end-torn-drag',
  dockPreview: 'tabs:dock-preview',
  dockIndex: 'tabs:dock-index',
  showAppMenu: 'tabs:show-app-menu',
  showScaleMenu: 'tabs:show-scale-menu',
  reorder: 'tabs:reorder',
  changed: 'tabs:changed',
  chromePressed: 'tabs:chrome-pressed',
  startRename: 'tabs:start-rename',
  detachedInfo: 'tabs:detached-info',
  detachedInfoChanged: 'tabs:detached-info-changed',
  dockDetached: 'tabs:dock-detached',
  closeDetached: 'tabs:close-detached',
} as const
