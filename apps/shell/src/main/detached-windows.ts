import { basename } from 'node:path'
import { BrowserWindow, screen } from 'electron'
import type {
  BrowserWindowConstructorOptions,
  Rectangle,
  WebContents,
  WebContentsView,
} from 'electron'
import { createI18n, getUiLang } from '@mifolio/i18n'

import {
  docsQueryDirty,
  requestDocsClose,
  setActiveDocsResolver,
  teardownDocsRenderer,
} from '../../../docs/src/main/docs-main'
import {
  requestSheetsClose,
  resetSheetsShuttingDown,
  setActiveSheetsWebContents,
  sheetsPendingEditCount,
} from '../../../sheets/src/main/sheets-main'
import {
  requestSlidesClose,
  setActiveSlidesWebContents,
  slidesIsDirty,
} from '../../../slides/src/main/slides-main'
import { pdfIsDirty, requestPdfClose } from '../../../pdf/src/main/pdf-main'
import { markdownIsDirty, requestMarkdownClose } from '../../../markdown/src/main/markdown-main'
import {
  whiteboardIsDirty,
  requestWhiteboardClose,
} from '../../../whiteboard/src/main/whiteboard-main'
import { htmlIsDirty, requestHtmlClose } from '../../../html/src/main/html-main'
import { fileTitle } from './app-routing'
import { canonicalPath } from './tab-manager'
import type { DetachedTab } from './tab-manager'
import { shellQuitTracker } from './window-close-guard'
import {
  TABS_CHANNELS,
  type DetachedStripInfo,
  type DockPreview,
  type OpenDocumentTab,
  type TabKind,
} from '../shared/tabs-api'
import { EXTERNAL_SYNC_CHANNELS, type ActiveExternalSyncBanner } from '../shared/external-sync-api'
import {
  DOCK_BAND_SLACK,
  DOCK_DWELL_MS,
  dockBand,
  dockZoneAt,
  type DockZone,
  isSettledRect,
  pointInRect,
} from '../shared/tab-drag-geometry'

/**
 * Detached editor windows: a tab's live WebContentsView reparented into its
 * own BrowserWindow, so the document — including unsaved edits — moves
 * without a reload. Three ways in, two ways out:
 *
 *   in:  "Open in New Window" on a tab; dragging a tab off the strip
 *        (tear-off: the new window follows the still-held pointer);
 *   out: closing the window (own unsaved-changes guard); dragging the
 *        window's title bar over the shell's tab strip, which docks the
 *        document back as a tab (also mid tear-off, when the held pointer
 *        returns to the strip).
 *
 * The window uses the native frame (the shell's tab strip is the drag surface
 * in tab mode; a detached window has none), and the focused window claims the
 * process-global menu/active-editor targets — the shell's tab manager takes
 * them back on its own window's focus (refreshActiveTargets).
 */
interface DetachedRecord {
  window: BrowserWindow
  view: WebContentsView
  kind: TabKind
  filePath?: string
  /** tear the window down with no save prompt (agent/MCP close) */
  closeWithoutPrompt: () => void
  /** the view left for the shell strip: the pending destroy must not touch it */
  released: boolean
  /** where the pointer is relative to the shell strip while the window is
   *  dragged: on the strip (a release docks), approaching it, or neither */
  dockZone: DockZone | null
  /** dwell timer: docks once the cursor has rested over the strip (macOS/Linux) */
  dockTimer: ReturnType<typeof setTimeout> | null
  /** steps the window's fade while a dock comes into reach */
  fadeTimer: ReturnType<typeof setInterval> | null
  /** Windows: where the user's drag of this window started; null while the
   *  window is not being dragged by hand */
  dragFrom: [number, number] | null
  /** base title before any external-sync conflict prefix */
  baseTitle: string
  /** active external-sync conflict banner state for this detached window */
  syncBanner: ActiveExternalSyncBanner | null
  /** top pixel inset reserved when a conflict banner is active */
  syncBannerHeightPx: number
  /** relayout helper bound to this window */
  layoutView: () => void
}

/** keyed by the view's webContents id — the same key the app modules use */
const detached = new Map<number, DetachedRecord>()

/** tab-style ids for the control host / MCP: `detached:<webContents id>` */
const ID_PREFIX = 'detached:'

let onChanged: () => void = () => {}
let onClosedTab: ((detachedTabId: string) => void) | null = null

/** fires whenever a detached window opens, closes, or changes file (open-documents publishing) */
export function setDetachedChangedListener(listener: () => void): void {
  onChanged = listener
}

/** fires when a detached window closes or docks so external-sync can drop its state */
export function setDetachedClosedListener(
  listener: ((detachedTabId: string) => void) | null,
): void {
  onClosedTab = listener
}

/**
 * The shell side of docking, registered by the shell window: where its strip
 * is on screen, how to show the insertion indicator, and how to take a
 * document back. Null while there is no shell window to dock into.
 */
export interface DockHost {
  /** screen rect the cursor must hover to dock; null when the shell is gone or hidden */
  band: () => Rectangle | null
  /** show (pointer at window-CSS x, in which zone, for which document) or
   *  clear (null) the strip's dock feedback */
  preview: (preview: DockPreview | null) => void
  /** put the document back into the strip (at the slot the strip last reported) */
  dock: (tab: DetachedTab) => void
}
let dockHost: DockHost | null = null
export function setDockHost(host: DockHost | null): void {
  dockHost = host
}

/**
 * The window chrome a detached window draws itself, registered by the shell:
 * the same tab strip as the shell window (its renderer in detached mode) over
 * the editor view, with the caption buttons overlaid as in the shell window.
 * Unset (unit tests), the window keeps the native frame.
 */
export interface DetachedChrome {
  /** frame options: hidden title bar + caption overlay (or hiddenInset), the strip's preload */
  windowOptions: () => BrowserWindowConstructorOptions
  /** load the strip page into the window's own webContents */
  load: (win: BrowserWindow) => void
  /** height of the strip in window DIPs (it follows the interface scale) */
  stripHeight: () => number
  /** re-apply the caption overlay after a theme or interface-scale change */
  refresh: (win: BrowserWindow) => void
}
let chrome: DetachedChrome | null = null
export function setDetachedChrome(next: DetachedChrome | null): void {
  chrome = next
}

/** what the detached window's strip shows for its one document */
function stripInfoOf(rec: DetachedRecord): DetachedStripInfo {
  return {
    kind: rec.kind,
    title: rec.baseTitle || (rec.filePath ? basename(rec.filePath) : ''),
    ...(rec.filePath ? { filePath: rec.filePath } : {}),
    conflict: rec.syncBanner !== null,
    dockArmed: rec.dockZone !== null,
  }
}

/** tell the window's own strip what it shows */
function sendStripInfo(rec: DetachedRecord): void {
  if (!chrome || rec.window.isDestroyed()) return
  const wc = rec.window.webContents
  if (wc && !wc.isDestroyed()) wc.send(TABS_CHANNELS.detachedInfoChanged, stripInfoOf(rec))
}

/** set the window title and tell the strip (the strip draws the plain title) */
function setRecordTitle(rec: DetachedRecord, title: string): void {
  if (rec.window.isDestroyed()) return
  rec.window.setTitle(title)
  sendStripInfo(rec)
}

/** the detached record whose strip is this webContents (the window's own page) */
function recordOfStrip(sender: WebContents): DetachedRecord | undefined {
  for (const rec of detached.values())
    if (!rec.released && !rec.window.isDestroyed() && rec.window.webContents === sender) return rec
  return undefined
}

/** the strip asks what it shows; null when the sender is no detached window */
export function detachedStripInfo(sender: WebContents): DetachedStripInfo | null {
  const rec = recordOfStrip(sender)
  return rec ? stripInfoOf(rec) : null
}

/** the strip's "back to the main window" button: dock without a drag */
export function dockDetachedFromStrip(sender: WebContents): boolean {
  const rec = recordOfStrip(sender)
  if (!rec || !dockHost) return false
  // the strip asking is this window's own page: let its IPC call return
  // before the window (and the page) goes away
  setTimeout(() => {
    if (!rec.released && !rec.window.isDestroyed()) dockDetachedWindow(rec)
  }, 0)
  return true
}

/** the strip tab's close button: the window's own close path (unsaved-changes prompt) */
export function closeDetachedFromStrip(sender: WebContents): boolean {
  const rec = recordOfStrip(sender)
  if (!rec) return false
  rec.window.close()
  return true
}

/** theme / interface scale changed: caption overlay colors and the strip's height */
export function refreshDetachedChrome(): void {
  if (!chrome) return
  for (const rec of detached.values()) {
    if (rec.released || rec.window.isDestroyed()) continue
    chrome.refresh(rec.window)
    rec.layoutView()
  }
}

/** the one window mid tear-off: created under the held pointer, following it */
let torn: {
  rec: DetachedRecord
  grabDx: number
  grabDy: number
  /** the size the window was torn off at, re-applied on every steer */
  width: number
  height: number
} | null = null

function recordById(id: string): DetachedRecord | undefined {
  if (!id.startsWith(ID_PREFIX)) return undefined
  const rec = detached.get(Number(id.slice(ID_PREFIX.length)))
  return rec && !rec.window.isDestroyed() ? rec : undefined
}

/** True when E2E runs request invisible, non-focus-stealing windows. */
function isSilentE2e(): boolean {
  return process.env.MIFOLIO_E2E === '1' && process.env.MIFOLIO_E2E_SILENT === '1'
}

function bringToFront(win: BrowserWindow): void {
  if (isSilentE2e()) return
  if (win.isMinimized()) win.restore()
  win.show()
  win.focus()
}

const DEFAULT_SIZE: Record<string, { width: number; height: number }> = {
  docs: { width: 1360, height: 900 },
  sheets: { width: 1440, height: 900 },
  slides: { width: 1440, height: 900 },
  pdf: { width: 1200, height: 900 },
  markdown: { width: 1200, height: 850 },
  html: { width: 1200, height: 850 },
  whiteboard: { width: 1200, height: 850 },
}

/** where the pointer sits inside a freshly torn-off window's title bar */
const TEAR_GRAB = { dx: 120, dy: 14 }

export function isDetachedEditorWindow(win: BrowserWindow): boolean {
  for (const rec of detached.values()) if (rec.window === win) return true
  return false
}

/** focus the detached window editing this file, for open-path dedup (Home, recents, CLI) */
export function focusDetachedByPath(path: string): boolean {
  const wanted = canonicalPath(path)
  for (const rec of detached.values()) {
    if (rec.filePath && canonicalPath(rec.filePath) === wanted && !rec.window.isDestroyed()) {
      bringToFront(rec.window)
      return true
    }
  }
  return false
}

/** control-host lookup: a detached editor answers like a tab, with a `detached:` id */
export function findDetachedTabByPath(
  path: string,
): { id: string; kind: TabKind; webContents: WebContents } | undefined {
  const wanted = canonicalPath(path)
  for (const [wcId, rec] of detached) {
    if (rec.filePath && canonicalPath(rec.filePath) === wanted && !rec.window.isDestroyed()) {
      return { id: ID_PREFIX + wcId, kind: rec.kind, webContents: rec.view.webContents }
    }
  }
  return undefined
}

/** lookup a detached editor by its hosted view's webContents id (external-sync & sync-scroll) */
export function findByWebContentsId(wcId: number):
  | {
      id: string
      kind: TabKind
      filePath?: string
      webContents: WebContents
      window: BrowserWindow
    }
  | undefined {
  const rec = detached.get(wcId)
  if (!rec || rec.released || rec.window.isDestroyed()) return undefined
  return {
    id: ID_PREFIX + wcId,
    kind: rec.kind,
    ...(rec.filePath ? { filePath: rec.filePath } : {}),
    webContents: rec.view.webContents,
    window: rec.window,
  }
}

/** all live detached tab ids (`detached:<wcId>`), for external-sync pruning checks */
export function listDetachedIds(): string[] {
  const ids: string[] = []
  for (const [wcId, rec] of detached) {
    if (!rec.released && !rec.window.isDestroyed()) ids.push(ID_PREFIX + wcId)
  }
  return ids
}

const tDetachedBanner = createI18n({
  zh: { deleted: '[磁盘文件已删除] ', modified: '[文件已被外部修改] ' },
  en: { deleted: '[Deleted on disk] ', modified: '[Modified externally] ' },
  vi: { deleted: '[Đã xóa trên đĩa] ', modified: '[Đã sửa bên ngoài] ' },
  tr: { deleted: '[Diskten silindi] ', modified: '[Dışarıdan değiştirildi] ' },
  hu: { deleted: '[Törölve a lemezről] ', modified: '[Külsőleg módosítva] ' },
  ja: { deleted: '[ディスクから削除] ', modified: '[外部で変更済み] ' },
  ko: { deleted: '[디스크에서 삭제됨] ', modified: '[외부에서 수정됨] ' },
  fr: { deleted: '[Supprimé du disque] ', modified: '[Modifié à l’extérieur] ' },
  de: { deleted: '[Vom Datenträger gelöscht] ', modified: '[Extern geändert] ' },
  es: { deleted: '[Eliminado del disco] ', modified: '[Modificado externamente] ' },
  th: { deleted: '[ถูกลบจากดิสก์] ', modified: '[ถูกแก้ไขจากภายนอก] ' },
  id: { deleted: '[Dihapus dari disk] ', modified: '[Diubah secara eksternal] ' },
  ru: { deleted: '[Удалено с диска] ', modified: '[Изменено извне] ' },
  ar: { deleted: '[محذوف من القرص] ', modified: '[تم تعديله خارجيًا] ' },
  pt: { deleted: '[Excluído do disco] ', modified: '[Modificado externamente] ' },
  it: { deleted: '[Eliminato dal disco] ', modified: '[Modificato esternamente] ' },
  pl: { deleted: '[Usunięto z dysku] ', modified: '[Zmieniono zewnętrznie] ' },
  cs: { deleted: '[Smazáno z disku] ', modified: '[Upraveno externě] ' },
  nl: { deleted: '[Verwijderd van schijf] ', modified: '[Extern gewijzigd] ' },
  ms: { deleted: '[Dipadam daripada cakera] ', modified: '[Diubah secara luaran] ' },
  he: { deleted: '[נמחק מהדיסק] ', modified: '[שונה חיצונית] ' },
  hi: { deleted: '[डिस्क से हटाया गया] ', modified: '[बाहर से संशोधित] ' },
  'zh-TW': { deleted: '[磁碟檔案已刪除] ', modified: '[檔案已被外部修改] ' },
})

/** Localized window-title prefix for an external-sync conflict on a detached window. */
export function detachedSyncTitlePrefix(
  status: ActiveExternalSyncBanner['status'] | undefined,
  lang = getUiLang(),
): string {
  if (status === 'deleted') return tDetachedBanner(lang, 'deleted')
  if (status === 'conflict') return tDetachedBanner(lang, 'modified')
  return ''
}

/** surface or clear an external-sync conflict banner on a detached editor window */
export function setDetachedSyncBanner(
  wcId: number,
  banner: ActiveExternalSyncBanner | null,
  heightPx = 0,
): boolean {
  const rec = detached.get(wcId)
  if (!rec || rec.released || rec.window.isDestroyed()) return false
  rec.syncBanner = banner
  rec.syncBannerHeightPx = banner ? Math.max(0, Math.round(heightPx)) : 0
  const prefix = detachedSyncTitlePrefix(banner?.status)
  setRecordTitle(rec, prefix ? `${prefix}${rec.baseTitle}` : rec.baseTitle)
  rec.layoutView()
  const wc = rec.view.webContents as WebContents & {
    send?: (ch: string, ...args: unknown[]) => void
  }
  if (!wc.isDestroyed() && typeof wc.send === 'function') {
    wc.send(EXTERNAL_SYNC_CHANNELS.snapshotChanged, {
      activeBanner: banner,
      pulses: banner
        ? [{ filePath: banner.filePath, updatedAt: banner.updatedAt, state: 'conflict' as const }]
        : [],
      conflictTabIds: banner ? [banner.tabId] : [],
      recentlyReloadedTabIds: [],
    })
  }
  return true
}

/** active external-sync banner currently attached to a detached window (for inspection/tests) */
export function detachedSyncBannerFor(wcId: number): ActiveExternalSyncBanner | null {
  return detached.get(wcId)?.syncBanner ?? null
}

/** the detached window hosting this webContents (dialog parenting: fromWebContents
 *  cannot resolve a WebContentsView's host) */
export function detachedFileForWebContents(wcId: number): string | undefined {
  return detached.get(wcId)?.filePath
}

export function describeDetachedWebContents(
  wcId: number,
): { kind: TabKind; title: string; filePath?: string } | null {
  const rec = detached.get(wcId)
  if (!rec || rec.released || rec.window.isDestroyed()) return null
  return {
    kind: rec.kind,
    title: rec.window.getTitle(),
    ...(rec.filePath ? { filePath: rec.filePath } : {}),
  }
}

export function closeDetachedForWebContents(wcId: number): boolean {
  return closeDetachedWithoutPrompt(ID_PREFIX + wcId)
}

export function detachedWindowForWebContents(wcId: number): BrowserWindow | undefined {
  const rec = detached.get(wcId)
  return rec && !rec.window.isDestroyed() ? rec.window : undefined
}

export function detachedWindowsOf(kind: TabKind): BrowserWindow[] {
  const out: BrowserWindow[] = []
  for (const rec of detached.values())
    if (rec.kind === kind && !rec.released && !rec.window.isDestroyed()) out.push(rec.window)
  return out
}

/** the detached windows of a kind as window-switching sees them, oldest first */
export function detachedTabsOf(kind: TabKind): { id: string; title: string; focused: boolean }[] {
  const out: { id: string; title: string; focused: boolean }[] = []
  for (const [wcId, rec] of detached) {
    if (rec.kind !== kind || rec.released || rec.window.isDestroyed()) continue
    out.push({
      id: ID_PREFIX + wcId,
      title: rec.window.getTitle(),
      focused: rec.window.isFocused(),
    })
  }
  return out
}

/** takes the documents out of every detached window of a kind, closing the windows, for the shell to make tabs of */
export function releaseDetachedOf(kind: TabKind): DetachedTab[] {
  const out: DetachedTab[] = []
  for (const rec of [...detached.values()]) {
    if (rec.kind !== kind || rec.released || rec.window.isDestroyed() || torn?.rec === rec) continue
    out.push(releaseDetached(rec))
  }
  return out
}

let dockingHeldUntil = 0

/** a window moved by the app must not dock when it lands under the pointer */
export function holdDocking(ms = 1500): void {
  dockingHeldUntil = Date.now() + ms
}

/** editor kind of the focused detached window, if a detached window has focus */
export function focusedDetachedKind(): TabKind | undefined {
  return focusedDetachedTab()?.kind
}

/** the focused detached window's document, in the shape the menu targets use
 *  (pdf / markdown / html menus resolve their target through the shell) */
export function focusedDetachedTab():
  | {
      id: string
      kind: TabKind
      webContents: WebContents
      filePath?: string
      window: BrowserWindow
    }
  | undefined {
  for (const [wcId, rec] of detached) {
    if (!rec.window.isDestroyed() && rec.window.isFocused()) {
      return {
        id: ID_PREFIX + wcId,
        kind: rec.kind,
        webContents: rec.view.webContents,
        ...(rec.filePath ? { filePath: rec.filePath } : {}),
        window: rec.window,
      }
    }
  }
  return undefined
}

export function isDetachedTabId(id: string): boolean {
  return recordById(id) !== undefined
}

/** bring a detached editor forward; false when the id is not a detached window */
export function activateDetached(id: string): boolean {
  const rec = recordById(id)
  if (!rec) return false
  bringToFront(rec.window)
  return true
}

export function detachedWebContentsFor(id: string): WebContents | undefined {
  return recordById(id)?.view.webContents
}

export function closeDetachedWithoutPrompt(id: string): boolean {
  const rec = recordById(id)
  if (!rec) return false
  rec.closeWithoutPrompt()
  return true
}

/** unsaved-changes state of one detached document, whichever family owns it */
async function detachedIsDirty(rec: DetachedRecord): Promise<boolean> {
  const wc = rec.view.webContents
  if (wc.isDestroyed()) return false
  switch (rec.kind) {
    case 'sheets':
      return sheetsPendingEditCount(wc.id) > 0
    case 'docs':
      return docsQueryDirty(wc)
    case 'slides':
      return slidesIsDirty(wc.id)
    case 'pdf':
      return pdfIsDirty(wc.id)
    case 'markdown':
      return markdownIsDirty(wc.id)
    case 'html':
      return htmlIsDirty(wc.id)
    case 'whiteboard':
      return whiteboardIsDirty(wc.id)
    default:
      return false
  }
}

/** run the family's save/don't-save/cancel prompt when the document is dirty;
 *  true when the window may close (same helpers as the tab close path) */
async function confirmDetachedClose(rec: DetachedRecord): Promise<boolean> {
  if (!(await detachedIsDirty(rec))) return true
  const wc = rec.view.webContents
  const win = rec.window
  switch (rec.kind) {
    case 'sheets':
      return requestSheetsClose(wc, win)
    case 'docs':
      return requestDocsClose(wc, win)
    case 'slides':
      return requestSlidesClose(wc, win)
    case 'pdf':
      return requestPdfClose(wc, win)
    case 'markdown':
      return requestMarkdownClose(wc, win)
    case 'html':
      return requestHtmlClose(wc, win)
    case 'whiteboard':
      return requestWhiteboardClose(wc, win)
    default:
      return true
  }
}

/** the detached editors in the same shape as TabManager.openDocuments (agent/MCP targets) */
export async function detachedOpenDocuments(): Promise<OpenDocumentTab[]> {
  const out: OpenDocumentTab[] = []
  for (const [wcId, rec] of detached) {
    if (rec.window.isDestroyed()) continue
    const dirty = await detachedIsDirty(rec)
    // the dirty query yielded: the window may have closed meanwhile
    if (rec.window.isDestroyed()) continue
    out.push({
      id: ID_PREFIX + wcId,
      kind: rec.kind as OpenDocumentTab['kind'],
      title: rec.window.getTitle(),
      ...(rec.filePath ? { filePath: rec.filePath } : {}),
      active: rec.window.isFocused(),
      dirty,
    })
  }
  return out
}

/** Save As / open-in-place landed on a new path — keep the window title and
 *  the dedup registry in sync (same contract as TabManager.setTabFileFor). */
export function detachedSetFileFor(webContentsId: number, filePath: string): void {
  const rec = detached.get(webContentsId)
  if (!rec) return
  rec.filePath = filePath
  rec.baseTitle = basename(filePath)
  setRecordTitle(rec, rec.baseTitle)
  onChanged()
}

/** an untitled document named itself before its first save (html: from the first AI request) */
export function detachedSetTitleFor(webContentsId: number, title: string): void {
  const rec = detached.get(webContentsId)
  if (!rec || rec.filePath || rec.window.isDestroyed()) return
  rec.baseTitle = title
  setRecordTitle(rec, title)
}

/** a rename on disk (Home list) — follow it, same contract as renameTabFile */
export function detachedRenameFile(
  oldPath: string,
  newPath: string,
): { kind: TabKind; webContents: WebContents } | undefined {
  const wanted = canonicalPath(oldPath)
  for (const rec of detached.values()) {
    if (rec.filePath && canonicalPath(rec.filePath) === wanted) {
      rec.filePath = newPath
      rec.baseTitle = fileTitle(newPath)
      setRecordTitle(rec, rec.baseTitle)
      onChanged()
      return { kind: rec.kind, webContents: rec.view.webContents }
    }
  }
  return undefined
}

/** every detached window's open file (agent/MCP open-documents publishing) */
export function detachedFilePaths(): string[] {
  const paths: string[] = []
  for (const rec of detached.values())
    if (rec.filePath && !rec.window.isDestroyed()) paths.push(rec.filePath)
  return paths
}

function clearDockTimer(rec: DetachedRecord): void {
  if (rec.dockTimer) clearTimeout(rec.dockTimer)
  rec.dockTimer = null
}

/** how see-through a dragged window is in each dock zone: a hint on the
 *  approach, a faint ghost over the strip — the strip shows its tab there,
 *  and the window would otherwise cover exactly that */
const DOCK_OPACITY: Record<DockZone, number> = { near: 0.85, on: 0.12 }
/** the fade into a zone, in steps (out of one it is immediate) */
const DOCK_FADE_STEPS = 3
const DOCK_FADE_STEP_MS = 30
/** macOS/Linux report no drag release: approach feedback left this long
 *  without a move is taken as a release away from the strip */
const DOCK_NEAR_IDLE_MS = 700

/**
 * Show the dock feedback for `zone` (null: none) on the dragged window: it
 * fades — stepwise on the way down, at once on the way back so it is never
 * lost — and its own strip outlines its tab while a dock is in reach.
 */
function applyDockLook(rec: DetachedRecord, zone: DockZone | null): void {
  if (rec.dockZone === zone) return
  const armedChanged = (rec.dockZone === null) !== (zone === null)
  rec.dockZone = zone
  if (rec.fadeTimer) clearInterval(rec.fadeTimer)
  rec.fadeTimer = null
  const win = rec.window
  if (win.isDestroyed()) return
  const target = zone ? DOCK_OPACITY[zone] : 1
  const from = win.getOpacity()
  if (target >= from) win.setOpacity(target)
  else {
    let step = 0
    const tick = (): void => {
      step += 1
      if (win.isDestroyed() || step >= DOCK_FADE_STEPS) {
        if (rec.fadeTimer) clearInterval(rec.fadeTimer)
        rec.fadeTimer = null
      }
      if (!win.isDestroyed()) win.setOpacity(from + ((target - from) * step) / DOCK_FADE_STEPS)
    }
    tick()
    if (step < DOCK_FADE_STEPS) rec.fadeTimer = setInterval(tick, DOCK_FADE_STEP_MS)
  }
  if (armedChanged) sendStripInfo(rec)
}

function clearDockHover(rec: DetachedRecord): void {
  clearDockTimer(rec)
  if (rec.dockZone === null) return
  applyDockLook(rec, null)
  if (torn?.rec !== rec) dockHost?.preview(null)
}

/**
 * Lift the document out of its window without closing the renderer: the view
 * is unparented and the window destroyed (no close prompt — nothing is being
 * discarded). The caller re-homes the view.
 */
function releaseDetached(rec: DetachedRecord): DetachedTab {
  const { window: win, view, kind, filePath } = rec
  clearDockHover(rec)
  rec.released = true
  if (torn?.rec === rec) torn = null
  const title = rec.baseTitle || (filePath ? basename(filePath) : '')
  const detachedId = ID_PREFIX + view.webContents.id
  detached.delete(view.webContents.id)
  if (!win.isDestroyed()) {
    win.contentView.removeChildView(view)
    win.destroy()
  }
  onClosedTab?.(detachedId)
  onChanged()
  return { view, kind, title, filePath }
}

function dockDetachedWindow(rec: DetachedRecord): void {
  const host = dockHost
  if (!host || rec.released || rec.window.isDestroyed()) return
  host.dock(releaseDetached(rec))
}

/**
 * Native title-bar drag: sample the cursor against the shell strip's dock
 * band. Near or on it → the strip's insertion slot and the window's fade;
 * elsewhere → clear both.
 *
 * Docking itself waits for the release: on Windows the end of the native
 * drag arrives as `moved`, and the window docks there if the cursor is over
 * the strip — never while the button is still held (a pass over the strip,
 * or a pause on it, must not swallow the window). macOS and Linux report no
 * release (`moved` fires on every step there, or not at all), so resting
 * over the strip remains the commit on those platforms, Chrome-style.
 *
 * TODO(macOS, Linux): not handled yet — to be developed. Only the Windows
 * path has been built and checked on a real machine:
 *   - release-only docking: macOS/Linux still dock on a dwell over the strip
 *     (no release signal found yet), and fall back to an idle timeout
 *     (DOCK_NEAR_IDLE_MS) to drop the approach feedback;
 *   - the fade (setOpacity) is a no-op on Linux, so only the strip's own
 *     feedback shows there;
 *   - neither platform has been tried with the detached window's own strip.
 */
function trackDockHover(rec: DetachedRecord): void {
  if (rec.released || !dockHost || Date.now() < dockingHeldUntil) return
  const band = dockHost.band()
  const cursor = screen.getCursorScreenPoint()
  const zone = band ? dockZoneAt(cursor.x, cursor.y, stripOfBand(band)) : null
  if (!band || !zone) {
    clearDockHover(rec)
    return
  }
  applyDockLook(rec, zone)
  dockHost.preview({ x: cursor.x - band.x, zone, kind: rec.kind, title: stripInfoOf(rec).title })
  clearDockTimer(rec)
  if (process.platform === 'win32') return
  rec.dockTimer = setTimeout(
    () => {
      rec.dockTimer = null
      const nowBand = dockHost?.band()
      const now = screen.getCursorScreenPoint()
      if (zone === 'on' && nowBand && pointInRect(now.x, now.y, nowBand)) dockDetachedWindow(rec)
      else clearDockHover(rec)
    },
    zone === 'on' ? DOCK_DWELL_MS : DOCK_NEAR_IDLE_MS,
  )
}

/** the strip itself inside a dock band (the band adds DOCK_BAND_SLACK above and below) */
function stripOfBand(band: Rectangle): {
  left: number
  right: number
  top: number
  bottom: number
} {
  return {
    left: band.x,
    right: band.x + band.width,
    top: band.y + DOCK_BAND_SLACK,
    bottom: band.y + band.height - DOCK_BAND_SLACK,
  }
}

/** screen rect of the shell's dock band for a given shell window (null when hidden).
 *  `scale` is the live interface scale: the band has to cover the strip as it is
 *  actually rendered, or a scaled-up strip outgrows the band and re-docking
 *  misses. */
export function dockBandFor(shellWindow: BrowserWindow | null, scale = 1): Rectangle | null {
  if (!shellWindow || shellWindow.isDestroyed() || !shellWindow.isVisible()) return null
  if (shellWindow.isMinimized()) return null
  return dockBand(shellWindow.getContentBounds(), DOCK_BAND_SLACK, scale)
}

/** frame origin that puts the pointer (at) inside the new window's title bar,
 *  kept on the pointer's display */
function tearOffOrigin(at: { x: number; y: number }, size: { width: number; height: number }) {
  const area = screen.getDisplayNearestPoint(at).workArea
  const x = Math.min(Math.max(at.x - TEAR_GRAB.dx, area.x), area.x + area.width - size.width)
  const y = Math.min(Math.max(at.y - TEAR_GRAB.dy, area.y), area.y + area.height - size.height)
  return { x: toInt(x), y: toInt(y) }
}

// Electron rejects -0 as an int argument ("conversion failure"); Math.round
// yields -0 for values in (-0.5, 0), e.g. a window steered to the screen edge
function toInt(v: number): number {
  return Math.round(v) || 0
}

export function createDetachedEditorWindow(options: {
  view: WebContentsView
  kind: TabKind
  title: string
  filePath?: string
  applyMenuFor: (kind: TabKind) => void
  /**
   * tear-off: place the window so the pointer at this screen point sits in
   * its title bar, and show it without focus — the shell keeps receiving the
   * held pointer's moves and steers the window until release
   */
  tearOffAt?: { x: number; y: number }
}): BrowserWindow {
  const { view, kind, title, filePath, applyMenuFor, tearOffAt } = options
  const silent = isSilentE2e()
  const size = DEFAULT_SIZE[kind] ?? { width: 1360, height: 900 }
  const origin = tearOffAt ? tearOffOrigin(tearOffAt, size) : {}
  // The shell's chrome: the window's own page is the tab strip (one tab, the
  // menu button, "back to the main window") and the caption buttons overlay
  // it, as in the shell window; the editor view sits below. Without it (unit
  // tests) the native frame and menu bar stay.
  const frame: BrowserWindowConstructorOptions = chrome
    ? chrome.windowOptions()
    : { autoHideMenuBar: process.platform !== 'win32' }
  const win = new BrowserWindow({
    ...frame,
    ...size,
    ...origin,
    minWidth: 720,
    minHeight: 550,
    title,
    show: silent ? false : !tearOffAt,
    ...(silent
      ? {
          skipTaskbar: true,
          focusable: false,
          paintWhenInitiallyHidden: true,
          webPreferences: { ...frame.webPreferences, backgroundThrottling: false },
        }
      : {}),
  })
  if (!chrome && process.platform === 'win32' && typeof win.setMenuBarVisibility === 'function') {
    win.setMenuBarVisibility(true)
  }
  const wcId = view.webContents.id
  let closeConfirmed = false
  // Detach the view before destroying the window so the docs teardown path
  // (which must never close the webContents — see TabManager.closeTab) stays
  // in control of the renderer's lifetime.
  const tearDown = () => {
    if (win.isDestroyed() || rec.released) return
    closeConfirmed = true
    clearDockHover(rec)
    if (torn?.rec === rec) torn = null
    win.contentView.removeChildView(view)
    detached.delete(wcId)
    if (kind === 'docs') teardownDocsRenderer(view.webContents)
    else view.webContents.close()
    win.destroy()
  }
  const layout = () => {
    if (win.isDestroyed()) return
    const bounds = win.getContentBounds()
    // A minimized or mid-restore window can report a degenerate client rect;
    // applying it would blank the document view (the white screen after a
    // Windows taskbar restore). Keep the last good layout instead.
    if (!isSettledRect(bounds)) return
    // below the strip, and below a conflict banner when one is up
    const inset = (chrome ? chrome.stripHeight() : 0) + rec.syncBannerHeightPx
    const top = Math.min(inset, Math.max(0, bounds.height - 120))
    view.setBounds({
      x: 0,
      y: top,
      width: bounds.width,
      height: Math.max(0, bounds.height - top),
    })
  }
  const rec: DetachedRecord = {
    window: win,
    view,
    kind,
    filePath,
    closeWithoutPrompt: tearDown,
    released: false,
    dockZone: null,
    dockTimer: null,
    fadeTimer: null,
    dragFrom: null,
    baseTitle: title,
    syncBanner: null,
    syncBannerHeightPx: 0,
    layoutView: layout,
  }
  detached.set(wcId, rec)
  onChanged()

  win.contentView.addChildView(view)
  chrome?.load(win)
  // same Linux/X11 quirk as the shell window: `resize` fires before the WM
  // applies the new size, so a follow-up layout on the next tick is required
  win.on('resize', () => {
    layout()
    setImmediate(() => layout())
  })
  // a taskbar restore needs the same sync + next-tick reconciliation: on
  // Windows the client bounds may not have settled when `restore` fires
  win.on('restore', () => {
    layout()
    setImmediate(() => layout())
  })
  layout()
  view.setVisible(true)
  if (tearOffAt) {
    const pos = win.getPosition()
    const [width, height] = win.getSize()
    torn = { rec, grabDx: tearOffAt.x - pos[0], grabDy: tearOffAt.y - pos[1], width, height }
    if (!silent) win.showInactive()
  } else if (!silent) {
    view.webContents.focus()
  }

  // the title is owned here (detach-time tab title, Save As updates);
  // the renderer's static <title> must not overwrite it
  win.on('page-title-updated', (event) => event.preventDefault())

  // The focused window owns the process-global menu-command targets; the
  // shell's tab manager re-claims both on its own window's focus.
  win.on('focus', () => {
    if (kind === 'docs')
      setActiveDocsResolver(() => (view.webContents.isDestroyed() ? null : view.webContents))
    if (kind === 'sheets') setActiveSheetsWebContents(view.webContents)
    if (kind === 'slides') setActiveSlidesWebContents(view.webContents)
    applyMenuFor(kind)
  })

  // Dragging the window by its title bar over the shell's tab strip docks the
  // document back. A torn-off window is steered by the shell's held pointer
  // instead, and that path decides about docking itself.
  win.on('move', () => {
    if (torn?.rec === rec) return
    // Windows: only a drag by hand. A move made by the app reports no end
    // (`moved`), and would leave the window faded with nothing to restore it.
    if (process.platform === 'win32' && !rec.dragFrom) return
    trackDockHover(rec)
  })
  // Windows reports the end of a native drag as `moved`: the release. Dock
  // only now, and only if the cursor is over the strip at that moment (read
  // afresh: no `move` arrives while a window pinned at the screen edge stays
  // put). macOS fires `moved` on every step, so it is no release signal there.
  if (process.platform === 'win32') {
    // `will-move` comes before each step of a drag by hand, never for a move
    // the app makes: the first one marks where the drag started.
    win.on('will-move', () => {
      if (torn?.rec === rec || rec.dragFrom) return
      const [x, y] = win.getPosition()
      rec.dragFrom = [x, y]
    })
    win.on('moved', () => {
      if (torn?.rec === rec) return
      const from = rec.dragFrom
      rec.dragFrom = null
      if (!from) {
        clearDockHover(rec)
        return
      }
      // Esc cancels a drag by putting the window back where it started; the
      // pointer may still be over the strip, but nothing was released there
      const [x, y] = win.getPosition()
      if (x === from[0] && y === from[1]) {
        clearDockHover(rec)
        return
      }
      trackDockHover(rec)
      if (rec.dockZone === null) return
      if (rec.dockZone !== 'on') {
        clearDockHover(rec)
        return
      }
      // Not inside the handler: `moved` is the window's own end-of-move
      // message, and destroying the window while it is still being
      // dispatched took the whole process down. Dock on the next turn.
      setTimeout(() => {
        if (rec.released || win.isDestroyed() || torn?.rec === rec) return
        trackDockHover(rec)
        if (rec.dockZone === 'on') dockDetachedWindow(rec)
        else clearDockHover(rec)
      }, 0)
    })
  }

  // Unsaved-changes guard, same helpers as the tab close path.
  // a second close event while the prompt is open must not re-enter the
  // prompt (the same double-trigger the main window guards against)
  let promptInFlight = false
  let holdingQuit = false
  const vetoQuit = (): void => {
    resetSheetsShuttingDown()
    shellQuitTracker().reset()
  }
  win.on('close', (event) => {
    if (closeConfirmed || rec.released) return
    const quitTracker = shellQuitTracker()
    // cancelling the close also cancels an in-flight app.quit(): the quit is
    // held here and issued again once this window may close, or the app is
    // left running with no window (macOS)
    event.preventDefault()
    if (quitTracker.quitting() && !holdingQuit) {
      holdingQuit = true
      quitTracker.hold()
    }
    if (promptInFlight) return
    promptInFlight = true
    void (async () => {
      try {
        // a denied close vetoes any quit that was in flight: the sheets close
        // guard must prompt again on later closes instead of silently proceeding
        if (await confirmDetachedClose(rec)) {
          tearDown()
          if (quitTracker.quitting()) quitTracker.quit()
        } else vetoQuit()
      } catch (err) {
        console.error('[shell] detached window close prompt failed:', err)
        vetoQuit()
      } finally {
        promptInFlight = false
        if (holdingQuit) {
          holdingQuit = false
          quitTracker.release()
        }
      }
    })()
  })
  win.on('closed', () => {
    clearDockHover(rec)
    if (torn?.rec === rec) torn = null
    detached.delete(wcId)
    onClosedTab?.(ID_PREFIX + wcId)
    onChanged()
  })
  return win
}

/** steer the torn-off window after the held pointer (screen coordinates);
 *  `zone` is where the strip sees the pointer, for the window's dock look */
export function dragTornWindow(x: number, y: number, zone: DockZone | null = null): void {
  if (!torn || torn.rec.window.isDestroyed()) return
  applyDockLook(torn.rec, zone)
  const win = torn.rec.window
  const nx = toInt(x - torn.grabDx)
  const ny = toInt(y - torn.grabDy)
  const [cx, cy] = win.getPosition()
  // The pointer has not moved the window: nothing to do. Moving it anyway
  // closed a loop — the window changes under the held pointer, Chromium sends
  // the strip a synthetic move at the same spot, and that steered again.
  if (nx === cx && ny === cy) return
  // Position AND size, never setPosition: at a fractional display scale
  // (150%) Windows rounds the size up on each move, so a window steered by
  // setPosition grew a pixel per step and kept growing while held still.
  win.setBounds({ x: nx, y: ny, width: torn.width, height: torn.height })
}

/** the pointer was released: the torn-off window is an ordinary detached window now */
export function endTornDrag(): void {
  const rec = torn?.rec
  torn = null
  if (!rec || rec.window.isDestroyed()) return
  applyDockLook(rec, null)
  if (isSilentE2e()) return
  rec.window.focus()
  rec.view.webContents.focus()
}

/** the held pointer came back over the strip: take the document out of the
 *  torn-off window (destroying it) so the shell can make it a tab again */
export function takeTornTab(): DetachedTab | null {
  const rec = torn?.rec
  torn = null
  if (!rec || rec.released || rec.window.isDestroyed()) return null
  return releaseDetached(rec)
}

/** true while a torn-off window is following the shell's held pointer */
export function isTearingOff(): boolean {
  return torn !== null && !torn.rec.window.isDestroyed()
}
