import { WHITEBOARD_NAME } from '../../../whiteboard/src/shared/name'
import { basename, join } from 'node:path'
import { existsSync, realpathSync } from 'node:fs'
import {
  createWhiteboardView,
  requestWhiteboardClose,
  whiteboardIsDirty,
} from '../../../whiteboard/src/main/whiteboard-main'
import { app, BrowserWindow, shell, WebContentsView } from 'electron'
import type { Rectangle, WebContents } from 'electron'

import {
  createDocsView,
  docsQueryDirty,
  markDocsNewBlank,
  openPathInDocsView,
  queueDocsAiContent,
  queueDocsResultDoc,
  type ResultDoc,
  requestDocsClose,
  setActiveDocsResolver,
  teardownDocsRenderer,
} from '../../../docs/src/main/docs-main'
import type { AiDocContent } from '../../../docs/src/shared/ipc'
import {
  createMarkdownView,
  markdownIsDirty,
  openPathInMarkdownView,
  requestMarkdownClose,
} from '../../../markdown/src/main/markdown-main'
import {
  createHtmlPresentView,
  createHtmlView,
  htmlIsDirty,
  requestHtmlClose,
} from '../../../html/src/main/html-main'
import {
  createPdfView,
  clearPdfDirty,
  pdfIsDirty,
  requestPdfClose,
} from '../../../pdf/src/main/pdf-main'
import {
  createSheetsView,
  nudgeQueuedWorkbook,
  queueWorkbookForView,
  requestSheetsClose,
  setActiveSheetsWebContents,
  setSheetsNewBlank,
  sheetsPendingEditCount,
} from '../../../sheets/src/main/sheets-main'
import {
  createSlidesView,
  requestSlidesClose,
  setActiveSlidesWebContents,
  slidesIsDirty,
} from '../../../slides/src/main/slides-main'
import { hasActiveExternalReview, rendererUrl, safeExternalUrl } from '@mifolio/electron-utils'
import type { DocumentTabKind, OpenDocumentTab, TabKind, TabSummary } from '../shared/tabs-api'
import { isSettledRect } from '../shared/tab-drag-geometry'
import { computeScaledContentBounds } from './ui-scale'
import { mostRecentlyActive } from './whiteboard-insert'
import { fileTitle } from './app-routing'
import {
  DEFAULT_IDLE_MS,
  DEFAULT_MAX_LIVE_TABS,
  MEMORY_BUDGET_SHARE,
  pickTabsToSleep,
  SLEEP_SWEEP_INTERVAL_MS,
  type SleepPolicy,
} from './tab-hibernation'
import { captureViewState, holdViewState, restoreViewState, type ViewState } from './tab-view-state'

/** a tab lifted out of the strip with its live view: what "Open in New Window",
 *  tear-off and dock hand back and forth between the shell and a detached window */
export interface DetachedTab {
  view: WebContentsView
  kind: TabKind
  title: string
  filePath?: string
}

interface TabRecord {
  id: string
  kind: TabKind
  /** null for the Home tab — it's rendered by the shell window's own webContents */
  view: WebContentsView | null
  title: string
  filePath?: string
  /** chrome-free Present tab: no file, no editor menu or save/export targets */
  present?: boolean
  /** when the tab last became or stopped being the active one */
  lastActiveAt: number
  /** when an agent or the CLI last asked for this tab's view */
  lastReachedAt?: number
  /** never put to sleep (tab context menu) */
  pinned?: boolean
  /** renderer destroyed to free memory; `view` is null until the tab is shown again */
  dormant?: boolean
  /** reading position taken when the tab went to sleep */
  viewState?: ViewState
}

const HOME_ID = 'home'

type SpareKind = 'markdown' | 'docs' | 'sheets'

interface SpareSlot {
  view: WebContentsView
  attached: boolean
}

const MAX_SPARE_VIEWS = 3
/**
 * Editors held pre-warmed. A spare is a whole renderer (measured: Docs about
 * 105 MB, Sheets about 140 MB, Markdown about 45 MB) and saves a quarter to
 * half a second on the next open, so only the cheap Markdown one is kept.
 * MIFOLIO_PREWARM=markdown,docs,sheets brings the others back (tests).
 */
const DEFAULT_PREWARMED = 'markdown'
const SPARE_WARM_MARKDOWN_MS = 800
const SPARE_WARM_DOCS_MS = 1800
const SPARE_REPLENISH_MS = 1500
const SPARE_SHEETS_WARM_MS = 3000

/**
 * Owns every open tab (Home + docs + sheets) inside the shell's single
 * BrowserWindow. Docs/sheets tabs are WebContentsView children of that
 * window; only the active one is visible at a time. Home has no view of its
 * own — hiding every other tab reveals the shell window's own content.
 */
export class TabManager {
  private readonly tabs: TabRecord[] = [
    { id: HOME_ID, kind: 'home', view: null, title: 'Mifolio', lastActiveAt: Date.now() },
  ]
  private activeId: string = HOME_ID
  private nextId = 1
  /** tab whose page entered HTML fullscreen (e.g. slides slideshow) — its view covers the tab strip */
  private htmlFullScreenId: string | null = null
  /** webContents ids whose view must cover the tab strip without HTML fullscreen
   *  (slides show: the window snaps via simpleFullScreen and asks for the bleed
   *  over IPC, since requestFullscreen would animate the native transition) */
  private readonly bleedWcIds = new Set<number>()
  /** tabs mid unsaved-changes prompt, so a second close click doesn't stack dialogs */
  private readonly closingIds = new Set<string>()
  private closedListener: ((tab: { kind: TabKind; filePath: string }) => void) | null = null
  /** views whose HTML-fullscreen listeners are installed: a view that leaves
   *  for a detached window and docks back must not get a second pair */
  private readonly fullScreenTracked = new WeakSet<WebContentsView>()
  /** Pre-warmed idle editor views keyed by kind so file opens skip cold Chromium boot. */
  private readonly spareViews = new Map<SpareKind, SpareSlot>()
  private readonly spareTimers = new Map<SpareKind, ReturnType<typeof setTimeout>>()
  private leftInsetPx: () => number = () => 0
  private topBannerPx: () => number = () => 0
  private sidebarSide: () => 'left' | 'right' = () => 'left'
  private inputFocusLocked = false
  /** the launch splash is playing over the shell page: document views stay hidden */
  private covered = false
  /** Invoked before tab switches, window resizes, or splash cover changes to cancel any active sidebar curtain. */
  private sidebarTransitionGuard: (() => void) | null = null

  constructor(
    private readonly shellWindow: BrowserWindow,
    private readonly onChanged: () => void,
    private readonly applyMenuFor: (kind: TabKind) => void,
    /** localized placeholder title for a tab that has no file yet */
    private readonly untitledTitleFor?: (kind: TabKind) => string,
    /**
     * The live interface scale (mifolio#1913). A getter rather than a value so a change
     * made from the View menu reaches the next layout without rebuilding this.
     */
    private readonly uiScale: () => number = () => 1,
    /** Theme surface color applied to newly created views to avoid white flashes in dark mode. */
    private readonly themeBg?: () => string,
  ) {
    // Layout once synchronously for macOS/Windows (bounds are already correct),
    // then once more on the next tick. On Linux/X11, `resize` fires before the
    // window manager applies the new size, so getContentBounds() is still the
    // pre-maximize size inside the handler and a follow-up layout is required.
    // See https://github.com/genspark-ai/mifolio/issues/15
    shellWindow.on('resize', () => {
      this.sidebarTransitionGuard?.()
      this.layout()
      setImmediate(() => this.layout())
    })
    // Windows fires `restore` when a minimized window comes back from the taskbar,
    // sometimes before the client bounds have settled — the same stale-geometry
    // race as Linux/X11 maximize (issue #15). Reconcile synchronously (the bounds
    // are usually already right) and once more on the next tick. Bounded: exactly
    // two layout passes per restore, no polling, no recurring timers.
    shellWindow.on('restore', () => {
      this.sidebarTransitionGuard?.()
      this.reconcileAfterWindowRestore()
      setImmediate(() => this.reconcileAfterWindowRestore())
    })
    shellWindow.on('closed', () => {
      // Electron leaves child WebContentsView renderers alive after the window closes.
      this.discardAllSpareViews()
      for (const tab of this.tabs) {
        const view = tab.view
        tab.view = null
        if (view) destroyView(tab.kind, view)
      }
    })
  }

  /** Pre-warm idle editor views once the shell window has finished initial load
   *  (only the kinds in the prewarm list). */
  warmSpareViews(): void {
    if (process.env.MIFOLIO_NO_SPARE_VIEW || this.shellWindow.isDestroyed()) return
    this.scheduleSpareView('markdown', SPARE_WARM_MARKDOWN_MS)
    this.scheduleSpareView('docs', SPARE_WARM_DOCS_MS)
  }

  private applyThemeBackground(view: WebContentsView): void {
    if (!this.themeBg) return
    if (typeof view.setBackgroundColor === 'function') {
      view.setBackgroundColor(this.themeBg())
    }
  }

  /** Re-apply the active theme surface color to every open tab view and spare view
   *  so runtime light/dark theme switches never flash the previous theme's background
   *  when a document view resizes. */
  refreshThemeBackground(): void {
    if (!this.themeBg) return
    for (const tab of this.tabs) {
      if (tab.view && !tab.view.webContents.isDestroyed()) {
        this.applyThemeBackground(tab.view)
      }
    }
    for (const slot of this.spareViews.values()) {
      if (!slot.view.webContents.isDestroyed()) {
        this.applyThemeBackground(slot.view)
      }
    }
  }

  /** Register a hook invoked before tab switches, window resizes, or cover toggles
   *  so any in-flight sidebar curtain can commit final bounds and tear down cleanly. */
  setSidebarTransitionGuard(guard: (() => void) | null): void {
    this.sidebarTransitionGuard = guard
  }

  /** Whether an editor WebContentsView is currently visible over the shell DOM. */
  hasVisibleDocumentView(): boolean {
    if (this.covered || this.shellWindow.isDestroyed()) return false
    const active = this.tabs.find((t) => t.id === this.activeId)
    if (!active?.view || active.view.webContents.isDestroyed()) return false
    return typeof active.view.getVisible === 'function' ? active.view.getVisible() : true
  }

  /** Active visible document WebContents, or null when on Home / splash-covered. */
  getActiveDocumentWebContents(): WebContents | null {
    if (!this.hasVisibleDocumentView()) return null
    const active = this.tabs.find((t) => t.id === this.activeId)
    return active?.view?.webContents ?? null
  }

  /** Active visible document kind (e.g. 'docs' | 'sheets' | 'slides'), or null on Home. */
  getActiveDocumentKind(): TabKind | null {
    if (!this.hasVisibleDocumentView()) return null
    const active = this.tabs.find((t) => t.id === this.activeId)
    return active?.kind ?? null
  }

  /** Current native bounds of the active visible document view, or null on Home. */
  getActiveDocumentBounds(): Rectangle | null {
    if (!this.hasVisibleDocumentView()) return null
    const active = this.tabs.find((t) => t.id === this.activeId)
    return active?.view?.getBounds?.() ?? null
  }

  private createSpareView(kind: SpareKind): WebContentsView {
    switch (kind) {
      case 'markdown':
        return createMarkdownView()
      case 'docs':
        return createDocsView()
      case 'sheets':
        return createSheetsView({ includeAiHandlers: false })
    }
  }

  private scheduleSpareView(kind: SpareKind, delayMs: number): void {
    if (
      process.env.MIFOLIO_NO_SPARE_VIEW ||
      !isPrewarmed(kind) ||
      this.spareTimers.has(kind) ||
      this.spareViews.has(kind) ||
      this.spareViews.size >= MAX_SPARE_VIEWS ||
      this.shellWindow.isDestroyed()
    ) {
      return
    }
    const timer = setTimeout(() => {
      this.spareTimers.delete(kind)
      if (
        this.spareViews.has(kind) ||
        this.spareViews.size >= MAX_SPARE_VIEWS ||
        this.shellWindow.isDestroyed()
      ) {
        return
      }
      const view = this.createSpareView(kind)
      this.applyThemeBackground(view)
      if (kind === 'sheets') {
        const active = this.tabs.find((t) => t.id === this.activeId)
        // Registering the session made the spare the menu-action target; restore the real active sheet.
        setActiveSheetsWebContents(
          active?.kind === 'sheets' ? (active.view?.webContents ?? null) : null,
        )
      }
      const slot: SpareSlot = { view, attached: false }
      this.spareViews.set(kind, slot)
      // A view attached while its first page is still loading takes the
      // window's keyboard focus when that page commits, hidden or not.
      // Attach it once the page has loaded; a spare handed out before then
      // is attached by the tab-opening method.
      view.webContents.once('did-finish-load', () => {
        if (this.spareViews.get(kind)?.view !== view || this.shellWindow.isDestroyed()) return
        this.shellWindow.contentView.addChildView(view)
        view.setVisible(false)
        // The window may be minimized or mid-restore when the spare attaches; a
        // degenerate rect would leave the spare zero-sized until its next layout.
        const bounds = this.contentBounds()
        if (isSettledRect(bounds)) view.setBounds(bounds)
        slot.attached = true
      })
      view.webContents.once('render-process-gone', () => {
        if (this.spareViews.get(kind)?.view !== view) return
        this.spareViews.delete(kind)
        if (slot.attached && !this.shellWindow.isDestroyed()) {
          this.shellWindow.contentView.removeChildView(view)
        }
        destroyView(kind, view)
      })
    }, delayMs)
    this.spareTimers.set(kind, timer)
  }

  /** Take a pooled spare view if available (and loaded when requireAttached is true). */
  private takeSpareView(kind: SpareKind, requireAttached: boolean): SpareSlot | null {
    const slot = this.spareViews.get(kind)
    if (!slot) return null
    if (slot.view.webContents.isDestroyed()) {
      this.spareViews.delete(kind)
      return null
    }
    if (requireAttached && !slot.attached) return null
    this.spareViews.delete(kind)
    return slot
  }

  private discardAllSpareViews(): void {
    for (const timer of this.spareTimers.values()) {
      clearTimeout(timer)
    }
    this.spareTimers.clear()
    for (const [kind, slot] of [...this.spareViews.entries()]) {
      this.spareViews.delete(kind)
      if (slot.view.webContents.isDestroyed()) continue
      if (slot.attached && !this.shellWindow.isDestroyed()) {
        this.shellWindow.contentView.removeChildView(slot.view)
      }
      destroyView(kind, slot.view)
    }
  }

  private untitled(kind: TabKind, fallback: string): string {
    return this.untitledTitleFor?.(kind) ?? fallback
  }

  setLayoutInsets(
    leftInsetPx: () => number,
    topBannerPx: () => number,
    sidebarSide: () => 'left' | 'right' = () => 'left',
  ): void {
    this.leftInsetPx = leftInsetPx
    this.topBannerPx = topBannerPx
    this.sidebarSide = sidebarSide
    this.layout()
  }

  setSidebarSide(side: 'left' | 'right' | (() => 'left' | 'right')): void {
    this.sidebarSide = typeof side === 'function' ? side : () => side
    this.layout()
  }

  /**
   * Hide every document view while the launch splash plays over the shell page
   * (main/splash-gate.ts), then bring the active one back. Tabs opened in the
   * meantime (session restore, a launch path) stay hidden until the cover lifts.
   */
  setCovered(covered: boolean): void {
    if (this.covered === covered) return
    this.sidebarTransitionGuard?.()
    this.covered = covered
    if (this.shellWindow.isDestroyed()) return
    for (const t of this.tabs) t.view?.setVisible(!covered && t.id === this.activeId)
    if (!covered) {
      this.layout()
      this.focusActiveView()
    }
  }

  setInputFocusLocked(locked: boolean): void {
    this.inputFocusLocked = locked
  }

  private contentBoundsForInset(sidebarInsetPx: number): Rectangle {
    const { width, height } = this.shellWindow.getContentBounds()
    if (this.htmlFullScreenId !== null && this.htmlFullScreenId === this.activeId) {
      return { x: 0, y: 0, width, height }
    }
    const active = this.tabs.find((t) => t.id === this.activeId)
    if (active?.view && this.bleedWcIds.has(active.view.webContents.id)) {
      return { x: 0, y: 0, width, height }
    }
    // The strip is `zoom`ed by the interface scale (up to 200% on 4K/HiDPI),
    // and in RTL locales (`ar` / `he`) the workspace sidebar docks on the
    // physical right edge so the document view starts at x = 0.
    return computeScaledContentBounds({
      windowWidth: width,
      windowHeight: height,
      uiScale: this.uiScale(),
      sidebarInsetPx,
      topBannerPx: this.topBannerPx(),
      sidebarSide: this.sidebarSide(),
    })
  }

  private contentBounds(): Rectangle {
    return this.contentBoundsForInset(this.leftInsetPx())
  }

  /** Apply an intermediate animated bounds frame during a native sidebar glide. */
  applySidebarMotionFrame(insetPx: number, constantWidthPx?: number): void {
    if (this.shellWindow.isDestroyed() || this.covered) return
    const active = this.tabs.find((t) => t.id === this.activeId)
    if (!active?.view || active.view.webContents.isDestroyed()) return
    if (
      (this.htmlFullScreenId !== null && this.htmlFullScreenId === active.id) ||
      this.bleedWcIds.has(active.view.webContents.id)
    ) {
      return
    }
    const base = this.contentBoundsForInset(insetPx)
    if (!isSettledRect(base)) return
    const bounds =
      typeof constantWidthPx === 'number' && constantWidthPx > 0
        ? { ...base, width: constantWidthPx }
        : base
    active.view.setBounds(bounds)
  }

  /** Grow/restore a tab view over the tab strip on request (slides show fullscreen) */
  setContentBleed(wc: WebContents, on: boolean): void {
    if (on) this.bleedWcIds.add(wc.id)
    else this.bleedWcIds.delete(wc.id)
    this.layout()
  }

  /**
   * When a tab's page enters HTML fullscreen (the slides slideshow calls requestFullscreen),
   * grow its view over the tab strip so nothing of the shell chrome shows;
   * restore the normal bounds on leave.
   */
  private trackHtmlFullScreen(view: WebContentsView): void {
    if (this.fullScreenTracked.has(view)) return
    this.fullScreenTracked.add(view)
    // resolved at event time: the same view gets a fresh id every time it docks
    const currentId = () => this.tabs.find((t) => t.view === view)?.id
    view.webContents.on('enter-html-full-screen', () => {
      const id = currentId()
      if (id === undefined) return
      this.htmlFullScreenId = id
      this.layout()
    })
    view.webContents.on('leave-html-full-screen', () => {
      const id = currentId()
      if (id !== undefined && this.htmlFullScreenId === id) this.htmlFullScreenId = null
      this.layout()
    })
  }

  /** re-fit the active tab's view after a window resize */
  layout(): void {
    // Deferred resize layouts can land after the shell window was closed.
    if (this.shellWindow.isDestroyed()) return
    const bounds = this.contentBounds()
    // A minimized or mid-restore window can report a degenerate client rect;
    // applying it would shrink the active view to nothing — the white screen
    // after a Windows taskbar restore. Keep the last good layout instead.
    if (!isSettledRect(bounds)) return
    const active = this.tabs.find((t) => t.id === this.activeId)
    if (active?.view) {
      active.view.setBounds(bounds)
    }
  }

  /**
   * Re-fit the active view after the native window returns from the taskbar.
   * Deliberately narrower than activateTab: no visibility toggles, no focus,
   * no menu, no onChanged — the active tab, its WebContentsView and every
   * other document stay exactly as they were.
   */
  reconcileAfterWindowRestore(): void {
    if (this.shellWindow.isDestroyed() || this.shellWindow.isMinimized()) return
    this.layout()
  }

  /** files open in any tab, for the open-documents registry */
  openFilePaths(): string[] {
    return this.tabs.flatMap((t) => (t.filePath ? [t.filePath] : []))
  }

  /** canonical paths of currently dirty open tabs (sync sources + tracked docs wcIds) */
  openDirtyFilePathsSync(extraDirtyWcIds?: ReadonlySet<number>): string[] {
    const out = new Set<string>()
    for (const tab of this.tabs) {
      if (!tab.filePath || tab.present) continue
      const wc = tab.view?.webContents
      if (!wc || wc.isDestroyed()) continue
      let dirty = extraDirtyWcIds?.has(wc.id) ?? false
      if (!dirty) {
        switch (tab.kind) {
          case 'sheets':
            dirty = sheetsPendingEditCount(wc.id) > 0
            break
          case 'pdf':
            dirty = pdfIsDirty(wc.id)
            break
          case 'markdown':
            dirty = markdownIsDirty(wc.id)
            break
          case 'html':
            dirty = htmlIsDirty(wc.id)
            break
          case 'whiteboard':
            dirty = whiteboardIsDirty(wc.id)
            break
          case 'slides':
            dirty = slidesIsDirty(wc.id)
            break
        }
      }
      if (dirty) out.add(canonicalPath(tab.filePath) ?? tab.filePath)
    }
    return [...out]
  }

  getActiveTab():
    { id: string; kind: TabKind; filePath?: string; webContentsId?: number } | undefined {
    const tab = this.tabs.find((t) => t.id === this.activeId)
    if (!tab) return undefined
    const wc = tab.view?.webContents
    return {
      id: tab.id,
      kind: tab.kind,
      ...(tab.filePath ? { filePath: tab.filePath } : {}),
      ...(wc && !wc.isDestroyed() ? { webContentsId: wc.id } : {}),
    }
  }

  findTabByWebContentsId(
    wcId: number,
  ): { id: string; kind: TabKind; filePath?: string; webContents?: WebContents } | undefined {
    const tab = this.tabs.find((t) => t.view?.webContents.id === wcId)
    if (!tab) return undefined
    return {
      id: tab.id,
      kind: tab.kind,
      ...(tab.filePath ? { filePath: tab.filePath } : {}),
      ...(tab.view ? { webContents: tab.view.webContents } : {}),
    }
  }

  list(): TabSummary[] {
    return this.tabs.map((t) => ({
      id: t.id,
      kind: t.kind,
      title: t.title,
      closable: t.id !== HOME_ID,
      active: t.id === this.activeId,
      ...(t.filePath ? { filePath: t.filePath } : {}),
      ...(t.dormant ? { dormant: true } : {}),
      ...(t.pinned ? { pinned: true } : {}),
    }))
  }

  /**
   * Documents an MCP agent may act on: every editor tab except Home (no file)
   * and chrome-free Present tabs (a live preview of another tab's document, so
   * acting on it would double-count that document).
   *
   * Dirtiness is resolved here per family because it is not uniform — five
   * families answer synchronously in the main process, docs has to ask its
   * renderer. Hence the async signature.
   */
  async openDocuments(): Promise<OpenDocumentTab[]> {
    const tabs = this.tabs.filter(
      (tab) => tab.kind !== 'home' && !tab.present && (tab.view || tab.dormant),
    )
    return Promise.all(
      tabs.map(async (tab) => ({
        id: tab.id,
        kind: tab.kind as DocumentTabKind,
        title: tab.title,
        ...(tab.filePath ? { filePath: tab.filePath } : {}),
        active: tab.id === this.activeId,
        dirty: await this.tabIsDirty(tab),
      })),
    )
  }

  /** unsaved-changes state of one tab, whichever family owns it */
  private async tabIsDirty(tab: TabRecord): Promise<boolean> {
    const wc = tab.view?.webContents
    if (!wc || wc.isDestroyed()) return false
    switch (tab.kind) {
      case 'sheets':
        return sheetsPendingEditCount(wc.id) > 0
      case 'pdf':
        return pdfIsDirty(wc.id)
      case 'markdown':
        return markdownIsDirty(wc.id)
      case 'html':
        return htmlIsDirty(wc.id)
      case 'whiteboard':
        return whiteboardIsDirty(wc.id)
      case 'slides':
        return slidesIsDirty(wc.id)
      case 'docs':
        return docsQueryDirty(wc)
      default:
        return false
    }
  }

  openHomeTab(): void {
    this.activateTab(HOME_ID)
  }

  /** The in-app user manual (issue #1520): a closable tab showing the shell
      renderer's help mode — the same bundle, branched on ?mode=help, so no
      second renderer build is needed. */
  openHelpTab(): string {
    // F1 again, or the Help menu while the manual is already open, focuses it
    // instead of stacking a second copy: the tab is closable (only Home is
    // not), so "press F1 again" is an ordinary thing to do
    const existing = this.tabs.find((t) => t.kind === 'help')
    if (existing) {
      this.activateTab(existing.id)
      return existing.id
    }
    const view = createHelpView()
    this.applyThemeBackground(view)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.tabs.push({
      id,
      kind: 'help',
      view,
      title: this.untitled('help', 'Mifolio Help'),
      lastActiveAt: Date.now(),
    })
    this.activateTab(id)
    return id
  }

  openDocsTab(
    openPath?: string,
    options?: {
      newBlank?: boolean
      aiContent?: AiDocContent
      resultDoc?: ResultDoc
      afterTabId?: string
    },
  ): string {
    const canUseSpare =
      Boolean(openPath) && !options?.newBlank && !options?.aiContent && !options?.resultDoc
    const spare = canUseSpare ? this.takeSpareView('docs', true) : null
    const view = spare?.view ?? createDocsView(openPath)
    if (!spare) this.applyThemeBackground(view)
    if (spare && openPath) {
      openPathInDocsView(view.webContents, openPath)
    }
    const id = `t${this.nextId++}`
    if (options?.newBlank) markDocsNewBlank(view.webContents.id)
    if (options?.aiContent) queueDocsAiContent(view.webContents.id, options.aiContent)
    if (options?.resultDoc) queueDocsResultDoc(view.webContents.id, options.resultDoc)
    if (!spare?.attached) {
      this.shellWindow.contentView.addChildView(view)
      view.setVisible(false)
    }
    this.trackHtmlFullScreen(view)
    const afterTabId = options?.afterTabId
    const targetIndex =
      afterTabId === undefined
        ? -1
        : this.tabs.findIndex((tab) => tab.kind === 'docs' && tab.id === afterTabId)
    this.tabs.splice(targetIndex < 0 ? this.tabs.length : targetIndex + 1, 0, {
      id,
      lastActiveAt: Date.now(),
      kind: 'docs',
      view,
      title: openPath ? basename(openPath) : this.untitled('docs', 'Mifolio Docs'),
      filePath: openPath,
    })
    if (spare) this.scheduleSpareView('docs', SPARE_REPLENISH_MS)
    this.activateTab(id)
    return id
  }

  openSheetsTab(
    openPath?: string,
    options?: { newBlank?: boolean; displayTitle?: string; unsavedNew?: boolean },
  ): string {
    if (options?.newBlank) setSheetsNewBlank()
    const spare = this.takeSpareView('sheets', false)
    const view =
      spare?.view ??
      createSheetsView({ includeAiHandlers: false, openingWorkbook: Boolean(openPath) })
    if (!spare) this.applyThemeBackground(view)
    // bind the path to this tab's webContents: a multi-select Open creates
    // several sheets tabs in one loop, so a single global path would be
    // overwritten before the earlier tabs consume it
    if (openPath) {
      queueWorkbookForView(view.webContents, openPath)
      if (spare) nudgeQueuedWorkbook(view.webContents)
    }
    const id = `t${this.nextId++}`
    if (!spare?.attached) {
      this.shellWindow.contentView.addChildView(view)
      view.setVisible(false)
    }
    this.trackHtmlFullScreen(view)
    const isUnsavedNew = options?.unsavedNew === true
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'sheets',
      view,
      title:
        options?.displayTitle ??
        (openPath && !isUnsavedNew ? basename(openPath) : this.untitled('sheets', 'Sheets')),
      filePath: isUnsavedNew ? undefined : openPath,
    })
    if (spare) this.scheduleSpareView('sheets', SPARE_REPLENISH_MS)
    this.activateTab(id)
    return id
  }

  openSlidesTab(openPath?: string): string {
    const view = createSlidesView(openPath)
    this.applyThemeBackground(view)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackHtmlFullScreen(view)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'slides',
      view,
      title: openPath ? basename(openPath) : this.untitled('slides', 'Slides'),
      filePath: openPath,
    })
    this.activateTab(id)
    return id
  }

  openPdfTab(openPath: string): string {
    const view = createPdfView(openPath)
    this.applyThemeBackground(view)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackHtmlFullScreen(view)
    this.tabs.push({
      id,
      kind: 'pdf',
      view,
      title: basename(openPath),
      filePath: openPath,
      lastActiveAt: Date.now(),
    })
    this.activateTab(id)
    return id
  }

  /**
   * Add a tab for `filePath` without showing it (Home's "Stay on Home when
   * opening a document", mifolio#2990): it waits dormant, with no renderer,
   * and loads when it is first shown, the way a tab woken from sleep does.
   */
  addBackgroundTab(kind: TabKind, filePath: string): string {
    const id = `t${this.nextId++}`
    this.tabs.push({
      id,
      kind,
      view: null,
      dormant: true,
      title: basename(filePath),
      filePath,
      lastActiveAt: Date.now(),
    })
    this.onChanged()
    return id
  }

  /** Home is the tab on screen */
  homeIsActive(): boolean {
    return this.activeId === HOME_ID
  }

  /** Remount the tab's renderer so it re-reads its file from disk (View > Reload). */
  reloadTab(id: string): void {
    const tab = this.tabs.find((t) => t.id === id)
    const wc = tab?.view?.webContents
    if (!wc || wc.isDestroyed()) return
    if (tab.kind === 'pdf') clearPdfDirty(wc.id)
    wc.reload()
  }

  openMarkdownTab(openPath?: string): string {
    const spare = openPath ? this.takeSpareView('markdown', true) : null
    const view = spare?.view ?? createMarkdownView(openPath)
    if (!spare) this.applyThemeBackground(view)
    if (spare && openPath) {
      openPathInMarkdownView(view.webContents, openPath)
    }
    const id = `t${this.nextId++}`
    if (!spare?.attached) {
      this.shellWindow.contentView.addChildView(view)
      view.setVisible(false)
    }
    this.trackHtmlFullScreen(view)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'markdown',
      view,
      title: openPath ? basename(openPath) : this.untitled('markdown', 'Markdown'),
      filePath: openPath,
    })
    if (spare) this.scheduleSpareView('markdown', SPARE_REPLENISH_MS)
    this.activateTab(id)
    return id
  }

  openWhiteboardTab(openPath?: string, folder?: string): string {
    const view = createWhiteboardView(openPath, folder)
    this.applyThemeBackground(view)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'whiteboard',
      view,
      title: openPath ? fileTitle(openPath) : this.untitled('whiteboard', WHITEBOARD_NAME),
      filePath: openPath,
    })
    this.activateTab(id)
    return id
  }

  activeWhiteboardTab() {
    const tab = this.tabs.find((item) => item.id === this.activeId)
    return tab?.kind === 'whiteboard' && tab.view
      ? { id: tab.id, webContents: tab.view.webContents, filePath: tab.filePath }
      : undefined
  }

  findWhiteboardTabByPath(path: string): string | undefined {
    return this.findTabOfKindByPath('whiteboard', path)
  }

  dirtyWhiteboardTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs.flatMap((tab) =>
      tab.kind === 'whiteboard' && tab.view && whiteboardIsDirty(tab.view.webContents.id)
        ? [{ id: tab.id, webContents: tab.view.webContents }]
        : [],
    )
  }

  openHtmlTab(openPath?: string): string {
    const view = createHtmlView(openPath)
    this.applyThemeBackground(view)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackHtmlFullScreen(view)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'html',
      view,
      title: openPath ? basename(openPath) : this.untitled('html', 'HTML'),
      filePath: openPath,
    })
    this.activateTab(id)
    return id
  }

  /** Present → New tab: a chrome-free html tab showing the owner tab's live preview */
  openHtmlPresentTab(owner: WebContents, title: string): string {
    const view = createHtmlPresentView(owner, title)
    this.applyThemeBackground(view)
    const id = `t${this.nextId++}`
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackHtmlFullScreen(view)
    this.tabs.push({
      id,
      lastActiveAt: Date.now(),
      kind: 'html',
      view,
      title: title || this.untitled('html', 'HTML'),
      present: true,
    })
    this.activateTab(id)
    return id
  }

  activateTab(id: string): void {
    const target = this.tabs.find((t) => t.id === id)
    if (!target) return
    this.sidebarTransitionGuard?.()
    if (target.dormant) this.reviveTab(target)
    const now = Date.now()
    const previous = this.tabs.find((t) => t.id === this.activeId)
    if (previous) previous.lastActiveAt = now
    target.lastActiveAt = now
    for (const t of this.tabs) t.view?.setVisible(!this.covered && t.id === id)
    const bounds = this.contentBounds()
    // a bring-forward while the window is minimized or mid-restore must not
    // zero-size the view being activated (same guard as layout())
    if (target.view && isSettledRect(bounds)) target.view.setBounds(bounds)
    this.activeId = id
    if (target.view) void restoreViewState(target.view.webContents)
    if (target.kind === 'sheets') this.scheduleSpareView('sheets', SPARE_SHEETS_WARM_MS)
    this.refreshActiveTargets()
    this.focusActiveView()
    this.onChanged()
  }

  /** ⇧⌘] / Ctrl+Tab and back (tab-keys.ts): the next tab in strip order, wrapping round */
  activateAdjacentTab(step: 1 | -1): void {
    if (this.tabs.length < 2) return
    const index = this.tabs.findIndex((t) => t.id === this.activeId)
    const next = this.tabs[(index + step + this.tabs.length) % this.tabs.length]!
    this.activateTab(next.id)
  }

  /** Hand keyboard focus to the active tab's view. The click that opened or
   *  switched a tab lands on the chrome webContents (tab strip, Home list),
   *  and a WebContentsView made visible does not take focus on its own — so
   *  without this, typing after every open/switch keeps going to a hidden
   *  view. Home has no view of its own; the shell window's webContents is
   *  the focus target there. Skipped while the window is unfocused
   *  (background opens must not steal OS focus); the window's `focus`
   *  handler re-runs it. */
  focusActiveView(): void {
    if (this.inputFocusLocked) return
    if (this.shellWindow.isDestroyed() || !this.shellWindow.isFocused()) return
    const target = this.tabs.find((t) => t.id === this.activeId)
    if (!target) return
    // under the launch splash the keyboard belongs to the shell page (any key skips it)
    if (target.view && !this.covered) target.view.webContents.focus()
    else this.shellWindow.webContents.focus()
  }

  /** Re-point the process-global active-editor targets and the app menu at this
   *  window's active tab. Called on every activation and on shell-window focus:
   *  a detached editor window ("Open in New Window") claims the same globals
   *  while it is focused. */
  refreshActiveTargets(): void {
    const target = this.tabs.find((t) => t.id === this.activeId)
    if (!target) return
    setActiveDocsResolver(() => {
      // the window's `closed` teardown nulls views while the docs tab stays active
      const wc = target.kind === 'docs' ? target.view?.webContents : undefined
      return wc && !wc.isDestroyed() ? wc : null
    })
    if (target.kind === 'sheets' && target.view) setActiveSheetsWebContents(target.view.webContents)
    if (target.kind === 'slides' && target.view) setActiveSlidesWebContents(target.view.webContents)
    this.applyMenuFor(target.present ? 'home' : target.kind)
  }

  /** move a tab to a new index in the strip; Home is pinned at index 0 */
  reorderTab(id: string, toIndex: number): void {
    if (id === HOME_ID) return
    const fromIndex = this.tabs.findIndex((t) => t.id === id)
    if (fromIndex < 0) return
    const clamped = Math.min(Math.max(Math.trunc(toIndex), 1), this.tabs.length - 1)
    if (clamped === fromIndex) return
    const [moved] = this.tabs.splice(fromIndex, 1)
    this.tabs.splice(clamped, 0, moved)
    this.onChanged()
  }

  /** kind, title and file of the document tab rendered by `webContentsId` (Home has no view) */
  describeWebContents(
    webContentsId: number,
  ): { kind: TabKind; title: string; filePath?: string } | null {
    const tab = this.tabs.find((t) => t.view?.webContents.id === webContentsId)
    if (!tab) return null
    return { kind: tab.kind, title: tab.title, ...(tab.filePath ? { filePath: tab.filePath } : {}) }
  }

  tabIdForWebContents(webContentsId: number): string | undefined {
    return this.tabs.find((t) => t.view?.webContents.id === webContentsId)?.id
  }

  /** a module opened a file inside an existing tab (⌘O / queued path) — sync title + dedupe path */
  setTabFileFor(webContentsId: number, filePath: string): void {
    const tab = this.tabs.find((t) => t.view?.webContents.id === webContentsId)
    if (!tab) return
    tab.filePath = filePath
    tab.title = basename(filePath)
    this.onChanged()
  }

  /** an untitled document named itself before its first save (html: from the first AI request) */
  setTabTitleFor(webContentsId: number, title: string): void {
    const tab = this.tabs.find((t) => t.view?.webContents.id === webContentsId)
    if (!tab || tab.filePath || tab.title === title) return
    tab.title = title
    this.onChanged()
  }

  /** a file was renamed on disk (rename from the Home list) — sync any open tab's title/path;
   *  returns the affected views so callers can notify the embedded editors */
  renameTabFile(
    oldPath: string,
    newPath: string,
  ): Array<{ kind: TabKind; webContents: WebContents }> {
    const affected: Array<{ kind: TabKind; webContents: WebContents }> = []
    let renamed = 0
    for (const tab of this.tabs) {
      if (tab.filePath !== oldPath) continue
      tab.filePath = newPath
      tab.title = fileTitle(newPath)
      renamed++
      if (tab.view) affected.push({ kind: tab.kind, webContents: tab.view.webContents })
    }
    if (renamed > 0) this.onChanged()
    return affected
  }

  /** sheets tabs whose renderer reports unsaved journal edits (shell-close guard) */
  dirtySheetsTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter(
        (t) => t.kind === 'sheets' && t.view && sheetsPendingEditCount(t.view.webContents.id) > 0,
      )
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  /** pdf tabs whose renderer reports unsaved markups/form edits (shell-close guard) */
  dirtyPdfTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'pdf' && t.view && pdfIsDirty(t.view.webContents.id))
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  /** markdown tabs whose renderer reports unsaved edits (shell-close guard) */
  dirtyMarkdownTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'markdown' && t.view && markdownIsDirty(t.view.webContents.id))
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  /** html tabs whose renderer reports unsaved edits (shell-close guard) */
  dirtyHtmlTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'html' && t.view && htmlIsDirty(t.view.webContents.id))
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  /** slides tabs whose main-process session has unsaved edits (shell-close guard) */
  dirtySlidesTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'slides' && t.view && slidesIsDirty(t.view.webContents.id))
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  /** all live docs tabs — dirtiness lives renderer-side, caller queries async (shell-close guard) */
  docsTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'docs' && t.view)
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  /** all live slides tabs (MCP bridge resolves its new tab's webContents through this) */
  slidesTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'slides' && t.view)
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  latestLiveTab(kind: 'docs' | 'slides'): { id: string; webContents: WebContents } | undefined {
    const tab = mostRecentlyActive(this.tabs.filter((t) => t.kind === kind && t.view))
    return tab && { id: tab.id, webContents: tab.view!.webContents }
  }

  /** all live sheets tabs (MCP bridge resolves its new tab's webContents through this) */
  sheetsTabs(): Array<{ id: string; webContents: WebContents }> {
    return this.tabs
      .filter((t) => t.kind === 'sheets' && t.view)
      .map((t) => ({ id: t.id, webContents: t.view!.webContents }))
  }

  /** closes whichever tab is currently active; no-op for Home (Cmd+W target) */
  closeActiveTab(): void {
    void this.closeTab(this.activeId)
  }

  async closeTab(id: string): Promise<void> {
    if (id === HOME_ID) return
    const tab = this.tabs.find((t) => t.id === id)
    if (!tab || this.closingIds.has(id)) return
    let closeGuard =
      tab.view &&
      (tab.kind === 'sheets' && sheetsPendingEditCount(tab.view.webContents.id) > 0
        ? requestSheetsClose
        : tab.kind === 'pdf' && pdfIsDirty(tab.view.webContents.id)
          ? requestPdfClose
          : tab.kind === 'markdown' && markdownIsDirty(tab.view.webContents.id)
            ? requestMarkdownClose
            : tab.kind === 'html' && htmlIsDirty(tab.view.webContents.id)
              ? requestHtmlClose
              : tab.kind === 'slides' && slidesIsDirty(tab.view.webContents.id)
                ? requestSlidesClose
                : tab.kind === 'whiteboard' && whiteboardIsDirty(tab.view.webContents.id)
                  ? requestWhiteboardClose
                  : null)
    // docs dirty state lives in the renderer and needs an async query; skip the guard when clean (avoids a flash activation)
    if (!closeGuard && tab.kind === 'docs' && tab.view) {
      this.closingIds.add(id)
      try {
        if (await docsQueryDirty(tab.view.webContents)) closeGuard = requestDocsClose
      } finally {
        this.closingIds.delete(id)
      }
    }
    if (closeGuard && tab.view) {
      // Bring the tab into view so the save prompt has visible context.
      if (this.activeId !== id) this.activateTab(id)
      this.closingIds.add(id)
      try {
        if (!(await closeGuard(tab.view.webContents, this.shellWindow))) return
      } finally {
        this.closingIds.delete(id)
      }
    }
    this.removeTab(id)
  }

  /**
   * Close a tab with no save prompt. The caller must have already settled the
   * document's unsaved changes (the MCP close tool saves or discards first):
   * this is the plain removal step of `closeTab`, so a dialog never appears in
   * a flow the user did not start.
   * Returns false when there is no such tab (already closed) or one is mid-prompt.
   */
  closeTabWithoutPrompt(id: string): boolean {
    if (id === HOME_ID) return false
    const tab = this.tabs.find((t) => t.id === id)
    if (!tab || this.closingIds.has(id)) return false
    this.removeTab(id)
    return true
  }

  /** the tab's renderer is gone: a close prompt in flight can never answer, so it does not hold the tab */
  closeDeadTab(id: string): boolean {
    if (id === HOME_ID || !this.tabs.some((t) => t.id === id)) return false
    this.removeTab(id)
    return true
  }

  /** detach + drop one tab and re-activate a neighbour (no guards, no prompts) */
  private removeTab(id: string): void {
    const idx = this.tabs.findIndex((t) => t.id === id)
    if (idx < 0) return
    if (this.htmlFullScreenId === id) this.htmlFullScreenId = null
    const [removed] = this.tabs.splice(idx, 1)
    if (removed.filePath && !removed.present)
      this.closedListener?.({ kind: removed.kind, filePath: removed.filePath })
    if (this.activeId === id) {
      const fallback = this.tabs[idx - 1] ?? this.tabs[0]
      this.activateTab(fallback.id)
    } else {
      this.onChanged()
    }
    if (removed.view) {
      removed.view.setVisible(false)
      this.shellWindow.contentView.removeChildView(removed.view)
      destroyView(removed.kind, removed.view)
    }
  }

  /** a tab with an available renderer; crashed tabs belong to the recovery prompt */
  private isLive(tab: TabRecord): boolean {
    const wc = tab.view?.webContents
    return !!wc && !wc.isDestroyed() && !wc.isCrashed()
  }

  setPinned(id: string, pinned: boolean): void {
    const tab = this.tabs.find((t) => t.id === id)
    if (!tab || tab.kind === 'home') return
    tab.pinned = pinned
    this.onChanged()
  }

  /**
   * Destroy the renderer of a background tab and keep only what is needed to
   * reopen it: kind, path, title, position. Refuses the active tab, pinned
   * tabs, untitled documents, Present tabs, the manual, a tab mid-prompt or in
   * HTML fullscreen, anything with unsaved changes, and a document whose file
   * is gone from disk (the tab holds the only copy on screen). Resolves true
   * when the tab went to sleep.
   */
  async sleepTab(id: string): Promise<boolean> {
    const tab = this.tabs.find((t) => t.id === id)
    if (!tab?.view || !this.canSleep(tab)) return false
    // read the position first, so the dirty check stays the last wait before teardown
    const viewState = await captureViewState(tab.view.webContents)
    if (await this.tabIsDirty(tab)) return false
    // re-check: both queries yielded, and the tab may have been shown or moved
    // to its own window meanwhile
    if (!this.tabs.includes(tab) || !tab.view || !this.canSleep(tab)) return false
    const view = tab.view
    tab.view = null
    tab.dormant = true
    tab.viewState = viewState
    view.setVisible(false)
    this.shellWindow.contentView.removeChildView(view)
    destroyView(tab.kind, view)
    this.onChanged()
    return true
  }

  private canSleep(tab: TabRecord): boolean {
    return (
      tab.id !== this.activeId &&
      this.isLive(tab) &&
      !tab.pinned &&
      !tab.present &&
      !!tab.filePath &&
      tab.kind !== 'home' &&
      tab.kind !== 'help' &&
      !this.closingIds.has(tab.id) &&
      this.htmlFullScreenId !== tab.id &&
      existsSync(tab.filePath)
    )
  }

  /** rebuild a sleeping tab's view from its file, in place; the caller shows it */
  private reviveTab(tab: TabRecord): void {
    const view = createViewFor(tab.kind, tab.filePath)
    if (!view) return
    this.applyThemeBackground(view)
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackHtmlFullScreen(view)
    tab.view = view
    tab.dormant = false
    tab.lastActiveAt = Date.now()
    if (tab.viewState) holdViewState(view.webContents, tab.viewState)
    tab.viewState = undefined
  }

  /** a sleeping tab asked for by its webContents (agents, CLI, menus) wakes in the background */
  private ensureLive(tab: TabRecord | undefined): TabRecord | undefined {
    // being worked on from outside counts as use: do not put it to sleep under them
    if (tab) tab.lastReachedAt = Date.now()
    if (tab?.dormant) {
      this.reviveTab(tab)
      this.onChanged()
    }
    return tab
  }

  /**
   * One pass of the sleep policy: background tabs idle past `policy.idleMs`
   * sleep while more than `policy.maxLiveTabs` renderers are alive; over the
   * memory budget the oldest sleeps regardless. Returns the ids put to sleep.
   */
  async sleepIdleTabs(
    policy: SleepPolicy,
    now = Date.now(),
    overBudget = false,
  ): Promise<string[]> {
    const live = this.tabs.filter((t) => this.isLive(t))
    const candidates: { id: string; lastActiveAt: number }[] = []
    // dirtiness is resolved here, not in canSleep: it is async for docs, and a
    // dirty tab left among the candidates would be picked (and refused) on
    // every sweep, starving the clean tabs behind it
    for (const t of live) {
      if (!overBudget && t.view && hasActiveExternalReview(t.view.webContents.id)) continue
      if (this.canSleep(t) && !(await this.tabIsDirty(t)))
        candidates.push({ id: t.id, lastActiveAt: Math.max(t.lastActiveAt, t.lastReachedAt ?? 0) })
    }
    const slept: string[] = []
    for (const id of pickTabsToSleep(candidates, live.length, policy, now, overBudget)) {
      if (await this.sleepTab(id)) slept.push(id)
    }
    return slept
  }

  /**
   * Run the sleep policy every minute while `enabled()` holds. The budget
   * check sums every process of the app against a share of physical memory.
   */
  startSleepSweeper(enabled: () => boolean): () => void {
    const policy: SleepPolicy = {
      maxLiveTabs: envNumber('MIFOLIO_TAB_SLEEP_MAX_LIVE') ?? DEFAULT_MAX_LIVE_TABS,
      idleMs: envNumber('MIFOLIO_TAB_SLEEP_IDLE_MS') ?? DEFAULT_IDLE_MS,
    }
    let running = false
    const timer = setInterval(
      () => {
        if (!enabled() || running || this.shellWindow.isDestroyed()) return
        running = true
        void this.sleepIdleTabs(policy, Date.now(), appOverMemoryBudget()).finally(() => {
          running = false
        })
      },
      envNumber('MIFOLIO_TAB_SLEEP_SWEEP_MS') ?? SLEEP_SWEEP_INTERVAL_MS,
    )
    timer.unref?.()
    return () => clearInterval(timer)
  }

  /** told when a tab with a file is closed (not detached), so it can be reopened */
  setClosedListener(listener: ((tab: { kind: TabKind; filePath: string }) => void) | null): void {
    this.closedListener = listener
  }

  /** Remove a tab from the strip WITHOUT destroying its WebContentsView and
   *  hand it to the caller ("Open in New Window" — the live document, unsaved
   *  edits included, moves into a detached editor window). Null while a close
   *  prompt is pending on the tab. */
  detachTab(id: string): DetachedTab | null {
    if (id === HOME_ID) return null
    const idx = this.tabs.findIndex((t) => t.id === id)
    const tab = idx >= 0 ? this.tabs[idx] : undefined
    if (!tab?.view || tab.present || this.closingIds.has(id)) return null
    this.tabs.splice(idx, 1)
    if (this.htmlFullScreenId === id) this.htmlFullScreenId = null
    const view = tab.view
    view.setVisible(false)
    this.shellWindow.contentView.removeChildView(view)
    // woken in the background and moved out before it was ever shown here
    void restoreViewState(view.webContents)
    if (this.activeId === id) {
      const fallback = this.tabs[idx - 1] ?? this.tabs[0]
      this.activateTab(fallback.id)
    } else {
      this.onChanged()
    }
    return { view, kind: tab.kind, title: tab.title, filePath: tab.filePath }
  }

  /** Whether a tab can leave the strip for its own window (tear-off / Open in
   *  New Window): every document tab except a chrome-free Present tab. */
  canDetachTab(id: string): boolean {
    const tab = this.tabs.find((t) => t.id === id)
    return !!tab?.view && !tab.present && !this.closingIds.has(id)
  }

  /**
   * The inverse of detachTab: a live view coming back from a detached window
   * (dock by dragging the window onto the strip, or a tear-off that returned
   * mid-gesture) becomes a tab again at `index` — Home stays pinned at 0, an
   * out-of-range or omitted index appends — and is activated. The document,
   * unsaved edits included, is untouched: only the view's parent changes.
   */
  attachTab(record: DetachedTab, index?: number): string {
    const id = `t${this.nextId++}`
    const { view } = record
    this.shellWindow.contentView.addChildView(view)
    view.setVisible(false)
    this.trackHtmlFullScreen(view)
    const slot =
      index === undefined || !Number.isFinite(index)
        ? this.tabs.length
        : Math.min(Math.max(Math.trunc(index), 1), this.tabs.length)
    this.tabs.splice(slot, 0, {
      id,
      kind: record.kind,
      view,
      title: record.title,
      filePath: record.filePath,
      lastActiveAt: Date.now(),
    })
    this.activateTab(id)
    return id
  }

  /** the editor tab showing this file, whichever module owns it (path compared after resolving links) */
  findTabByPath(
    path?: string,
  ): { id: string; kind: TabKind; webContents: WebContents } | undefined {
    const wanted = canonicalPath(path)
    const tab = this.ensureLive(
      this.tabs.find(
        (t) =>
          (t.view || t.dormant) && t.filePath && !t.present && canonicalPath(t.filePath) === wanted,
      ),
    )
    return tab?.view ? { id: tab.id, kind: tab.kind, webContents: tab.view.webContents } : undefined
  }

  webContentsForTab(id: string): WebContents | undefined {
    return this.ensureLive(this.tabs.find((t) => t.id === id))?.view?.webContents
  }

  private findTabOfKindByPath(kind: TabKind, path?: string): string | undefined {
    const wanted = canonicalPath(path)
    return this.tabs.find(
      (t) =>
        t.kind === kind &&
        (t.view || t.dormant) &&
        t.filePath &&
        !t.present &&
        canonicalPath(t.filePath) === wanted,
    )?.id
  }

  findDocsTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('docs', path)
  }

  findSheetsTab(): string | undefined {
    return this.tabs.find((t) => t.kind === 'sheets')?.id
  }

  findSheetsTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('sheets', path)
  }

  findSlidesTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('slides', path)
  }

  findPdfTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('pdf', path)
  }

  findMarkdownTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('markdown', path)
  }

  findHtmlTabByPath(path?: string): string | undefined {
    return this.findTabOfKindByPath('html', path)
  }

  /** the active tab's html view, if the active tab is html (html menu target) */
  activeHtmlTab(): { id: string; webContents: WebContents; filePath?: string } | undefined {
    const tab = this.tabs.find((t) => t.id === this.activeId)
    return tab?.kind === 'html' && tab.view && !tab.present
      ? { id: tab.id, webContents: tab.view.webContents, filePath: tab.filePath }
      : undefined
  }

  /** the active tab's markdown view, if the active tab is markdown (markdown menu target) */
  activeMarkdownTab(): { id: string; webContents: WebContents; filePath?: string } | undefined {
    const tab = this.tabs.find((t) => t.id === this.activeId)
    return tab?.kind === 'markdown' && tab.view
      ? { id: tab.id, webContents: tab.view.webContents, filePath: tab.filePath }
      : undefined
  }

  /** the active tab's pdf view, if the active tab is a pdf (pdf menu target) */
  activePdfTab(): { id: string; webContents: WebContents; filePath?: string } | undefined {
    const tab = this.tabs.find((t) => t.id === this.activeId)
    return tab?.kind === 'pdf' && tab.view
      ? { id: tab.id, webContents: tab.view.webContents, filePath: tab.filePath }
      : undefined
  }
}

/** the editor view for a tab rebuilt from its file (sleep/wake); null for kinds that cannot be */
function createViewFor(kind: TabKind, filePath: string | undefined): WebContentsView | null {
  if (!filePath) return null
  switch (kind) {
    case 'docs':
      return createDocsView(filePath)
    case 'sheets': {
      const view = createSheetsView({ includeAiHandlers: false, openingWorkbook: true })
      queueWorkbookForView(view.webContents, filePath)
      return view
    }
    case 'slides':
      return createSlidesView(filePath)
    case 'pdf':
      return createPdfView(filePath)
    case 'markdown':
      return createMarkdownView(filePath)
    case 'html':
      return createHtmlView(filePath)
    case 'whiteboard':
      return createWhiteboardView(filePath)
    default:
      return null
  }
}

/** release a view's renderer; docs needs its main-process bookkeeping dropped first */
function destroyView(kind: TabKind, view: WebContentsView): void {
  if (view.webContents.isDestroyed()) return
  if (kind === 'docs') teardownDocsRenderer(view.webContents)
  view.webContents.close()
}

function isPrewarmed(kind: SpareKind): boolean {
  return (process.env.MIFOLIO_PREWARM ?? DEFAULT_PREWARMED).split(',').includes(kind)
}

/** test hooks: the sweep is minutes-scale by design, too slow for an e2e run */
function envNumber(name: string): number | undefined {
  const value = Number(process.env[name])
  return Number.isFinite(value) && value > 0 ? value : undefined
}

function appOverMemoryBudget(): boolean {
  try {
    const usedKB = app.getAppMetrics().reduce((sum, m) => sum + m.memory.workingSetSize, 0)
    return usedKB > process.getSystemMemoryInfo().total * MEMORY_BUDGET_SHARE
  } catch {
    return false
  }
}

export function canonicalPath(path: string | undefined): string | undefined {
  if (path === undefined) return undefined
  try {
    return realpathSync.native(path)
  } catch {
    return path
  }
}

/** The manual shares the shell's renderer bundle and preload: the view is just
    the shell renderer at ?mode=help. Dev serves it from the dev server, the
    packaged app from the `help` scheme root registered in shell main. */
function createHelpView(): WebContentsView {
  const view = new WebContentsView({
    webPreferences: {
      preload: join(__dirname, '../preload/index.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  view.webContents.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url)
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  void view.webContents.loadURL(
    rendererUrl(process.env.ELECTRON_RENDERER_URL, 'help', { mode: 'help' }),
  )
  return view
}
