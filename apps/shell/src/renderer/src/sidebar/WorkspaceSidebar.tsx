import { useCallback, useEffect, useRef, useState } from 'react'
import type { CSSProperties, PointerEvent as ReactPointerEvent, TransitionEvent } from 'react'
import type { ExternalSyncSnapshot } from '../../../shared/external-sync-api'
import type { FolderListing, FolderRoot } from '../../../shared/home-api'
import { clampSidebarWidth, sidebarTransitionDurationMs } from '../../../shared/sidebar-api'
import type {
  SidebarMenuAction,
  SidebarPanel,
  SidebarShortcutCommand,
  SidebarState,
} from '../../../shared/sidebar-api'
import type { TabSummary } from '../../../shared/tabs-api'
import { notifyFilesChanged, onFilesChanged } from '../file-events'
import { useI18n } from '../locale'
import { BookmarksPanel } from './BookmarksPanel'
import { FilesPanel } from './FilesPanel'
import { QuickSwitcherPanel } from './QuickSwitcherPanel'
import { RibbonBar, getBaseName, getDirPath, isPathUnder, normalizePathKey } from './RibbonBar'
import { SearchPanel } from './SearchPanel'
import {
  collectVisibleDirsToLoad,
  parsePersistedExpandedDirs,
  resolveToggleDirTransition,
} from './tree-state'
import './sidebar.css'

const EXPANDED_DIRS_STORAGE_KEY = 'workspaceSidebar.expandedDirs'

function readPersistedExpandedDirs(): Set<string> {
  try {
    return parsePersistedExpandedDirs(
      localStorage.getItem(EXPANDED_DIRS_STORAGE_KEY),
      normalizePathKey,
    )
  } catch {
    return new Set()
  }
}

function writePersistedExpandedDirs(dirs: ReadonlySet<string>): void {
  try {
    localStorage.setItem(EXPANDED_DIRS_STORAGE_KEY, JSON.stringify([...dirs]))
  } catch {
    // Ignore storage quota or private mode errors
  }
}

interface WorkspaceSidebarProps {
  state: SidebarState
  onUpdateState: (patch: Partial<SidebarState>) => void
  tabs: readonly TabSummary[]
  activeFilePath?: string
  externalSync: ExternalSyncSnapshot
  rtl?: boolean
  homeActive?: boolean
  homeSqueezing?: boolean
  onResizingChange?: (resizing: boolean) => void
  onPanelTransitionEnd?: (open: boolean) => void
}

export function WorkspaceSidebar({
  state,
  onUpdateState,
  tabs,
  activeFilePath,
  externalSync,
  rtl = false,
  homeActive = true,
  homeSqueezing,
  onResizingChange,
  onPanelTransitionEnd,
}: WorkspaceSidebarProps) {
  const { t } = useI18n()
  const tRef = useRef(t)
  tRef.current = t

  const stateRef = useRef(state)
  stateRef.current = state
  const onUpdateStateRef = useRef(onUpdateState)
  onUpdateStateRef.current = onUpdateState

  const [roots, setRoots] = useState<FolderRoot[]>([])
  const rootsRef = useRef(roots)
  rootsRef.current = roots

  const [expandedDirs, setExpandedDirs] = useState<Set<string>>(readPersistedExpandedDirs)
  const expandedDirsRef = useRef(expandedDirs)
  expandedDirsRef.current = expandedDirs

  const [listings, setListings] = useState<Record<string, FolderListing>>({})
  const listingsRef = useRef(listings)
  listingsRef.current = listings

  const [resizing, setResizing] = useState(false)
  const [panelSliding, setPanelSliding] = useState(false)
  const prevOpenRef = useRef(state.open)
  const prevStageRef = useRef({ open: state.open, panel: state.activePanel })
  const slideFallbackTimerRef = useRef<number | null>(null)
  const [searchFocusNonce, setSearchFocusNonce] = useState(0)
  const [quickFocusNonce, setQuickFocusNonce] = useState(0)
  const [bookmarksRefreshNonce, setBookmarksRefreshNonce] = useState(0)
  const [renameRequest, setRenameRequest] = useState<{
    path: string
    isDir: boolean
    nonce: number
  } | null>(null)
  const [newFolderRequest, setNewFolderRequest] = useState<{
    dir: string
    nonce: number
  } | null>(null)

  const prevBeforeQuickRef = useRef<{ open: boolean; activePanel: SidebarPanel } | null>(null)
  const nonceRef = useRef(1)
  const mountedRef = useRef(true)
  const hasPersistedInitRef = useRef(false)
  const loadSeqRef = useRef(new Map<string, number>())
  const inFlightDirsRef = useRef(new Set<string>())

  useEffect(() => {
    mountedRef.current = true
    return () => {
      mountedRef.current = false
    }
  }, [])

  useEffect(() => {
    if (!hasPersistedInitRef.current) {
      hasPersistedInitRef.current = true
      return
    }
    writePersistedExpandedDirs(expandedDirs)
  }, [expandedDirs])

  const loadDir = useCallback((dir: string) => {
    if (!dir) return
    const key = normalizePathKey(dir)
    const seq = (loadSeqRef.current.get(key) ?? 0) + 1
    loadSeqRef.current.set(key, seq)
    inFlightDirsRef.current.add(key)
    void window.aiOffice
      .listFolder(dir)
      .then((listing) => {
        if (loadSeqRef.current.get(key) === seq) {
          inFlightDirsRef.current.delete(key)
        }
        if (!mountedRef.current || loadSeqRef.current.get(key) !== seq) return
        setListings((prev) => ({ ...prev, [key]: listing }))
      })
      .catch(() => {
        if (loadSeqRef.current.get(key) === seq) {
          inFlightDirsRef.current.delete(key)
        }
        if (!mountedRef.current || loadSeqRef.current.get(key) !== seq) return
        setListings((prev) =>
          prev[key] ? prev : { ...prev, [key]: { dir, folders: [], files: [], missing: true } },
        )
      })
      .finally(() => {
        if (loadSeqRef.current.get(key) === seq) {
          inFlightDirsRef.current.delete(key)
        }
      })
  }, [])

  const loadDirs = useCallback(
    (dirs: readonly string[]) => {
      const seen = new Set<string>()
      for (const dir of dirs) {
        if (!dir) continue
        const key = normalizePathKey(dir)
        if (seen.has(key)) continue
        seen.add(key)
        loadDir(dir)
      }
    },
    [loadDir],
  )

  const refreshRoots = useCallback(
    (overrideActiveRootPath?: string | null) => {
      void window.aiOffice.folderRoots().then((nextRoots) => {
        setRoots(nextRoots)
        let effectiveActiveRootPath =
          overrideActiveRootPath !== undefined
            ? overrideActiveRootPath
            : stateRef.current.activeRootPath
        if (
          effectiveActiveRootPath &&
          !nextRoots.some(
            (r) => normalizePathKey(r.path) === normalizePathKey(effectiveActiveRootPath!),
          )
        ) {
          effectiveActiveRootPath = null
          onUpdateStateRef.current({ activeRootPath: null })
        }
        // Ensure top-level visible root(s) are loaded immediately
        const dirsToLoad: string[] = []
        if (effectiveActiveRootPath) {
          dirsToLoad.push(effectiveActiveRootPath)
        } else if (nextRoots.length === 1) {
          dirsToLoad.push(nextRoots[0].path)
        } else if (nextRoots.length > 1) {
          // Expand first root if nothing was persisted yet
          if (expandedDirsRef.current.size === 0 && nextRoots[0]) {
            const firstKey = normalizePathKey(nextRoots[0].path)
            const next = new Set([firstKey])
            expandedDirsRef.current = next
            setExpandedDirs(next)
            dirsToLoad.push(nextRoots[0].path)
          }
          for (const r of nextRoots) {
            if (expandedDirsRef.current.has(normalizePathKey(r.path))) {
              dirsToLoad.push(r.path)
            }
          }
        }
        loadDirs(dirsToLoad)
      })
    },
    [loadDirs],
  )

  useEffect(() => {
    refreshRoots()
  }, [refreshRoots])

  // Cascade-load visible expanded directory contents whenever roots, activeRootPath,
  // expandedDirs, or parent listings change so persisted nested folders never remain
  // unloaded until an unrelated click.
  useEffect(() => {
    const dirsToEnsure = collectVisibleDirsToLoad(
      roots,
      state.activeRootPath,
      expandedDirs,
      listings,
      normalizePathKey,
    )
    for (const dir of dirsToEnsure) {
      const key = normalizePathKey(dir)
      if (!inFlightDirsRef.current.has(key)) {
        loadDir(dir)
      }
    }
  }, [state.activeRootPath, roots, expandedDirs, listings, loadDir])

  // Live refresh when files/folders change on disk or via Home/TabBar
  useEffect(() => {
    const offFolder = window.aiOffice.onFolderChanged((changedDirs) => {
      const changedKeys = new Set(changedDirs.map(normalizePathKey))
      const toReload: string[] = []
      for (const [key, listing] of Object.entries(listingsRef.current)) {
        if (changedKeys.has(key)) {
          toReload.push(listing.dir)
        }
      }
      if (toReload.length > 0) loadDirs(toReload)
      const hasUnknownRoot = changedDirs.some(
        (dir) => !rootsRef.current.some((r) => isPathUnder(r.path, dir)),
      )
      if (hasUnknownRoot) refreshRoots()
    })
    const offFiles = onFilesChanged(() => {
      const loadedDirs = Object.values(listingsRef.current).map((l) => l.dir)
      if (loadedDirs.length > 0) loadDirs(loadedDirs)
      setBookmarksRefreshNonce((n) => n + 1)
    })
    return () => {
      offFolder()
      offFiles()
    }
  }, [loadDirs, refreshRoots])

  const openQuickSwitcher = useCallback(() => {
    const cur = stateRef.current
    if (cur.activePanel !== 'quick') {
      prevBeforeQuickRef.current = { open: cur.open, activePanel: cur.activePanel }
    }
    onUpdateStateRef.current({ open: true, activePanel: 'quick' })
    setQuickFocusNonce((n) => n + 1)
  }, [])

  const closeQuickSwitcher = useCallback(() => {
    window.aiOfficeSidebar?.setInputFocusLock(false)
    const prev = prevBeforeQuickRef.current
    prevBeforeQuickRef.current = null
    if (prev) {
      onUpdateStateRef.current({
        open: prev.open,
        activePanel: prev.activePanel === 'quick' ? 'files' : prev.activePanel,
      })
    } else {
      onUpdateStateRef.current({ activePanel: 'files' })
    }
  }, [])

  const handleSelectPanel = useCallback(
    (panel: SidebarPanel) => {
      const cur = stateRef.current
      if (panel === 'quick') {
        if (cur.open && cur.activePanel === 'quick') {
          closeQuickSwitcher()
        } else {
          openQuickSwitcher()
        }
        return
      }
      prevBeforeQuickRef.current = null
      if (cur.open && cur.activePanel === panel) {
        onUpdateStateRef.current({ open: false })
        return
      }
      onUpdateStateRef.current({ open: true, activePanel: panel })
      if (panel === 'search') {
        setSearchFocusNonce((n) => n + 1)
      }
    },
    [closeQuickSwitcher, openQuickSwitcher],
  )

  const handleOpenFile = useCallback((filePath: string) => {
    void window.aiOffice.openPath(filePath)
    void window.aiOfficeExternalSync?.acknowledgeFilePulse(filePath)
  }, [])

  const handleExpandDirs = useCallback(
    (dirs: string[]) => {
      if (dirs.length === 0) return
      const prev = expandedDirsRef.current
      const next = new Set(prev)
      let changed = false
      for (const d of dirs) {
        const key = normalizePathKey(d)
        if (!next.has(key)) {
          next.add(key)
          changed = true
        }
      }
      if (changed) {
        expandedDirsRef.current = next
        setExpandedDirs(next)
      }
      loadDirs(dirs)
    },
    [loadDirs],
  )

  const handleToggleDir = useCallback(
    (dir: string) => {
      const key = normalizePathKey(dir)
      const transition = resolveToggleDirTransition(
        expandedDirsRef.current,
        key,
        Boolean(listingsRef.current[key]),
        inFlightDirsRef.current.has(key),
      )
      if (transition.changed && transition.next) {
        expandedDirsRef.current = transition.next
        setExpandedDirs(transition.next)
      }
      if (transition.shouldLoad) {
        loadDir(dir)
      }
    },
    [loadDir],
  )

  const handleCollapseAll = useCallback(() => {
    if (expandedDirsRef.current.size === 0) return
    const next = new Set<string>()
    expandedDirsRef.current = next
    setExpandedDirs(next)
  }, [])

  // Subscribe to main-process keyboard shortcuts
  useEffect(() => {
    const handleShortcut = (cmd: SidebarShortcutCommand) => {
      const cur = stateRef.current
      if (cmd === 'toggle-sidebar') {
        onUpdateStateRef.current({ open: !cur.open })
      } else if (cmd === 'focus-search') {
        prevBeforeQuickRef.current = null
        onUpdateStateRef.current({ open: true, activePanel: 'search' })
        setSearchFocusNonce((n) => n + 1)
      } else if (cmd === 'open-quick-switcher') {
        openQuickSwitcher()
      }
    }
    return window.aiOfficeSidebar?.onShortcut(handleShortcut)
  }, [openQuickSwitcher])

  // Subscribe to native menu actions routed back from main
  useEffect(() => {
    const handleMenuAction = (action: SidebarMenuAction) => {
      switch (action.type) {
        case 'open':
          handleOpenFile(action.path)
          break
        case 'open-new-window':
          void window.aiOfficeSidebar?.openInNewWindow(action.path)
          break
        case 'toggle-star':
          void window.aiOffice.toggleStar(action.path).then(() => {
            setBookmarksRefreshNonce((n) => n + 1)
            loadDirs([getDirPath(action.path)])
            notifyFilesChanged()
          })
          break
        case 'start-rename':
          onUpdateStateRef.current({ open: true, activePanel: 'files' })
          setRenameRequest({
            path: action.path,
            isDir: action.isDir,
            nonce: ++nonceRef.current,
          })
          break
        case 'start-new-folder': {
          const cur = stateRef.current
          const patch: Partial<SidebarState> = { open: true, activePanel: 'files' }
          if (cur.activeRootPath && !isPathUnder(cur.activeRootPath, action.dir)) {
            const ownerRoot = rootsRef.current.find((r) => isPathUnder(r.path, action.dir))
            if (ownerRoot) patch.activeRootPath = ownerRoot.path
          }
          onUpdateStateRef.current(patch)
          handleExpandDirs([action.dir])
          setNewFolderRequest({ dir: action.dir, nonce: ++nonceRef.current })
          break
        }
        case 'new-file': {
          const opts = { dir: action.dir }
          if (action.kind === 'markdown') void window.aiOffice.newMarkdown(opts)
          else if (action.kind === 'docs') void window.aiOffice.newDoc(opts)
          else if (action.kind === 'sheets') void window.aiOffice.newSheet(opts)
          else if (action.kind === 'slides') void window.aiOffice.newSlide(opts)
          else if (action.kind === 'html') void window.aiOffice.newHtml(opts)
          else if (action.kind === 'whiteboard') void window.aiOffice.newWhiteboard(opts)
          break
        }
        case 'duplicate':
          void window.aiOffice.duplicateFile(action.path).then(() => {
            loadDirs([getDirPath(action.path)])
            notifyFilesChanged()
          })
          break
        case 'reveal':
          void window.aiOffice.revealPath(action.path)
          break
        case 'delete': {
          const confirmed = window.confirm(
            tRef.current('deleteConfirmOne', { name: getBaseName(action.path) }),
          )
          if (!confirmed) break
          const parent = getDirPath(action.path)
          const op = action.isDir
            ? window.aiOffice.deleteFolder(action.path)
            : window.aiOffice.deleteFiles([action.path])
          void op.then(() => {
            loadDirs([parent])
            setBookmarksRefreshNonce((n) => n + 1)
            notifyFilesChanged()
          })
          break
        }
        case 'select-root':
          onUpdateStateRef.current({ activeRootPath: action.rootPath })
          if (action.rootPath) loadDirs([action.rootPath])
          break
        case 'add-root':
          void window.aiOffice.addFolderRoot().then((added) => {
            if (added) {
              onUpdateStateRef.current({
                activeRootPath: added.path,
                open: true,
                activePanel: 'files',
              })
              handleExpandDirs([added.path])
              refreshRoots(added.path)
            }
          })
          break
        case 'remove-root':
          void window.aiOffice.removeFolderRoot(action.rootPath).then(() => {
            const cur = stateRef.current
            const removedWasActive =
              cur.activeRootPath !== null &&
              normalizePathKey(cur.activeRootPath) === normalizePathKey(action.rootPath)
            if (removedWasActive) {
              onUpdateStateRef.current({ activeRootPath: null })
            }
            refreshRoots(removedWasActive ? null : undefined)
          })
          break
        case 'change-default-root': {
          const prevDefault = rootsRef.current.find((r) => !r.removable)?.path ?? null
          void window.aiOffice.pickDefaultSaveDir().then((picked) => {
            if (!picked) return
            const cur = stateRef.current
            const wasViewingDefault =
              cur.activeRootPath !== null &&
              prevDefault !== null &&
              normalizePathKey(cur.activeRootPath) === normalizePathKey(prevDefault)
            if (wasViewingDefault) {
              onUpdateStateRef.current({ activeRootPath: picked })
            }
            handleExpandDirs([picked])
            refreshRoots(wasViewingDefault ? picked : undefined)
            notifyFilesChanged()
          })
          break
        }
        case 'refresh-root': {
          const dirsToReload: string[] = []
          if (action.rootPath) {
            dirsToReload.push(action.rootPath)
            for (const listing of Object.values(listingsRef.current)) {
              if (
                isPathUnder(action.rootPath, listing.dir) &&
                expandedDirsRef.current.has(normalizePathKey(listing.dir))
              ) {
                dirsToReload.push(listing.dir)
              }
            }
          } else {
            for (const r of rootsRef.current) dirsToReload.push(r.path)
            for (const listing of Object.values(listingsRef.current)) {
              if (expandedDirsRef.current.has(normalizePathKey(listing.dir))) {
                dirsToReload.push(listing.dir)
              }
            }
          }
          refreshRoots()
          if (dirsToReload.length > 0) loadDirs(dirsToReload)
          break
        }
        case 'set-sort':
          onUpdateStateRef.current({ sortMode: action.sortMode })
          break
        case 'bookmark-move-group':
          void window.aiOffice.setStarredGroup([action.path], action.group).then(() => {
            setBookmarksRefreshNonce((n) => n + 1)
            notifyFilesChanged()
          })
          break
      }
    }
    return window.aiOfficeSidebar?.onMenuAction(handleMenuAction)
  }, [handleOpenFile, handleExpandDirs, loadDirs, refreshRoots])

  const handleOpenVaultMenu = useCallback((x: number, y: number) => {
    void window.aiOfficeSidebar?.showVaultMenu({ x, y })
  }, [])

  const handleOpenHome = useCallback(() => {
    void window.aiOfficeSidebar?.openHome()
  }, [])

  const handleOpenSettings = useCallback(() => {
    void window.aiOfficeSidebar?.openSettings()
  }, [])

  // Track active Home-mode slide transitions when not driven by AppFrame's
  // synchronous `homeSqueezing` prop so `.ws-panel-clip` clips while sliding
  // and restores `overflow: visible` once docked (preserving the 7px resizer hit strip).
  useEffect(() => {
    if (homeSqueezing !== undefined) return
    const prevOpen = prevOpenRef.current
    prevOpenRef.current = state.open
    if (!homeActive || resizing) {
      if (slideFallbackTimerRef.current !== null) {
        window.clearTimeout(slideFallbackTimerRef.current)
        slideFallbackTimerRef.current = null
      }
      setPanelSliding(false)
      return
    }
    if (prevOpen !== state.open) {
      setPanelSliding(true)
      if (slideFallbackTimerRef.current !== null) {
        window.clearTimeout(slideFallbackTimerRef.current)
      }
      slideFallbackTimerRef.current = window.setTimeout(
        () => {
          slideFallbackTimerRef.current = null
          setPanelSliding(false)
        },
        sidebarTransitionDurationMs(state.open) + 50,
      )
    }
  }, [state.open, homeActive, homeSqueezing, resizing])

  useEffect(
    () => () => {
      if (slideFallbackTimerRef.current !== null) {
        window.clearTimeout(slideFallbackTimerRef.current)
      }
    },
    [],
  )

  // Drag resizer clamped to 200..480px, throttled with requestAnimationFrame
  const handleResizePointerDown = (event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.button !== 0) return
    event.preventDefault()
    const el = event.currentTarget
    el.setPointerCapture(event.pointerId)
    setResizing(true)
    onResizingChange?.(true)

    const startX = event.clientX
    const startWidth = stateRef.current.width
    let pendingWidth: number | null = null
    let rafId = 0

    const flushWidth = () => {
      rafId = 0
      if (pendingWidth !== null) {
        onUpdateStateRef.current({ width: pendingWidth })
        pendingWidth = null
      }
    }

    const onMove = (e: PointerEvent) => {
      const dx = rtl ? startX - e.clientX : e.clientX - startX
      const next = clampSidebarWidth(startWidth + dx)
      pendingWidth = next
      if (!rafId) {
        rafId = window.requestAnimationFrame(flushWidth)
      }
    }

    const onEnd = () => {
      el.removeEventListener('pointermove', onMove)
      el.removeEventListener('pointerup', onEnd)
      el.removeEventListener('pointercancel', onEnd)
      if (rafId) {
        window.cancelAnimationFrame(rafId)
        rafId = 0
      }
      if (pendingWidth !== null) {
        onUpdateStateRef.current({ width: pendingWidth })
        pendingWidth = null
      }
      setResizing(false)
      onResizingChange?.(false)
    }

    el.addEventListener('pointermove', onMove)
    el.addEventListener('pointerup', onEnd)
    el.addEventListener('pointercancel', onEnd)
  }

  const handlePanelTransitionEnd = useCallback(
    (event: TransitionEvent<HTMLDivElement>) => {
      if (
        event.target !== event.currentTarget ||
        (event.propertyName !== 'opacity' && event.propertyName !== 'width')
      ) {
        return
      }
      if (slideFallbackTimerRef.current !== null) {
        window.clearTimeout(slideFallbackTimerRef.current)
        slideFallbackTimerRef.current = null
      }
      setPanelSliding(false)
      onPanelTransitionEnd?.(stateRef.current.open)
    },
    [onPanelTransitionEnd],
  )

  const hasUnseenFilesPulse =
    externalSync.pulses.length > 0 && (!state.open || state.activePanel !== 'files')

  const clearRenameRequest = useCallback(() => setRenameRequest(null), [])
  const clearNewFolderRequest = useCallback(() => setNewFolderRequest(null), [])
  const handleRefreshRoots = useCallback(() => refreshRoots(), [refreshRoots])
  const handleSelectRoot = useCallback((rootPath: string | null) => {
    onUpdateStateRef.current({ activeRootPath: rootPath })
  }, [])

  const panelWidth = clampSidebarWidth(state.width)
  const panelVisuallyOpen = state.open
  const panelInert = !state.open
  const effectivePanelSliding =
    homeActive && !resizing && (homeSqueezing !== undefined ? homeSqueezing : panelSliding)
  // Only animate the stage cross-fade when switching panels while the sidebar
  // was ALREADY open; opening from closed uses the outer stage fade/drift.
  const animateStageSwitch =
    prevStageRef.current.open && state.open && prevStageRef.current.panel !== state.activePanel
  prevStageRef.current = { open: state.open, panel: state.activePanel }
  const clipStyle = {
    '--ws-panel-width': `${panelWidth}px`,
  } as CSSProperties

  return (
    <aside
      className={`ws-sidebar${resizing ? ' is-resizing' : ''}${homeActive ? ' is-home-mode' : ' is-doc-mode'}`}
      aria-label={t('wsFiles')}
    >
      <RibbonBar
        open={state.open}
        activePanel={state.activePanel}
        activeRootPath={state.activeRootPath}
        hasUnseenFilesPulse={hasUnseenFilesPulse}
        onSelectPanel={handleSelectPanel}
        onOpenVaultMenu={handleOpenVaultMenu}
        onOpenHome={handleOpenHome}
        onOpenSettings={handleOpenSettings}
      />

      <div
        className={`ws-panel-clip${panelVisuallyOpen ? ' is-open' : ' is-closed'}${effectivePanelSliding ? ' is-sliding' : ''}`}
        style={clipStyle}
        onTransitionEnd={handlePanelTransitionEnd}
      >
        <div
          className={`ws-panel${panelVisuallyOpen ? ' is-open' : ' is-closed'}${effectivePanelSliding ? ' is-sliding' : ''}`}
          aria-hidden={panelInert}
          inert={panelInert}
          onTransitionEnd={handlePanelTransitionEnd}
        >
          <div className="ws-panel-stage">
            <div
              className={`ws-panel-stage-inner${animateStageSwitch ? ' is-switching' : ''}`}
              key={state.activePanel}
            >
              {state.activePanel === 'files' && (
                <FilesPanel
                  roots={roots}
                  activeRootPath={state.activeRootPath}
                  sortMode={state.sortMode}
                  activeFilePath={activeFilePath}
                  pulses={externalSync.pulses}
                  listings={listings}
                  expandedDirs={expandedDirs}
                  onToggleDir={handleToggleDir}
                  onExpandDirs={handleExpandDirs}
                  onCollapseAll={handleCollapseAll}
                  onRefreshDirs={loadDirs}
                  onRefreshRoots={handleRefreshRoots}
                  onOpenFile={handleOpenFile}
                  onOpenVaultMenu={handleOpenVaultMenu}
                  onSelectRoot={handleSelectRoot}
                  renameRequest={renameRequest}
                  onClearRenameRequest={clearRenameRequest}
                  newFolderRequest={newFolderRequest}
                  onClearNewFolderRequest={clearNewFolderRequest}
                />
              )}

              {state.activePanel === 'search' && (
                <SearchPanel
                  roots={roots}
                  activeRootPath={state.activeRootPath}
                  focusNonce={searchFocusNonce}
                  onOpenFile={handleOpenFile}
                  onOpenVaultMenu={handleOpenVaultMenu}
                />
              )}

              {state.activePanel === 'bookmarks' && (
                <BookmarksPanel
                  roots={roots}
                  activeRootPath={state.activeRootPath}
                  activeFilePath={activeFilePath}
                  pulses={externalSync.pulses}
                  refreshNonce={bookmarksRefreshNonce}
                  onOpenFile={handleOpenFile}
                  onOpenVaultMenu={handleOpenVaultMenu}
                />
              )}

              {state.activePanel === 'quick' && (
                <QuickSwitcherPanel
                  roots={roots}
                  activeRootPath={state.activeRootPath}
                  tabs={tabs}
                  listings={listings}
                  focusNonce={quickFocusNonce}
                  onOpenFile={handleOpenFile}
                  onActivateTab={(tabId) => void window.aiOfficeTabs.activate(tabId)}
                  onClose={closeQuickSwitcher}
                  onOpenVaultMenu={handleOpenVaultMenu}
                />
              )}
            </div>
          </div>

          <div
            className={`ws-resizer${resizing ? ' is-dragging' : ''}`}
            role="separator"
            aria-orientation="vertical"
            onPointerDown={handleResizePointerDown}
          />
        </div>
      </div>
    </aside>
  )
}
