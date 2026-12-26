import { prefersReducedMotion, useSpringActiveGlide, useSpringHoverTrack } from '@mifolio/ui'
import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { DragEvent as ReactDragEvent, ReactElement } from 'react'
import { AI_PULSE_DURATION_MS } from '../../../shared/external-sync-api'
import type { ExternalFilePulse } from '../../../shared/external-sync-api'
import type { FileEntry, FolderEntry, FolderListing, FolderRoot } from '../../../shared/home-api'
import type { SidebarSortMode } from '../../../shared/sidebar-api'
import { FileBadge } from '../file-badge'
import { notifyFilesChanged } from '../file-events'
import { useI18n } from '../locale'
import { renamedFileName } from '../TabBar'
import {
  VaultHeader,
  getAncestorDirs,
  getBaseName,
  getDirPath,
  isPathUnder,
  normalizePathKey,
} from './RibbonBar'

const DRAG_SIDEBAR_MIME = 'application/x-mifolio-sidebar-path'

interface FilesPanelProps {
  roots: readonly FolderRoot[]
  activeRootPath: string | null
  sortMode: SidebarSortMode
  activeFilePath?: string
  pulses: readonly ExternalFilePulse[]
  listings: Readonly<Record<string, FolderListing>>
  expandedDirs: ReadonlySet<string>
  onToggleDir: (dir: string) => void
  onExpandDirs: (dirs: string[]) => void
  onCollapseAll: () => void
  onRefreshDirs: (dirs: string[]) => void
  onRefreshRoots: () => void
  onOpenFile: (filePath: string) => void
  onOpenVaultMenu: (x: number, y: number) => void
  onSelectRoot: (rootPath: string | null) => void
  renameRequest: { path: string; isDir: boolean; nonce: number } | null
  onClearRenameRequest: () => void
  newFolderRequest: { dir: string; nonce: number } | null
  onClearNewFolderRequest: () => void
}

function FolderGlyph({ open }: { open: boolean }) {
  if (open) {
    return (
      <svg width="15" height="15" viewBox="0 0 24 24" fill="none" aria-hidden="true">
        <path
          d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"
          stroke="currentColor"
          strokeWidth="1.7"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
    )
  }
  return (
    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="M3.5 6.5A2 2 0 0 1 5.5 4.5h4.2l2 2.2h6.8a2 2 0 0 1 2 2v8.8a2 2 0 0 1-2 2h-13a2 2 0 0 1-2-2V6.5Z"
        stroke="currentColor"
        strokeWidth="1.65"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function ChevronGlyph({ open }: { open: boolean }) {
  return (
    <span className={`ws-chevron${open ? ' is-open' : ''}`} aria-hidden="true">
      <svg width="11" height="11" viewBox="0 0 12 12" fill="none">
        <path
          d="M4.2 2.5 8 6 4.2 9.5"
          stroke="currentColor"
          strokeWidth="1.4"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
    </span>
  )
}

function sortFolders(folders: readonly FolderEntry[], sortMode: SidebarSortMode): FolderEntry[] {
  const list = [...folders]
  list.sort((a, b) => {
    switch (sortMode) {
      case 'name-desc':
        return b.name.localeCompare(a.name, undefined, { numeric: true, sensitivity: 'base' })
      case 'mtime-desc':
        return b.mtimeMs - a.mtimeMs || a.name.localeCompare(b.name)
      case 'mtime-asc':
        return a.mtimeMs - b.mtimeMs || a.name.localeCompare(b.name)
      case 'name-asc':
      default:
        return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' })
    }
  })
  return list
}

function sortFiles(files: readonly FileEntry[], sortMode: SidebarSortMode): FileEntry[] {
  const list = [...files]
  list.sort((a, b) => {
    switch (sortMode) {
      case 'name-desc':
        return b.name.localeCompare(a.name, undefined, { numeric: true, sensitivity: 'base' })
      case 'mtime-desc':
        return b.mtimeMs - a.mtimeMs || a.name.localeCompare(b.name)
      case 'mtime-asc':
        return a.mtimeMs - b.mtimeMs || a.name.localeCompare(b.name)
      case 'name-asc':
      default:
        return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' })
    }
  })
  return list
}

function renderIndentGuides(depth: number): ReactElement[] {
  const guides: ReactElement[] = []
  for (let i = 0; i < depth; i++) {
    guides.push(
      <span
        key={i}
        className="ws-indent-guide"
        style={{ left: `${14 + i * 14}px` }}
        aria-hidden="true"
      />,
    )
  }
  return guides
}

/**
 * Bidirectional damped accordion for folder subtrees.
 * - Lazy-mounts on first open so closed folders carry zero DOM cost.
 * - Waits for `ready` (directory listing loaded) before transitioning 0fr -> 1fr
 *   so even a first-time async folder click unfolds smoothly.
 * - Keeps children mounted during the swift 1fr -> 0fr collapse transition,
 *   cancelling cleanly if re-opened mid-collapse, then unmounts on settle.
 */
function FolderAccordion({
  open,
  ready,
  renderContent,
}: {
  open: boolean
  ready: boolean
  renderContent: () => ReactElement | null
}) {
  const shouldBeOpen = open && ready
  const [mounted, setMounted] = useState(() => shouldBeOpen)
  const [expanded, setExpanded] = useState(() => shouldBeOpen)
  const wrapRef = useRef<HTMLDivElement>(null)

  useEffect(() => {
    if (shouldBeOpen) {
      if (!mounted) {
        setMounted(true)
        if (prefersReducedMotion()) setExpanded(true)
        return
      }
      if (!expanded) {
        if (prefersReducedMotion()) {
          setExpanded(true)
          return
        }
        // Double-rAF guarantees one painted 0fr frame before transitioning to 1fr
        let raf2 = 0
        const raf1 = requestAnimationFrame(() => {
          raf2 = requestAnimationFrame(() => setExpanded(true))
        })
        return () => {
          cancelAnimationFrame(raf1)
          cancelAnimationFrame(raf2)
        }
      }
      return
    }

    if (mounted) {
      setExpanded(false)
      if (prefersReducedMotion()) {
        setMounted(false)
        return
      }
      const timer = window.setTimeout(() => setMounted(false), 240)
      return () => window.clearTimeout(timer)
    }
    return
  }, [shouldBeOpen, mounted, expanded])

  if (!mounted) return null
  const content = renderContent()
  if (!content) return null

  return (
    <div
      ref={wrapRef}
      className={`ws-tree-accordion${expanded ? ' is-open' : ''}`}
      onTransitionEnd={(event) => {
        if (
          event.target === wrapRef.current &&
          event.propertyName === 'grid-template-rows' &&
          !shouldBeOpen
        ) {
          setMounted(false)
        }
      }}
    >
      <div className="ws-tree-accordion-inner">{content}</div>
    </div>
  )
}

export function FilesPanel({
  roots,
  activeRootPath,
  sortMode,
  activeFilePath,
  pulses,
  listings,
  expandedDirs,
  onToggleDir,
  onExpandDirs,
  onCollapseAll,
  onRefreshDirs,
  onRefreshRoots,
  onOpenFile,
  onOpenVaultMenu,
  onSelectRoot,
  renameRequest,
  onClearRenameRequest,
  newFolderRequest,
  onClearNewFolderRequest,
}: FilesPanelProps) {
  const { t } = useI18n()
  const scrollRef = useRef<HTMLDivElement>(null)
  const hoverIndicatorRef = useRef<HTMLSpanElement>(null)
  const activeIndicatorRef = useRef<HTMLSpanElement>(null)
  const activeAccentRef = useRef<HTMLSpanElement>(null)
  const [selectedDir, setSelectedDir] = useState<string | null>(null)
  const [dropTargetDir, setDropTargetDir] = useState<string | null>(null)
  const [now, setNow] = useState(() => Date.now())

  // Inline rename state
  const [renaming, setRenaming] = useState<{ path: string; isDir: boolean; value: string } | null>(
    null,
  )
  const renamingRef = useRef(renaming)
  renamingRef.current = renaming

  // Inline new folder state
  const [creatingFolder, setCreatingFolder] = useState<{ dir: string; value: string } | null>(null)
  const creatingFolderRef = useRef(creatingFolder)
  creatingFolderRef.current = creatingFolder

  // Tick timer only while at least one AI pulse is still within the 15s active pill window
  const hasRecentAiPulse = useMemo(
    () =>
      pulses.some((p) => p.state !== 'conflict' && Date.now() - p.updatedAt < AI_PULSE_DURATION_MS),
    [pulses],
  )

  useEffect(() => {
    if (!hasRecentAiPulse) return
    setNow(Date.now())
    const id = window.setInterval(() => setNow(Date.now()), 2000)
    return () => window.clearInterval(id)
  }, [hasRecentAiPulse])

  // Pulse lookup map keyed by normalized file path
  const pulseMap = useMemo(() => {
    const map = new Map<string, ExternalFilePulse>()
    for (const pulse of pulses) {
      map.set(normalizePathKey(pulse.filePath), pulse)
    }
    return map
  }, [pulses])

  // Apply external rename requests from native context menu
  useEffect(() => {
    if (!renameRequest) return
    setRenaming({
      path: renameRequest.path,
      isDir: renameRequest.isDir,
      value: getBaseName(renameRequest.path),
    })
    onClearRenameRequest()
  }, [renameRequest, onClearRenameRequest])

  // Apply external new-folder requests from native context menu
  useEffect(() => {
    if (!newFolderRequest) return
    onExpandDirs([newFolderRequest.dir])
    setCreatingFolder({ dir: newFolderRequest.dir, value: '' })
    onClearNewFolderRequest()
  }, [newFolderRequest, onExpandDirs, onClearNewFolderRequest])

  const activeRoot = useMemo(() => {
    if (activeRootPath) {
      return (
        roots.find((r) => normalizePathKey(r.path) === normalizePathKey(activeRootPath)) ?? null
      )
    }
    if (roots.length === 1) return roots[0]
    return null
  }, [roots, activeRootPath])

  const defaultActionDir = useMemo(() => {
    if (selectedDir) {
      if (!activeRoot || isPathUnder(activeRoot.path, selectedDir)) {
        return selectedDir
      }
    }
    if (activeFilePath) {
      const dir = getDirPath(activeFilePath)
      if (activeRoot && isPathUnder(activeRoot.path, dir)) return dir
      if (!activeRoot && roots.some((r) => isPathUnder(r.path, dir))) return dir
    }
    if (activeRoot) return activeRoot.path
    return roots.find((r) => r.usable)?.path ?? roots[0]?.path ?? ''
  }, [selectedDir, activeRoot, activeFilePath, roots])

  const activeFileKey = activeFilePath ? normalizePathKey(activeFilePath) : ''

  const findTreeRow = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const rows = container.querySelectorAll<HTMLElement>('.ws-tree-row[data-ws-path]')
    for (const row of rows) {
      if (row.dataset.wsPath === key) return row
    }
    return null
  }, [])

  useSpringHoverTrack({
    containerRef: scrollRef,
    indicatorRef: hoverIndicatorRef,
    itemSelector: '.ws-tree-row',
    skipSelector: '.is-active, .is-drop-target',
    axis: 'y',
    preset: 'treeHover',
    activeClass: 'has-hover-indicator',
  })

  useSpringActiveGlide({
    containerRef: scrollRef,
    indicatorRef: activeIndicatorRef,
    accentRef: activeAccentRef,
    accentInsetPx: 5,
    activeKey: activeFileKey || null,
    findElement: findTreeRow,
    axis: 'y',
    preset: 'treeActive',
    glidingClass: 'is-active-gliding',
  })

  const commitRename = () => {
    const cur = renamingRef.current
    renamingRef.current = null
    setRenaming(null)
    window.aiOfficeSidebar?.setInputFocusLock(false)
    if (!cur) return
    const trimmed = cur.value.trim()
    if (!trimmed) return
    const original = getBaseName(cur.path)
    const nextName = cur.isDir ? trimmed : renamedFileName(cur.path, trimmed)
    if (nextName === original) return
    const parent = getDirPath(cur.path)
    const promise = cur.isDir
      ? window.aiOffice.renameFolder(cur.path, nextName)
      : window.aiOffice.renameFile(cur.path, nextName)
    void promise.then((res) => {
      if (!res.ok) {
        window.alert(res.error ?? t('renameFailed'))
        return
      }
      onRefreshDirs([parent])
      notifyFilesChanged()
    })
  }

  const cancelRename = () => {
    renamingRef.current = null
    setRenaming(null)
    window.aiOfficeSidebar?.setInputFocusLock(false)
  }

  const commitNewFolder = () => {
    const cur = creatingFolderRef.current
    creatingFolderRef.current = null
    setCreatingFolder(null)
    window.aiOfficeSidebar?.setInputFocusLock(false)
    if (!cur) return
    const trimmed = cur.value.trim()
    if (!trimmed) return
    void window.aiOffice.createFolder(cur.dir, trimmed).then((res) => {
      if (!res.ok) {
        window.alert(res.error ?? t('renameFailed'))
        return
      }
      onRefreshDirs([cur.dir])
      if (res.path) onExpandDirs([cur.dir, res.path])
    })
  }

  const cancelNewFolder = () => {
    creatingFolderRef.current = null
    setCreatingFolder(null)
    window.aiOfficeSidebar?.setInputFocusLock(false)
  }

  const handleRevealActive = () => {
    if (!activeFilePath) return
    let bestRoot: FolderRoot | null = null
    for (const r of roots) {
      if (
        isPathUnder(r.path, activeFilePath) &&
        (!bestRoot || r.path.length > bestRoot.path.length)
      ) {
        bestRoot = r
      }
    }
    if (!bestRoot) return
    if (activeRootPath && normalizePathKey(activeRootPath) !== normalizePathKey(bestRoot.path)) {
      onSelectRoot(bestRoot.path)
    }
    const ancestors = getAncestorDirs(activeFilePath, bestRoot.path)
    onExpandDirs(ancestors)
    const targetKey = normalizePathKey(activeFilePath)
    window.setTimeout(() => {
      const container = scrollRef.current
      if (!container) return
      const nodes = container.querySelectorAll<HTMLElement>('[data-ws-path]')
      for (const node of nodes) {
        if (node.dataset.wsPath === targetKey) {
          node.scrollIntoView({ block: 'center', behavior: 'smooth' })
          break
        }
      }
    }, 120)
  }

  const handleDropIntoDir = (event: ReactDragEvent, targetDir: string) => {
    event.preventDefault()
    event.stopPropagation()
    setDropTargetDir(null)

    if (event.dataTransfer.files && event.dataTransfer.files.length > 0) {
      const droppedPaths: string[] = []
      for (const file of Array.from(event.dataTransfer.files)) {
        const resolved = window.aiOffice.pathForFile?.(file)
        if (resolved) droppedPaths.push(resolved)
      }
      if (droppedPaths.length > 0) {
        void window.aiOffice.dropFolderRoots(droppedPaths).then(() => {
          onRefreshRoots()
        })
      }
      return
    }

    const srcPath = event.dataTransfer.getData(DRAG_SIDEBAR_MIME)
    if (!srcPath || !targetDir) return
    if (normalizePathKey(srcPath) === normalizePathKey(targetDir)) return
    if (isPathUnder(srcPath, targetDir)) return
    const srcParent = getDirPath(srcPath)
    if (normalizePathKey(srcParent) === normalizePathKey(targetDir)) return

    void window.aiOffice.movePaths([srcPath], targetDir, 'keepBoth').then(() => {
      onRefreshDirs([srcParent, targetDir])
      notifyFilesChanged()
    })
  }

  const folderHasDescendantPulse = (folderPath: string): boolean => {
    for (const pulse of pulses) {
      if (isPathUnder(folderPath, pulse.filePath)) return true
    }
    return false
  }

  const visibleCount = useMemo(() => {
    const countDir = (dir: string): number => {
      const listing = listings[normalizePathKey(dir)]
      if (!listing) return 0
      let total = listing.folders.length + listing.files.length
      for (const folder of listing.folders) {
        if (expandedDirs.has(normalizePathKey(folder.path))) {
          total += countDir(folder.path)
        }
      }
      return total
    }
    if (roots.length === 0) return 0
    if (activeRoot) return countDir(activeRoot.path)
    let total = roots.length
    for (const root of roots) {
      if (expandedDirs.has(normalizePathKey(root.path))) {
        total += countDir(root.path)
      }
    }
    return total
  }, [roots, activeRoot, listings, expandedDirs])

  const renderNewFolderRow = (dir: string, depth: number): ReactElement | null => {
    if (!creatingFolder || normalizePathKey(creatingFolder.dir) !== normalizePathKey(dir)) {
      return null
    }
    return (
      <div
        key={`__new_folder__:${dir}`}
        className="ws-tree-row"
        style={{ paddingLeft: `${8 + depth * 14}px` }}
      >
        {renderIndentGuides(depth)}
        <span className="ws-chevron-spacer" />
        <span className="ws-folder-icon">
          <FolderGlyph open={false} />
        </span>
        <input
          className="ws-inline-input"
          autoFocus
          value={creatingFolder.value}
          placeholder={t('wsNewFolderPlaceholder')}
          aria-label={t('wsNewFolder')}
          onFocus={() => window.aiOfficeSidebar?.setInputFocusLock(true)}
          onChange={(event) => setCreatingFolder({ dir, value: event.target.value })}
          onKeyDown={(event) => {
            if (event.nativeEvent.isComposing) return
            if (event.key === 'Enter') {
              event.preventDefault()
              commitNewFolder()
            } else if (event.key === 'Escape') {
              event.preventDefault()
              cancelNewFolder()
            }
          }}
          onBlur={commitNewFolder}
        />
      </div>
    )
  }

  const renderDirChildren = (dir: string, depth: number): ReactElement[] => {
    const key = normalizePathKey(dir)
    const listing = listings[key]
    const nodes: ReactElement[] = []

    const newFolderRow = renderNewFolderRow(dir, depth)
    if (newFolderRow) nodes.push(newFolderRow)

    if (!listing) return nodes

    const folders = sortFolders(listing.folders, sortMode)
    const files = sortFiles(listing.files, sortMode)

    for (const folder of folders) {
      const fKey = normalizePathKey(folder.path)
      const isOpen = expandedDirs.has(fKey)
      const isRenamingThis =
        renaming !== null && renaming.isDir && normalizePathKey(renaming.path) === fKey
      const isDrop = dropTargetDir !== null && normalizePathKey(dropTargetDir) === fKey
      const showCollapsedDot = !isOpen && folderHasDescendantPulse(folder.path)

      nodes.push(
        <div
          key={`dir:${folder.path}`}
          data-ws-path={fKey}
          className={`ws-tree-row${isDrop ? ' is-drop-target' : ''}`}
          style={{ paddingLeft: `${8 + depth * 14}px` }}
          title={folder.path}
          draggable={!isRenamingThis}
          onClick={() => {
            setSelectedDir(folder.path)
            onToggleDir(folder.path)
          }}
          onContextMenu={(event) => {
            event.preventDefault()
            setSelectedDir(folder.path)
            void window.aiOfficeSidebar?.showEntryMenu({
              path: folder.path,
              name: folder.name,
              isDir: true,
              starred: false,
              x: Math.round(event.clientX),
              y: Math.round(event.clientY),
            })
          }}
          onDragStart={(event) => {
            event.dataTransfer.setData(DRAG_SIDEBAR_MIME, folder.path)
            event.dataTransfer.effectAllowed = 'move'
          }}
          onDragOver={(event) => {
            event.preventDefault()
            event.stopPropagation()
            if (dropTargetDir !== folder.path) setDropTargetDir(folder.path)
          }}
          onDragLeave={(event) => {
            if (!event.currentTarget.contains(event.relatedTarget as Node | null)) {
              if (dropTargetDir === folder.path) setDropTargetDir(null)
            }
          }}
          onDrop={(event) => handleDropIntoDir(event, folder.path)}
        >
          {renderIndentGuides(depth)}
          <ChevronGlyph open={isOpen} />
          <span className="ws-folder-icon">
            <FolderGlyph open={isOpen} />
          </span>
          {isRenamingThis ? (
            <input
              className="ws-inline-input"
              autoFocus
              value={renaming.value}
              aria-label={t('rename')}
              onClick={(event) => event.stopPropagation()}
              onFocus={(event) => {
                window.aiOfficeSidebar?.setInputFocusLock(true)
                event.currentTarget.select()
              }}
              onChange={(event) => setRenaming({ ...renaming, value: event.target.value })}
              onKeyDown={(event) => {
                if (event.nativeEvent.isComposing) return
                if (event.key === 'Enter') {
                  event.preventDefault()
                  commitRename()
                } else if (event.key === 'Escape') {
                  event.preventDefault()
                  cancelRename()
                }
              }}
              onBlur={commitRename}
            />
          ) : (
            <span className="ws-row-label">{folder.name}</span>
          )}
          {showCollapsedDot && <span className="ws-quiet-dot" aria-hidden="true" />}
        </div>,
      )

      const hasFolderListing = Boolean(listings[fKey])
      const hasNewFolderInside =
        creatingFolder !== null && normalizePathKey(creatingFolder.dir) === fKey
      nodes.push(
        <FolderAccordion
          key={`children:${folder.path}`}
          open={isOpen}
          ready={hasFolderListing || hasNewFolderInside}
          renderContent={() => {
            const children = renderDirChildren(folder.path, depth + 1)
            if (children.length > 0) return <>{children}</>
            if (hasFolderListing) {
              return (
                <div
                  className="ws-folder-empty-row"
                  style={{ paddingLeft: `${26 + (depth + 1) * 14}px` }}
                >
                  {t('wsFolderEmpty')}
                </div>
              )
            }
            return null
          }}
        />,
      )
    }

    for (const file of files) {
      const fileKey = normalizePathKey(file.path)
      const isActive = activeFileKey !== '' && fileKey === activeFileKey
      const isRenamingThis =
        renaming !== null && !renaming.isDir && normalizePathKey(renaming.path) === fileKey
      const pulse = pulseMap.get(fileKey)
      const isConflict = pulse?.state === 'conflict'
      const isRecentAi =
        pulse !== undefined && !isConflict && now - pulse.updatedAt < AI_PULSE_DURATION_MS
      const isQuietAi = pulse !== undefined && !isConflict && !isRecentAi

      nodes.push(
        <div
          key={`file:${file.path}`}
          data-ws-path={fileKey}
          className={`ws-tree-row${isActive ? ' is-active' : ''}${isRecentAi && !isActive ? ' is-ai-pulse' : ''}`}
          style={{ paddingLeft: `${8 + depth * 14}px` }}
          title={file.path}
          draggable={!isRenamingThis}
          onClick={() => {
            setSelectedDir(getDirPath(file.path))
            onOpenFile(file.path)
          }}
          onContextMenu={(event) => {
            event.preventDefault()
            setSelectedDir(getDirPath(file.path))
            void window.aiOfficeSidebar?.showEntryMenu({
              path: file.path,
              name: file.name,
              isDir: false,
              starred: file.starred,
              x: Math.round(event.clientX),
              y: Math.round(event.clientY),
            })
          }}
          onDragStart={(event) => {
            event.dataTransfer.setData(DRAG_SIDEBAR_MIME, file.path)
            event.dataTransfer.effectAllowed = 'move'
          }}
        >
          {renderIndentGuides(depth)}
          <span className="ws-chevron-spacer" />
          <span className="ws-file-icon">
            <FileBadge ext={file.ext} size={20} />
          </span>
          {isRenamingThis ? (
            <input
              className="ws-inline-input"
              autoFocus
              value={renaming.value}
              aria-label={t('rename')}
              onClick={(event) => event.stopPropagation()}
              onFocus={(event) => {
                window.aiOfficeSidebar?.setInputFocusLock(true)
                const dot = event.currentTarget.value.lastIndexOf('.')
                if (dot > 0) event.currentTarget.setSelectionRange(0, dot)
                else event.currentTarget.select()
              }}
              onChange={(event) => setRenaming({ ...renaming, value: event.target.value })}
              onKeyDown={(event) => {
                if (event.nativeEvent.isComposing) return
                if (event.key === 'Enter') {
                  event.preventDefault()
                  commitRename()
                } else if (event.key === 'Escape') {
                  event.preventDefault()
                  cancelRename()
                }
              }}
              onBlur={commitRename}
            />
          ) : (
            <span className="ws-row-label">{file.name}</span>
          )}
          {!isRenamingThis && isConflict && (
            <span className="ws-badge ws-badge-conflict">{t('wsConflictBadge')}</span>
          )}
          {!isRenamingThis && isRecentAi && (
            <span className="ws-badge ws-badge-ai">
              <span className="ws-pulse-dot" aria-hidden="true" />
              {t('wsAiUpdated')}
            </span>
          )}
          {!isRenamingThis && isQuietAi && <span className="ws-quiet-dot" aria-hidden="true" />}
        </div>,
      )
    }

    return nodes
  }

  const renderTreeContent = (): ReactElement => {
    if (roots.length === 0) {
      return (
        <div className="ws-empty">
          <span>{t('wsEmptyWorkspaces')}</span>
          <button
            type="button"
            className="ws-empty-btn"
            onClick={() =>
              void window.aiOffice.addFolderRoot().then((added) => {
                if (added) {
                  onSelectRoot(added.path)
                  onExpandDirs([added.path])
                  onRefreshRoots()
                }
              })
            }
          >
            {t('wsAddWorkspace')}
          </button>
        </div>
      )
    }

    // Single active root (either explicitly picked or only 1 workspace exists): render contents at depth 0
    if (activeRoot) {
      const children = renderDirChildren(activeRoot.path, 0)
      if (children.length === 0 && listings[normalizePathKey(activeRoot.path)]) {
        return <div className="ws-empty">{t('wsFolderEmpty')}</div>
      }
      return <>{children}</>
    }

    // Multiple roots in "All workspaces" view: render each root as a collapsible depth-0 folder
    const rootNodes: ReactElement[] = []
    for (const root of roots) {
      const rKey = normalizePathKey(root.path)
      const isOpen = expandedDirs.has(rKey)
      const isDrop = dropTargetDir !== null && normalizePathKey(dropTargetDir) === rKey
      const showCollapsedDot = !isOpen && folderHasDescendantPulse(root.path)

      rootNodes.push(
        <div
          key={`root:${root.path}`}
          data-ws-path={rKey}
          className={`ws-tree-row${isDrop ? ' is-drop-target' : ''}${!root.readable ? ' is-muted' : ''}`}
          style={{ paddingLeft: '8px' }}
          title={root.path}
          onClick={() => {
            setSelectedDir(root.path)
            onToggleDir(root.path)
          }}
          onContextMenu={(event) => {
            event.preventDefault()
            setSelectedDir(root.path)
            void window.aiOfficeSidebar?.showEntryMenu({
              path: root.path,
              name: root.name,
              isDir: true,
              starred: false,
              isRoot: true,
              removableRoot: root.removable,
              x: Math.round(event.clientX),
              y: Math.round(event.clientY),
            })
          }}
          onDragOver={(event) => {
            event.preventDefault()
            event.stopPropagation()
            if (dropTargetDir !== root.path) setDropTargetDir(root.path)
          }}
          onDragLeave={(event) => {
            if (!event.currentTarget.contains(event.relatedTarget as Node | null)) {
              if (dropTargetDir === root.path) setDropTargetDir(null)
            }
          }}
          onDrop={(event) => handleDropIntoDir(event, root.path)}
        >
          <ChevronGlyph open={isOpen} />
          <span className="ws-folder-icon">
            <FolderGlyph open={isOpen} />
          </span>
          <span className="ws-row-label">{root.name}</span>
          {showCollapsedDot && <span className="ws-quiet-dot" aria-hidden="true" />}
          <button
            type="button"
            className="ws-row-more-btn"
            title={root.name}
            aria-label={root.name}
            onClick={(event) => {
              event.stopPropagation()
              setSelectedDir(root.path)
              const rect = event.currentTarget.getBoundingClientRect()
              void window.aiOfficeSidebar?.showEntryMenu({
                path: root.path,
                name: root.name,
                isDir: true,
                starred: false,
                isRoot: true,
                removableRoot: root.removable,
                x: Math.round(rect.left),
                y: Math.round(rect.bottom + 2),
              })
            }}
          >
            <svg width="13" height="13" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true">
              <circle cx="3.2" cy="8" r="1.25" />
              <circle cx="8" cy="8" r="1.25" />
              <circle cx="12.8" cy="8" r="1.25" />
            </svg>
          </button>
        </div>,
      )
      const hasRootListing = Boolean(listings[rKey])
      const hasNewFolderInRoot =
        creatingFolder !== null && normalizePathKey(creatingFolder.dir) === rKey
      rootNodes.push(
        <FolderAccordion
          key={`root-children:${root.path}`}
          open={isOpen}
          ready={hasRootListing || hasNewFolderInRoot}
          renderContent={() => {
            const rootChildren = renderDirChildren(root.path, 1)
            if (rootChildren.length > 0) return <>{rootChildren}</>
            if (hasRootListing) {
              return (
                <div className="ws-folder-empty-row" style={{ paddingLeft: `${26 + 1 * 14}px` }}>
                  {t('wsFolderEmpty')}
                </div>
              )
            }
            return null
          }}
        />,
      )
    }
    return <>{rootNodes}</>
  }

  const treeContent = renderTreeContent()

  return (
    <div className="ws-panel-inner">
      <VaultHeader
        roots={roots}
        activeRootPath={activeRootPath}
        onOpenVaultMenu={onOpenVaultMenu}
      />

      <div className="ws-panel-header">
        <span className="ws-panel-title">{t('wsFiles')}</span>
        <div className="ws-panel-actions">
          <button
            type="button"
            className="ws-icon-btn"
            title={t('wsNewFile')}
            aria-label={t('wsNewFile')}
            disabled={!defaultActionDir}
            onClick={(event) => {
              if (!defaultActionDir) return
              const rect = event.currentTarget.getBoundingClientRect()
              void window.aiOfficeSidebar?.showNewFileMenu({
                dir: defaultActionDir,
                x: Math.round(rect.left),
                y: Math.round(rect.bottom + 2),
              })
            }}
          >
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <path
                d="M14 3.5H7a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8.5L14 3.5Z"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinejoin="round"
              />
              <path
                d="M14 3.5V8.5h5M12 12v5M9.5 14.5h5"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          </button>

          <button
            type="button"
            className="ws-icon-btn"
            title={t('wsNewFolder')}
            aria-label={t('wsNewFolder')}
            disabled={!defaultActionDir}
            onClick={() => {
              if (!defaultActionDir) return
              onExpandDirs([defaultActionDir])
              setCreatingFolder({ dir: defaultActionDir, value: '' })
            }}
          >
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <path
                d="M3.5 6.5A2 2 0 0 1 5.5 4.5h4.2l2 2.2h6.8a2 2 0 0 1 2 2v8.8a2 2 0 0 1-2 2h-13a2 2 0 0 1-2-2V6.5Z"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinejoin="round"
              />
              <path
                d="M12 10.8v5M9.5 13.3h5"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinecap="round"
              />
            </svg>
          </button>

          <button
            type="button"
            className="ws-icon-btn"
            title={t('wsRevealActive')}
            aria-label={t('wsRevealActive')}
            disabled={!activeFilePath}
            onClick={handleRevealActive}
          >
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <circle cx="12" cy="12" r="5.5" stroke="currentColor" strokeWidth="1.6" />
              <path
                d="M12 3v3M12 18v3M3 12h3M18 12h3"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinecap="round"
              />
            </svg>
          </button>

          <button
            type="button"
            className="ws-icon-btn"
            title={t('wsCollapseAll')}
            aria-label={t('wsCollapseAll')}
            onClick={onCollapseAll}
          >
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <path
                d="m7 4 5 5 5-5M7 20l5-5 5 5"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          </button>

          <button
            type="button"
            className="ws-icon-btn"
            title={t('wsSort')}
            aria-label={t('wsSort')}
            onClick={(event) => {
              const rect = event.currentTarget.getBoundingClientRect()
              void window.aiOfficeSidebar?.showSortMenu({
                x: Math.round(rect.left),
                y: Math.round(rect.bottom + 2),
              })
            }}
          >
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <path
                d="M8 5v14M8 5 4.5 8.5M8 5l3.5 3.5M16 19V5M16 19l-3.5-3.5M16 19l3.5-3.5"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          </button>
        </div>
      </div>

      <div
        className="ws-scroll"
        ref={scrollRef}
        onDragOver={(event) => {
          event.preventDefault()
        }}
        onDrop={(event) => {
          const target = activeRoot?.path ?? defaultActionDir
          if (target) handleDropIntoDir(event, target)
        }}
      >
        <span className="ws-hover-indicator" ref={hoverIndicatorRef} aria-hidden="true" />
        <span className="ws-active-indicator" ref={activeIndicatorRef} aria-hidden="true" />
        <span className="ws-active-accent" ref={activeAccentRef} aria-hidden="true" />
        <div className="ws-tree-content">{treeContent}</div>
      </div>

      <div className="ws-footer">
        <span className="ws-footer-left">
          <span className="ws-live-dot" aria-hidden="true" />
          <span>{t('wsLiveWatch')}</span>
        </span>
        <span className="ws-footer-right">{t('wsItemCount', { n: visibleCount })}</span>
      </div>
    </div>
  )
}
