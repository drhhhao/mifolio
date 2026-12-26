import { useSpringActiveGlide, useSpringHoverTrack } from '@mifolio/ui'
import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { AI_PULSE_DURATION_MS } from '../../../shared/external-sync-api'
import type { ExternalFilePulse } from '../../../shared/external-sync-api'
import type { FolderRoot, RecentEntry } from '../../../shared/home-api'
import { FileBadge } from '../file-badge'
import { notifyFilesChanged, onFilesChanged } from '../file-events'
import { useI18n } from '../locale'
import { VaultHeader, getParentFolderName, isPathUnder, normalizePathKey } from './RibbonBar'

interface BookmarksPanelProps {
  roots: readonly FolderRoot[]
  activeRootPath: string | null
  activeFilePath?: string
  pulses: readonly ExternalFilePulse[]
  refreshNonce: number
  onOpenFile: (filePath: string) => void
  onOpenVaultMenu: (x: number, y: number) => void
}

const UNGROUPED_KEY = '__ungrouped__'

export function BookmarksPanel({
  roots,
  activeRootPath,
  activeFilePath,
  pulses,
  refreshNonce,
  onOpenFile,
  onOpenVaultMenu,
}: BookmarksPanelProps) {
  const { t } = useI18n()
  const scrollRef = useRef<HTMLDivElement>(null)
  const hoverIndicatorRef = useRef<HTMLSpanElement>(null)
  const activeIndicatorRef = useRef<HTMLSpanElement>(null)
  const activeAccentRef = useRef<HTMLSpanElement>(null)
  const [entries, setEntries] = useState<RecentEntry[]>([])
  const [groups, setGroups] = useState<string[]>([])
  const [collapsedGroups, setCollapsedGroups] = useState<ReadonlySet<string>>(() => new Set())
  const [now, setNow] = useState(() => Date.now())

  useEffect(() => {
    let alive = true
    const load = () => {
      void Promise.all([
        window.aiOffice.starred({ limit: 500 }),
        window.aiOffice.starredGroups(),
      ]).then(([page, groupNames]) => {
        if (!alive) return
        setEntries(page.entries)
        setGroups(groupNames)
      })
    }
    load()
    const offFiles = onFilesChanged(load)
    return () => {
      alive = false
      offFiles()
    }
  }, [refreshNonce])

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

  const pulseMap = useMemo(() => {
    const map = new Map<string, ExternalFilePulse>()
    for (const p of pulses) map.set(normalizePathKey(p.filePath), p)
    return map
  }, [pulses])

  const visibleEntries = useMemo(() => {
    if (!activeRootPath) return entries
    return entries.filter((e) => isPathUnder(activeRootPath, e.path))
  }, [entries, activeRootPath])

  const sections = useMemo(() => {
    const byGroup = new Map<string, RecentEntry[]>()
    for (const entry of visibleEntries) {
      const key = entry.group || UNGROUPED_KEY
      const bucket = byGroup.get(key)
      if (bucket) bucket.push(entry)
      else byGroup.set(key, [entry])
    }
    const ordered: Array<{ key: string; name: string | null; items: RecentEntry[] }> = []
    for (const name of groups) {
      const items = byGroup.get(name)
      if (items && items.length > 0) {
        ordered.push({ key: name, name, items })
        byGroup.delete(name)
      }
    }
    for (const [key, items] of byGroup) {
      if (key !== UNGROUPED_KEY && items.length > 0) {
        ordered.push({ key, name: key, items })
      }
    }
    const ungrouped = byGroup.get(UNGROUPED_KEY)
    if (ungrouped && ungrouped.length > 0) {
      ordered.push({ key: UNGROUPED_KEY, name: null, items: ungrouped })
    }
    return ordered
  }, [visibleEntries, groups])

  const activeFileKey = activeFilePath ? normalizePathKey(activeFilePath) : ''

  const findBookmarkRow = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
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
    skipSelector: '.is-active',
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
    findElement: findBookmarkRow,
    axis: 'y',
    preset: 'treeActive',
    glidingClass: 'is-active-gliding',
  })
  const activeIsStarred = useMemo(
    () => activeFileKey !== '' && entries.some((e) => normalizePathKey(e.path) === activeFileKey),
    [entries, activeFileKey],
  )

  const toggleGroup = (key: string) => {
    setCollapsedGroups((prev) => {
      const next = new Set(prev)
      if (next.has(key)) next.delete(key)
      else next.add(key)
      return next
    })
  }

  const collapseAll = () => {
    setCollapsedGroups(new Set(sections.map((s) => s.key)))
  }

  return (
    <div className="ws-panel-inner">
      <VaultHeader
        roots={roots}
        activeRootPath={activeRootPath}
        onOpenVaultMenu={onOpenVaultMenu}
      />

      <div className="ws-panel-header">
        <span className="ws-panel-title">{t('wsBookmarks')}</span>
        <div className="ws-panel-actions">
          <button
            type="button"
            className="ws-icon-btn"
            title={activeIsStarred ? t('unstar') : t('wsBookmarkActive')}
            aria-label={activeIsStarred ? t('unstar') : t('wsBookmarkActive')}
            disabled={!activeFilePath}
            onClick={() => {
              if (!activeFilePath) return
              void window.aiOffice.toggleStar(activeFilePath).then(() => {
                notifyFilesChanged()
              })
            }}
          >
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <path
                d="M6.5 4.5h11a1 1 0 0 1 1 1v14.8l-6.5-4.3-6.5 4.3V5.5a1 1 0 0 1 1-1Z"
                stroke="currentColor"
                strokeWidth="1.6"
                fill={activeIsStarred ? 'currentColor' : 'none'}
                strokeLinejoin="round"
              />
            </svg>
          </button>

          <button
            type="button"
            className="ws-icon-btn"
            title={t('wsCollapseAll')}
            aria-label={t('wsCollapseAll')}
            onClick={collapseAll}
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
        </div>
      </div>

      <div className="ws-scroll" ref={scrollRef}>
        <span className="ws-hover-indicator" ref={hoverIndicatorRef} aria-hidden="true" />
        <span className="ws-active-indicator" ref={activeIndicatorRef} aria-hidden="true" />
        <span className="ws-active-accent" ref={activeAccentRef} aria-hidden="true" />
        <div className="ws-tree-content">
          {sections.length === 0 ? (
            <div className="ws-empty">{t('wsBookmarksEmpty')}</div>
          ) : (
            sections.map((section) => {
              const isCollapsed = collapsedGroups.has(section.key)
              const sectionLabel = section.name ?? t('wsBookmarksDefaultGroup')
              return (
                <div key={section.key}>
                  <button
                    type="button"
                    className="ws-section-head"
                    aria-expanded={!isCollapsed}
                    onClick={() => toggleGroup(section.key)}
                  >
                    <span
                      className={`ws-chevron${!isCollapsed ? ' is-open' : ''}`}
                      aria-hidden="true"
                    >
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
                    <span className="ws-section-label">{sectionLabel}</span>
                    <span className="ws-section-count">{section.items.length}</span>
                  </button>

                  <div
                    className={`ws-tree-accordion${!isCollapsed ? ' is-open' : ''}`}
                    aria-hidden={isCollapsed}
                    inert={isCollapsed}
                  >
                    <div className="ws-tree-accordion-inner">
                      {section.items.map((entry) => {
                        const entryKey = normalizePathKey(entry.path)
                        const isActive = activeFileKey !== '' && entryKey === activeFileKey
                        const pulse = pulseMap.get(entryKey)
                        const isConflict = pulse?.state === 'conflict'
                        const isRecentAi =
                          pulse !== undefined &&
                          !isConflict &&
                          now - pulse.updatedAt < AI_PULSE_DURATION_MS
                        const isQuietAi = pulse !== undefined && !isConflict && !isRecentAi
                        const parentName = getParentFolderName(entry.path)

                        return (
                          <div
                            key={entry.path}
                            data-ws-path={entryKey}
                            className={`ws-tree-row${isActive ? ' is-active' : ''}${isRecentAi && !isActive ? ' is-ai-pulse' : ''}`}
                            style={{ paddingLeft: '14px' }}
                            title={entry.path}
                            onClick={() => onOpenFile(entry.path)}
                            onContextMenu={(event) => {
                              event.preventDefault()
                              void window.aiOfficeSidebar?.showBookmarkMenu({
                                path: entry.path,
                                groups,
                                currentGroup: entry.group,
                                x: Math.round(event.clientX),
                                y: Math.round(event.clientY),
                              })
                            }}
                          >
                            <span className="ws-file-icon">
                              <FileBadge ext={entry.ext} size={20} />
                            </span>
                            <span className="ws-row-label">{entry.name}</span>
                            {isConflict ? (
                              <span className="ws-badge ws-badge-conflict">
                                {t('wsConflictBadge')}
                              </span>
                            ) : isRecentAi ? (
                              <span className="ws-badge ws-badge-ai">
                                <span className="ws-pulse-dot" aria-hidden="true" />
                                {t('wsAiUpdated')}
                              </span>
                            ) : isQuietAi ? (
                              <span className="ws-quiet-dot" aria-hidden="true" />
                            ) : (
                              parentName && <span className="ws-row-sub">{parentName}</span>
                            )}
                          </div>
                        )
                      })}
                    </div>
                  </div>
                </div>
              )
            })
          )}
        </div>
      </div>

      <div className="ws-footer">
        <span className="ws-footer-left">
          {t('wsBookmarksCount', { n: visibleEntries.length })}
        </span>
      </div>
    </div>
  )
}
