import { useSpringActiveGlide } from '@mifolio/ui'
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type { FileEntry, FolderListing, FolderRoot } from '../../../shared/home-api'
import type { TabSummary } from '../../../shared/tabs-api'
import { FileBadge } from '../file-badge'
import { useI18n } from '../locale'
import { fileExtension } from '../TabBar'
import { VaultHeader, getRelativePath, isPathUnder, normalizePathKey } from './RibbonBar'

interface QuickSwitcherPanelProps {
  roots: readonly FolderRoot[]
  activeRootPath: string | null
  tabs: readonly TabSummary[]
  listings: Readonly<Record<string, FolderListing>>
  focusNonce: number
  onOpenFile: (filePath: string) => void
  onActivateTab: (tabId: string) => void
  onClose: () => void
  onOpenVaultMenu: (x: number, y: number) => void
}

interface QuickItem {
  key: string
  section: 'tabs' | 'files'
  tabId?: string
  path?: string
  name: string
  ext: string
  subtitle: string
  score: number
}

function matchScore(text: string, queryLower: string): number {
  if (!queryLower) return 1
  const lower = text.toLowerCase()
  if (lower === queryLower) return 100
  if (lower.startsWith(queryLower)) return 80
  const idx = lower.indexOf(queryLower)
  if (idx >= 0) return 60 - Math.min(idx, 20)
  // Subsequence fuzzy match
  let qi = 0
  for (let i = 0; i < lower.length && qi < queryLower.length; i++) {
    if (lower[i] === queryLower[qi]) qi++
  }
  return qi === queryLower.length ? 25 : 0
}

export function QuickSwitcherPanel({
  roots,
  activeRootPath,
  tabs,
  listings,
  focusNonce,
  onOpenFile,
  onActivateTab,
  onClose,
  onOpenVaultMenu,
}: QuickSwitcherPanelProps) {
  const { t } = useI18n()
  const inputRef = useRef<HTMLInputElement>(null)
  const listRef = useRef<HTMLDivElement>(null)
  const activeIndicatorRef = useRef<HTMLSpanElement>(null)
  const [query, setQuery] = useState('')
  const [selectedIndex, setSelectedIndex] = useState(0)
  const [searchResults, setSearchResults] = useState<FileEntry[]>([])
  const seqRef = useRef(0)

  useEffect(() => {
    setQuery('')
    setSelectedIndex(0)
    inputRef.current?.focus()
  }, [focusNonce])

  useEffect(() => {
    const trimmed = query.trim()
    if (!trimmed) {
      setSearchResults([])
      return
    }
    const seq = ++seqRef.current
    const timer = window.setTimeout(() => {
      void window.aiOffice.searchFiles({ q: trimmed, limit: 30 }).then((res) => {
        if (seq === seqRef.current) {
          setSearchResults(res.hits)
          setSelectedIndex(0)
        }
      })
    }, 140)
    return () => window.clearTimeout(timer)
  }, [query])

  const cachedFiles = useMemo(() => {
    const seen = new Set<string>()
    const list: FileEntry[] = []
    for (const listing of Object.values(listings)) {
      for (const file of listing.files) {
        const key = normalizePathKey(file.path)
        if (seen.has(key)) continue
        if (activeRootPath && !isPathUnder(activeRootPath, file.path)) continue
        seen.add(key)
        list.push(file)
      }
    }
    return list
  }, [listings, activeRootPath])

  const items = useMemo<QuickItem[]>(() => {
    const queryLower = query.trim().toLowerCase()
    const openTabPathKeys = new Set<string>()

    const tabItems: QuickItem[] = []
    for (const tab of tabs) {
      if (tab.kind === 'home' || tab.kind === 'help') continue
      const score = matchScore(tab.title, queryLower)
      if (score <= 0) continue
      if (tab.filePath) openTabPathKeys.add(normalizePathKey(tab.filePath))
      const ext = tab.filePath ? fileExtension(tab.filePath).toLowerCase() : tab.kind
      tabItems.push({
        key: `tab:${tab.id}`,
        section: 'tabs',
        tabId: tab.id,
        path: tab.filePath,
        name: tab.title,
        ext,
        subtitle: tab.filePath ? getRelativePath(tab.filePath, roots) : '',
        score,
      })
    }
    tabItems.sort((a, b) => b.score - a.score || a.name.localeCompare(b.name))

    const fileMap = new Map<string, FileEntry>()
    for (const f of searchResults) {
      if (activeRootPath && !isPathUnder(activeRootPath, f.path)) continue
      fileMap.set(normalizePathKey(f.path), f)
    }
    for (const f of cachedFiles) {
      const k = normalizePathKey(f.path)
      if (!fileMap.has(k)) fileMap.set(k, f)
    }

    const fileItems: QuickItem[] = []
    for (const [key, file] of fileMap) {
      if (openTabPathKeys.has(key)) continue
      const nameScore = matchScore(file.name, queryLower)
      const rel = getRelativePath(file.path, roots)
      const pathScore = queryLower ? Math.floor(matchScore(rel, queryLower) * 0.6) : 0
      const score = Math.max(nameScore, pathScore)
      if (score <= 0) continue
      fileItems.push({
        key: `file:${file.path}`,
        section: 'files',
        path: file.path,
        name: file.name,
        ext: file.ext,
        subtitle: rel,
        score,
      })
    }
    fileItems.sort((a, b) => b.score - a.score || a.name.localeCompare(b.name))

    return [...tabItems, ...fileItems.slice(0, 40)]
  }, [query, tabs, searchResults, cachedFiles, activeRootPath, roots])

  const safeSelectedIndex = items.length > 0 ? Math.min(selectedIndex, items.length - 1) : 0
  const selectedKey = items[safeSelectedIndex]?.key ?? null
  // Snap cleanly when the result list changes (typing/filtering/new results) and
  // glide only on keyboard arrow or pointer hover selection changes.
  const prevItemsRef = useRef(items)
  const itemsChanged = prevItemsRef.current !== items

  const findQuickItem = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const rows = container.querySelectorAll<HTMLElement>('.ws-quick-item[data-quick-key]')
    for (const row of rows) {
      if (row.dataset.quickKey === key) return row
    }
    return null
  }, [])

  useSpringActiveGlide({
    containerRef: listRef,
    indicatorRef: activeIndicatorRef,
    activeKey: selectedKey,
    findElement: findQuickItem,
    axis: 'y',
    preset: 'treeHover',
    disabled: itemsChanged,
    glidingClass: 'is-quick-gliding',
  })

  useLayoutEffect(() => {
    prevItemsRef.current = items
  }, [items])

  useEffect(() => {
    const el = listRef.current?.querySelector<HTMLElement>('.ws-quick-item.is-selected')
    el?.scrollIntoView({ block: 'nearest' })
  }, [safeSelectedIndex])

  const openItem = (item: QuickItem) => {
    if (item.tabId && !item.path) {
      onActivateTab(item.tabId)
    } else if (item.path) {
      onOpenFile(item.path)
    } else if (item.tabId) {
      onActivateTab(item.tabId)
    }
    onClose()
  }

  const tabItems = items.filter((i) => i.section === 'tabs')
  const fileItems = items.filter((i) => i.section === 'files')

  return (
    <div className="ws-panel-inner">
      <VaultHeader
        roots={roots}
        activeRootPath={activeRootPath}
        onOpenVaultMenu={onOpenVaultMenu}
      />

      <div className="ws-search-box">
        <div className="ws-input-wrap">
          <span className="ws-input-icon" aria-hidden="true">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none">
              <path
                d="M13.2 3.5 6 13.2h5.2L10.8 20.5 18 10.8h-5.2l.4-7.3Z"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinejoin="round"
              />
            </svg>
          </span>
          <input
            ref={inputRef}
            className="ws-text-input"
            type="text"
            value={query}
            placeholder={t('wsQuickPlaceholder')}
            aria-label={t('wsQuickSwitcher')}
            spellCheck={false}
            onFocus={() => window.aiOfficeSidebar?.setInputFocusLock(true)}
            onBlur={() => window.aiOfficeSidebar?.setInputFocusLock(false)}
            onChange={(event) => {
              setQuery(event.target.value)
              setSelectedIndex(0)
            }}
            onKeyDown={(event) => {
              if (event.nativeEvent.isComposing) return
              if (event.key === 'ArrowDown') {
                event.preventDefault()
                if (items.length > 0) {
                  setSelectedIndex((prev) => (prev + 1) % items.length)
                }
              } else if (event.key === 'ArrowUp') {
                event.preventDefault()
                if (items.length > 0) {
                  setSelectedIndex((prev) => (prev - 1 + items.length) % items.length)
                }
              } else if (event.key === 'Enter') {
                event.preventDefault()
                const picked = items[safeSelectedIndex]
                if (picked) openItem(picked)
              } else if (event.key === 'Escape') {
                event.preventDefault()
                onClose()
              }
            }}
          />
          {query && (
            <button
              type="button"
              className="ws-clear-btn"
              title={t('cancel')}
              aria-label={t('cancel')}
              onClick={() => {
                setQuery('')
                setSelectedIndex(0)
                inputRef.current?.focus()
              }}
            >
              ×
            </button>
          )}
        </div>
      </div>

      <div className="ws-scroll" ref={listRef}>
        <span className="ws-quick-active-indicator" ref={activeIndicatorRef} aria-hidden="true" />
        <div className="ws-tree-content">
          {items.length === 0 ? (
            <div className="ws-empty">{t('wsQuickEmpty')}</div>
          ) : (
            <>
              {tabItems.length > 0 && (
                <>
                  <div className="ws-quick-section-title">{t('wsQuickOpenTabs')}</div>
                  {tabItems.map((item, idx) => (
                    <div
                      key={item.key}
                      data-quick-key={item.key}
                      className={`ws-quick-item${idx === safeSelectedIndex ? ' is-selected' : ''}`}
                      title={item.path ?? item.name}
                      onMouseEnter={() => setSelectedIndex(idx)}
                      onClick={() => openItem(item)}
                    >
                      <span className="ws-file-icon">
                        <FileBadge ext={item.ext} size={20} />
                      </span>
                      <div className="ws-quick-meta">
                        <span className="ws-quick-name">{item.name}</span>
                        {item.subtitle && <span className="ws-quick-path">{item.subtitle}</span>}
                      </div>
                    </div>
                  ))}
                </>
              )}

              {fileItems.length > 0 && (
                <>
                  <div className="ws-quick-section-title">{t('wsQuickFiles')}</div>
                  {fileItems.map((item, idx) => {
                    const globalIdx = tabItems.length + idx
                    return (
                      <div
                        key={item.key}
                        data-quick-key={item.key}
                        className={`ws-quick-item${globalIdx === safeSelectedIndex ? ' is-selected' : ''}`}
                        title={item.path ?? item.name}
                        onMouseEnter={() => setSelectedIndex(globalIdx)}
                        onClick={() => openItem(item)}
                      >
                        <span className="ws-file-icon">
                          <FileBadge ext={item.ext} size={15} />
                        </span>
                        <div className="ws-quick-meta">
                          <span className="ws-quick-name">{item.name}</span>
                          {item.subtitle && <span className="ws-quick-path">{item.subtitle}</span>}
                        </div>
                      </div>
                    )
                  })}
                </>
              )}
            </>
          )}
        </div>
      </div>

      <div className="ws-footer">
        <span className="ws-footer-left">{t('wsQuickHint')}</span>
      </div>
    </div>
  )
}
