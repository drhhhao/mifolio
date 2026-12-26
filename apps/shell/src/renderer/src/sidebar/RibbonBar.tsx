import { useSpringActiveGlide } from '@mifolio/ui'
import { useCallback, useEffect, useRef, useState } from 'react'
import type { ExternalSyncApi } from '../../../shared/external-sync-api'
import type { FolderRoot } from '../../../shared/home-api'
import type { SidebarApi, SidebarPanel } from '../../../shared/sidebar-api'
import { useI18n } from '../locale'

declare global {
  interface Window {
    aiOfficeSidebar?: SidebarApi
    aiOfficeExternalSync?: ExternalSyncApi
  }
}

const IS_WIN = typeof navigator !== 'undefined' && navigator.platform.toLowerCase().includes('win')

export function normalizePathKey(p: string): string {
  const unified = p.replace(/\\/g, '/').replace(/\/+$/, '')
  return IS_WIN ? unified.toLowerCase() : unified
}

export function isPathUnder(root: string, candidate: string): boolean {
  const r = normalizePathKey(root)
  const c = normalizePathKey(candidate)
  if (!r || !c) return false
  if (c === r) return true
  return c.startsWith(`${r}/`)
}

export function getDirPath(p: string): string {
  const cut = Math.max(p.lastIndexOf('/'), p.lastIndexOf('\\'))
  if (cut < 0) return p
  const dir = p.slice(0, cut)
  return dir === '' || /^[A-Za-z]:$/.test(dir) ? p.slice(0, cut + 1) : dir
}

export function getBaseName(p: string): string {
  const cut = Math.max(p.lastIndexOf('/'), p.lastIndexOf('\\'))
  return cut >= 0 ? p.slice(cut + 1) : p
}

export function getParentFolderName(p: string): string {
  return getBaseName(getDirPath(p))
}

export function getRelativePath(filePath: string, roots: readonly FolderRoot[]): string {
  let best: FolderRoot | null = null
  for (const r of roots) {
    if (isPathUnder(r.path, filePath) && (!best || r.path.length > best.path.length)) {
      best = r
    }
  }
  const dir = getDirPath(filePath)
  if (best) {
    if (normalizePathKey(dir) === normalizePathKey(best.path)) return best.name
    const rel = dir
      .slice(best.path.length)
      .replace(/^[\\/]+/, '')
      .split(/[\\/]/)
      .filter(Boolean)
      .join(' / ')
    return rel || best.name
  }
  return getParentFolderName(filePath)
}

export function getAncestorDirs(filePath: string, rootPath: string): string[] {
  if (!isPathUnder(rootPath, filePath)) return []
  const dirs: string[] = [rootPath]
  const dir = getDirPath(filePath)
  if (normalizePathKey(dir) === normalizePathKey(rootPath)) return dirs
  const rest = dir.slice(rootPath.length).replace(/^[\\/]+/, '')
  if (!rest) return dirs
  const sep = rootPath.includes('\\') && !rootPath.includes('/') ? '\\' : '/'
  let cur = rootPath.replace(/[\\/]+$/, '')
  for (const part of rest.split(/[\\/]/).filter(Boolean)) {
    cur = `${cur}${sep}${part}`
    dirs.push(cur)
  }
  return dirs
}

interface VaultHeaderProps {
  roots: readonly FolderRoot[]
  activeRootPath: string | null
  onOpenVaultMenu: (x: number, y: number) => void
}

export function VaultHeader({ roots, activeRootPath, onOpenVaultMenu }: VaultHeaderProps) {
  const { t } = useI18n()
  const [menuOpen, setMenuOpen] = useState(false)
  const activeRoot = activeRootPath
    ? roots.find((r) => normalizePathKey(r.path) === normalizePathKey(activeRootPath))
    : roots.length === 1
      ? roots[0]
      : null
  const label = activeRoot ? activeRoot.name : t('wsAllWorkspaces')

  useEffect(() => {
    if (!menuOpen) return
    const close = () => setMenuOpen(false)
    window.addEventListener('focus', close)
    return () => window.removeEventListener('focus', close)
  }, [menuOpen])

  return (
    <div className="ws-vault-row">
      <button
        type="button"
        className="ws-vault-btn"
        title={activeRoot?.path ?? t('wsVaultMenu')}
        aria-label={t('wsVaultMenu')}
        aria-haspopup="menu"
        aria-expanded={menuOpen}
        onClick={(event) => {
          const rect = event.currentTarget.getBoundingClientRect()
          setMenuOpen((prev) => !prev)
          onOpenVaultMenu(Math.round(rect.left), Math.round(rect.bottom + 2))
        }}
        onContextMenu={(event) => {
          event.preventDefault()
          void window.aiOfficeSidebar?.showVaultContextMenu({
            rootPath: activeRoot?.path ?? activeRootPath,
            x: Math.round(event.clientX),
            y: Math.round(event.clientY),
          })
        }}
      >
        <span className="ws-vault-icon" aria-hidden="true">
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none">
            <path
              d="m12 4 8 4.2-8 4.2-8-4.2L12 4Z"
              stroke="currentColor"
              strokeWidth="1.7"
              strokeLinejoin="round"
            />
            <path
              d="m4 12.2 8 4.2 8-4.2"
              stroke="currentColor"
              strokeWidth="1.7"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
            <path
              d="m4 16.2 8 4.2 8-4.2"
              stroke="currentColor"
              strokeWidth="1.7"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </span>
        <span className="ws-vault-name">{label}</span>
        <span className="ws-vault-chevron" aria-hidden="true">
          <svg width="12" height="12" viewBox="0 0 16 16" fill="none">
            <path
              d="M4.5 6.5 8 10l3.5-3.5"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </span>
      </button>
      <button
        type="button"
        className="ws-icon-btn ws-vault-more-btn"
        title={activeRoot ? `${label} · ${t('wsVaultMenu')}` : t('wsVaultMenu')}
        aria-label={t('wsVaultMenu')}
        onClick={(event) => {
          event.stopPropagation()
          const rect = event.currentTarget.getBoundingClientRect()
          void window.aiOfficeSidebar?.showVaultContextMenu({
            rootPath: activeRoot?.path ?? activeRootPath,
            x: Math.round(rect.left),
            y: Math.round(rect.bottom + 2),
          })
        }}
      >
        <svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true">
          <circle cx="3.2" cy="8" r="1.25" />
          <circle cx="8" cy="8" r="1.25" />
          <circle cx="12.8" cy="8" r="1.25" />
        </svg>
      </button>
    </div>
  )
}

interface RibbonBarProps {
  open: boolean
  activePanel: SidebarPanel
  activeRootPath?: string | null
  hasUnseenFilesPulse: boolean
  onSelectPanel: (panel: SidebarPanel) => void
  onOpenVaultMenu: (x: number, y: number) => void
  onOpenHome: () => void
  onOpenSettings: () => void
}

export function RibbonBar({
  open,
  activePanel,
  activeRootPath = null,
  hasUnseenFilesPulse,
  onSelectPanel,
  onOpenVaultMenu,
  onOpenHome,
  onOpenSettings,
}: RibbonBarProps) {
  const { t } = useI18n()
  const topGroupRef = useRef<HTMLDivElement>(null)
  const activeIndicatorRef = useRef<HTMLSpanElement>(null)
  const activeAccentRef = useRef<HTMLSpanElement>(null)

  const isActive = (panel: SidebarPanel): boolean => open && activePanel === panel

  const findRibbonBtn = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const btns = container.querySelectorAll<HTMLElement>('.ws-ribbon-btn[data-ribbon-panel]')
    for (const btn of btns) {
      if (btn.dataset.ribbonPanel === key) return btn
    }
    return null
  }, [])

  useSpringActiveGlide({
    containerRef: topGroupRef,
    indicatorRef: activeIndicatorRef,
    accentRef: activeAccentRef,
    accentInsetPx: 7,
    activeKey: open ? activePanel : null,
    findElement: findRibbonBtn,
    axis: 'y',
    preset: 'ribbon',
    glidingClass: 'is-ribbon-gliding',
  })

  return (
    <nav className="ws-ribbon" aria-label={t('wsFiles')}>
      <div className="ws-ribbon-group" ref={topGroupRef}>
        <span className="ws-ribbon-active-indicator" ref={activeIndicatorRef} aria-hidden="true" />
        <span className="ws-ribbon-accent-bar" ref={activeAccentRef} aria-hidden="true" />
        <button
          type="button"
          data-ribbon-panel="files"
          className={`ws-ribbon-btn${isActive('files') ? ' is-active' : ''}`}
          title={t('wsFiles')}
          aria-label={t('wsFiles')}
          aria-pressed={isActive('files')}
          onClick={() => onSelectPanel('files')}
        >
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path
              d="M3.5 6.5A2 2 0 0 1 5.5 4.5h4.2l2 2.2h6.8a2 2 0 0 1 2 2v8.8a2 2 0 0 1-2 2h-13a2 2 0 0 1-2-2V6.5Z"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinejoin="round"
            />
          </svg>
          {hasUnseenFilesPulse && <span className="ws-ribbon-dot" aria-hidden="true" />}
        </button>

        <button
          type="button"
          data-ribbon-panel="search"
          className={`ws-ribbon-btn${isActive('search') ? ' is-active' : ''}`}
          title={t('wsSearch')}
          aria-label={t('wsSearch')}
          aria-pressed={isActive('search')}
          onClick={() => onSelectPanel('search')}
        >
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <circle cx="11" cy="11" r="6.5" stroke="currentColor" strokeWidth="1.5" />
            <path
              d="m16 16 4.5 4.5"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
            />
          </svg>
        </button>

        <button
          type="button"
          data-ribbon-panel="bookmarks"
          className={`ws-ribbon-btn${isActive('bookmarks') ? ' is-active' : ''}`}
          title={t('wsBookmarks')}
          aria-label={t('wsBookmarks')}
          aria-pressed={isActive('bookmarks')}
          onClick={() => onSelectPanel('bookmarks')}
        >
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path
              d="M6.5 4.5h11a1 1 0 0 1 1 1v14.8l-6.5-4.3-6.5 4.3V5.5a1 1 0 0 1 1-1Z"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinejoin="round"
            />
          </svg>
        </button>

        <div className="ws-ribbon-divider" aria-hidden="true" />

        <button
          type="button"
          data-ribbon-panel="quick"
          className={`ws-ribbon-btn${isActive('quick') ? ' is-active' : ''}`}
          title={t('wsQuickSwitcher')}
          aria-label={t('wsQuickSwitcher')}
          aria-pressed={isActive('quick')}
          onClick={() => onSelectPanel('quick')}
        >
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path
              d="M13.2 3.5 6 13.2h5.2L10.8 20.5 18 10.8h-5.2l.4-7.3Z"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinejoin="round"
            />
          </svg>
        </button>
      </div>

      <div className="ws-ribbon-group ws-ribbon-bottom">
        <button
          type="button"
          className="ws-ribbon-btn"
          title={t('wsVaultMenu')}
          aria-label={t('wsVaultMenu')}
          onClick={(event) => {
            const rect = event.currentTarget.getBoundingClientRect()
            onOpenVaultMenu(Math.round(rect.right + 4), Math.round(rect.top))
          }}
          onContextMenu={(event) => {
            event.preventDefault()
            void window.aiOfficeSidebar?.showVaultContextMenu({
              rootPath: activeRootPath,
              x: Math.round(event.clientX),
              y: Math.round(event.clientY),
            })
          }}
        >
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path
              d="m12 4 8 4.2-8 4.2-8-4.2L12 4Z"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinejoin="round"
            />
            <path
              d="m4 12.2 8 4.2 8-4.2"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
            <path
              d="m4 16.2 8 4.2 8-4.2"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </button>

        <button
          type="button"
          className="ws-ribbon-btn"
          title={t('wsHome')}
          aria-label={t('wsHome')}
          onClick={onOpenHome}
        >
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path
              d="M4.5 10.5 12 4.2l7.5 6.3V19a1.5 1.5 0 0 1-1.5 1.5H6A1.5 1.5 0 0 1 4.5 19v-8.5Z"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinejoin="round"
            />
            <path
              d="M9.5 20.5v-5.8h5v5.8"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinejoin="round"
            />
          </svg>
        </button>

        <button
          type="button"
          className="ws-ribbon-btn"
          title={t('settings')}
          aria-label={t('settings')}
          onClick={onOpenSettings}
        >
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <circle cx="12" cy="12" r="3" stroke="currentColor" strokeWidth="1.5" />
            <path
              d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09a1.65 1.65 0 0 0-1-1.51 1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09a1.65 1.65 0 0 0 1.51-1 1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33h.08a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82v.08a1.65 1.65 0 0 0 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1Z"
              stroke="currentColor"
              strokeWidth="1.4"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </button>
      </div>
    </nav>
  )
}
