import { useEffect, useState } from 'react'
import type { DetachedStripInfo } from '../../shared/tabs-api'
import { KIND_ICON, formatTabTooltip } from './TabBar'
import { useI18n } from './locale'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')

/**
 * The tab strip of a detached editor window (the shell renderer in
 * ?mode=detached): the shell window's strip reduced to what a child window
 * needs — the menu button, its one document tab, and "back to the main
 * window". The tab is the window's grip: dragging it moves the window, and
 * the main process docks it when it rests over the shell's strip.
 */
export function DetachedStrip(): React.JSX.Element {
  const { t } = useI18n()
  const [info, setInfo] = useState<DetachedStripInfo | null>(null)

  useEffect(() => {
    let live = true
    const off = window.aiOfficeTabs.onDetachedInfo((next) => setInfo(next))
    void window.aiOfficeTabs.detachedInfo().then((first) => {
      if (live && first) setInfo((current) => current ?? first)
    })
    return () => {
      live = false
      off()
    }
  }, [])

  return (
    <div className="tab-bar detached-strip">
      <div className="tab-bar-drag-spacer" />
      {!IS_MAC && (
        <button
          className="tab-app-menu-btn"
          title={t('appMenu')}
          aria-label={t('appMenu')}
          onClick={(event) => {
            const rect = event.currentTarget.getBoundingClientRect()
            void window.aiOfficeTabs.showAppMenu(Math.round(rect.left), Math.round(rect.bottom))
          }}
        >
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path
              d="M4 7h16M4 12h16M4 17h16"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
            />
          </svg>
        </button>
      )}
      <div className="tab-strip">
        {info && (
          <div
            className={`tab-item active${info.dockArmed ? ' dock-armed' : ''}`}
            title={formatTabTooltip({ ...info, id: 'detached', closable: true, active: true })}
          >
            <span className="tab-plate" aria-hidden="true" />
            <span className="tab-icon">{KIND_ICON[info.kind]}</span>
            <span className="tab-title">{info.title}</span>
            {info.conflict && (
              <span className="tab-sync-dot tab-sync-dot-conflict" aria-hidden="true" />
            )}
            <button
              className="tab-close"
              title={t('closeTab')}
              aria-label={t('closeTab')}
              onClick={(event) => {
                event.stopPropagation()
                void window.aiOfficeTabs.closeDetached()
              }}
            >
              ×
            </button>
          </div>
        )}
      </div>
      <div className="tab-bar-drag-gutter" />
      <button
        className="tab-dock-btn"
        title={t('dockToMainWindow')}
        aria-label={t('dockToMainWindow')}
        onClick={() => void window.aiOfficeTabs.dockDetached()}
      >
        {/* a window with a tab bar, an arrow pointing into the bar */}
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" aria-hidden="true">
          <g stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round">
            <path d="M21 4H3C2.44772 4 2 4.44772 2 5V19C2 19.5523 2.44772 20 3 20H21C21.5523 20 22 19.5523 22 19V5C22 4.44772 21.5523 4 21 4Z" />
            <path d="M2 8.5H22" />
            <path d="M16.5 17L9 11.5" />
            <path d="M9 16V11.5H13.5" />
          </g>
        </svg>
      </button>
      <div className="tab-bar-caption-spacer" />
    </div>
  )
}
