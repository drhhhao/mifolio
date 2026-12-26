import React, { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import { prefersReducedMotion, usePresence } from '@mifolio/ui'
import '@mifolio/ui/tokens.css'
import './tray-menu.css'
import { FileBadge } from './file-badge'
import type { TrayMenuAction, TrayMenuState, TrayMenuWindowApi } from '../../shared/tray-menu-api'

declare global {
  interface Window {
    aiOfficeTrayMenu: TrayMenuWindowApi
  }
}

type SubmenuId = 'new' | 'workspace' | null

function applyDocumentTheme(state: TrayMenuState): void {
  document.documentElement.lang = state.lang
  document.documentElement.dir = state.dir
  if (state.theme === 'system') {
    document.documentElement.removeAttribute('data-theme')
  } else {
    document.documentElement.setAttribute('data-theme', state.theme)
  }
}

function IconNewDoc() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M4 2.25h5.2L12.5 5.5v8.25a.75.75 0 0 1-.75.75H4a.75.75 0 0 1-.75-.75V3A.75.75 0 0 1 4 2.25Z"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinejoin="round"
      />
      <path d="M9 2.5v3.25h3.25" stroke="currentColor" strokeWidth="1.4" strokeLinejoin="round" />
      <path d="M8 7.5v4M6 9.5h4" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
    </svg>
  )
}

function IconOpenFile() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M2.25 4.25A1.25 1.25 0 0 1 3.5 3h2.8l1.2 1.4h5A1.25 1.25 0 0 1 13.75 5.65v6.1A1.25 1.25 0 0 1 12.5 13h-9a1.25 1.25 0 0 1-1.25-1.25v-7.5Z"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function IconWorkspace() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <rect
        x="2.25"
        y="2.25"
        width="4.75"
        height="4.75"
        rx="1.2"
        stroke="currentColor"
        strokeWidth="1.4"
      />
      <rect
        x="9"
        y="2.25"
        width="4.75"
        height="4.75"
        rx="1.2"
        stroke="currentColor"
        strokeWidth="1.4"
      />
      <rect
        x="2.25"
        y="9"
        width="4.75"
        height="4.75"
        rx="1.2"
        stroke="currentColor"
        strokeWidth="1.4"
      />
      <rect
        x="9"
        y="9"
        width="4.75"
        height="4.75"
        rx="1.2"
        stroke="currentColor"
        strokeWidth="1.4"
      />
    </svg>
  )
}

function IconHome() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M2.5 7.25 8 2.75l5.5 4.5v5.5a.75.75 0 0 1-.75.75H9.75V9.75h-3.5v3.75h-3a.75.75 0 0 1-.75-.75v-5.5Z"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function IconPower() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path d="M8 2.25v4.5" stroke="currentColor" strokeWidth="1.45" strokeLinecap="round" />
      <path
        d="M5.1 4.25a4.75 4.75 0 1 0 5.8 0"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
      />
    </svg>
  )
}

function IconSettings() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M2.25 5h6.5M12.25 5h1.5M2.25 11h1.5M7.25 11h6.5"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
      />
      <circle cx="10.5" cy="5" r="1.65" stroke="currentColor" strokeWidth="1.4" />
      <circle cx="5.5" cy="11" r="1.65" stroke="currentColor" strokeWidth="1.4" />
    </svg>
  )
}

function IconUpdate() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M12.75 8a4.75 4.75 0 1 1-1.2-3.15"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
      />
      <path
        d="M12.25 2.75v2.6h-2.6"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function IconQuit() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M6.25 2.75h-2.5a1 1 0 0 0-1 1v8.5a1 1 0 0 0 1 1h2.5"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M9.75 5.25 12.75 8l-3 2.75M6 8h6.5"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function IconChevron({ side }: { side: 'left' | 'right' }) {
  return (
    <svg width="11" height="11" viewBox="0 0 12 12" fill="none" aria-hidden="true">
      <path
        d={side === 'left' ? 'M7.5 2.75 4.25 6l3.25 3.25' : 'M4.5 2.75 7.75 6 4.5 9.25'}
        stroke="currentColor"
        strokeWidth="1.45"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function IconCheck() {
  return (
    <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M3.25 8.5 6.5 11.75 12.75 4.75"
        stroke="currentColor"
        strokeWidth="1.75"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function IconPlus() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M8 3.25v9.5M3.25 8h9.5"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
      />
    </svg>
  )
}

function IconExternalFolder() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M9.5 2.75h3.75V6.5M13 3l-5.25 5.25"
        stroke="currentColor"
        strokeWidth="1.35"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M12.25 9.25v3a1 1 0 0 1-1 1h-7.5a1 1 0 0 1-1-1v-7.5a1 1 0 0 1 1-1h3"
        stroke="currentColor"
        strokeWidth="1.35"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

const POPUP_EXIT_MS = 135

function TrayMenuApp() {
  const [state, setState] = useState<TrayMenuState | null>(null)
  const [openSubmenu, setOpenSubmenu] = useState<SubmenuId>(null)
  const [closingCard, setClosingCard] = useState(false)
  const [subTop, setSubTop] = useState(0)
  const lastSubmenuRef = useRef<Exclude<SubmenuId, null> | null>(null)
  if (openSubmenu !== null) lastSubmenuRef.current = openSubmenu
  const subPresence = usePresence(openSubmenu !== null)
  const visibleSubmenu = openSubmenu ?? (subPresence.present ? lastSubmenuRef.current : null)
  const lastNonceRef = useRef<number>(-1)
  const closeTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const cardCloseTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const subSlotRef = useRef<HTMLDivElement | null>(null)
  const subCardRef = useRef<HTMLDivElement | null>(null)
  const newTriggerRef = useRef<HTMLButtonElement | null>(null)
  const wsTriggerRef = useRef<HTMLButtonElement | null>(null)

  const clearCloseTimer = useCallback(() => {
    if (closeTimerRef.current !== null) {
      clearTimeout(closeTimerRef.current)
      closeTimerRef.current = null
    }
  }, [])

  const clearCardCloseTimer = useCallback(() => {
    if (cardCloseTimerRef.current !== null) {
      clearTimeout(cardCloseTimerRef.current)
      cardCloseTimerRef.current = null
    }
  }, [])

  const dismissAnimated = useCallback(() => {
    if (closingCard) return
    clearCloseTimer()
    setOpenSubmenu(null)
    if (prefersReducedMotion()) {
      window.aiOfficeTrayMenu.dismiss()
      return
    }
    setClosingCard(true)
    clearCardCloseTimer()
    cardCloseTimerRef.current = setTimeout(() => {
      cardCloseTimerRef.current = null
      window.aiOfficeTrayMenu.dismiss()
    }, POPUP_EXIT_MS)
  }, [closingCard, clearCloseTimer, clearCardCloseTimer])

  const scheduleCloseSubmenu = () => {
    clearCloseTimer()
    closeTimerRef.current = setTimeout(() => {
      setOpenSubmenu(null)
    }, 110)
  }

  useEffect(() => {
    let alive = true
    const onState = (next: TrayMenuState) => {
      if (!alive) return
      applyDocumentTheme(next)
      setState(next)
      // Reset expanded submenu only on a fresh right-click open (new nonce),
      // keeping state intact when live updates arrive (e.g. toggling autostart).
      if (next.nonce !== lastNonceRef.current) {
        lastNonceRef.current = next.nonce
        clearCloseTimer()
        clearCardCloseTimer()
        setClosingCard(false)
        setOpenSubmenu(null)
      }
    }
    const off = window.aiOfficeTrayMenu.onState(onState)
    void window.aiOfficeTrayMenu.getState().then((initial) => {
      if (initial) onState(initial)
    })
    return () => {
      alive = false
      clearCloseTimer()
      clearCardCloseTimer()
      off()
    }
  }, [clearCloseTimer, clearCardCloseTimer])

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (closingCard) return
      if (event.key === 'Escape') {
        event.preventDefault()
        if (openSubmenu !== null) {
          setOpenSubmenu(null)
        } else {
          dismissAnimated()
        }
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [closingCard, openSubmenu, dismissAnimated])

  useLayoutEffect(() => {
    if (!visibleSubmenu || !subSlotRef.current || !subCardRef.current) return
    const triggerEl = visibleSubmenu === 'new' ? newTriggerRef.current : wsTriggerRef.current
    if (!triggerEl) return
    const slotRect = subSlotRef.current.getBoundingClientRect()
    const triggerRect = triggerEl.getBoundingClientRect()
    const cardHeight = subCardRef.current.offsetHeight
    const desiredTop = triggerRect.top - slotRect.top - 4
    const maxTop = Math.max(0, slotRect.height - cardHeight)
    setSubTop(Math.max(0, Math.min(desiredTop, maxTop)))
  }, [visibleSubmenu, state])

  if (!state) return null

  const run = (action: TrayMenuAction) => {
    if (closingCard) return
    void window.aiOfficeTrayMenu.runAction(action)
  }

  const openSub = (id: Exclude<SubmenuId, null>) => {
    if (closingCard) return
    clearCloseTimer()
    setOpenSubmenu(id)
  }

  const chevronSide = state.expandSide

  return (
    <div
      className={`tray-menu-shell${state.expandSide === 'right' ? ' is-expand-right' : ''}`}
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) dismissAnimated()
      }}
    >
      <div
        ref={subSlotRef}
        className="tray-menu-sub-slot"
        onMouseEnter={clearCloseTimer}
        onMouseLeave={scheduleCloseSubmenu}
      >
        {subPresence.present && visibleSubmenu === 'new' && (
          <div
            ref={subCardRef}
            className="tray-menu-sub-card"
            data-state={subPresence.dataState}
            aria-hidden={subPresence.closing || undefined}
            role="menu"
            aria-label={state.labels.newDocument}
            style={{ top: `${subTop}px` }}
          >
            {state.newItems.map((item) => (
              <button
                key={item.kind}
                type="button"
                role="menuitem"
                className="tray-menu-row tray-new-row"
                onClick={() => run({ type: 'new-document', kind: item.kind })}
              >
                <span className="tray-new-badge">
                  <FileBadge ext={item.kind} size={16} variant="folder" />
                </span>
                <span className="tray-menu-label">{item.label}</span>
                <span className="tray-new-ext">{item.ext}</span>
              </button>
            ))}
          </div>
        )}

        {subPresence.present && visibleSubmenu === 'workspace' && (
          <div
            ref={subCardRef}
            className="tray-menu-sub-card is-workspace"
            data-state={subPresence.dataState}
            aria-hidden={subPresence.closing || undefined}
            role="menu"
            aria-label={state.labels.openWorkspace}
            style={{ top: `${subTop}px` }}
          >
            {state.showAllWorkspaces && (
              <>
                <button
                  type="button"
                  role="menuitemradio"
                  aria-checked={state.allWorkspacesChecked}
                  className="tray-menu-row"
                  onClick={() => run({ type: 'open-workspace', rootPath: null })}
                >
                  <span className="tray-ws-check">
                    {state.allWorkspacesChecked ? <IconCheck /> : null}
                  </span>
                  <span className="tray-menu-label">{state.labels.allWorkspaces}</span>
                </button>
                <div className="tray-menu-sep" role="separator" />
              </>
            )}

            <div className="tray-ws-list">
              {state.workspaces.map((ws) => (
                <button
                  key={ws.path}
                  type="button"
                  role="menuitemradio"
                  aria-checked={ws.checked}
                  disabled={!ws.readable}
                  className="tray-menu-row"
                  title={ws.path}
                  onClick={() => run({ type: 'open-workspace', rootPath: ws.path })}
                >
                  <span className="tray-ws-check">{ws.checked ? <IconCheck /> : null}</span>
                  <span className="tray-menu-label">{ws.name}</span>
                  {ws.isDefault && <span className="tray-ws-badge">{state.labels.defaultTag}</span>}
                </button>
              ))}
            </div>

            <div className="tray-menu-sep" role="separator" />

            <button
              type="button"
              role="menuitem"
              className="tray-menu-row tray-ws-action"
              onClick={() => run({ type: 'add-workspace' })}
            >
              <span className="tray-ws-check">
                <IconPlus />
              </span>
              <span className="tray-menu-label">{state.labels.addWorkspace}</span>
            </button>

            {state.revealWorkspacePath && (
              <button
                type="button"
                role="menuitem"
                className="tray-menu-row tray-ws-action"
                onClick={() =>
                  run({ type: 'reveal-workspace', dirPath: state.revealWorkspacePath! })
                }
              >
                <span className="tray-ws-check">
                  <IconExternalFolder />
                </span>
                <span className="tray-menu-label">{state.labels.revealInExplorer}</span>
              </button>
            )}
          </div>
        )}
      </div>

      <div
        key={state.nonce}
        className="tray-menu-card"
        data-state={closingCard ? 'closing' : 'open'}
        aria-hidden={closingCard || undefined}
        role="menu"
        aria-label="Mifolio"
        style={{ marginTop: `${state.mainTopOffset}px` }}
      >
        <button
          type="button"
          role="menuitem"
          className="tray-menu-row is-primary"
          onMouseEnter={scheduleCloseSubmenu}
          onClick={() => run({ type: 'show-window' })}
        >
          {state.appIconDataUrl ? (
            <img className="tray-menu-app-icon" src={state.appIconDataUrl} alt="" />
          ) : (
            <span className="tray-menu-icon">
              <IconHome />
            </span>
          )}
          <span className="tray-menu-label">{state.labels.showWindow}</span>
          <span className="tray-menu-live-dot" aria-hidden="true" />
        </button>

        <div className="tray-menu-sep" role="separator" />

        <button
          ref={newTriggerRef}
          type="button"
          role="menuitem"
          aria-haspopup="menu"
          aria-expanded={openSubmenu === 'new'}
          className={`tray-menu-row${openSubmenu === 'new' ? ' is-expanded' : ''}`}
          onMouseEnter={() => openSub('new')}
          onClick={() => openSub('new')}
        >
          <span className="tray-menu-icon">
            <IconNewDoc />
          </span>
          <span className="tray-menu-label">{state.labels.newDocument}</span>
          <span className="tray-menu-chevron">
            <IconChevron side={chevronSide} />
          </span>
        </button>

        <button
          type="button"
          role="menuitem"
          className="tray-menu-row"
          onMouseEnter={scheduleCloseSubmenu}
          onClick={() => run({ type: 'open-local-file' })}
        >
          <span className="tray-menu-icon">
            <IconOpenFile />
          </span>
          <span className="tray-menu-label">{state.labels.openLocalFile}</span>
        </button>

        <button
          ref={wsTriggerRef}
          type="button"
          role="menuitem"
          aria-haspopup="menu"
          aria-expanded={openSubmenu === 'workspace'}
          className={`tray-menu-row${openSubmenu === 'workspace' ? ' is-expanded' : ''}`}
          onMouseEnter={() => openSub('workspace')}
          onClick={() => openSub('workspace')}
        >
          <span className="tray-menu-icon">
            <IconWorkspace />
          </span>
          <span className="tray-menu-label">{state.labels.openWorkspace}</span>
          <span className="tray-menu-chevron">
            <IconChevron side={chevronSide} />
          </span>
        </button>

        <button
          type="button"
          role="menuitem"
          className="tray-menu-row"
          onMouseEnter={scheduleCloseSubmenu}
          onClick={() => run({ type: 'open-home' })}
        >
          <span className="tray-menu-icon">
            <IconHome />
          </span>
          <span className="tray-menu-label">{state.labels.openHome}</span>
        </button>

        <div className="tray-menu-sep" role="separator" />

        {state.launchAtLoginSupported && (
          <button
            type="button"
            role="menuitemcheckbox"
            aria-checked={state.launchAtLogin}
            className="tray-menu-row"
            onMouseEnter={scheduleCloseSubmenu}
            onClick={() => run({ type: 'toggle-launch-at-login', enabled: !state.launchAtLogin })}
          >
            <span className="tray-menu-icon">
              <IconPower />
            </span>
            <span className="tray-menu-label">{state.labels.launchAtLogin}</span>
            <span
              className={`tray-mini-switch${state.launchAtLogin ? ' is-on' : ''}`}
              aria-hidden="true"
            />
          </button>
        )}

        <button
          type="button"
          role="menuitem"
          className="tray-menu-row"
          onMouseEnter={scheduleCloseSubmenu}
          onClick={() => run({ type: 'open-settings' })}
        >
          <span className="tray-menu-icon">
            <IconSettings />
          </span>
          <span className="tray-menu-label">{state.labels.settings}</span>
        </button>

        <button
          type="button"
          role="menuitem"
          className="tray-menu-row"
          onMouseEnter={scheduleCloseSubmenu}
          onClick={() => run({ type: 'check-for-updates' })}
        >
          <span className="tray-menu-icon">
            <IconUpdate />
          </span>
          <span className="tray-menu-label">{state.labels.checkForUpdates}</span>
        </button>

        <div className="tray-menu-sep" role="separator" />

        <button
          type="button"
          role="menuitem"
          className="tray-menu-row is-danger"
          onMouseEnter={scheduleCloseSubmenu}
          onClick={() => run({ type: 'quit' })}
        >
          <span className="tray-menu-icon">
            <IconQuit />
          </span>
          <span className="tray-menu-label">{state.labels.quit}</span>
        </button>
      </div>
    </div>
  )
}

createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <TrayMenuApp />
  </React.StrictMode>,
)
