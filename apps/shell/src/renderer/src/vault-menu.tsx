import React, { useEffect, useState } from 'react'
import { createRoot } from 'react-dom/client'
import '@mifolio/ui/tokens.css'
import './vault-menu.css'
import type { VaultMenuState, VaultMenuWindowApi } from '../../shared/vault-menu-api'

declare global {
  interface Window {
    aiOfficeVaultMenu: VaultMenuWindowApi
  }
}

function applyDocumentTheme(state: VaultMenuState): void {
  document.documentElement.lang = state.lang
  document.documentElement.dir = state.dir
  if (state.theme === 'system') {
    document.documentElement.removeAttribute('data-theme')
  } else {
    document.documentElement.setAttribute('data-theme', state.theme)
  }
}

function CheckGlyph() {
  return (
    <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M3.5 8.2 6.5 11.2 12.5 4.8"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function PlusGlyph() {
  return (
    <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M8 3.2v9.6M3.2 8h9.6"
        stroke="currentColor"
        strokeWidth="1.6"
        strokeLinecap="round"
      />
    </svg>
  )
}

function MoreGlyph() {
  return (
    <svg width="13" height="13" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true">
      <circle cx="3.2" cy="8" r="1.2" />
      <circle cx="8" cy="8" r="1.2" />
      <circle cx="12.8" cy="8" r="1.2" />
    </svg>
  )
}

type FlatRow =
  | { key: string; kind: 'all' }
  | { key: string; kind: 'root'; rootPath: string }
  | { key: string; kind: 'add' }

function prefersReducedMotion(): boolean {
  return (
    typeof window !== 'undefined' &&
    typeof window.matchMedia === 'function' &&
    window.matchMedia('(prefers-reduced-motion: reduce)').matches
  )
}

const POPUP_EXIT_MS = 135

function VaultMenuApp() {
  const [state, setState] = useState<VaultMenuState | null>(null)
  const [activeKey, setActiveKey] = useState<string | null>(null)
  const [contextKey, setContextKey] = useState<string | null>(null)
  const [closing, setClosing] = useState(false)
  const closeTimerRef = React.useRef<number | null>(null)

  const clearCloseTimer = React.useCallback(() => {
    if (closeTimerRef.current !== null) {
      window.clearTimeout(closeTimerRef.current)
      closeTimerRef.current = null
    }
  }, [])

  const dismissAnimated = React.useCallback(() => {
    if (closing) return
    if (prefersReducedMotion()) {
      window.aiOfficeVaultMenu.dismiss()
      return
    }
    setClosing(true)
    clearCloseTimer()
    closeTimerRef.current = window.setTimeout(() => {
      closeTimerRef.current = null
      window.aiOfficeVaultMenu.dismiss()
    }, POPUP_EXIT_MS)
  }, [closing, clearCloseTimer])

  useEffect(() => {
    let alive = true
    const onState = (next: VaultMenuState) => {
      if (!alive) return
      clearCloseTimer()
      applyDocumentTheme(next)
      setClosing(false)
      setState(next)
      setActiveKey(null)
      setContextKey(null)
    }
    const offState = window.aiOfficeVaultMenu.onState(onState)
    const offCtx = window.aiOfficeVaultMenu.onContextClosed(() => {
      if (alive) setContextKey(null)
    })
    void window.aiOfficeVaultMenu.getState().then((initial) => {
      if (initial) onState(initial)
    })
    return () => {
      alive = false
      clearCloseTimer()
      offState()
      offCtx()
    }
  }, [clearCloseTimer])

  useEffect(() => {
    if (!state) return
    const rows: FlatRow[] = [
      { key: '__all__', kind: 'all' },
      ...state.items.map((item): FlatRow => ({
        key: item.id,
        kind: 'root',
        rootPath: item.rootPath,
      })),
      { key: '__add__', kind: 'add' },
    ]
    const onKeyDown = (event: KeyboardEvent) => {
      if (closing) return
      if (event.key === 'Escape') {
        event.preventDefault()
        dismissAnimated()
        return
      }
      if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
        event.preventDefault()
        const delta = event.key === 'ArrowDown' ? 1 : -1
        setActiveKey((cur) => {
          const idx = cur ? rows.findIndex((r) => r.key === cur) : -1
          const nextIdx =
            idx < 0 ? (delta > 0 ? 0 : rows.length - 1) : (idx + delta + rows.length) % rows.length
          return rows[nextIdx]?.key ?? null
        })
        return
      }
      if (event.key === 'Enter' || event.key === ' ') {
        const current = rows.find((r) => r.key === activeKey)
        if (!current) return
        event.preventDefault()
        if (current.kind === 'all') window.aiOfficeVaultMenu.selectRoot(null)
        else if (current.kind === 'root') window.aiOfficeVaultMenu.selectRoot(current.rootPath)
        else window.aiOfficeVaultMenu.addRoot()
        return
      }
      if (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10')) {
        const current = rows.find((r) => r.key === activeKey)
        if (!current || current.kind === 'add') return
        event.preventDefault()
        setContextKey(current.key)
        window.aiOfficeVaultMenu.openContextMenu({
          rootPath: current.kind === 'root' ? current.rootPath : null,
          x: 200,
          y: 40,
        })
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [state, activeKey, closing, dismissAnimated])

  if (!state) return null

  const openContextFor = (key: string, rootPath: string | null, x: number, y: number) => {
    setActiveKey(key)
    setContextKey(key)
    window.aiOfficeVaultMenu.openContextMenu({
      rootPath,
      x: Math.round(x),
      y: Math.round(y),
    })
  }

  return (
    <div
      className="vault-menu-shell"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) dismissAnimated()
      }}
    >
      <div
        key={state.nonce}
        className="vault-menu-card"
        data-state={closing ? 'closing' : 'open'}
        aria-hidden={closing || undefined}
        role="menu"
        aria-label={state.allLabel}
        onMouseLeave={() => {
          if (!contextKey) setActiveKey(null)
        }}
      >
        <div
          className={`vault-menu-row${activeKey === '__all__' ? ' is-active' : ''}${
            contextKey === '__all__' ? ' is-context-open' : ''
          }`}
          onMouseEnter={() => setActiveKey('__all__')}
          onContextMenu={(event) => {
            event.preventDefault()
            openContextFor('__all__', null, event.clientX, event.clientY)
          }}
        >
          <button
            type="button"
            role="menuitemradio"
            aria-checked={state.allChecked}
            className="vault-menu-item"
            onClick={() => window.aiOfficeVaultMenu.selectRoot(null)}
          >
            <span className="vault-menu-check">{state.allChecked && <CheckGlyph />}</span>
            <span className="vault-menu-label">{state.allLabel}</span>
          </button>
          <button
            type="button"
            className="vault-menu-more"
            title={state.moreTooltip}
            aria-label={state.moreTooltip}
            onClick={(event) => {
              event.stopPropagation()
              const rect = event.currentTarget.getBoundingClientRect()
              openContextFor('__all__', null, rect.right, rect.bottom)
            }}
          >
            <MoreGlyph />
          </button>
        </div>

        {state.items.length > 0 && (
          <>
            <div className="vault-menu-sep" role="separator" />
            <div className="vault-menu-list">
              {state.items.map((item) => (
                <div
                  key={item.id}
                  className={`vault-menu-row${activeKey === item.id ? ' is-active' : ''}${
                    contextKey === item.id ? ' is-context-open' : ''
                  }`}
                  onMouseEnter={() => setActiveKey(item.id)}
                  onContextMenu={(event) => {
                    event.preventDefault()
                    openContextFor(item.id, item.rootPath, event.clientX, event.clientY)
                  }}
                >
                  <button
                    type="button"
                    role="menuitemradio"
                    aria-checked={item.checked}
                    className="vault-menu-item"
                    title={item.rootPath}
                    onClick={() => window.aiOfficeVaultMenu.selectRoot(item.rootPath)}
                  >
                    <span className="vault-menu-check">{item.checked && <CheckGlyph />}</span>
                    <span className="vault-menu-label">{item.label}</span>
                    {item.badge && <span className="vault-menu-badge">{item.badge}</span>}
                  </button>
                  <button
                    type="button"
                    className="vault-menu-more"
                    title={state.moreTooltip}
                    aria-label={`${item.label} · ${state.moreTooltip}`}
                    onClick={(event) => {
                      event.stopPropagation()
                      const rect = event.currentTarget.getBoundingClientRect()
                      openContextFor(item.id, item.rootPath, rect.right, rect.bottom)
                    }}
                  >
                    <MoreGlyph />
                  </button>
                </div>
              ))}
            </div>
          </>
        )}

        <div className="vault-menu-sep" role="separator" />

        <div
          className={`vault-menu-row${activeKey === '__add__' ? ' is-active' : ''}`}
          onMouseEnter={() => setActiveKey('__add__')}
        >
          <button
            type="button"
            role="menuitem"
            className="vault-menu-item vault-menu-item-add"
            onClick={() => window.aiOfficeVaultMenu.addRoot()}
          >
            <span className="vault-menu-check">
              <PlusGlyph />
            </span>
            <span className="vault-menu-label">{state.addLabel}</span>
          </button>
        </div>
      </div>
    </div>
  )
}

createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <VaultMenuApp />
  </React.StrictMode>,
)
