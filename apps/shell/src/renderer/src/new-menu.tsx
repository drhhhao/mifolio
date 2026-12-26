import React, { useEffect, useState } from 'react'
import { createRoot } from 'react-dom/client'
import '@mifolio/ui/tokens.css'
import './new-menu.css'
import { FileBadge } from './file-badge'
import type { NewMenuState, NewMenuWindowApi } from '../../shared/new-menu-api'

declare global {
  interface Window {
    aiOfficeNewMenu: NewMenuWindowApi
  }
}

function applyDocumentTheme(state: NewMenuState): void {
  document.documentElement.lang = state.lang
  document.documentElement.dir = state.dir
  if (state.theme === 'system') {
    document.documentElement.removeAttribute('data-theme')
  } else {
    document.documentElement.setAttribute('data-theme', state.theme)
  }
}

function OpenFolderGlyph() {
  return (
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="M3.5 7.5A2.5 2.5 0 0 1 6 5h3.9c.7 0 1.35.32 1.8.85l.9 1.05H18a2.5 2.5 0 0 1 2.5 2.5v7.1A2.5 2.5 0 0 1 18 19H6a2.5 2.5 0 0 1-2.5-2.5v-9Z"
        stroke="currentColor"
        strokeWidth="1.7"
        strokeLinejoin="round"
      />
      <path d="M12 10.5v5M9.5 13h5" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" />
    </svg>
  )
}

function prefersReducedMotion(): boolean {
  return (
    typeof window !== 'undefined' &&
    typeof window.matchMedia === 'function' &&
    window.matchMedia('(prefers-reduced-motion: reduce)').matches
  )
}

const POPUP_EXIT_MS = 135

function NewMenuApp() {
  const [state, setState] = useState<NewMenuState | null>(null)
  const [activeIndex, setActiveIndex] = useState<number | null>(null)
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
      window.aiOfficeNewMenu.dismiss()
      return
    }
    setClosing(true)
    clearCloseTimer()
    closeTimerRef.current = window.setTimeout(() => {
      closeTimerRef.current = null
      window.aiOfficeNewMenu.dismiss()
    }, POPUP_EXIT_MS)
  }, [closing, clearCloseTimer])

  useEffect(() => {
    let alive = true
    const onState = (next: NewMenuState) => {
      if (!alive) return
      clearCloseTimer()
      applyDocumentTheme(next)
      setClosing(false)
      setState(next)
      setActiveIndex(null)
    }
    const off = window.aiOfficeNewMenu.onState(onState)
    void window.aiOfficeNewMenu.getState().then((initial) => {
      if (initial) onState(initial)
    })
    return () => {
      alive = false
      clearCloseTimer()
      off()
    }
  }, [clearCloseTimer])

  useEffect(() => {
    if (!state) return
    const items = state.items
    const count = items.length
    const onKeyDown = (event: KeyboardEvent) => {
      if (closing) return
      if (event.key === 'Escape') {
        event.preventDefault()
        dismissAnimated()
        return
      }
      if (count === 0) return
      if (event.key === 'ArrowRight') {
        event.preventDefault()
        setActiveIndex((cur) => (cur === null ? 0 : (cur + 1) % count))
      } else if (event.key === 'ArrowLeft') {
        event.preventDefault()
        setActiveIndex((cur) => (cur === null ? count - 1 : (cur - 1 + count) % count))
      } else if (event.key === 'ArrowDown') {
        event.preventDefault()
        setActiveIndex((cur) => (cur === null ? 0 : (cur + 2) % count))
      } else if (event.key === 'ArrowUp') {
        event.preventDefault()
        setActiveIndex((cur) => (cur === null ? count - 1 : (cur - 2 + count) % count))
      } else if (event.key === 'Enter' || event.key === ' ') {
        if (activeIndex !== null && items[activeIndex]) {
          event.preventDefault()
          window.aiOfficeNewMenu.select(items[activeIndex].id)
        }
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [state, activeIndex, closing, dismissAnimated])

  if (!state) return null

  return (
    <div
      className="new-menu-shell"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) dismissAnimated()
      }}
    >
      <div
        key={state.nonce}
        className="new-menu-card"
        data-state={closing ? 'closing' : 'open'}
        aria-hidden={closing || undefined}
        role="menu"
        aria-label={state.title}
        onMouseLeave={() => setActiveIndex(null)}
      >
        <div className="new-menu-header">
          <span className="new-menu-title">{state.title}</span>
        </div>
        <div className="new-menu-grid">
          {state.items.map((item, idx) => (
            <button
              key={item.id}
              type="button"
              role="menuitem"
              className={`new-menu-item${activeIndex === idx ? ' is-active' : ''}`}
              onMouseEnter={() => setActiveIndex(idx)}
              onClick={() => window.aiOfficeNewMenu.select(item.id)}
            >
              <span className="new-menu-item-icon">
                {item.kind === 'open' ? (
                  <span className="new-menu-open-dash">
                    <OpenFolderGlyph />
                  </span>
                ) : (
                  <FileBadge ext={item.kind} size={40} variant="folder" />
                )}
              </span>
              <span className="new-menu-item-text">
                <span className="new-menu-item-name">{item.label}</span>
                <span className="new-menu-item-sub">{item.subtitle}</span>
              </span>
            </button>
          ))}
        </div>
      </div>
    </div>
  )
}

createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <NewMenuApp />
  </React.StrictMode>,
)
