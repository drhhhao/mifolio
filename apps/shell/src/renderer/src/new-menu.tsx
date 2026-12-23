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

function NewMenuApp() {
  const [state, setState] = useState<NewMenuState | null>(null)
  const [activeIndex, setActiveIndex] = useState<number | null>(null)

  useEffect(() => {
    let alive = true
    const onState = (next: NewMenuState) => {
      if (!alive) return
      applyDocumentTheme(next)
      setState(next)
      setActiveIndex(null)
    }
    const off = window.aiOfficeNewMenu.onState(onState)
    void window.aiOfficeNewMenu.getState().then((initial) => {
      if (initial) onState(initial)
    })
    return () => {
      alive = false
      off()
    }
  }, [])

  useEffect(() => {
    if (!state) return
    const items = state.items
    const count = items.length
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        window.aiOfficeNewMenu.dismiss()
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
  }, [state, activeIndex])

  if (!state) return null

  return (
    <div
      className="new-menu-shell"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) window.aiOfficeNewMenu.dismiss()
      }}
    >
      <div
        key={state.nonce}
        className="new-menu-card"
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
