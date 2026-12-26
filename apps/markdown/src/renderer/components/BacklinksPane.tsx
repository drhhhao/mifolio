import { useEffect, useRef, useState } from 'react'
import type { PointerEvent, ReactElement, ReactNode } from 'react'
import { useI18n } from '../i18n/locale'
import type { WikiBacklink } from '../../shared/ipc'
import { clampOutlineWidth } from './OutlinePane'

/**
 * The backlinks sidebar: notes whose links land on the open document. The
 * index is derived — nothing is stored in the vault — so the list is exactly
 * what an Obsidian-compatible vault's own backlinks show for the same files.
 * A row opens its source note; the header button re-walks when the vault
 * changed elsewhere.
 */
export function BacklinksPane({
  path,
  onOpen,
  width,
  onResize,
  switcher,
  embedded = false,
}: {
  /** absolute path of the open document; null while untitled */
  path: string | null
  onOpen: (path: string) => void
  width?: number
  onResize?: (width: number) => void
  switcher?: ReactNode
  embedded?: boolean
}): ReactElement {
  const { t } = useI18n()
  const [links, setLinks] = useState<WikiBacklink[] | null>(null)
  const [reload, setReload] = useState(0)
  const [spinning, setSpinning] = useState(false)
  const spinTimerRef = useRef<number | null>(null)
  const [dragging, setDragging] = useState(false)
  const drag = useRef<{ x: number; width: number } | null>(null)
  const current = clampOutlineWidth(width ?? 220)

  useEffect(() => {
    return () => {
      if (spinTimerRef.current !== null) window.clearTimeout(spinTimerRef.current)
    }
  }, [])

  const triggerRefresh = () => {
    setReload((n) => n + 1)
    setSpinning(false)
    if (spinTimerRef.current !== null) window.clearTimeout(spinTimerRef.current)
    requestAnimationFrame(() => {
      setSpinning(true)
      spinTimerRef.current = window.setTimeout(() => {
        spinTimerRef.current = null
        setSpinning(false)
      }, 420)
    })
  }

  const onPointerDown = (e: PointerEvent<HTMLDivElement>) => {
    if (!onResize || e.button !== 0) return
    drag.current = { x: e.clientX, width: current }
    e.currentTarget.setPointerCapture(e.pointerId)
    setDragging(true)
  }
  const onPointerMove = (e: PointerEvent<HTMLDivElement>) => {
    if (!drag.current || !onResize) return
    onResize(clampOutlineWidth(drag.current.width + e.clientX - drag.current.x))
  }
  const onPointerUp = () => {
    drag.current = null
    setDragging(false)
  }

  useEffect(() => {
    let cancelled = false
    setLinks(null)
    // The browser test harness has no Electron channel; an absent API is an
    // empty list, not a failed pane.
    if (!path || typeof window.markdownApi?.wikiBacklinks !== 'function') {
      setLinks([])
      return
    }
    window.markdownApi
      .wikiBacklinks(path)
      .then((result) => {
        if (!cancelled) setLinks(result)
      })
      .catch(() => {
        if (!cancelled) setLinks([])
      })
    return () => {
      cancelled = true
    }
  }, [path, reload])

  const name = (source: string): string => {
    const file = source.replaceAll('\\', '/').split('/').pop() ?? source
    const dot = file.lastIndexOf('.')
    return dot > 0 ? file.slice(0, dot) : file
  }

  const body = (
    <>
      <div className="md-backlinks-head">
        <span className="md-backlinks-title">{t('backlinks')}</span>
        <div className="md-backlinks-head-right">
          {links !== null && <span className="md-count-chip">{links.length}</span>}
          <button
            type="button"
            className="md-backlinks-refresh"
            aria-label={t('backlinksRefresh')}
            title={t('backlinksRefresh')}
            onClick={triggerRefresh}
          >
            <span
              className={`md-backlinks-refresh-glyph${spinning ? ' is-spinning' : ''}`}
              aria-hidden="true"
            >
              ⟳
            </span>
          </button>
        </div>
      </div>
      {links === null ? null : links.length === 0 ? (
        <div className="md-backlinks-empty">{t('backlinksEmpty')}</div>
      ) : (
        <nav className="md-backlinks-list">
          {links.map((link, index) => (
            <button
              key={`${link.source}-${link.target}-${index}`}
              type="button"
              className="md-backlinks-item"
              title={link.source}
              onClick={() => onOpen(link.source)}
            >
              <span className="md-backlinks-name">{name(link.source)}</span>
              <span className="md-backlinks-target">{link.target}</span>
            </button>
          ))}
        </nav>
      )}
    </>
  )

  if (embedded) return body

  return (
    <>
      <aside
        className="md-backlinks"
        aria-label={t('backlinks')}
        style={onResize ? { width: current } : undefined}
      >
        {switcher}
        {body}
      </aside>
      {onResize && (
        <div
          className={`md-outline-resizer${dragging ? ' dragging' : ''}`}
          role="separator"
          aria-orientation="vertical"
          aria-label={t('outlineResize')}
          onPointerDown={onPointerDown}
          onPointerMove={onPointerMove}
          onPointerUp={onPointerUp}
          onPointerCancel={onPointerUp}
        />
      )}
    </>
  )
}
