import { useEffect, useRef, useState } from 'react'
import type { PointerEvent, ReactElement, ReactNode } from 'react'
import { useI18n } from '../i18n/locale'
import { clampOutlineWidth } from './OutlinePane'

/**
 * The tags sidebar: every #tag in the vault with the notes carrying it, most
 * used first. The index is derived — nothing is stored in the vault — so the
 * list is exactly what the files' own text says. A tag expands to its notes;
 * a note row opens it.
 */
export function TagsPane({
  onOpen,
  width,
  onResize,
  switcher,
  embedded = false,
}: {
  onOpen: (path: string) => void
  width?: number
  onResize?: (width: number) => void
  switcher?: ReactNode
  embedded?: boolean
}): ReactElement {
  const { t } = useI18n()
  const [tags, setTags] = useState<{ tag: string; files: string[] }[] | null>(null)
  const [openTag, setOpenTag] = useState<string | null>(null)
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
    setReload((v) => v + 1)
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
    setTags(null)
    // The browser test harness has no Electron channel; an absent API is an
    // empty list, not a failed pane.
    if (typeof window.markdownApi?.wikiTags !== 'function') {
      setTags([])
      return
    }
    window.markdownApi
      .wikiTags()
      .then((result) => {
        if (!cancelled) setTags(result)
      })
      .catch(() => {
        if (!cancelled) setTags([])
      })
    return () => {
      cancelled = true
    }
  }, [reload])

  const name = (source: string): string => {
    const file = source.replaceAll('\\', '/').split('/').pop() ?? source
    const dot = file.lastIndexOf('.')
    return dot > 0 ? file.slice(0, dot) : file
  }

  const body = (
    <>
      <div className="md-backlinks-head">
        <span className="md-backlinks-title">{t('tags')}</span>
        <div className="md-backlinks-head-right">
          {tags !== null && <span className="md-count-chip">{tags.length}</span>}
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
      {tags === null ? (
        <div className="md-backlinks-empty">{t('loading')}</div>
      ) : tags.length === 0 ? (
        <div className="md-backlinks-empty">{t('tagsEmpty')}</div>
      ) : (
        <ul className="md-backlinks-list md-tags-tree">
          {tags.map(({ tag, files }) => {
            const isOpen = openTag === tag
            return (
              <li key={tag}>
                <button
                  type="button"
                  aria-expanded={isOpen}
                  className={`md-tag-row${isOpen ? ' active' : ''}`}
                  onClick={() => setOpenTag((v) => (v === tag ? null : tag))}
                >
                  <svg
                    className={`md-tag-chev${isOpen ? ' is-open' : ''}`}
                    width="11"
                    height="11"
                    viewBox="0 0 16 16"
                    fill="none"
                    stroke="currentColor"
                    strokeWidth="1.8"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    aria-hidden="true"
                  >
                    <path d="M6 4.5 9.5 8 6 11.5" />
                  </svg>
                  <span className="md-backlinks-name">#{tag}</span>
                  <span className="md-tag-count">{files.length}</span>
                </button>
                <div className={`md-acc-collapse${isOpen ? ' is-open' : ''}`} aria-hidden={!isOpen}>
                  <div className="md-acc-collapse-inner">
                    <ul className="md-backlinks-list md-tags-notes">
                      {files.map((file) => (
                        <li key={file}>
                          <button
                            type="button"
                            className="md-tag-note-item"
                            title={file}
                            tabIndex={isOpen ? undefined : -1}
                            onClick={() => onOpen(file)}
                          >
                            <span className="md-backlinks-name">{name(file)}</span>
                          </button>
                        </li>
                      ))}
                    </ul>
                  </div>
                </div>
              </li>
            )
          })}
        </ul>
      )}
    </>
  )

  if (embedded) return body

  return (
    <>
      <aside
        className="md-backlinks"
        aria-label={t('tags')}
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
