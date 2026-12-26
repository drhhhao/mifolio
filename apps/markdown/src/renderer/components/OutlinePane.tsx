import { useCallback, useRef, useState } from 'react'
import type { PointerEvent, ReactElement, ReactNode } from 'react'
import { useSpringActiveGlide, useSpringHoverTrack } from '@mifolio/ui'
import { useI18n } from '../i18n/locale'
import type { OutlineItem } from '../editor/outline'

export const OUTLINE_MIN_WIDTH = 160
export const OUTLINE_MAX_WIDTH = 480
const OUTLINE_DEFAULT_WIDTH = 220

export function clampOutlineWidth(width: number): number {
  return Math.min(OUTLINE_MAX_WIDTH, Math.max(OUTLINE_MIN_WIDTH, Math.round(width)))
}

/**
 * Document outline sidebar: heading list in document order, indented by level
 * (PDF bookmark parity). Clicking an entry jumps the editor cursor there; the
 * right edge drags to resize.
 */
export function OutlinePane({
  items,
  activePos,
  onJump,
  width,
  onResize,
  switcher,
  embedded = false,
}: {
  items: OutlineItem[]
  activePos?: number | null
  onJump: (pos: number) => void
  width?: number
  onResize?: (width: number) => void
  switcher?: ReactNode
  embedded?: boolean
}): ReactElement {
  const { t } = useI18n()
  const [dragging, setDragging] = useState(false)
  const drag = useRef<{ x: number; width: number } | null>(null)
  const current = clampOutlineWidth(width ?? OUTLINE_DEFAULT_WIDTH)
  const listRef = useRef<HTMLElement>(null)
  const hoverIndicatorRef = useRef<HTMLSpanElement>(null)
  const activeIndicatorRef = useRef<HTMLSpanElement>(null)
  const accentBarRef = useRef<HTMLSpanElement>(null)

  const findOutlineItem = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const nodes = container.querySelectorAll<HTMLElement>('.md-outline-item[data-outline-key]')
    for (const el of nodes) {
      if (el.dataset.outlineKey === key) return el
    }
    return null
  }, [])

  const activeKey =
    items.length > 0 && activePos !== undefined && activePos !== null ? String(activePos) : null

  useSpringActiveGlide({
    containerRef: listRef,
    indicatorRef: activeIndicatorRef,
    accentRef: accentBarRef,
    accentInsetPx: 6,
    activeKey,
    findElement: findOutlineItem,
    axis: 'y',
    preset: 'treeActive',
    glidingClass: 'is-outline-gliding',
  })

  useSpringHoverTrack({
    containerRef: listRef,
    indicatorRef: hoverIndicatorRef,
    itemSelector: '.md-outline-item',
    skipSelector: '.active',
    axis: 'y',
    preset: 'treeHover',
  })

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

  const body = (
    <>
      <div className="md-side-meta">
        <span className="md-outline-title">{t('outline')}</span>
        <span className="md-count-chip">{items.length}</span>
      </div>
      {items.length === 0 ? (
        <div className="md-outline-empty">{t('outlineEmpty')}</div>
      ) : (
        <nav className="md-outline-list" ref={listRef}>
          <span className="md-outline-hover-indicator" ref={hoverIndicatorRef} aria-hidden="true" />
          <span
            className="md-outline-active-indicator"
            ref={activeIndicatorRef}
            aria-hidden="true"
          />
          <span className="md-outline-active-accent" ref={accentBarRef} aria-hidden="true" />
          {items.map((item, index) => {
            const isActive = activePos !== undefined && activePos !== null && item.pos === activePos
            return (
              <button
                key={`${item.pos}-${index}`}
                type="button"
                data-outline-key={String(item.pos)}
                className={`md-outline-item md-ol-h${Math.min(6, Math.max(1, item.level))}${isActive ? ' active' : ''}`}
                data-level={item.level}
                data-tip={item.text}
                title={item.text}
                onClick={() => onJump(item.pos)}
              >
                <span className="md-ol-lvl">H{item.level}</span>
                <span className="md-ol-text">{item.text}</span>
              </button>
            )
          })}
        </nav>
      )}
    </>
  )

  if (embedded) return body

  return (
    <>
      <aside className="md-outline" aria-label={t('outline')} style={{ width: current }}>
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
