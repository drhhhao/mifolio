/**
 * Context menu — fixed positioning, kept within the viewport; closes on any click/Escape or a
 * scroll outside the menu. A menu taller than the viewport scrolls its own body instead.
 * Items that are null render as separators; items with `sub` open a flyout on hover, and a row
 * of that flyout may open one more.
 */
import React, { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { useEscOverlay } from '../esc-overlay'
import { platformShortcuts } from '@mifolio/i18n'
import { usePresence } from '@mifolio/ui'
import { CollapseChevron } from './PresenceSlot'

export interface CtxItem {
  label: string
  /** Shortcut hint on the right */
  hint?: string
  disabled?: boolean
  danger?: boolean
  /** Check mark on the left (toggle items) */
  checked?: boolean
  onClick?: () => void
  /** Flyout items; one of them may carry a flyout of its own, no deeper */
  sub?: Array<CtxItem | null>
  /** Row of color swatches rendered under the label instead of a clickable item ('none' = the clear square) */
  swatches?: string[]
  onSwatch?: (color: string) => void
}

interface Props {
  x: number
  y: number
  items: Array<CtxItem | null>
  onClose: () => void
  /** Menu over a live text edit: presses must not move focus (the overlay commits on blur) */
  keepEdit?: boolean
  /** Optional presence lifecycle state when controlled by outer usePresence */
  dataState?: 'open' | 'closing'
}

type OriginQuadrant = 'top-left' | 'top-right' | 'bottom-left' | 'bottom-right'

export function ContextMenu({ x, y, items, onClose, keepEdit, dataState = 'open' }: Props) {
  useEscOverlay(dataState !== 'closing')
  const ref = useRef<HTMLDivElement>(null)
  const [pos, setPos] = useState({ x, y })
  const [origin, setOrigin] = useState<OriginQuadrant>(() => {
    const horiz = x > window.innerWidth * 0.65 ? 'right' : 'left'
    const vert = y > window.innerHeight * 0.65 ? 'bottom' : 'top'
    return `${vert}-${horiz}`
  })
  const [openSub, setOpenSub] = useState<number | null>(null)
  const lastSubRef = useRef<number | null>(null)
  if (openSub != null) lastSubRef.current = openSub
  const subPresence = usePresence(openSub != null)
  const shownSub = openSub ?? (subPresence.present ? lastSubRef.current : null)
  const subRef = useRef<HTMLDivElement>(null)
  const subAnchor = useRef<DOMRect | null>(null)
  const subCloseTimer = useRef<number | null>(null)
  const [subStyle, setSubStyle] = useState<React.CSSProperties>()
  const [subPlacement, setSubPlacement] = useState<'left' | 'right'>('right')

  const cancelSubClose = () => {
    if (subCloseTimer.current != null) {
      window.clearTimeout(subCloseTimer.current)
      subCloseTimer.current = null
    }
  }
  const scheduleSubClose = () => {
    cancelSubClose()
    subCloseTimer.current = window.setTimeout(() => {
      subCloseTimer.current = null
      setOpenSub(null)
    }, 110)
  }
  useEffect(() => cancelSubClose, [])

  const openSubAt = (i: number, host: Element) => {
    cancelSubClose()
    subAnchor.current = host.getBoundingClientRect()
    setOpenSub(i)
  }

  // The flyout is fixed-positioned from the host row's rect: the menu body scrolls when
  // taller than the viewport, and an absolutely-positioned flyout would be clipped by
  // that scroll box
  useLayoutEffect(() => {
    const el = subRef.current
    const anchor = subAnchor.current
    if (openSub == null || !el || !anchor) return
    const r = el.getBoundingClientRect()
    const flipLeft = anchor.right + 2 + r.width > window.innerWidth - 4
    const left = flipLeft
      ? Math.max(4, Math.min(anchor.left - r.width - 2, window.innerWidth - r.width - 4))
      : Math.max(4, Math.min(anchor.right + 2, window.innerWidth - r.width - 4))
    const top = Math.max(4, Math.min(anchor.top - 5, window.innerHeight - r.height - 4))
    setSubPlacement(flipLeft ? 'left' : 'right')
    setSubStyle({ position: 'fixed', left, top, margin: 0 })
  }, [openSub])

  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const { innerWidth, innerHeight } = window
    const r = el.getBoundingClientRect()
    const nextX = Math.max(4, Math.min(x, innerWidth - r.width - 4))
    const nextY = Math.max(4, Math.min(y, innerHeight - r.height - 4))
    setPos({ x: nextX, y: nextY })
    const horiz = nextX < x - 8 ? 'right' : 'left'
    const vert = nextY < y - 8 ? 'bottom' : 'top'
    setOrigin(`${vert}-${horiz}`)
  }, [x, y])

  useEffect(() => {
    if (dataState === 'closing') return
    // Capture: Escape only closes the menu, it must not reach the text editor (commit) or the canvas (deselect)
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return
      e.preventDefault()
      e.stopPropagation()
      onClose()
    }
    const onDown = (e: MouseEvent) => {
      if (!ref.current?.contains(e.target as Node)) onClose()
    }
    // Wheel inside the menu scrolls an overflowing menu body; only an outside scroll closes
    const onWheel = (e: WheelEvent) => {
      if (!ref.current?.contains(e.target as Node)) onClose()
    }
    window.addEventListener('keydown', onKey, true)
    window.addEventListener('mousedown', onDown)
    window.addEventListener('wheel', onWheel)
    window.addEventListener('blur', onClose)
    return () => {
      window.removeEventListener('keydown', onKey, true)
      window.removeEventListener('mousedown', onDown)
      window.removeEventListener('wheel', onWheel)
      window.removeEventListener('blur', onClose)
    }
  }, [onClose, dataState])

  const swatchRow = (swatches: string[], onSwatch?: (color: string) => void) => (
    <div className="ctx-swatches-row">
      {swatches.map((c) => (
        <button
          key={c}
          className={`ctx-swatch ${c === 'none' ? 'ctx-swatch-none' : ''}`}
          style={c === 'none' ? undefined : { background: c }}
          data-tip={c}
          aria-label={c}
          onClick={() => {
            onClose()
            onSwatch?.(c)
          }}
        >
          {c === 'none' ? '✕' : ''}
        </button>
      ))}
    </div>
  )

  const plainItem = (item: CtxItem, key: number) => (
    <button
      key={key}
      className={`ctx-item ${item.danger ? 'danger' : ''}${item.checked ? ' ctx-checked' : ''}`}
      disabled={item.disabled}
      onClick={() => {
        onClose()
        item.onClick?.()
      }}
    >
      <span>{item.label}</span>
      {item.hint && <span className="ctx-hint">{platformShortcuts(item.hint)}</span>}
    </button>
  )

  return (
    <div
      ref={ref}
      className="ctx-menu"
      data-origin={origin}
      data-state={dataState}
      style={{ left: pos.x, top: pos.y }}
      onContextMenu={(e) => e.preventDefault()}
      onScroll={() => setOpenSub(null)}
      {...(keepEdit ? { 'data-keep-edit': '', onMouseDown: (e) => e.preventDefault() } : {})}
    >
      {items.map((item, i) =>
        item === null ? (
          <div key={i} className="ctx-sep" />
        ) : item.swatches ? (
          <div key={i} className="ctx-swatches">
            <span className="ctx-swatches-label">{item.label}</span>
            {swatchRow(item.swatches, item.onSwatch)}
          </div>
        ) : item.sub ? (
          <div
            key={i}
            className="ctx-sub-host"
            onMouseEnter={(e) => !item.disabled && openSubAt(i, e.currentTarget)}
            onMouseLeave={scheduleSubClose}
          >
            <button
              className={`ctx-item${openSub === i ? ' ctx-sub-open' : ''}`}
              disabled={item.disabled}
              aria-expanded={openSub === i}
              onClick={(e) => openSubAt(i, e.currentTarget)}
            >
              <span>{item.label}</span>
              <span className="ctx-hint ctx-sub-caret" aria-hidden="true">
                <CollapseChevron size={10} />
              </span>
            </button>
            {shownSub === i && subPresence.present && (
              <div
                ref={subRef}
                className="ctx-menu ctx-submenu"
                data-placement={subPlacement}
                data-state={openSub === i ? subPresence.dataState : 'closing'}
                style={subStyle}
                onMouseEnter={cancelSubClose}
                onMouseLeave={scheduleSubClose}
              >
                {item.sub.map((it, j) =>
                  it === null ? (
                    <div key={j} className="ctx-sep" />
                  ) : it.swatches ? (
                    <div key={j} className="ctx-swatches">
                      {swatchRow(it.swatches, it.onSwatch)}
                    </div>
                  ) : it.sub ? (
                    <NestedSub key={j} item={it} plain={plainItem} />
                  ) : (
                    plainItem(it, j)
                  ),
                )}
              </div>
            )}
          </div>
        ) : (
          plainItem(item, i)
        ),
      )}
    </div>
  )
}

/** A flyout row that opens a flyout of its own (the show's Pointer Options > Pen Color). */
function NestedSub({
  item,
  plain,
}: {
  item: CtxItem
  plain: (item: CtxItem, key: number) => React.ReactNode
}) {
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const host = useRef<HTMLDivElement>(null)
  const fly = useRef<HTMLDivElement>(null)
  const closeTimer = useRef<number | null>(null)
  const [style, setStyle] = useState<React.CSSProperties>()
  const [placement, setPlacement] = useState<'left' | 'right'>('right')

  const cancelClose = () => {
    if (closeTimer.current != null) {
      window.clearTimeout(closeTimer.current)
      closeTimer.current = null
    }
  }
  const scheduleClose = () => {
    cancelClose()
    closeTimer.current = window.setTimeout(() => {
      closeTimer.current = null
      setOpen(false)
    }, 110)
  }
  useEffect(() => cancelClose, [])

  // fixed from the row's rect, as the first flyout is: its parent may scroll
  useLayoutEffect(() => {
    const el = fly.current
    const anchor = host.current?.getBoundingClientRect()
    if (!open || !el || !anchor) return
    const r = el.getBoundingClientRect()
    const flipLeft = anchor.right + 2 + r.width > window.innerWidth - 4
    const left = flipLeft
      ? Math.max(4, Math.min(anchor.left - r.width - 2, window.innerWidth - r.width - 4))
      : Math.max(4, Math.min(anchor.right + 2, window.innerWidth - r.width - 4))
    const top = Math.max(4, Math.min(anchor.top - 5, window.innerHeight - r.height - 4))
    setPlacement(flipLeft ? 'left' : 'right')
    setStyle({ position: 'fixed', left, top, margin: 0 })
  }, [open])
  return (
    <div
      ref={host}
      className="ctx-sub-host"
      onMouseEnter={() => {
        cancelClose()
        if (!item.disabled) setOpen(true)
      }}
      onMouseLeave={scheduleClose}
    >
      <button
        className={`ctx-item${open ? ' ctx-sub-open' : ''}`}
        disabled={item.disabled}
        aria-expanded={open}
        onClick={() => {
          cancelClose()
          setOpen(true)
        }}
      >
        <span>{item.label}</span>
        <span className="ctx-hint ctx-sub-caret" aria-hidden="true">
          <CollapseChevron size={10} />
        </span>
      </button>
      {presence.present && (
        <div
          ref={fly}
          className="ctx-menu ctx-submenu"
          data-placement={placement}
          data-state={presence.dataState}
          style={style}
          onMouseEnter={cancelClose}
          onMouseLeave={scheduleClose}
        >
          {(item.sub ?? []).map((it, j) =>
            it === null ? <div key={j} className="ctx-sep" /> : plain(it, j),
          )}
        </div>
      )}
    </div>
  )
}
