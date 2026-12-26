/**
 * Office-style floating formatting Mini Toolbar shared across Docs, Sheets, and Slides.
 *
 * Mounts above a text selection or right-click context menu with:
 * - viewport-safe positioning and automatic flip below near the top edge,
 * - smooth distance-based opacity fade as the pointer moves away,
 * - instant solidify to full opacity on hover,
 * - Escape and outside-click dismissal,
 * - compact 1-row or 2-row layout with buttons, toggles, separators, color/dropdown triggers,
 *   and custom inline controls.
 */
import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { useDismissablePopover, useEscapeLayer } from './popover-dismiss'
import { usePresence } from './use-presence'
import './mini-toolbar.css'

export interface MiniToolbarAnchorRect {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
  readonly width?: number
  readonly height?: number
}

export interface MiniToolbarButtonAction {
  readonly kind?: 'button'
  readonly id: string
  readonly label: string
  readonly icon?: React.ReactNode
  readonly text?: string
  readonly active?: boolean
  readonly disabled?: boolean
  readonly shortcut?: string
  readonly onClick: () => void
}

export interface MiniToolbarDropdownAction {
  readonly kind: 'dropdown' | 'color'
  readonly id: string
  readonly label: string
  readonly icon?: React.ReactNode
  readonly text?: string
  /** Active color preview bar for `kind: 'color'` triggers (document color value). */
  readonly swatchColor?: string
  readonly active?: boolean
  readonly disabled?: boolean
  readonly expanded?: boolean
  readonly shortcut?: string
  readonly onClick: (triggerEl: HTMLButtonElement) => void
  /** Optional inline popover rendered anchored to this trigger while open. */
  readonly renderPopover?: () => React.ReactNode
}

export interface MiniToolbarSeparatorAction {
  readonly kind: 'separator'
  readonly id?: string
}

export interface MiniToolbarCustomAction {
  readonly kind: 'custom'
  readonly id: string
  readonly render: () => React.ReactNode
}

export type MiniToolbarAction =
  | MiniToolbarButtonAction
  | MiniToolbarDropdownAction
  | MiniToolbarSeparatorAction
  | MiniToolbarCustomAction

export interface MiniToolbarPositionOptions {
  /** Gap in pixels between the anchor rect and the toolbar. Default: 8. */
  readonly gap?: number
  /** Minimum viewport margin in pixels. Default: 8. */
  readonly margin?: number
  /** Horizontal alignment relative to anchorRect. Default: 'center'. */
  readonly align?: 'center' | 'start'
}

export interface MiniToolbarPosition {
  readonly left: number
  readonly top: number
  readonly placement: 'above' | 'below'
}

export interface MiniToolbarFadeOptions {
  /** Distance (px) from the toolbar edge where opacity stays at 1. Default: 16. */
  readonly solidRadius?: number
  /** Distance (px) from the toolbar edge where opacity reaches minOpacity. Default: 160. */
  readonly fadeEndRadius?: number
  /** Minimum opacity when the pointer is far away. Default: 0.18. */
  readonly minOpacity?: number
}

export interface MiniToolbarProps {
  readonly open: boolean
  readonly anchorRect: MiniToolbarAnchorRect | null
  /** Single-row shorthand. Ignored when `rows` is provided. */
  readonly actions?: readonly MiniToolbarAction[]
  /** Multi-row layout (e.g. 2-row Office Mini Toolbar). */
  readonly rows?: ReadonlyArray<readonly MiniToolbarAction[]>
  readonly onDismiss: () => void
  readonly ariaLabel?: string
  readonly className?: string
  readonly align?: 'center' | 'start'
  readonly gap?: number
  readonly margin?: number
  /** Smoothly fade opacity as the pointer moves away from the toolbar. Default: true. */
  readonly fadeOnMove?: boolean
  /** Optional distance (px) beyond which moving the pointer dismisses the toolbar. */
  readonly dismissDistance?: number
  readonly fadeOptions?: MiniToolbarFadeOptions
  /** Extra elements treated as inside (e.g. an open portal popover) so clicks do not dismiss. */
  readonly insideElements?: () => ReadonlyArray<Element | null | undefined>
}

const DEFAULT_GAP = 8
const DEFAULT_MARGIN = 8
const DEFAULT_SOLID_RADIUS = 16
const DEFAULT_FADE_END_RADIUS = 160
const DEFAULT_MIN_OPACITY = 0.18

/**
 * Computes a viewport-safe fixed position for the Mini Toolbar, preferring above
 * `anchorRect` and flipping below when there is not enough room near the top edge.
 */
export function computeMiniToolbarPosition(
  anchorRect: MiniToolbarAnchorRect,
  toolbarSize: { readonly width: number; readonly height: number },
  viewport: { readonly width: number; readonly height: number },
  options: MiniToolbarPositionOptions = {},
): MiniToolbarPosition {
  const gap = options.gap ?? DEFAULT_GAP
  const margin = options.margin ?? DEFAULT_MARGIN
  const align = options.align ?? 'center'
  const anchorWidth = anchorRect.width ?? Math.max(0, anchorRect.right - anchorRect.left)

  const desiredLeft =
    align === 'start' ? anchorRect.left : anchorRect.left + anchorWidth / 2 - toolbarSize.width / 2
  const maxLeft = Math.max(margin, viewport.width - toolbarSize.width - margin)
  const left = Math.round(Math.min(Math.max(desiredLeft, margin), maxLeft))

  const aboveTop = anchorRect.top - gap - toolbarSize.height
  const belowTop = anchorRect.bottom + gap
  let placement: 'above' | 'below' = 'above'
  let top = aboveTop

  if (aboveTop < margin) {
    const fitsBelow = belowTop + toolbarSize.height <= viewport.height - margin
    if (fitsBelow || anchorRect.top < viewport.height - anchorRect.bottom) {
      placement = 'below'
      top = belowTop
    }
  }

  const maxTop = Math.max(margin, viewport.height - toolbarSize.height - margin)
  top = Math.round(Math.min(Math.max(top, margin), maxTop))
  return { left, top, placement }
}

/**
 * Computes the Euclidean distance from a pointer coordinate to the nearest
 * point on `rect` (0 when the pointer is inside the rectangle).
 */
export function distanceToRect(
  pointer: { readonly x: number; readonly y: number },
  rect: {
    readonly left: number
    readonly top: number
    readonly right: number
    readonly bottom: number
  },
): number {
  const dx =
    pointer.x < rect.left
      ? rect.left - pointer.x
      : pointer.x > rect.right
        ? pointer.x - rect.right
        : 0
  const dy =
    pointer.y < rect.top
      ? rect.top - pointer.y
      : pointer.y > rect.bottom
        ? pointer.y - rect.bottom
        : 0
  return Math.hypot(dx, dy)
}

/**
 * Computes Office-style distance-based opacity for the Mini Toolbar.
 */
export function computeMiniToolbarOpacity(
  pointer: { readonly x: number; readonly y: number },
  toolbarRect: {
    readonly left: number
    readonly top: number
    readonly right: number
    readonly bottom: number
  },
  options: MiniToolbarFadeOptions = {},
): number {
  const solidRadius = options.solidRadius ?? DEFAULT_SOLID_RADIUS
  const fadeEndRadius = Math.max(solidRadius + 1, options.fadeEndRadius ?? DEFAULT_FADE_END_RADIUS)
  const minOpacity = options.minOpacity ?? DEFAULT_MIN_OPACITY
  const dist = distanceToRect(pointer, toolbarRect)
  if (dist <= solidRadius) return 1
  if (dist >= fadeEndRadius) return minOpacity
  const ratio = (dist - solidRadius) / (fadeEndRadius - solidRadius)
  return Number((1 - ratio * (1 - minOpacity)).toFixed(3))
}

function CaretDown() {
  return (
    <span className="gs-mini-toolbar-caret" aria-hidden="true">
      <svg width="9" height="9" viewBox="0 0 12 12" fill="none">
        <path
          d="M3 4.5 6 7.5l3-3"
          stroke="currentColor"
          strokeWidth="1.5"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
    </span>
  )
}

export function MiniToolbar({
  open,
  anchorRect,
  actions,
  rows,
  onDismiss,
  ariaLabel = 'Formatting mini toolbar',
  className,
  align = 'center',
  gap = DEFAULT_GAP,
  margin = DEFAULT_MARGIN,
  fadeOnMove = true,
  dismissDistance,
  fadeOptions,
  insideElements,
}: MiniToolbarProps): React.JSX.Element | null {
  const toolbarRef = useRef<HTMLDivElement>(null)
  const hoveredRef = useRef(false)
  const onDismissRef = useRef(onDismiss)
  onDismissRef.current = onDismiss
  const fadeOptionsRef = useRef(fadeOptions)
  fadeOptionsRef.current = fadeOptions

  const [opacity, setOpacity] = useState(1)
  const [tracking, setTracking] = useState(false)
  const [position, setPosition] = useState<MiniToolbarPosition>(() =>
    anchorRect
      ? computeMiniToolbarPosition(
          anchorRect,
          { width: 240, height: 36 },
          {
            width: typeof window !== 'undefined' ? window.innerWidth : 1280,
            height: typeof window !== 'undefined' ? window.innerHeight : 800,
          },
          { align, gap, margin },
        )
      : { left: margin, top: margin, placement: 'above' },
  )

  const resolvedRows = useMemo<ReadonlyArray<readonly MiniToolbarAction[]>>(() => {
    if (rows && rows.length > 0) return rows
    if (actions && actions.length > 0) return [actions]
    return []
  }, [rows, actions])

  const lastRowsRef = useRef<ReadonlyArray<readonly MiniToolbarAction[]>>(resolvedRows)
  if (resolvedRows.length > 0) {
    lastRowsRef.current = resolvedRows
  }

  const isVisible = open && anchorRect !== null && resolvedRows.length > 0
  const presence = usePresence(isVisible)

  const reposition = useCallback(() => {
    if (!anchorRect || !toolbarRef.current) return
    const rect = toolbarRef.current.getBoundingClientRect()
    // Prefer unscaled layout dimensions so Frame-0 entrance scale(0.95) does not skew placement.
    const width = toolbarRef.current.offsetWidth || rect.width || 240
    const height = toolbarRef.current.offsetHeight || rect.height || 36
    const next = computeMiniToolbarPosition(
      anchorRect,
      { width, height },
      { width: window.innerWidth, height: window.innerHeight },
      { align, gap, margin },
    )
    setPosition(next)
  }, [anchorRect, align, gap, margin])

  useLayoutEffect(() => {
    if (!isVisible) {
      setTracking(false)
      return
    }
    setOpacity(1)
    hoveredRef.current = false
    reposition()
  }, [isVisible, reposition, resolvedRows])

  // Engage damped coordinate tracking only after the initial open frame so
  // first appearance snaps to the selection while subsequent selection changes
  // glide smoothly without flying from a stale position.
  useEffect(() => {
    if (!isVisible) {
      setTracking(false)
      return
    }
    if (tracking) return
    if (typeof requestAnimationFrame !== 'function') {
      setTracking(true)
      return
    }
    const id = requestAnimationFrame(() => setTracking(true))
    return () => cancelAnimationFrame(id)
  }, [isVisible, tracking])

  useEffect(() => {
    if (!isVisible) return
    window.addEventListener('resize', reposition)
    return () => window.removeEventListener('resize', reposition)
  }, [isVisible, reposition])

  useDismissablePopover(isVisible, () => onDismissRef.current(), {
    inside: () => [toolbarRef.current, ...(insideElements?.() ?? [])],
  })
  useEscapeLayer(isVisible, () => onDismissRef.current())

  useEffect(() => {
    if (!isVisible || !fadeOnMove) return
    const onPointerMove = (e: MouseEvent) => {
      if (hoveredRef.current) {
        setOpacity(1)
        return
      }
      const el = toolbarRef.current
      if (!el) return
      const rect = el.getBoundingClientRect()
      const pointer = { x: e.clientX, y: e.clientY }
      if (dismissDistance !== undefined && distanceToRect(pointer, rect) > dismissDistance) {
        onDismissRef.current()
        return
      }
      setOpacity(computeMiniToolbarOpacity(pointer, rect, fadeOptionsRef.current))
    }
    window.addEventListener('mousemove', onPointerMove, { passive: true })
    return () => window.removeEventListener('mousemove', onPointerMove)
  }, [isVisible, fadeOnMove, dismissDistance])

  if (!presence.present) return null

  const displayRows = isVisible ? resolvedRows : lastRowsRef.current
  if (displayRows.length === 0) return null

  const renderAction = (action: MiniToolbarAction, rowIndex: number, idx: number) => {
    if (action.kind === 'separator') {
      return (
        <span
          key={action.id ?? `sep-${rowIndex}-${idx}`}
          className="gs-mini-toolbar-sep"
          role="separator"
          aria-orientation="vertical"
        />
      )
    }

    if (action.kind === 'custom') {
      return (
        <span key={action.id} className="gs-mini-toolbar-custom">
          {action.render()}
        </span>
      )
    }

    const tip = action.shortcut ? `${action.label} (${action.shortcut})` : action.label

    const isDropdownAction = (
      item: MiniToolbarButtonAction | MiniToolbarDropdownAction,
    ): item is MiniToolbarDropdownAction => item.kind === 'dropdown' || item.kind === 'color'

    if (isDropdownAction(action)) {
      return (
        <span key={action.id} className="gs-mini-toolbar-dropdown-wrap">
          <button
            type="button"
            className={`gs-mini-toolbar-btn${action.active ? ' is-active' : ''}`}
            disabled={action.disabled}
            aria-label={action.label}
            aria-haspopup="true"
            aria-expanded={Boolean(action.expanded)}
            data-tip={tip}
            data-action-id={action.id}
            onMouseDown={(e) => e.preventDefault()}
            onClick={(e) => action.onClick(e.currentTarget)}
          >
            {action.kind === 'color' ? (
              <span className="gs-mini-toolbar-color">
                {action.icon ?? action.text}
                <span
                  className="gs-mini-toolbar-swatch"
                  style={action.swatchColor ? { backgroundColor: action.swatchColor } : undefined}
                />
              </span>
            ) : (
              <>
                {action.icon}
                {action.text && <span>{action.text}</span>}
              </>
            )}
            <CaretDown />
          </button>
          {action.expanded && action.renderPopover ? action.renderPopover() : null}
        </span>
      )
    }

    return (
      <button
        key={action.id}
        type="button"
        className={`gs-mini-toolbar-btn${action.active ? ' is-active' : ''}`}
        disabled={action.disabled}
        aria-label={action.label}
        aria-pressed={action.active !== undefined ? action.active : undefined}
        data-tip={tip}
        data-action-id={action.id}
        onMouseDown={(e) => e.preventDefault()}
        onClick={action.onClick}
      >
        {action.icon}
        {action.text && <span>{action.text}</span>}
      </button>
    )
  }

  return (
    <div
      ref={toolbarRef}
      role="toolbar"
      aria-label={ariaLabel}
      aria-hidden={presence.closing || undefined}
      data-placement={position.placement}
      data-state={presence.dataState}
      className={`gs-mini-toolbar${tracking && !presence.closing ? ' is-tracking' : ''}${className ? ` ${className}` : ''}`}
      style={{
        left: `${position.left}px`,
        top: `${position.top}px`,
        opacity: presence.closing ? undefined : opacity,
      }}
      onMouseEnter={() => {
        if (presence.closing) return
        hoveredRef.current = true
        setOpacity(1)
      }}
      onMouseLeave={() => {
        hoveredRef.current = false
      }}
    >
      {displayRows.map((row, rowIndex) => (
        <div key={rowIndex} className="gs-mini-toolbar-row">
          {row.map((action, idx) => renderAction(action, rowIndex, idx))}
        </div>
      ))}
    </div>
  )
}
