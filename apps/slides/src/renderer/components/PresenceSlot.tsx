import React, { useLayoutEffect, useRef } from 'react'
import { DEFAULT_EXIT_MS, usePresence } from '@mifolio/ui'

/**
 * Clamps a CSS-anchored `position: fixed` popover inside the viewport via
 * margins (never touching `transform`) so Chromium scroll compensation inside
 * scrollable sidebars (e.g. FormatPane) cannot push the popover off-screen.
 * Probes `marginLeft` vs `marginRight` and `marginTop` vs `marginBottom` so
 * right-aligned (`right: anchor(right)`) and `flip-block` popovers nudge reliably.
 */
export function useClampFixedPopover(
  popRef: React.RefObject<HTMLElement | null>,
  open: boolean,
  margin = 8,
): void {
  useLayoutEffect(() => {
    const el = popRef.current
    if (!open || !el) return
    const clamp = (): void => {
      el.style.marginLeft = ''
      el.style.marginRight = ''
      el.style.marginTop = ''
      el.style.marginBottom = ''
      const rect = el.getBoundingClientRect()
      if (rect.width <= 0 || rect.height <= 0) return
      const vw = document.documentElement.clientWidth || window.innerWidth
      const vh = document.documentElement.clientHeight || window.innerHeight
      let dx = 0
      let dy = 0
      if (rect.right > vw - margin) dx = vw - margin - rect.right
      if (rect.left + dx < margin) dx = margin - rect.left
      if (rect.bottom > vh - margin) dy = vh - margin - rect.bottom
      if (rect.top + dy < margin) dy = margin - rect.top
      if (Math.abs(dx) >= 1) {
        const px = Math.round(dx)
        el.style.marginLeft = `${px}px`
        const afterX = el.getBoundingClientRect()
        if (Math.abs(afterX.left - rect.left) < 0.5) {
          el.style.marginLeft = ''
          el.style.marginRight = `${-px}px`
        }
      }
      if (Math.abs(dy) >= 1) {
        const py = Math.round(dy)
        el.style.marginTop = `${py}px`
        const afterY = el.getBoundingClientRect()
        if (Math.abs(afterY.top - rect.top) < 0.5) {
          el.style.marginTop = ''
          el.style.marginBottom = `${-py}px`
        }
      }
    }
    clamp()
    window.addEventListener('resize', clamp, { passive: true })
    window.addEventListener('scroll', clamp, true)
    return () => {
      window.removeEventListener('resize', clamp)
      window.removeEventListener('scroll', clamp, true)
    }
  }, [popRef, open, margin])
}

/**
 * Keeps the last non-null value alive while `usePresence` finishes its exit
 * animation (`closing` state), so conditionally mounted overlays, popovers,
 * context menus, and drawers play their full damped exit transition before
 * unmounting without null-dereferencing their props.
 */
export function usePresenceValue<T>(
  value: T | null | undefined | false,
  exitMs: number = DEFAULT_EXIT_MS,
): {
  readonly present: boolean
  readonly value: T | null
  readonly dataState: 'open' | 'closing'
  readonly closing: boolean
} {
  const open = Boolean(value)
  const presence = usePresence(open, exitMs)
  const lastRef = useRef<T | null>(null)
  if (open) lastRef.current = value as T
  const shown = open ? (value as T) : presence.present ? lastRef.current : null
  return {
    present: presence.present && shown !== null,
    value: shown,
    dataState: presence.dataState,
    closing: presence.closing,
  }
}

/**
 * Lightweight presence wrapper (`display: contents`) that keeps conditionally
 * mounted popovers, menus, and modal backdrops mounted for `exitMs` with
 * `data-state="closing"` so CSS exit transitions play smoothly before unmount.
 */
export function PresenceWrap({
  open,
  exitMs = DEFAULT_EXIT_MS,
  className = 'slides-presence-wrap',
  children,
}: {
  readonly open: boolean
  readonly exitMs?: number
  readonly className?: string
  readonly children: React.ReactNode | (() => React.ReactNode)
}): React.JSX.Element | null {
  const presence = usePresence(open, exitMs)
  const lastRef = useRef<React.ReactNode>(null)
  const content = open ? (typeof children === 'function' ? children() : children) : lastRef.current
  if (open) lastRef.current = content
  if (!presence.present) return null
  return (
    <div
      className={className}
      data-state={presence.dataState}
      aria-hidden={presence.closing || undefined}
    >
      {content}
    </div>
  )
}

/**
 * Crisp 90°-rotatable SVG chevron (pointing right when collapsed, down when open)
 * replacing hard-switched ▸/▾ characters in accordions, sections, and tree twisties.
 */
export function CollapseChevron({
  size = 11,
  className = '',
}: {
  readonly size?: number
  readonly className?: string
}): React.JSX.Element {
  return (
    <svg
      className={className ? `slides-chevron ${className}` : 'slides-chevron'}
      width={size}
      height={size}
      viewBox="0 0 12 12"
      fill="none"
      aria-hidden="true"
    >
      <path
        d="M4.25 2.5 7.75 6l-3.5 3.5"
        stroke="currentColor"
        strokeWidth="1.6"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

/** Crisp 180°-rotatable SVG downward caret for compact dropdown triggers. */
export function CaretChevron({
  size = 10,
  className = '',
}: {
  readonly size?: number
  readonly className?: string
}): React.JSX.Element {
  return (
    <svg
      className={className ? `slides-caret ${className}` : 'slides-caret'}
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      aria-hidden="true"
    >
      <path
        d="M5.5 9.25 12 15.75l6.5-6.5"
        stroke="currentColor"
        strokeWidth="2.6"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}
