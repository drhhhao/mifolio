import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type CSSProperties,
  type ReactNode,
} from 'react'
import {
  DEFAULT_EXIT_MS,
  prefersReducedMotion,
  usePresence,
  type PresenceResult,
} from '@mifolio/ui'
import { IconCaret } from './icons'

export const DRAWER_EXIT_MS = 210

/**
 * Returns `ms` in real browser / Electron environments where CSS animations
 * run, or `0` in headless jsdom unit tests where `matchMedia` is absent so
 * synchronous DOM assertions remain deterministic.
 */
export function docsExitMs(ms: number = DEFAULT_EXIT_MS): number {
  if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return 0
  if (prefersReducedMotion()) return 0
  return ms
}

/** `usePresence` wrapper tuned for Docs (respects reduced motion & jsdom tests). */
export function useDocsPresence(open: boolean, exitMs: number = DEFAULT_EXIT_MS): PresenceResult {
  return usePresence(open, docsExitMs(exitMs))
}

/** Retains the last non-nullish value so closing panels keep rendering during exit. */
export function useLastValue<T>(value: T | null | undefined): T | null {
  const ref = useRef<T | null>(value ?? null)
  if (value !== null && value !== undefined) ref.current = value
  return value ?? ref.current
}

/** Compute quadrant `data-origin` for context menus after edge clamping / flipping. */
export function quadrantOrigin(
  anchorX: number,
  anchorY: number,
  left: number,
  top: number,
): 'top-left' | 'top-right' | 'bottom-left' | 'bottom-right' {
  const h = left < anchorX - 4 ? 'right' : 'left'
  const v = top < anchorY - 4 ? 'bottom' : 'top'
  return `${v}-${h}`
}

/**
 * Horizontal smooth-squeeze sidebar wrapper using `@mifolio/ui` `.ui-motion-drawer`.
 * Locks inner content to `width` so text never wraps/jitters while the adjacent
 * `flex: 1` document canvas smoothly squeezes and releases.
 */
export function SmoothDrawer({
  open,
  side,
  width,
  resizing = false,
  className,
  children,
}: {
  open: boolean
  side: 'left' | 'right'
  width: number
  resizing?: boolean
  className?: string
  children: ReactNode
}) {
  const exitMs = docsExitMs(DRAWER_EXIT_MS)
  const presence = usePresence(open, exitMs)
  const [entered, setEntered] = useState(open)

  useEffect(() => {
    if (!presence.present) {
      setEntered(false)
      return
    }
    if (!open) return
    if (exitMs <= 0) {
      setEntered(true)
      return
    }
    if (entered) return
    let raf2 = 0
    const raf1 = requestAnimationFrame(() => {
      raf2 = requestAnimationFrame(() => setEntered(true))
    })
    return () => {
      cancelAnimationFrame(raf1)
      cancelAnimationFrame(raf2)
    }
  }, [open, presence.present, exitMs, entered])

  if (!presence.present) return null
  const isOpen = open && (exitMs <= 0 || entered)
  const drawerState = isOpen ? 'open' : presence.closing ? 'closing' : 'entering'

  return (
    <div
      className={`ui-motion-drawer${side === 'left' ? ' ui-motion-drawer--left' : ''}${className ? ` ${className}` : ''}`}
      data-open={isOpen ? 'true' : 'false'}
      data-state={drawerState}
      data-resizing={resizing ? 'true' : undefined}
      aria-hidden={!open || undefined}
      style={{ '--ui-drawer-width': `${width}px` } as CSSProperties}
    >
      <div className="ui-motion-drawer-inner">{children}</div>
    </div>
  )
}

/**
 * Vertical smooth-squeeze drawer wrapper using `@mifolio/ui` `.ui-motion-drawer-y`
 * (e.g. bottom `EditableSplitPane`).
 */
export function SmoothDrawerY({
  open,
  height,
  resizing = false,
  className,
  children,
}: {
  open: boolean
  height: number
  resizing?: boolean
  className?: string
  children: ReactNode
}) {
  const exitMs = docsExitMs(DRAWER_EXIT_MS)
  const presence = usePresence(open, exitMs)
  const [entered, setEntered] = useState(open)

  useEffect(() => {
    if (!presence.present) {
      setEntered(false)
      return
    }
    if (!open) return
    if (exitMs <= 0) {
      setEntered(true)
      return
    }
    if (entered) return
    let raf2 = 0
    const raf1 = requestAnimationFrame(() => {
      raf2 = requestAnimationFrame(() => setEntered(true))
    })
    return () => {
      cancelAnimationFrame(raf1)
      cancelAnimationFrame(raf2)
    }
  }, [open, presence.present, exitMs, entered])

  if (!presence.present) return null
  const isOpen = open && (exitMs <= 0 || entered)
  const drawerState = isOpen ? 'open' : presence.closing ? 'closing' : 'entering'

  return (
    <div
      className={`ui-motion-drawer-y${className ? ` ${className}` : ''}`}
      data-open={isOpen ? 'true' : 'false'}
      data-state={drawerState}
      data-resizing={resizing ? 'true' : undefined}
      aria-hidden={!open || undefined}
      style={{ '--ui-drawer-height': `${height}px` } as CSSProperties}
    >
      <div className="ui-motion-drawer-y-inner">{children}</div>
    </div>
  )
}

/**
 * Bidirectional Grid `0fr <-> 1fr` accordion / tree collapse wrapper using
 * `@mifolio/ui` `.ui-motion-collapse`. Unmounts children after closing unless
 * `keepMounted` is set.
 */
export function SmoothCollapse({
  open,
  keepMounted = false,
  className,
  innerClassName,
  children,
}: {
  open: boolean
  keepMounted?: boolean
  className?: string
  innerClassName?: string
  children: ReactNode
}) {
  const exitMs = docsExitMs(DRAWER_EXIT_MS)
  const presence = usePresence(open, exitMs)
  const [entered, setEntered] = useState(open)

  useLayoutEffect(() => {
    if (!presence.present && !keepMounted) {
      setEntered(false)
      return
    }
    if (!open) return
    if (exitMs <= 0) {
      setEntered(true)
      return
    }
    if (entered) return
    let raf2 = 0
    const raf1 = requestAnimationFrame(() => {
      raf2 = requestAnimationFrame(() => setEntered(true))
    })
    return () => {
      cancelAnimationFrame(raf1)
      cancelAnimationFrame(raf2)
    }
  }, [open, presence.present, keepMounted, exitMs, entered])

  if (!keepMounted && !presence.present) return null
  const isOpen = open && (exitMs <= 0 || entered)

  return (
    <div
      className={`ui-motion-collapse${className ? ` ${className}` : ''}`}
      data-open={isOpen ? 'true' : 'false'}
      aria-hidden={!open || undefined}
    >
      <div className={`ui-motion-collapse-inner${innerClassName ? ` ${innerClassName}` : ''}`}>
        {children}
      </div>
    </div>
  )
}

/** Crisp SVG right-chevron rotating 90° smoothly when `open` (replaces ▸/▾ glyphs). */
export function MotionChevron({
  open,
  size = 11,
  className,
}: {
  open: boolean
  size?: number
  className?: string
}) {
  return (
    <span
      className={`ui-motion-chevron${className ? ` ${className}` : ''}`}
      data-open={open ? 'true' : undefined}
      aria-hidden="true"
    >
      <svg
        width={size}
        height={size}
        viewBox="0 0 12 12"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.75"
        strokeLinecap="round"
        strokeLinejoin="round"
      >
        <path d="M4.25 2.5 7.75 6l-3.5 3.5" />
      </svg>
    </span>
  )
}

/** Crisp SVG dropdown caret rotating 180° smoothly when `open`. */
export function MotionCaret({
  open,
  size = 9,
  className,
}: {
  open: boolean
  size?: number
  className?: string
}) {
  return (
    <span
      className={`ui-motion-caret${className ? ` ${className}` : ''}`}
      data-open={open ? 'true' : undefined}
      aria-hidden="true"
    >
      <IconCaret size={size} />
    </span>
  )
}

/**
 * Bidirectional presence wrapper for `.modal-backdrop` / `.modal` dialogs.
 * Uses `display: contents` so layout and stacking contexts stay untouched while
 * `[data-state="closing"]` drives smooth damped backdrop + card exit animations.
 */
export function ModalPresence({ open, children }: { open: boolean; children: ReactNode }) {
  const presence = useDocsPresence(open)
  const lastRef = useRef<ReactNode>(null)
  if (open) lastRef.current = children
  if (!presence.present) return null
  return (
    <div
      className="docs-modal-slot"
      data-state={presence.dataState}
      aria-hidden={presence.closing || undefined}
    >
      {open ? children : lastRef.current}
    </div>
  )
}
