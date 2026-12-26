import { useEffect, useRef, useState, type CSSProperties, type ReactNode } from 'react'
import { usePresence } from '@mifolio/ui'

/**
 * Remembers the last non-nullish value so a conditionally rendered element can
 * keep rendering its content while playing its exit animation via usePresence.
 */
export function useLastValue<T>(value: T | null | undefined): T | null | undefined {
  const ref = useRef<T | null | undefined>(value)
  if (value !== null && value !== undefined) ref.current = value
  return value ?? ref.current
}

/**
 * Smooth-squeeze horizontal right sidebar wrapper for Sheets task panes
 * (Chart Format, Pivot Fields, Comments, Note Pictures, Watch Window, External
 * Links, Slicers, Timelines).
 *
 * Animates width + flex-basis + opacity (240ms damped open / 200ms exit) while
 * locking the inner pane to `width` so text never wraps or jitters and the
 * adjacent flex: 1 spreadsheet canvas smoothly squeezes/releases every frame.
 * Deliberately avoids `transform` / `contain: layout` on the wrapper so
 * `position: fixed` popovers/dialogs inside panes (e.g. PivotFieldPane's
 * chip menu and settings modals) remain anchored to the viewport.
 */
export function SheetsRightDrawer({
  open,
  width,
  className,
  children,
}: {
  readonly open: boolean
  readonly width: number
  readonly className?: string
  readonly children: ReactNode
}): React.JSX.Element | null {
  const presence = usePresence(open, 200)
  const [expanded, setExpanded] = useState(false)

  useEffect(() => {
    if (!open) {
      setExpanded(false)
      return
    }
    if (
      typeof window !== 'undefined' &&
      typeof window.matchMedia === 'function' &&
      window.matchMedia('(prefers-reduced-motion: reduce)').matches
    ) {
      setExpanded(true)
      return
    }
    let raf2 = 0
    const raf1 = requestAnimationFrame(() => {
      raf2 = requestAnimationFrame(() => setExpanded(true))
    })
    return () => {
      cancelAnimationFrame(raf1)
      cancelAnimationFrame(raf2)
    }
  }, [open])

  if (!presence.present) return null

  const style = { '--sheets-drawer-w': `${width}px` } as CSSProperties
  return (
    <div
      className={`sheets-right-drawer${className ? ` ${className}` : ''}`}
      data-open={expanded && !presence.closing ? 'true' : 'false'}
      data-state={presence.dataState}
      aria-hidden={presence.closing || undefined}
      style={style}
    >
      <div className="sheets-right-drawer-inner">{children}</div>
    </div>
  )
}

/**
 * Grid 0fr <-> 1fr bidirectional smooth collapse for in-panel sections
 * (LargeFilterPanel advanced sections, FindReplacePanel format editor &
 * results, CustomSortDialog options bar, SpellingDialog detail, etc.).
 */
export function SheetsCollapse({
  open,
  className,
  innerClassName,
  children,
}: {
  readonly open: boolean
  readonly className?: string
  readonly innerClassName?: string
  readonly children: ReactNode
}): React.JSX.Element {
  return (
    <div
      className={`ui-motion-collapse${open ? ' is-open' : ''}${className ? ` ${className}` : ''}`}
      data-open={open ? 'true' : 'false'}
      aria-hidden={!open || undefined}
    >
      <div className={`ui-motion-collapse-inner${innerClassName ? ` ${innerClassName}` : ''}`}>
        {children}
      </div>
    </div>
  )
}

/**
 * Standard 90-degree rotating SVG chevron for collapsible triggers & trees.
 */
export function SheetsChevron({
  open,
  className,
}: {
  readonly open: boolean
  readonly className?: string
}): React.JSX.Element {
  return (
    <svg
      className={`ui-motion-chevron sheets-chevron${open ? ' is-open' : ''}${className ? ` ${className}` : ''}`}
      data-open={open ? 'true' : 'false'}
      width="10"
      height="10"
      viewBox="0 0 12 12"
      fill="none"
      aria-hidden="true"
    >
      <path
        d="M4.25 2.75 7.75 6l-3.5 3.25"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}
