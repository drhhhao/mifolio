import type { ReactNode } from 'react'
import { useCallback, useRef } from 'react'
import { useSpringActiveGlide, useSpringHoverTrack, type SpringPresetName } from '@mifolio/ui'

export interface SpringTabTrackProps {
  readonly as?: 'div' | 'nav'
  readonly className: string
  readonly role?: string
  readonly 'aria-label'?: string
  readonly activeKey: string | null | undefined
  readonly axis?: 'x' | 'y'
  readonly activePreset?: SpringPresetName
  readonly hoverPreset?: SpringPresetName
  readonly itemSelector?: string
  readonly skipSelector?: string
  readonly hoverClassName?: string
  readonly activeClassName?: string
  readonly disabled?: boolean
  readonly children: ReactNode
}

/**
 * Shared spring-damped segmented track and vertical listbox wrapper for Sheets.
 * Renders pointer-events:none <span> indicators below direct <button> children
 * so existing selectors (such as `.dialog-tabs button`) remain intact.
 */
export function SpringTabTrack({
  as = 'div',
  className,
  role,
  'aria-label': ariaLabel,
  activeKey,
  axis = 'x',
  activePreset = 'segmented',
  hoverPreset = 'tabHover',
  itemSelector = '[data-spring-key]',
  skipSelector = '.active',
  hoverClassName,
  activeClassName,
  disabled = false,
  children,
}: SpringTabTrackProps): React.JSX.Element {
  const containerRef = useRef<HTMLElement | null>(null)
  const hoverRef = useRef<HTMLSpanElement | null>(null)
  const activeRef = useRef<HTMLSpanElement | null>(null)

  const findElement = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('[data-spring-key]')
    for (const item of items) {
      if (item.dataset.springKey === key) return item
    }
    return null
  }, [])

  useSpringHoverTrack({
    containerRef,
    indicatorRef: hoverRef,
    itemSelector,
    skipSelector,
    axis,
    preset: hoverPreset,
    disabled,
  })

  useSpringActiveGlide({
    containerRef,
    indicatorRef: activeRef,
    activeKey,
    findElement,
    axis,
    preset: activePreset,
    disabled,
  })

  const hoverClasses = hoverClassName
    ? `sheets-spring-hover ${hoverClassName}`
    : 'sheets-spring-hover'
  const activeClasses = activeClassName
    ? `sheets-spring-active ${activeClassName}`
    : 'sheets-spring-active'

  if (as === 'nav') {
    return (
      <nav
        ref={(el) => {
          containerRef.current = el
        }}
        className={className}
        role={role}
        aria-label={ariaLabel}
      >
        <span ref={hoverRef} className={hoverClasses} aria-hidden="true" />
        <span ref={activeRef} className={activeClasses} aria-hidden="true" />
        {children}
      </nav>
    )
  }

  return (
    <div
      ref={(el) => {
        containerRef.current = el
      }}
      className={className}
      role={role}
      aria-label={ariaLabel}
    >
      <span ref={hoverRef} className={hoverClasses} aria-hidden="true" />
      <span ref={activeRef} className={activeClasses} aria-hidden="true" />
      {children}
    </div>
  )
}
