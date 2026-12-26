import { useCallback, useRef } from 'react'
import type { HTMLAttributes, ReactNode, RefObject } from 'react'
import { useSpringActiveGlide, useSpringHoverTrack, type SpringPresetName } from '@mifolio/ui'

export interface SpringTrackProps extends Omit<HTMLAttributes<HTMLDivElement>, 'children'> {
  /** Currently active item key, or null/undefined when no item is active. */
  activeKey: string | null | undefined
  /** Primary motion axis. Defaults to horizontal ('x'). */
  axis?: 'x' | 'y'
  /** Active indicator spring preset. Defaults to 'segmented'. */
  preset?: SpringPresetName
  /** Hover indicator spring preset, or false to disable pointer hover tracking. */
  hoverPreset?: SpringPresetName | false
  /** Attribute on descendant items matched against `activeKey`. Defaults to 'data-spring-key'. */
  keyAttr?: string
  /** CSS selector matching hoverable items inside the track. Defaults to 'button, [role="tab"], [role="option"], [role="treeitem"]'. */
  itemSelector?: string
  /** CSS selector for items where the hover indicator stays hidden. Defaults to '.active, .on, .is-active, [aria-selected="true"]'. */
  skipSelector?: string
  /** Class name for the active gliding indicator element. */
  indicatorClassName?: string
  /** Class name for the hover tracking indicator element. */
  hoverClassName?: string
  /** Optional class name for a vertical lagged accent bar (vertical lists/trees). */
  accentClassName?: string
  /** Top/bottom inset of the vertical accent bar in CSS px. Defaults to 5. */
  accentInsetPx?: number
  /** Class toggled on the container while the active indicator is gliding. */
  glidingClass?: string
  /** Class toggled on the container while hover tracking is enabled. */
  hoverActiveClass?: string
  /** Temporarily disables glide and hover tracking (e.g. during drag-to-reorder). */
  disabled?: boolean
  /** Optional external ref forwarded to the container element. */
  containerRef?: RefObject<HTMLDivElement | null>
  children: ReactNode
}

/**
 * Reusable Plan A ("Paper & Ink Damped" + magnetic detent) spring indicator
 * track for tab bars, segmented pill groups, view switchers, and vertical rails.
 */
export function SpringTrack({
  activeKey,
  axis = 'x',
  preset = 'segmented',
  hoverPreset = 'tabHover',
  keyAttr = 'data-spring-key',
  itemSelector = 'button, [role="tab"], [role="option"], [role="treeitem"]',
  skipSelector = '.active, .on, .is-active, [aria-selected="true"]',
  indicatorClassName = 'spring-active-pill',
  hoverClassName = 'spring-hover-pill',
  accentClassName,
  accentInsetPx = 5,
  glidingClass = 'is-indicator-gliding',
  hoverActiveClass = 'has-hover-indicator',
  disabled = false,
  containerRef: externalRef,
  className,
  children,
  ...rest
}: SpringTrackProps) {
  const internalRef = useRef<HTMLDivElement>(null)
  const containerRef = externalRef ?? internalRef
  const activeRef = useRef<HTMLSpanElement>(null)
  const hoverRef = useRef<HTMLSpanElement>(null)
  const accentRef = useRef<HTMLSpanElement>(null)

  const findElement = useCallback(
    (container: HTMLElement, key: string): HTMLElement | null => {
      const nodes = container.querySelectorAll<HTMLElement>(`[${keyAttr}]`)
      for (const el of nodes) {
        if (el.getAttribute(keyAttr) === key) return el
      }
      return null
    },
    [keyAttr],
  )

  useSpringActiveGlide({
    containerRef,
    indicatorRef: activeRef,
    accentRef: accentClassName ? accentRef : undefined,
    accentInsetPx,
    activeKey,
    findElement,
    axis,
    preset,
    disabled,
    glidingClass,
  })

  useSpringHoverTrack({
    containerRef,
    indicatorRef: hoverRef,
    itemSelector,
    skipSelector,
    axis,
    preset: hoverPreset === false ? 'tabHover' : hoverPreset,
    disabled: disabled || hoverPreset === false,
    activeClass: hoverActiveClass,
  })

  return (
    <div
      ref={containerRef}
      className={className ? `spring-track ${className}` : 'spring-track'}
      {...rest}
    >
      {hoverPreset !== false && (
        <span ref={hoverRef} className={hoverClassName} aria-hidden="true" />
      )}
      <span ref={activeRef} className={indicatorClassName} aria-hidden="true" />
      {accentClassName && <span ref={accentRef} className={accentClassName} aria-hidden="true" />}
      {children}
    </div>
  )
}
