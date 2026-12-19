/**
 * Office-style F6 / Shift+F6 landmark pane cycling.
 *
 * Moves keyboard focus across visible top-level workspace zones (such as
 * ribbon, sidebar, canvas, right-pane, statusbar), skipping hidden or empty
 * zones and wrapping cleanly in both directions.
 */
import { useCallback, useEffect, useRef, type RefObject } from 'react'

export interface PaneCycleZone {
  /** Stable identifier for the pane (e.g. 'ribbon', 'sidebar', 'canvas', 'right-pane', 'statusbar'). */
  readonly id: string
  /** React ref pointing to the zone container element. */
  readonly ref?: RefObject<HTMLElement | null>
  /** Lazy getter returning the zone container element. */
  readonly getElement?: () => HTMLElement | null
  /** Fallback CSS selector queried against `document` when ref/getElement are not provided. */
  readonly selector?: string
  /** Optional custom focus handler (e.g. focusing an editor canvas directly). */
  readonly focus?: (el: HTMLElement) => void
  /** Temporarily exclude this zone from cycling. */
  readonly disabled?: boolean
}

export interface UsePaneCycleOptions {
  readonly zones: readonly PaneCycleZone[]
  /** Enable global F6 / Shift+F6 handling. Default: true. */
  readonly enabled?: boolean
  /** Notified whenever F6 cycling moves focus to a zone. */
  readonly onZoneChange?: (zoneId: string) => void
}

export interface UsePaneCycleResult {
  /** Move focus to the next (+1) or previous (-1) visible zone. Returns the focused zone id or null. */
  readonly cycle: (direction: 1 | -1) => string | null
  /** Focus a specific zone by id. Returns true if the zone was visible and focusable. */
  readonly focusZone: (id: string) => boolean
}

const FOCUSABLE_SELECTOR = [
  'button:not([disabled])',
  'a[href]',
  'input:not([disabled]):not([type="hidden"])',
  'select:not([disabled])',
  'textarea:not([disabled])',
  '[tabindex]:not([tabindex="-1"])',
  '[contenteditable="true"]',
  '[contenteditable=""]',
].join(', ')

function resolveZoneElement(zone: PaneCycleZone): HTMLElement | null {
  if (zone.disabled) return null
  if (zone.ref) return zone.ref.current
  if (zone.getElement) return zone.getElement()
  if (zone.selector && typeof document !== 'undefined') {
    return document.querySelector<HTMLElement>(zone.selector)
  }
  return null
}

/**
 * Checks whether an element (and its ancestor chain) is visible and participates
 * in layout. Works consistently in both browsers and jsdom.
 */
export function isZoneVisible(el: HTMLElement): boolean {
  if (!el.isConnected) return false
  let node: HTMLElement | null = el
  while (node) {
    if (node.hidden || node.getAttribute('aria-hidden') === 'true') return false
    if (node.style.display === 'none' || node.style.visibility === 'hidden') return false
    if (typeof window !== 'undefined' && typeof window.getComputedStyle === 'function') {
      const style = window.getComputedStyle(node)
      if (style.display === 'none' || style.visibility === 'hidden') return false
    }
    node = node.parentElement
  }
  return true
}

function isElementFocusable(el: HTMLElement): boolean {
  if (!isZoneVisible(el)) return false
  if ('disabled' in el && (el as HTMLButtonElement).disabled) return false
  if (el.getAttribute('tabindex') === '-1') return false
  return true
}

/**
 * Finds the first visible focusable element inside `container`, falling back to
 * `container` itself if it is explicitly focusable.
 */
export function findFirstFocusable(container: HTMLElement): HTMLElement | null {
  const candidates = container.querySelectorAll<HTMLElement>(FOCUSABLE_SELECTOR)
  for (const el of candidates) {
    if (isElementFocusable(el)) return el
  }
  const tabIndexAttr = container.getAttribute('tabindex')
  const containerFocusable =
    (tabIndexAttr !== null && Number(tabIndexAttr) >= 0) ||
    container.getAttribute('contenteditable') === 'true' ||
    container.getAttribute('contenteditable') === ''
  return containerFocusable && isElementFocusable(container) ? container : null
}

/**
 * Moves focus to the next (+1) or previous (-1) visible zone that contains a
 * focusable element (or provides a custom `focus` callback).
 */
export function cyclePaneFocus(
  zones: readonly PaneCycleZone[],
  direction: 1 | -1,
  activeElement: Element | null = typeof document !== 'undefined' ? document.activeElement : null,
): string | null {
  if (zones.length === 0) return null

  const resolved = zones.map((zone) => {
    const el = resolveZoneElement(zone)
    return { zone, el }
  })

  const currentIndex = activeElement
    ? resolved.findIndex(({ el }) => el !== null && el.contains(activeElement))
    : -1

  const count = resolved.length
  const startIndex =
    currentIndex >= 0 ? (currentIndex + direction + count) % count : direction === 1 ? 0 : count - 1

  for (let step = 0; step < count; step++) {
    const idx = (startIndex + step * direction + count * count) % count
    const entry = resolved[idx]
    if (!entry || !entry.el || !isZoneVisible(entry.el)) continue

    if (entry.zone.focus) {
      entry.zone.focus(entry.el)
      return entry.zone.id
    }
    const target = findFirstFocusable(entry.el)
    if (target) {
      target.focus()
      return entry.zone.id
    }
  }

  return null
}

export function usePaneCycle({
  zones,
  enabled = true,
  onZoneChange,
}: UsePaneCycleOptions): UsePaneCycleResult {
  const zonesRef = useRef(zones)
  zonesRef.current = zones

  const onZoneChangeRef = useRef(onZoneChange)
  onZoneChangeRef.current = onZoneChange

  const cycle = useCallback((direction: 1 | -1): string | null => {
    const nextId = cyclePaneFocus(zonesRef.current, direction)
    if (nextId !== null) onZoneChangeRef.current?.(nextId)
    return nextId
  }, [])

  const focusZone = useCallback((id: string): boolean => {
    const zone = zonesRef.current.find((z) => z.id === id)
    if (!zone) return false
    const el = resolveZoneElement(zone)
    if (!el || !isZoneVisible(el)) return false
    if (zone.focus) {
      zone.focus(el)
      onZoneChangeRef.current?.(zone.id)
      return true
    }
    const target = findFirstFocusable(el)
    if (!target) return false
    target.focus()
    onZoneChangeRef.current?.(zone.id)
    return true
  }, [])

  useEffect(() => {
    if (!enabled) return
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key !== 'F6' || e.ctrlKey || e.metaKey || e.altKey || e.isComposing) return
      const direction: 1 | -1 = e.shiftKey ? -1 : 1
      const nextId = cyclePaneFocus(zonesRef.current, direction)
      if (nextId !== null) {
        e.preventDefault()
        onZoneChangeRef.current?.(nextId)
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [enabled])

  return { cycle, focusZone }
}
