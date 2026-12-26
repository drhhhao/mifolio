/**
 * Lifecycle presence hook for conditionally mounted overlays, popovers,
 * tooltips, toasts, and modal dialogs.
 *
 * Keeps the element mounted in `state: 'closing'` for `exitMs` (default 140ms,
 * matching `--dur-exit`) when `open` transitions from `true` to `false` so CSS
 * exit animations can finish before unmounting. Immediately unmounts when
 * `prefers-reduced-motion: reduce` is active or `exitMs <= 0`, and cancels any
 * pending unmount cleanly if `open` flips back to `true` mid-exit.
 */
import { useEffect, useLayoutEffect, useState } from 'react'
import { prefersReducedMotion } from './spring-indicator'

export type PresenceState = 'open' | 'closing' | 'closed'

export interface PresenceResult {
  /** Whether the element should remain mounted in the DOM (`open` or `closing`). */
  readonly present: boolean
  /** Current lifecycle phase: `'open'`, `'closing'`, or `'closed'`. */
  readonly state: PresenceState
  /** Convenience attribute value for `data-state={presence.dataState}`. */
  readonly dataState: 'open' | 'closing'
  /** Shorthand for `state === 'closing'`. */
  readonly closing: boolean
}

export const DEFAULT_EXIT_MS = 140

const useIsomorphicLayoutEffect = typeof window !== 'undefined' ? useLayoutEffect : useEffect

export function usePresence(open: boolean, exitMs: number = DEFAULT_EXIT_MS): PresenceResult {
  const [stayingMounted, setStayingMounted] = useState(open)
  const reduced = exitMs <= 0 || prefersReducedMotion()

  useIsomorphicLayoutEffect(() => {
    if (open) {
      setStayingMounted(true)
      return
    }
    if (!stayingMounted) return
    if (reduced) {
      setStayingMounted(false)
      return
    }
    const timer = window.setTimeout(() => {
      setStayingMounted(false)
    }, exitMs)
    return () => window.clearTimeout(timer)
  }, [open, stayingMounted, exitMs, reduced])

  const present = open || (!reduced && stayingMounted)
  const state: PresenceState = open ? 'open' : present ? 'closing' : 'closed'

  return {
    present,
    state,
    dataState: open ? 'open' : 'closing',
    closing: state === 'closing',
  }
}
