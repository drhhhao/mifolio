import { useEffect, useState } from 'react'

/**
 * Motion helpers for the settings dialog (CountUp and reduced-motion check).
 * Section navigation uses the shared Plan A spring-indicator engine from
 * @mifolio/ui instead of CSS offset transitions.
 */

/** True when motion should be skipped (also where matchMedia is missing, e.g. tests). */
export function prefersReducedMotion(): boolean {
  if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return true
  return window.matchMedia('(prefers-reduced-motion: reduce)').matches
}

/** number that counts up to `value` (ease-out cubic), static when motion is reduced */
export function CountUp({
  value,
  format,
  durationMs = 700,
}: {
  value: number
  format: (n: number) => string
  durationMs?: number
}) {
  const [shown, setShown] = useState(() => (prefersReducedMotion() ? value : 0))
  useEffect(() => {
    if (prefersReducedMotion() || typeof requestAnimationFrame !== 'function') {
      setShown(value)
      return
    }
    let raf = 0
    const start = performance.now()
    const tick = (now: number): void => {
      const p = Math.min(1, (now - start) / durationMs)
      setShown(value * (1 - Math.pow(1 - p, 3)))
      if (p < 1) raf = requestAnimationFrame(tick)
    }
    raf = requestAnimationFrame(tick)
    return () => cancelAnimationFrame(raf)
  }, [value, durationMs])
  return <span className="fx-count">{format(shown)}</span>
}
