import { useEffect, useState } from 'react'

export interface ExternalReloadToastProps {
  /** Monotonic timestamp (ms) of the last clean external reload, or null/0 when idle. */
  reloadedAt: number | null
  /** Primary short message (<= 12 chars), e.g. "Synced external edit". */
  label: string
  /** Optional short recency label, e.g. "Just now". */
  meta?: string
  /** Auto-hide duration in milliseconds (default 3000ms). */
  durationMs?: number
}

/**
 * Lightweight zero-layout-shift floating pill displayed in the top-right corner
 * of an editor view after an automatic clean hot-reload from disk.
 */
export function ExternalReloadToast({
  reloadedAt,
  label,
  meta,
  durationMs = 3000,
}: ExternalReloadToastProps) {
  const [visible, setVisible] = useState(false)

  useEffect(() => {
    if (!reloadedAt) {
      setVisible(false)
      return
    }
    setVisible(true)
    const timer = window.setTimeout(() => setVisible(false), durationMs)
    return () => window.clearTimeout(timer)
  }, [reloadedAt, durationMs])

  if (!visible) return null

  return (
    <div className="external-reload-toast" role="status" aria-live="polite">
      <span className="external-reload-toast-icon" aria-hidden="true">
        <svg width="11" height="11" viewBox="0 0 12 12" fill="none">
          <path
            d="M2.5 6.2L5 8.6L9.5 3.6"
            stroke="currentColor"
            strokeWidth="1.6"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      </span>
      <span>{label}</span>
      {meta ? <span className="external-reload-toast-meta">{meta}</span> : null}
    </div>
  )
}
