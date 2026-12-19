import { useEffect, useState } from 'react'
import { getCommonStrings, normalizeLang, type Lang } from '@genoffice/i18n'

const LEGACY_DEFAULT_LABELS = new Set(['已自动更新', 'Auto-updated'])

export interface ExternalReloadToastProps {
  /** Monotonic timestamp (ms) of the last clean external reload, or null/0 when idle. */
  reloadedAt: number | null
  /** Active UI language; drives the built-in 23-locale default label. */
  lang?: Lang
  /** Optional override for the primary short message (e.g. "Synced external edit"). */
  label?: string
  /** Optional short recency label, e.g. "Just now". */
  meta?: string
  /** Auto-hide duration in milliseconds (default 3000ms). */
  durationMs?: number
}

/**
 * Resolve the toast's primary label using the explicit override when provided,
 * falling back to the 23-locale `externalAutoUpdated` string for `lang` (or
 * `document.documentElement.lang`). Legacy binary hardcoded strings passed
 * without `lang` are automatically upgraded to the active document locale.
 */
export function resolveExternalReloadLabel(lang?: Lang, label?: string): string {
  const docLang =
    typeof document !== 'undefined' && document.documentElement?.lang
      ? normalizeLang(document.documentElement.lang)
      : undefined
  const effectiveLang: Lang = lang ?? docLang ?? 'en'
  if (label && !(lang === undefined && docLang !== undefined && LEGACY_DEFAULT_LABELS.has(label))) {
    return label
  }
  return getCommonStrings(effectiveLang).externalAutoUpdated
}

/**
 * Lightweight zero-layout-shift floating pill displayed in the top-right corner
 * of an editor view after an automatic clean hot-reload from disk.
 */
export function ExternalReloadToast({
  reloadedAt,
  lang,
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

  const resolvedLabel = resolveExternalReloadLabel(lang, label)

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
      <span>{resolvedLabel}</span>
      {meta ? <span className="external-reload-toast-meta">{meta}</span> : null}
    </div>
  )
}
