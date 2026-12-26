import { useEffect, useState } from 'react'
import { getCommonStrings, normalizeLang, type Lang } from '@mifolio/i18n'
import { usePresence } from './use-presence'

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
  /** Auto-hide duration in milliseconds for transient mode (default 3000ms). */
  durationMs?: number
  /**
   * When provided, switches the toast to top-center persistent review mode:
   * it stays visible until the user clicks the right-hand "Got it" button.
   */
  onAcknowledge?: () => void
  /** Optional override for the acknowledge button label (defaults to 23-locale `externalChangeAck`). */
  ackLabel?: string
}

function resolveEffectiveLang(lang?: Lang): Lang {
  const docLang =
    typeof document !== 'undefined' && document.documentElement?.lang
      ? normalizeLang(document.documentElement.lang)
      : undefined
  return lang ?? docLang ?? 'en'
}

/**
 * Resolve the toast's primary label using the explicit override when provided,
 * falling back to the 23-locale `externalAutoUpdated` (or `externalAiChanged`
 * in persistent review mode) string for `lang` (or `document.documentElement.lang`).
 */
export function resolveExternalReloadLabel(
  lang?: Lang,
  label?: string,
  persistent = false,
): string {
  const docLang =
    typeof document !== 'undefined' && document.documentElement?.lang
      ? normalizeLang(document.documentElement.lang)
      : undefined
  const effectiveLang = resolveEffectiveLang(lang)
  if (label && !(lang === undefined && docLang !== undefined && LEGACY_DEFAULT_LABELS.has(label))) {
    return label
  }
  const strings = getCommonStrings(effectiveLang)
  return persistent ? strings.externalAiChanged : strings.externalAutoUpdated
}

/**
 * Floating glass pill shown inside an editor viewport after an external file update.
 * - Transient mode (default): bottom-right non-interactive pill that auto-hides after `durationMs`.
 * - Persistent review mode (`onAcknowledge` provided): top-center interactive pill with a
 *   right-hand "Got it" button that stays visible until explicitly dismissed.
 */
export function ExternalReloadToast({
  reloadedAt,
  lang,
  label,
  meta,
  durationMs = 3000,
  onAcknowledge,
  ackLabel,
}: ExternalReloadToastProps) {
  const persistent = typeof onAcknowledge === 'function'
  const [visible, setVisible] = useState(false)
  const presence = usePresence(visible)

  useEffect(() => {
    if (!reloadedAt) {
      setVisible(false)
      return
    }
    setVisible(true)
    if (persistent) return
    const timer = window.setTimeout(() => setVisible(false), durationMs)
    return () => window.clearTimeout(timer)
  }, [reloadedAt, durationMs, persistent])

  if (!presence.present) return null

  const resolvedLabel = resolveExternalReloadLabel(lang, label, persistent)

  if (persistent) {
    const resolvedAck = ackLabel ?? getCommonStrings(resolveEffectiveLang(lang)).externalChangeAck
    return (
      <div
        className="external-reload-toast external-reload-toast--persistent"
        role="status"
        aria-live="polite"
        data-state={presence.dataState}
        aria-hidden={presence.closing || undefined}
      >
        <span className="external-reload-toast-dot" aria-hidden="true" />
        <span className="external-reload-toast-label">{resolvedLabel}</span>
        {meta ? <span className="external-reload-toast-meta">{meta}</span> : null}
        <button
          type="button"
          className="external-reload-toast-ack"
          onClick={() => {
            setVisible(false)
            onAcknowledge()
          }}
        >
          {resolvedAck}
        </button>
      </div>
    )
  }

  return (
    <div
      className="external-reload-toast"
      role="status"
      aria-live="polite"
      data-state={presence.dataState}
      aria-hidden={presence.closing || undefined}
    >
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
