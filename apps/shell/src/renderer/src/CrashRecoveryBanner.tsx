import { useCallback, useEffect, useRef, useState } from 'react'
import { usePresence } from '@mifolio/ui'
import type { RecoveryDocumentKind } from '@mifolio/electron-utils/recovery-copy'
import { useI18n } from './locale'

export interface CrashRecoveryItem {
  id: string
  kind: RecoveryDocumentKind
  title: string
  recoveryPath: string
  originalPath: string | null
  updatedAt: number
}

export interface CrashRecoveryBridge {
  list(): Promise<CrashRecoveryItem[]>
  restore(id: string): Promise<boolean>
  discard(id: string): Promise<boolean>
  discardAll(): Promise<number>
  onChanged?(handler: (entries: CrashRecoveryItem[]) => void): () => void
}

declare global {
  interface Window {
    aiOfficeCrashRecovery?: CrashRecoveryBridge
  }
}

export interface CrashRecoveryBannerProps {
  /** Optional controlled list (used in tests or parent-managed state). */
  initialEntries?: readonly CrashRecoveryItem[]
  onRestore?: (entry: CrashRecoveryItem) => Promise<void> | void
  onDiscardAll?: () => Promise<void> | void
}

const KIND_LABEL_KEYS = {
  docs: 'newDoc',
  sheets: 'newSheet',
  slides: 'newSlide',
  pdf: 'newPdf',
  markdown: 'newMarkdown',
  html: 'newHtml',
  whiteboard: 'newWhiteboard',
} as const satisfies Record<RecoveryDocumentKind, string>

function formatRecoveryTime(timestamp: number, locale: string): string {
  if (!Number.isFinite(timestamp) || timestamp <= 0) return ''
  try {
    return new Intl.DateTimeFormat(locale, {
      month: 'short',
      day: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    }).format(new Date(timestamp))
  } catch {
    return new Date(timestamp).toISOString()
  }
}

function isRecoveryItem(value: unknown): value is CrashRecoveryItem {
  if (!value || typeof value !== 'object') return false
  const r = value as Record<string, unknown>
  return (
    typeof r.id === 'string' &&
    typeof r.kind === 'string' &&
    typeof r.title === 'string' &&
    typeof r.recoveryPath === 'string'
  )
}

export function CrashRecoveryBanner({
  initialEntries,
  onRestore,
  onDiscardAll,
}: CrashRecoveryBannerProps) {
  const { t, dateLocale } = useI18n()
  const [entries, setEntries] = useState<CrashRecoveryItem[]>(() =>
    initialEntries ? [...initialEntries] : [],
  )
  const [busyId, setBusyId] = useState<string | null>(null)
  const [discardingAll, setDiscardingAll] = useState(false)

  useEffect(() => {
    if (initialEntries) {
      setEntries([...initialEntries])
      return
    }
    let active = true
    const bridge = window.aiOfficeCrashRecovery
    if (bridge) {
      void bridge
        .list()
        .then((list) => {
          if (active && Array.isArray(list)) setEntries(list.filter(isRecoveryItem))
        })
        .catch(() => {})
    }
    const offBridge = bridge?.onChanged?.((next) => {
      if (active && Array.isArray(next)) setEntries(next.filter(isRecoveryItem))
    })
    const onCustomEvent = (event: Event) => {
      const detail = (event as CustomEvent<unknown>).detail
      if (active && Array.isArray(detail)) {
        setEntries(detail.filter(isRecoveryItem))
      }
    }
    window.addEventListener('mifolio:crash-recovery', onCustomEvent)
    return () => {
      active = false
      offBridge?.()
      window.removeEventListener('mifolio:crash-recovery', onCustomEvent)
    }
  }, [initialEntries])

  const handleRestore = useCallback(
    async (entry: CrashRecoveryItem) => {
      if (busyId !== null || discardingAll) return
      setBusyId(entry.id)
      try {
        if (onRestore) {
          await onRestore(entry)
        } else if (window.aiOfficeCrashRecovery) {
          await window.aiOfficeCrashRecovery.restore(entry.id)
        } else {
          await window.aiOffice?.openPath(entry.originalPath ?? entry.recoveryPath)
        }
        setEntries((prev) => prev.filter((item) => item.id !== entry.id))
      } finally {
        setBusyId(null)
      }
    },
    [busyId, discardingAll, onRestore],
  )

  const handleDiscardAll = useCallback(async () => {
    if (busyId !== null || discardingAll) return
    setDiscardingAll(true)
    try {
      if (onDiscardAll) {
        await onDiscardAll()
      } else if (window.aiOfficeCrashRecovery) {
        await window.aiOfficeCrashRecovery.discardAll()
      }
      setEntries([])
    } finally {
      setDiscardingAll(false)
    }
  }, [busyId, discardingAll, onDiscardAll])

  const lastEntriesRef = useRef<CrashRecoveryItem[]>([])
  if (entries.length > 0) lastEntriesRef.current = entries
  const presence = usePresence(entries.length > 0, 200)
  const visibleEntries =
    entries.length > 0 ? entries : presence.present ? lastEntriesRef.current : []

  if (!presence.present || visibleEntries.length === 0) return null

  return (
    <div
      className="crash-recovery-wrap"
      data-state={presence.dataState}
      aria-hidden={presence.closing || undefined}
    >
      <div className="crash-recovery-wrap-inner">
        <section
          className="crash-recovery-banner"
          role="region"
          aria-label={t('crashRecoveryRegion')}
        >
          <div className="crash-recovery-header">
            <div className="crash-recovery-title-group">
              <span className="crash-recovery-icon" aria-hidden="true">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none">
                  <path
                    d="M12 3.5 2.8 19.5h18.4L12 3.5Z"
                    stroke="currentColor"
                    strokeWidth="1.8"
                    strokeLinejoin="round"
                  />
                  <path
                    d="M12 9.5v4.5M12 16.8v.4"
                    stroke="currentColor"
                    strokeWidth="1.8"
                    strokeLinecap="round"
                  />
                </svg>
              </span>
              <span className="crash-recovery-heading">
                {t('crashRecoveryHeading', { n: visibleEntries.length })}
              </span>
            </div>
            <button
              type="button"
              className="crash-recovery-discard-all"
              disabled={discardingAll || busyId !== null || presence.closing}
              onClick={() => void handleDiscardAll()}
            >
              {t('crashRecoveryDiscardAll')}
            </button>
          </div>

          <ul className="crash-recovery-list">
            {visibleEntries.map((entry) => {
              const timestampLabel = formatRecoveryTime(entry.updatedAt, dateLocale)
              const kindKey = KIND_LABEL_KEYS[entry.kind]
              const kindLabel = kindKey ? t(kindKey) : entry.kind
              const isRestoring = busyId === entry.id
              return (
                <li key={entry.id} className="crash-recovery-row">
                  <div className="crash-recovery-meta">
                    <span
                      className="crash-recovery-doc-title"
                      title={entry.originalPath ?? entry.title}
                    >
                      {entry.title}
                    </span>
                    <span className="crash-recovery-kind">{kindLabel}</span>
                    {entry.originalPath === null && (
                      <span className="crash-recovery-untitled">{t('untitled')}</span>
                    )}
                    {timestampLabel && (
                      <span className="crash-recovery-time">{timestampLabel}</span>
                    )}
                  </div>
                  <button
                    type="button"
                    className="crash-recovery-restore-btn"
                    disabled={isRestoring || discardingAll || presence.closing}
                    onClick={() => void handleRestore(entry)}
                  >
                    {isRestoring ? t('crashRecoveryRestoring') : t('crashRecoveryRestore')}
                  </button>
                </li>
              )
            })}
          </ul>
        </section>
      </div>
    </div>
  )
}
