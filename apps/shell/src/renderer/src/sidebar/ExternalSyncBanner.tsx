import { useState } from 'react'
import type { ActiveExternalSyncBanner } from '../../../shared/external-sync-api'
import { useI18n } from '../locale'

interface ExternalSyncBannerProps {
  banner: ActiveExternalSyncBanner | null
  leftOffsetPx: number
}

export function ExternalSyncBanner({ banner, leftOffsetPx }: ExternalSyncBannerProps) {
  const { t } = useI18n()
  const [busy, setBusy] = useState(false)

  if (!banner) return null

  const message = banner.status === 'deleted' ? t('extSyncDeletedMsg') : t('extSyncConflictMsg')

  const handleKeepMine = async () => {
    if (busy) return
    setBusy(true)
    try {
      await window.aiOfficeExternalSync?.keepTabMine(banner.tabId)
    } finally {
      setBusy(false)
    }
  }

  const handleReload = async () => {
    if (busy) return
    setBusy(true)
    try {
      await window.aiOfficeExternalSync?.reloadTabFromDisk(banner.tabId)
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="ext-sync-banner" role="alert" style={{ left: `${leftOffsetPx}px` }}>
      <div className="ext-sync-banner-left">
        <span className="ext-sync-banner-icon" aria-hidden="true">
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none">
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
        <span className="ext-sync-banner-msg" title={banner.filePath}>
          {message}
        </span>
      </div>

      <div className="ext-sync-banner-actions">
        <button
          type="button"
          className="ext-sync-btn-secondary"
          title={t('extSyncKeepMineTip')}
          disabled={busy}
          onClick={() => void handleKeepMine()}
        >
          {t('extSyncKeepMine')}
        </button>
        {banner.status !== 'deleted' && (
          <button
            type="button"
            className="ext-sync-btn-primary"
            title={t('extSyncReloadTip')}
            disabled={busy}
            onClick={() => void handleReload()}
          >
            {t('extSyncReload')}
          </button>
        )}
      </div>
    </div>
  )
}
