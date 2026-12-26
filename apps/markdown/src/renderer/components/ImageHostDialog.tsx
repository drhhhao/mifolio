import React, { useCallback, useEffect, useRef, useState } from 'react'
import { useSpringActiveGlide } from '@mifolio/ui'
import type { ImageHostConfig, ImageHostKind } from '../../shared/ipc'
import { t, type StringKey } from '../i18n/locale'
import { setImageHostConfigCache } from '../imageHostCache'

/**
 * Configure the bring-your-own image host for pasted/dropped pictures
 * (mifolio#388): pick a kind, fill its credentials, and pastes upload there
 * first with the local assets/ copy as the fallback. Keys stay in the user's
 * own settings file, like every other credential in the app.
 */
export function ImageHostDialog({
  onClose,
  onSaved,
  dataState = 'open',
}: {
  onClose: () => void
  onSaved: (config: ImageHostConfig | null) => void
  dataState?: 'open' | 'closing'
}): React.JSX.Element {
  const [loaded, setLoaded] = useState(false)
  const [kind, setKind] = useState<ImageHostKind>('s3')
  const [fields, setFields] = useState<Record<string, string>>({})
  const [saving, setSaving] = useState(false)
  const [error, setError] = useState('')
  const segTrackRef = useRef<HTMLDivElement>(null)
  const segIndicatorRef = useRef<HTMLSpanElement>(null)

  const findSegItem = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.md-seg-item[data-seg-key]')
    for (const el of items) {
      if (el.dataset.segKey === key) return el
    }
    return null
  }, [])

  useSpringActiveGlide({
    containerRef: segTrackRef,
    indicatorRef: segIndicatorRef,
    activeKey: loaded ? kind : null,
    findElement: findSegItem,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })

  useEffect(() => {
    let alive = true
    void window.markdownApi
      .getImageHost()
      .then((config) => {
        if (!alive) return
        if (config) {
          setKind(config.kind)
          setFields(
            Object.fromEntries(
              Object.entries(config).filter(([, v]) => typeof v === 'string'),
            ) as Record<string, string>,
          )
        }
        setLoaded(true)
      })
      .catch(() => {
        if (alive) setLoaded(true)
      })
    return () => {
      alive = false
    }
  }, [])

  const field = (key: string): string => fields[key] ?? ''
  const setField = (key: string) => (e: React.ChangeEvent<HTMLInputElement>) =>
    setFields((prev) => ({ ...prev, [key]: e.target.value }))

  /** build the config from the form; '' empties stay undefined so validation sees them */
  const buildConfig = (): ImageHostConfig | null => {
    const value = (key: string) => field(key).trim()
    if (kind === 's3')
      return {
        kind,
        endpoint: value('endpoint') || undefined,
        region: value('region') || undefined,
        bucket: value('bucket') || undefined,
        accessKeyId: value('accessKeyId') || undefined,
        secretAccessKey: value('secretAccessKey') || undefined,
        prefix: value('prefix') || undefined,
        publicBase: value('publicBase') || undefined,
      }
    if (kind === 'smms') return { kind, token: value('token') || undefined }
    return {
      kind,
      token: value('token') || undefined,
      owner: value('owner') || undefined,
      repo: value('repo') || undefined,
      branch: value('branch') || undefined,
      dir: value('dir') || undefined,
      urlPrefix: value('urlPrefix') || undefined,
    }
  }

  const save = async (): Promise<void> => {
    setSaving(true)
    setError('')
    try {
      const saved = await window.markdownApi.setImageHost(buildConfig())
      if (!saved) {
        setError(t('imageHostInvalid'))
        return
      }
      setImageHostConfigCache(saved)
      onSaved(saved)
      onClose()
    } finally {
      setSaving(false)
    }
  }

  const textRow = (key: string, labelKey: StringKey, opts?: { placeholder?: string }) => (
    <label className="image-host-row" key={key}>
      <span className="image-host-label">{t(labelKey)}</span>
      <input
        type="text"
        className="image-host-input"
        value={field(key)}
        onChange={setField(key)}
        placeholder={opts?.placeholder}
        autoComplete="off"
        spellCheck={false}
      />
    </label>
  )

  useEffect(() => {
    if (dataState === 'closing') return
    const onKey = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') onClose()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [onClose, dataState])

  return (
    <div
      className="image-host-backdrop ui-motion-backdrop"
      data-state={dataState}
      aria-hidden={dataState === 'closing' || undefined}
      onClick={() => {
        if (dataState !== 'closing') onClose()
      }}
    >
      <div
        className="image-host-dialog ui-motion-modal"
        role="dialog"
        aria-modal="true"
        aria-label={t('imageHostTitle')}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="image-host-head">
          <div>
            <h3 className="image-host-title">{t('imageHostTitle')}</h3>
            <p className="image-host-sub">{t('imageHostSub')}</p>
          </div>
          <button
            type="button"
            className="image-host-close"
            aria-label={t('closeEsc')}
            onClick={onClose}
          >
            ✕
          </button>
        </div>
        {!loaded ? null : (
          <>
            <div className="image-host-body">
              <div className="image-host-row image-host-kind-row">
                <span className="image-host-label">{t('imageHostKind')}</span>
                <div
                  className="md-seg-track"
                  role="radiogroup"
                  aria-label={t('imageHostKind')}
                  ref={segTrackRef}
                >
                  <span className="md-seg-indicator" ref={segIndicatorRef} aria-hidden="true" />
                  {(
                    [
                      { id: 's3', label: 'S3' },
                      { id: 'smms', label: 'SM.MS' },
                      { id: 'github', label: 'GitHub' },
                    ] as const
                  ).map((opt) => (
                    <button
                      key={opt.id}
                      type="button"
                      role="radio"
                      data-seg-key={opt.id}
                      aria-checked={kind === opt.id}
                      className={`md-seg-item${kind === opt.id ? ' active' : ''}`}
                      onClick={() => setKind(opt.id)}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>
              </div>
              <div className="image-host-fields" key={kind}>
                {kind === 's3' && (
                  <>
                    {textRow('endpoint', 'imageHostEndpoint')}
                    {textRow('region', 'imageHostRegion', { placeholder: 'auto' })}
                    {textRow('bucket', 'imageHostBucket')}
                    {textRow('accessKeyId', 'imageHostAccessKeyId')}
                    {textRow('secretAccessKey', 'imageHostSecretKey')}
                    {textRow('prefix', 'imageHostPrefix', { placeholder: 'notes/' })}
                    {textRow('publicBase', 'imageHostPublicBase')}
                  </>
                )}
                {kind === 'smms' && textRow('token', 'imageHostToken')}
                {kind === 'github' && (
                  <>
                    {textRow('token', 'imageHostToken')}
                    {textRow('owner', 'imageHostOwner')}
                    {textRow('repo', 'imageHostRepo')}
                    {textRow('branch', 'imageHostBranch', { placeholder: 'main' })}
                    {textRow('dir', 'imageHostDir', { placeholder: 'images/' })}
                    {textRow('urlPrefix', 'imageHostUrlPrefix')}
                  </>
                )}
              </div>
              {error && <div className="image-host-error">{error}</div>}
            </div>
            <div className="image-host-actions">
              <button type="button" className="image-host-btn" onClick={onClose}>
                {t('aiCancel')}
              </button>
              <button
                type="button"
                className="image-host-btn image-host-btn-primary"
                disabled={saving}
                onClick={() => void save()}
              >
                {t('imageHostSave')}
              </button>
            </div>
          </>
        )}
      </div>
    </div>
  )
}
