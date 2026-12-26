import { useCallback, useEffect, useRef, useState } from 'react'
import { PreviewFrame, type PreviewFrameHandle } from './preview/PreviewFrame'
import type { FromInspector } from './preview/inspector-protocol'
import { useI18n } from './i18n/locale'

/**
 * Present → New tab: the owner view's live preview and nothing else. The frame
 * carries the owner's inspector, which is told to behave as the published page.
 */
export function PresentView({ title }: { title: string }) {
  const { t } = useI18n()
  const [url, setUrl] = useState<string | null>(null)
  const frameRef = useRef<PreviewFrameHandle>(null)

  useEffect(() => {
    if (title) document.title = title
    let cancelled = false
    void window.htmlApi.getPreviewInfo().then((info) => {
      if (!cancelled) setUrl(info.url)
    })
    return () => {
      cancelled = true
    }
  }, [title])

  const onMessage = useCallback((msg: FromInspector) => {
    if (msg.type === 'gx:ready') frameRef.current?.post({ type: 'gx:setMode', mode: 'browse' })
  }, [])

  return (
    <div className="present-view">
      <div className="present-hud" aria-label={t('modePresent')}>
        <span className="present-hud-dot ui-motion-pulse-dot" aria-hidden="true" />
        <span className="present-hud-title">{title || t('untitled')}</span>
        <span className="present-hud-sep" aria-hidden="true" />
        <span className="present-hud-mode">{t('modePresent')}</span>
      </div>
      <PreviewFrame ref={frameRef} url={url} nonce={0} zoom={100} onMessage={onMessage} />
    </div>
  )
}
