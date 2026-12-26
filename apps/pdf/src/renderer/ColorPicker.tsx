import { useLayoutEffect, useRef } from 'react'
import type { ReactElement } from 'react'
import { ColorPicker } from '@mifolio/ui'
import { useI18n } from './i18n/locale'
import { isHexColor } from './color-presets'

interface ColorPickerPopoverProps {
  /** Current color as #rrggbb — highlights the matching swatch */
  value?: string
  /** Extra classes on the popover root (e.g. `rb-drop` when anchored to a ribbon trigger) */
  className?: string
  /** Lifecycle state driven by outer `usePresence` for bidirectional enter/exit motion */
  dataState?: 'open' | 'closing'
  onPick: (hex: string) => void
  onClose: () => void
}

/** The single color picker used across the PDF app: the shared Word-style
    theme/standard palette plus a "More Colors…" native picker entry. Preset
    picks apply immediately and close; custom picks apply live while the native
    dialog is open. Callers own the open state and outside-click behavior. */
export function ColorPickerPopover({
  value,
  className,
  dataState,
  onPick,
  onClose,
}: ColorPickerPopoverProps): ReactElement {
  const { t } = useI18n()
  const rootRef = useRef<HTMLDivElement>(null)
  const snapRef = useRef<HTMLDivElement>(null)

  // Anchored/floating parents (ribbon anchor positioning, the text-edit
  // editor's page coordinates) land the popover on fractional pixels, which
  // smears every 1px hairline inside — snap the inner wrapper to whole device
  // pixels so the outer root's pop-in/out transform stays unobstructed. Also
  // clamp position: fixed popovers to the viewport so a trigger scrolled off
  // the left/right edge of .ribbon-body or near a modal edge never clips.
  useLayoutEffect(() => {
    const root = rootRef.current
    const snap = snapRef.current
    const anchor = root?.parentElement ?? null
    const place = () => {
      if (root && anchor && window.getComputedStyle(root).position === 'fixed') {
        const w = root.offsetWidth
        const h = root.offsetHeight
        if (w > 0 && h > 0) {
          const ar = anchor.getBoundingClientRect()
          const pad = 8
          const vw = window.innerWidth
          const vh = window.innerHeight
          let left = ar.left
          if (left + w > vw - pad && ar.right - w >= pad) left = ar.right - w
          left = Math.max(pad, Math.min(left, vw - pad - w))
          let top = ar.bottom + 6
          if (top + h > vh - pad && ar.top - 6 - h >= pad) top = ar.top - 6 - h
          top = Math.max(pad, Math.min(top, vh - pad - h))
          root.style.setProperty('position-anchor', 'auto')
          root.style.setProperty('position-try-fallbacks', 'none')
          root.style.setProperty('position-visibility', 'always')
          root.style.marginLeft = ''
          root.style.marginRight = ''
          root.style.marginTop = ''
          root.style.marginBottom = ''
          delete root.dataset.mifolioClampX
          delete root.dataset.mifolioClampXProp
          delete root.dataset.mifolioClampY
          delete root.dataset.mifolioClampYProp
          root.style.left = `${Math.round(left)}px`
          root.style.top = `${Math.round(top)}px`
          root.style.right = 'auto'
          root.style.bottom = 'auto'
        }
      }
      if (!snap) return
      snap.style.transform = ''
      const dpr = window.devicePixelRatio || 1
      const r = snap.getBoundingClientRect()
      const dx = Math.round(r.left * dpr) / dpr - r.left
      const dy = Math.round(r.top * dpr) / dpr - r.top
      if (dx || dy) snap.style.transform = `translate(${dx}px, ${dy}px)`
    }
    place()
    window.addEventListener('resize', place)
    window.addEventListener('scroll', place, true)
    return () => {
      window.removeEventListener('resize', place)
      window.removeEventListener('scroll', place, true)
    }
  }, [])

  return (
    <div
      ref={rootRef}
      className={`pdf-color-popover ui-motion-pop${className ? ` ${className}` : ''}`}
      data-state={dataState}
      aria-hidden={dataState === 'closing' || undefined}
    >
      <div ref={snapRef} className="pdf-color-popover-inner">
        <ColorPicker
          value={value && isHexColor(value) ? value : null}
          strings={{
            themeColors: t('themeColors'),
            standardColors: t('standardColors'),
            moreColors: t('moreColors'),
          }}
          onPick={(hex) => {
            if (!hex || dataState === 'closing') return
            onPick(hex.toLowerCase())
            onClose()
          }}
          moreInputProps={{
            // Apply live without closing: the hidden native input lives inside
            // this popover, so unmounting it would tear down the open OS dialog
            onChange: (e) => onPick(e.currentTarget.value.toLowerCase()),
          }}
        />
      </div>
    </div>
  )
}
