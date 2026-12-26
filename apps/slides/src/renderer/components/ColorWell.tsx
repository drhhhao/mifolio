/**
 * Compact color well for the format pane: a swatch trigger opening the shared
 * Word-style palette (@mifolio/ui ColorPicker), fixed + anchored below the
 * trigger so it escapes the pane's scroll clip and opens leftwards (the pane
 * hugs the window's right edge).
 *
 * Outside-click/Escape close only — no blur close, because the "More Colors"
 * native dialog blurs the window while it is open. Custom picks apply live
 * through onPick while that dialog stays open.
 */
import { useEffect, useRef, useState } from 'react'
import { useEscOverlay } from '../esc-overlay'
import { ColorPicker, usePresence, type ThemeColorPick } from '@mifolio/ui'
import { useClampFixedPopover } from './PresenceSlot'
import { useI18n } from '../i18n/locale'
import { armColorInput } from '../color-input'
import { pickColorWithEyedropper } from '../eyedropper'
import '../w2a-enhancements.css'

export function ColorWell({
  value,
  label,
  onPick,
  getStageCanvas,
}: {
  /** current color (#rrggbb), painted on the trigger */
  readonly value: string
  readonly label: string
  /** `theme` is set when a cell of the document's theme grid was picked */
  readonly onPick: (hex: string, theme?: ThemeColorPick) => void
  /** Optional stage canvas supplier for fallback pixel sampling when window.EyeDropper is unavailable */
  readonly getStageCanvas?: () => HTMLCanvasElement | null
}): React.JSX.Element {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const popPresence = usePresence(open)
  useEscOverlay(open)
  const wrapRef = useRef<HTMLSpanElement>(null)
  const popRef = useRef<HTMLDivElement>(null)
  useClampFixedPopover(popRef, open)
  useEffect(() => {
    if (!open) return
    const onDown = (event: MouseEvent): void => {
      if (!wrapRef.current?.contains(event.target as Node)) setOpen(false)
    }
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') setOpen(false)
    }
    window.addEventListener('pointerdown', onDown, true)
    window.addEventListener('keydown', onKey)
    return () => {
      window.removeEventListener('pointerdown', onDown, true)
      window.removeEventListener('keydown', onKey)
    }
  }, [open])

  const handleEyedropper = async (): Promise<void> => {
    setOpen(false)
    const hex = await pickColorWithEyedropper(getStageCanvas ? { getStageCanvas } : undefined)
    if (hex) onPick(hex)
  }

  return (
    <span ref={wrapRef} className="fp-color-well-wrap">
      <button
        type="button"
        className="fp-color-well"
        data-tip={label}
        aria-label={label}
        aria-haspopup="dialog"
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
      >
        <span className="fp-color-well-swatch" style={{ background: value }} />
        <span className="fp-color-well-caret" aria-hidden="true">
          <svg width="11" height="11" viewBox="0 0 24 24" fill="none">
            <path
              d="M5.5 9.25 12 15.75l6.5-6.5"
              stroke="currentColor"
              strokeWidth="2.6"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </span>
      </button>
      {popPresence.present && (
        <div
          ref={popRef}
          className="fp-color-pop fp-color-pop-shell"
          data-state={popPresence.dataState}
          aria-hidden={popPresence.closing || undefined}
        >
          <ColorPicker
            className="fp-color-pop-inner"
            value={value}
            strings={{
              themeColors: t('ribbonThemeColorsSection'),
              standardColors: t('ribbonStandardColors'),
              moreColors: t('ribbonMoreColors'),
            }}
            onPick={(hex, theme) => {
              if (hex) onPick(hex, theme)
              setOpen(false)
            }}
            moreInputProps={{
              // re-fires change even when the confirmed color equals the shown one
              onPointerDown: (e) => armColorInput(e.currentTarget),
              // apply live without closing: unmounting the hidden input would
              // tear down the still-open native color dialog
              onChange: (e) => onPick(e.currentTarget.value),
            }}
          />
          <button
            type="button"
            className="fp-eyedropper-btn"
            aria-label="Eyedropper"
            onClick={() => void handleEyedropper()}
          >
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <path
                d="m19.5 4.5-3-3a2.12 2.12 0 0 0-3 0l-2.3 2.3-1.2-1.2-1.4 1.4 1.2 1.2-6.3 6.3a2 2 0 0 0-.5.9L2 18l5.6-1a2 2 0 0 0 .9-.5l6.3-6.3 1.2 1.2 1.4-1.4-1.2-1.2 2.3-2.3a2.12 2.12 0 0 0 0-3Z"
                stroke="currentColor"
                strokeWidth="1.75"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
            <span>Eyedropper</span>
          </button>
        </div>
      )}
    </span>
  )
}
