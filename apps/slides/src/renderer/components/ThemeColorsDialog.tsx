/** Format › Theme Colors…: preset color schemes + "Customize Colors..." 12-slot editor */
import { useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { sameColors, schemeKey, SCHEME_SLOTS, type ThemeScheme } from '../theme-variants'
import { VariantSwatch } from './VariantSwatch'
import './ThemeFontsDialog.css'

const SLOT_LABELS: Record<(typeof SCHEME_SLOTS)[number], string> = {
  dk1: 'Text/Background - Dark 1',
  lt1: 'Text/Background - Light 1',
  dk2: 'Text/Background - Dark 2',
  lt2: 'Text/Background - Light 2',
  accent1: 'Accent 1',
  accent2: 'Accent 2',
  accent3: 'Accent 3',
  accent4: 'Accent 4',
  accent5: 'Accent 5',
  accent6: 'Accent 6',
  hlink: 'Hyperlink',
  folHlink: 'Followed Hyperlink',
}

const ACCENT_PREVIEW_SLOTS = [
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
] as const

const normalizeHex6 = (val: string): string => {
  const clean = val.replace(/^#/, '').toUpperCase()
  return /^[0-9A-F]{6}$/.test(clean) ? clean : '000000'
}

export function ThemeColorsDialog({
  current,
  schemes,
  onApply,
  onClose,
}: {
  current: ThemeScheme
  schemes: readonly ThemeScheme[]
  onApply: (scheme: ThemeScheme) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [picked, setPicked] = useState(() =>
    Math.max(
      0,
      schemes.findIndex((s) => sameColors(s, current)),
    ),
  )
  const [customizing, setCustomizing] = useState(false)
  const [customName, setCustomName] = useState(`${current.name || 'Custom'} Custom`)
  const [customColors, setCustomColors] = useState<Record<string, string>>(() => ({
    ...current.colors,
  }))

  const openCustomizer = () => {
    const base = schemes[picked] ?? current
    setCustomName(`${base.name || 'Custom'} Custom`)
    setCustomColors({ ...base.colors })
    setCustomizing(true)
  }

  const updateSlot = (slot: (typeof SCHEME_SLOTS)[number], hexWithHash: string) => {
    const clean = normalizeHex6(hexWithHash)
    setCustomColors((prev) => ({ ...prev, [slot]: clean }))
  }

  const applyPreset = () => {
    const scheme = schemes[picked]
    if (scheme && !sameColors(scheme, current)) onApply(scheme)
    else onClose()
  }

  const applyCustom = () => {
    const fullColors: Record<string, string> = {}
    for (const slot of SCHEME_SLOTS) {
      fullColors[slot] = normalizeHex6(customColors[slot] ?? current.colors[slot] ?? '000000')
    }
    onApply({
      name: customName.trim() || 'Custom Colors',
      colors: fullColors,
    })
  }

  const previewBg = `#${normalizeHex6(customColors.lt1 ?? 'FFFFFF')}`
  const previewText = `#${normalizeHex6(customColors.dk1 ?? '000000')}`
  const previewSub = `#${normalizeHex6(customColors.dk2 ?? '44546A')}`
  const previewLink = `#${normalizeHex6(customColors.hlink ?? '0563C1')}`

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div
        className={`modal theme-colors-dlg${customizing ? ' theme-custom-dlg' : ''}`}
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id={titleId}>
          {customizing ? 'Create New Theme Colors' : t('ribbonThemeColorsTitle')}
        </h2>

        {!customizing ? (
          <>
            <div className="theme-colors-list" role="radiogroup" aria-labelledby={titleId}>
              {schemes.map((s, i) => (
                <label key={schemeKey(s)} className="dlg-radio">
                  <input
                    type="radio"
                    name="theme-colors"
                    checked={picked === i}
                    onChange={() => setPicked(i)}
                  />
                  <VariantSwatch scheme={s} />
                  {sameColors(s, current) ? `${s.name} (${t('ribbonSchemeCurrent')})` : s.name}
                </label>
              ))}
            </div>
            <div className="modal-actions">
              <button
                type="button"
                className="theme-dlg-secondary-btn"
                data-testid="customize-theme-colors-btn"
                onClick={openCustomizer}
              >
                Customize Colors…
              </button>
              <button type="button" onClick={onClose}>
                {t('ribbonCancel')}
              </button>
              <button type="button" className="primary" onClick={applyPreset}>
                {t('ribbonOk')}
              </button>
            </div>
          </>
        ) : (
          <>
            <label className="theme-name-row">
              <span>Name</span>
              <input
                type="text"
                value={customName}
                onChange={(e) => setCustomName(e.target.value)}
                data-testid="theme-colors-name-input"
              />
            </label>
            <div className="theme-custom-grid" data-testid="theme-colors-slot-grid">
              {SCHEME_SLOTS.map((slot) => {
                const hex = normalizeHex6(customColors[slot] ?? '000000')
                return (
                  <label key={slot} className="theme-slot-row">
                    <span className="theme-slot-label">{SLOT_LABELS[slot]}</span>
                    <span className="theme-slot-picker">
                      <input
                        type="color"
                        className="theme-slot-input"
                        data-testid={`theme-slot-${slot}`}
                        aria-label={SLOT_LABELS[slot]}
                        value={`#${hex}`}
                        onChange={(e) => updateSlot(slot, e.target.value)}
                      />
                      <span className="theme-slot-hex">#{hex}</span>
                    </span>
                  </label>
                )
              })}
            </div>
            <div
              className="theme-preview-card"
              data-testid="theme-colors-preview"
              style={{ background: previewBg, color: previewText }}
            >
              <p className="theme-preview-heading" style={{ color: previewText }}>
                Slide Heading Preview
              </p>
              <p className="theme-preview-body" style={{ color: previewSub }}>
                Body text with{' '}
                <span style={{ color: previewLink, textDecoration: 'underline' }}>hyperlink</span>
              </p>
              <div className="theme-preview-bars">
                {ACCENT_PREVIEW_SLOTS.map((slot) => (
                  <span
                    key={slot}
                    className="theme-preview-bar"
                    style={{ background: `#${normalizeHex6(customColors[slot] ?? '4472C4')}` }}
                  />
                ))}
              </div>
            </div>
            <div className="modal-actions">
              <button
                type="button"
                className="theme-dlg-secondary-btn"
                onClick={() => setCustomizing(false)}
              >
                Back
              </button>
              <button type="button" onClick={onClose}>
                {t('ribbonCancel')}
              </button>
              <button
                type="button"
                className="primary"
                data-testid="theme-colors-save-btn"
                onClick={applyCustom}
              >
                Save
              </button>
            </div>
          </>
        )}
      </div>
    </div>
  )
}
