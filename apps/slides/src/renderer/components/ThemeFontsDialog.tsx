/**
 * Design > Variants > Fonts (Theme Fonts dialog):
 * Built-in Office theme font pairs + "Customize Fonts..." mode with Heading/Body
 * Latin & East Asian (CJK) pickers and live typography preview.
 */
import { useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import './ThemeFontsDialog.css'

export interface ThemeFontPair {
  name: string
  majorLatin: string
  minorLatin: string
  majorEa?: string
  minorEa?: string
  majorCs?: string
  minorCs?: string
}

export const OFFICE_THEME_FONT_PAIRS: readonly ThemeFontPair[] = [
  {
    name: 'Office',
    majorLatin: 'Calibri Light',
    minorLatin: 'Calibri',
    majorEa: 'DengXian Light',
    minorEa: 'DengXian',
  },
  {
    name: 'Office 2007-2010',
    majorLatin: 'Cambria',
    minorLatin: 'Calibri',
    majorEa: 'SimSun',
    minorEa: 'SimSun',
  },
  {
    name: 'Segoe UI',
    majorLatin: 'Segoe UI',
    minorLatin: 'Segoe UI',
    majorEa: 'Microsoft YaHei',
    minorEa: 'Microsoft YaHei',
  },
  {
    name: 'Arial',
    majorLatin: 'Arial',
    minorLatin: 'Arial',
    majorEa: 'PingFang SC',
    minorEa: 'PingFang SC',
  },
  {
    name: 'Georgia',
    majorLatin: 'Georgia',
    minorLatin: 'Georgia',
    majorEa: 'Songti SC',
    minorEa: 'Songti SC',
  },
  {
    name: 'Candara',
    majorLatin: 'Candara',
    minorLatin: 'Candara',
    majorEa: 'Microsoft YaHei',
    minorEa: 'Microsoft YaHei',
  },
  {
    name: 'Trebuchet MS',
    majorLatin: 'Trebuchet MS',
    minorLatin: 'Calibri',
    majorEa: 'Microsoft YaHei',
    minorEa: 'DengXian',
  },
  {
    name: 'Corbel',
    majorLatin: 'Corbel',
    minorLatin: 'Corbel',
    majorEa: 'PingFang SC',
    minorEa: 'PingFang SC',
  },
  {
    name: 'Consolas',
    majorLatin: 'Consolas',
    minorLatin: 'Segoe UI',
    majorEa: 'Microsoft YaHei',
    minorEa: 'Microsoft YaHei',
  },
  {
    name: 'CJK Modern',
    majorLatin: 'Segoe UI',
    minorLatin: 'Segoe UI',
    majorEa: 'Noto Sans CJK SC',
    minorEa: 'Noto Sans CJK SC',
  },
]

export const LATIN_FONT_CHOICES: readonly string[] = [
  'Calibri Light',
  'Calibri',
  'Segoe UI',
  'Arial',
  'Helvetica',
  'Georgia',
  'Cambria',
  'Candara',
  'Corbel',
  'Trebuchet MS',
  'Verdana',
  'Times New Roman',
  'Garamond',
  'Consolas',
  'Inter',
]

export const CJK_FONT_CHOICES: readonly string[] = [
  '',
  'Microsoft YaHei',
  'PingFang SC',
  'DengXian',
  'DengXian Light',
  'Noto Sans CJK SC',
  'SimHei',
  'SimSun',
  'Songti SC',
  'Yu Gothic',
  'Hiragino Sans',
  'Malgun Gothic',
]

function sameFonts(a: ThemeFontPair, b: ThemeFontPair): boolean {
  return (
    a.majorLatin === b.majorLatin &&
    a.minorLatin === b.minorLatin &&
    (a.majorEa ?? '') === (b.majorEa ?? '') &&
    (a.minorEa ?? '') === (b.minorEa ?? '')
  )
}

export interface ThemeFontsDialogProps {
  current: ThemeFontPair
  pairs?: readonly ThemeFontPair[]
  onApply: (fonts: ThemeFontPair) => void
  onClose: () => void
}

export function ThemeFontsDialog({
  current,
  pairs = OFFICE_THEME_FONT_PAIRS,
  onApply,
  onClose,
}: ThemeFontsDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [customizing, setCustomizing] = useState(false)
  const [picked, setPicked] = useState(() =>
    Math.max(
      0,
      pairs.findIndex((p) => sameFonts(p, current)),
    ),
  )

  const [schemeName, setSchemeName] = useState(current.name || 'Custom Fonts')
  const [majorLatin, setMajorLatin] = useState(current.majorLatin || 'Calibri Light')
  const [minorLatin, setMinorLatin] = useState(current.minorLatin || 'Calibri')
  const [majorEa, setMajorEa] = useState(current.majorEa ?? '')
  const [minorEa, setMinorEa] = useState(current.minorEa ?? '')

  const latinChoices = Array.from(
    new Set([majorLatin, minorLatin, ...LATIN_FONT_CHOICES].filter(Boolean)),
  )
  const cjkChoices = Array.from(new Set(['', majorEa, minorEa, ...CJK_FONT_CHOICES]))

  const startCustomize = () => {
    const base = pairs[picked] ?? current
    setSchemeName(`${base.name || 'Custom'} Custom`)
    setMajorLatin(base.majorLatin || 'Calibri Light')
    setMinorLatin(base.minorLatin || 'Calibri')
    setMajorEa(base.majorEa ?? '')
    setMinorEa(base.minorEa ?? '')
    setCustomizing(true)
  }

  const applyPreset = () => {
    const pair = pairs[picked]
    if (pair && !sameFonts(pair, current)) onApply(pair)
    else onClose()
  }

  const applyCustom = () => {
    onApply({
      name: schemeName.trim() || 'Custom Fonts',
      majorLatin,
      minorLatin,
      ...(majorEa ? { majorEa } : { majorEa: '' }),
      ...(minorEa ? { minorEa } : { minorEa: '' }),
    })
  }

  const headingStack = [majorLatin, majorEa].filter(Boolean).join(', ')
  const bodyStack = [minorLatin, minorEa].filter(Boolean).join(', ')

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal theme-custom-dlg" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{customizing ? 'Customize Theme Fonts' : 'Theme Fonts'}</h2>

        {!customizing ? (
          <>
            <div className="theme-fonts-list" role="radiogroup" aria-labelledby={titleId}>
              {pairs.map((p, i) => {
                const isCurrent = sameFonts(p, current)
                return (
                  <label
                    key={`${p.name}:${p.majorLatin}:${p.minorLatin}`}
                    className={`theme-font-option${picked === i ? ' active' : ''}`}
                  >
                    <input
                      type="radio"
                      name="theme-fonts"
                      checked={picked === i}
                      onChange={() => setPicked(i)}
                    />
                    <span className="theme-font-sample-badge" aria-hidden>
                      <span style={{ fontFamily: p.majorLatin, fontSize: 16, fontWeight: 600 }}>
                        A
                      </span>
                      <span style={{ fontFamily: p.minorLatin, fontSize: 13 }}>a</span>
                    </span>
                    <span className="theme-font-meta">
                      <span className="theme-font-name">
                        {isCurrent ? `${p.name} (${t('ribbonSchemeCurrent')})` : p.name}
                      </span>
                      <span className="theme-font-detail">
                        {p.majorLatin} / {p.minorLatin}
                        {p.majorEa ? ` · ${p.majorEa}` : ''}
                      </span>
                    </span>
                  </label>
                )
              })}
            </div>
            <div className="modal-actions">
              <button
                type="button"
                className="theme-dlg-secondary-btn"
                data-testid="customize-theme-fonts-btn"
                onClick={startCustomize}
              >
                Customize Fonts…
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
                value={schemeName}
                onChange={(e) => setSchemeName(e.target.value)}
                data-testid="theme-fonts-name-input"
              />
            </label>
            <div className="theme-fonts-form">
              <label className="theme-font-field">
                <span>Heading font (Latin)</span>
                <select
                  value={majorLatin}
                  onChange={(e) => setMajorLatin(e.target.value)}
                  data-testid="theme-font-major-latin"
                >
                  {latinChoices.map((f) => (
                    <option key={f} value={f}>
                      {f}
                    </option>
                  ))}
                </select>
              </label>
              <label className="theme-font-field">
                <span>Body font (Latin)</span>
                <select
                  value={minorLatin}
                  onChange={(e) => setMinorLatin(e.target.value)}
                  data-testid="theme-font-minor-latin"
                >
                  {latinChoices.map((f) => (
                    <option key={f} value={f}>
                      {f}
                    </option>
                  ))}
                </select>
              </label>
              <label className="theme-font-field">
                <span>Heading font (CJK / East Asian)</span>
                <select
                  value={majorEa}
                  onChange={(e) => setMajorEa(e.target.value)}
                  data-testid="theme-font-major-ea"
                >
                  {cjkChoices.map((f) => (
                    <option key={f || '__default'} value={f}>
                      {f || '(Default script font)'}
                    </option>
                  ))}
                </select>
              </label>
              <label className="theme-font-field">
                <span>Body font (CJK / East Asian)</span>
                <select
                  value={minorEa}
                  onChange={(e) => setMinorEa(e.target.value)}
                  data-testid="theme-font-minor-ea"
                >
                  {cjkChoices.map((f) => (
                    <option key={f || '__default'} value={f}>
                      {f || '(Default script font)'}
                    </option>
                  ))}
                </select>
              </label>
            </div>
            <div className="theme-preview-card" data-testid="theme-fonts-preview">
              <p className="theme-preview-heading" style={{ fontFamily: headingStack }}>
                Heading Sample · 标题示例
              </p>
              <p className="theme-preview-body" style={{ fontFamily: bodyStack }}>
                Body text preview for slide paragraphs and bullets. 正文段落与项目符号预览。
              </p>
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
                data-testid="theme-fonts-save-btn"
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
