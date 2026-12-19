import { useState } from 'react'

import { DEFAULT_ITERATIVE_CALC, type IterativeCalcSettings } from './calc-options'
import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'
import './IterativeCalcDialog.css'

export interface IterativeCalcDialogProps {
  readonly settings: IterativeCalcSettings
  readonly onApply: (settings: IterativeCalcSettings) => void
  readonly onClose: () => void
}

interface DialogCopy {
  readonly title: string
  readonly enableLabel: string
  readonly maxIterationsLabel: string
  readonly maxChangeLabel: string
  readonly hint: string
  readonly errIterations: string
  readonly errChange: string
}

function copyForLang(lang: string): DialogCopy {
  if (lang === 'zh' || lang === 'zh-TW') {
    return {
      title: '迭代计算选项',
      enableLabel: '启用迭代计算',
      maxIterationsLabel: '最多迭代次数',
      maxChangeLabel: '最大误差',
      hint: '允许循环引用按上限收敛。',
      errIterations: '最多迭代次数须为 1 至 32767 的整数。',
      errChange: '最大误差须为大于 0 的数字。',
    }
  }
  return {
    title: 'Iterative Calculation',
    enableLabel: 'Enable iterative calculation',
    maxIterationsLabel: 'Maximum Iterations',
    maxChangeLabel: 'Maximum Change',
    hint: 'Allow circular references to converge.',
    errIterations: 'Maximum iterations must be an integer between 1 and 32767.',
    errChange: 'Maximum change must be a positive number.',
  }
}

export function validateIterativeCalcDraft(
  enabled: boolean,
  maxIterationsInput: string,
  maxChangeInput: string,
  copy: Pick<DialogCopy, 'errIterations' | 'errChange'>,
):
  | { readonly ok: true; readonly settings: IterativeCalcSettings }
  | { readonly ok: false; readonly error: string } {
  const parsedIterations = Number(maxIterationsInput.trim())
  const parsedChange = Number(maxChangeInput.trim())
  if (enabled) {
    if (!Number.isInteger(parsedIterations) || parsedIterations < 1 || parsedIterations > 32767) {
      return { ok: false, error: copy.errIterations }
    }
    if (!Number.isFinite(parsedChange) || parsedChange <= 0) {
      return { ok: false, error: copy.errChange }
    }
  }
  return {
    ok: true,
    settings: {
      enabled,
      maxIterations:
        Number.isInteger(parsedIterations) && parsedIterations >= 1 && parsedIterations <= 32767
          ? parsedIterations
          : DEFAULT_ITERATIVE_CALC.maxIterations,
      maxChange:
        Number.isFinite(parsedChange) && parsedChange > 0
          ? parsedChange
          : DEFAULT_ITERATIVE_CALC.maxChange,
    },
  }
}

export function IterativeCalcDialog({
  settings,
  onApply,
  onClose,
}: IterativeCalcDialogProps): React.JSX.Element {
  const { lang, t } = useI18n()
  const copy = copyForLang(lang)
  const [enabled, setEnabled] = useState(settings.enabled)
  const [maxIterations, setMaxIterations] = useState(String(settings.maxIterations))
  const [maxChange, setMaxChange] = useState(String(settings.maxChange))
  const [error, setError] = useState<string | null>(null)

  const modal = useModalDialog(onClose)

  const handleSubmit = (event?: React.FormEvent): void => {
    event?.preventDefault()
    const result = validateIterativeCalcDraft(enabled, maxIterations, maxChange, copy)
    if (!result.ok) {
      setError(result.error)
      return
    }
    setError(null)
    onApply(result.settings)
    onClose()
  }

  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog iterative-calc-dialog"
        role="dialog"
        {...modal}
        aria-label={copy.title}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{copy.title}</header>
        <form className="iterative-calc-body" onSubmit={handleSubmit}>
          <label className="iterative-calc-toggle">
            <input
              type="checkbox"
              checked={enabled}
              onChange={(event) => {
                setEnabled(event.target.checked)
                setError(null)
              }}
            />
            <span>{copy.enableLabel}</span>
          </label>
          <p className="iterative-calc-hint">{copy.hint}</p>
          <div className={`iterative-calc-fields${enabled ? '' : ' disabled'}`}>
            <label className="iterative-calc-field">
              <span>{copy.maxIterationsLabel}</span>
              <input
                type="number"
                min={1}
                max={32767}
                step={1}
                disabled={!enabled}
                value={maxIterations}
                onChange={(event) => {
                  setMaxIterations(event.target.value)
                  setError(null)
                }}
              />
            </label>
            <label className="iterative-calc-field">
              <span>{copy.maxChangeLabel}</span>
              <input
                type="number"
                min={0}
                step="any"
                disabled={!enabled}
                value={maxChange}
                onChange={(event) => {
                  setMaxChange(event.target.value)
                  setError(null)
                }}
              />
            </label>
          </div>
          {error !== null && (
            <p className="iterative-calc-error" role="alert">
              {error}
            </p>
          )}
          <div className="dialog-actions">
            <button type="button" className="secondary" onClick={onClose}>
              {t('dlgCancel')}
            </button>
            <button type="submit" className="primary-action">
              {t('dlgOk')}
            </button>
          </div>
        </form>
      </div>
    </div>
  )
}
