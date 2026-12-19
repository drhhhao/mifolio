/**
 * Design -> Slide Size -> Custom Size: width and height in mm, cm, inches, pt, or pi.
 * When the target aspect ratio differs from the current deck, shows a PowerPoint-style
 * scaling choice ("Maximize" vs "Ensure Fit") with a miniature proportion preview so
 * shapes, pictures, tables, and text scale uniformly without distortion.
 */
import { useState, type CSSProperties } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { EMU_PER_UNIT, emuToLength, lengthToEmu, type SizeUnit } from '../slide-size'
import type { SlideSizeScaleMode } from '../../shared/ipc'

const UNITS = Object.keys(EMU_PER_UNIT) as SizeUnit[]

type ScaleChoice = 'maximize' | 'ensureFit'

interface ScaleCopy {
  heading: string
  maximizeTitle: string
  maximizeDesc: string
  ensureFitTitle: string
  ensureFitDesc: string
}

function scaleCopyFor(lang: string): ScaleCopy {
  if (lang === 'zh') {
    return {
      heading: '内容缩放方式',
      maximizeTitle: '最大化',
      maximizeDesc: '填满画布，边缘可能裁切',
      ensureFitTitle: '确保适合',
      ensureFitDesc: '完整适配画布，不变形',
    }
  }
  if (lang === 'zh-TW') {
    return {
      heading: '內容縮放方式',
      maximizeTitle: '最大化',
      maximizeDesc: '填滿畫布，邊緣可能裁切',
      ensureFitTitle: '確保適合',
      ensureFitDesc: '完整適配畫布，不變形',
    }
  }
  return {
    heading: 'Content Scaling',
    maximizeTitle: 'Maximize',
    maximizeDesc: 'Fill slide; edges may clip',
    ensureFitTitle: 'Ensure Fit',
    ensureFitDesc: 'Fit all content proportionally',
  }
}

/** Miniature SVG diagram showing how content maps onto the target aspect ratio. */
function ScalePreview({
  mode,
  fromRatio,
  toRatio,
}: {
  mode: ScaleChoice
  fromRatio: number
  toRatio: number
}) {
  // Fit target slide rectangle inside a 84x52 viewport with room for overflow on maximize
  const boxW = 84
  const boxH = 52
  const maxSlideW = 58
  const maxSlideH = 34
  let slideW = maxSlideW
  let slideH = slideW / toRatio
  if (slideH > maxSlideH) {
    slideH = maxSlideH
    slideW = slideH * toRatio
  }
  const slideX = (boxW - slideW) / 2
  const slideY = (boxH - slideH) / 2

  // Compute scaled content rect preserving fromRatio
  const sx = slideW / fromRatio
  const sy = slideH / 1
  const scale = mode === 'maximize' ? Math.max(sx, sy) : Math.min(sx, sy)
  const contentW = fromRatio * scale
  const contentH = 1 * scale
  const contentX = (boxW - contentW) / 2
  const contentY = (boxH - contentH) / 2

  return (
    <svg
      width={boxW}
      height={boxH}
      viewBox={`0 0 ${boxW} ${boxH}`}
      aria-hidden="true"
      style={{ display: 'block', margin: '0 auto 6px', overflow: 'visible' }}
    >
      {/* Scaled content box (preserving original aspect ratio) */}
      <rect
        x={contentX}
        y={contentY}
        width={contentW}
        height={contentH}
        rx={2}
        fill="var(--accent-soft)"
        stroke="var(--accent)"
        strokeWidth={1.25}
      />
      {/* Representative inner circle + lines to emphasize aspect-ratio preservation */}
      <circle
        cx={boxW / 2 - Math.min(contentW, contentH) * 0.24}
        cy={boxH / 2}
        r={Math.max(3, Math.min(contentW, contentH) * 0.16)}
        fill="var(--accent)"
        opacity={0.75}
      />
      <line
        x1={boxW / 2 + 2}
        y1={boxH / 2 - 4}
        x2={boxW / 2 + Math.min(contentW, contentH) * 0.36}
        y2={boxH / 2 - 4}
        stroke="var(--accent)"
        strokeWidth={1.5}
        strokeLinecap="round"
        opacity={0.75}
      />
      <line
        x1={boxW / 2 + 2}
        y1={boxH / 2 + 2}
        x2={boxW / 2 + Math.min(contentW, contentH) * 0.26}
        y2={boxH / 2 + 2}
        stroke="var(--accent)"
        strokeWidth={1.5}
        strokeLinecap="round"
        opacity={0.5}
      />
      {/* Target slide boundary */}
      <rect
        x={slideX}
        y={slideY}
        width={slideW}
        height={slideH}
        rx={2}
        fill="none"
        stroke="var(--text-dim)"
        strokeWidth={1.25}
        strokeDasharray={mode === 'maximize' ? '3 2' : undefined}
      />
    </svg>
  )
}

export interface SlideSizeDialogProps {
  initial: { cx: number; cy: number }
  defaultUnit: SizeUnit
  onApply: (cx: number, cy: number, scaleMode?: SlideSizeScaleMode) => void
  onClose: () => void
}

export function SlideSizeDialog({ initial, defaultUnit, onApply, onClose }: SlideSizeDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { lang, t } = useI18n()
  const [unit, setUnit] = useState<SizeUnit>(defaultUnit)
  // `emu` is the exact size behind an untouched field, so unit switches never compound rounding
  const field = (emu: number) => ({
    text: emuToLength(emu, defaultUnit),
    emu: emu as number | null,
  })
  const [width, setWidth] = useState(() => field(initial.cx))
  const [height, setHeight] = useState(() => field(initial.cy))
  const [scaleMode, setScaleMode] = useState<ScaleChoice>('ensureFit')
  const toEmu = (f: { text: string; emu: number | null }) => f.emu ?? lengthToEmu(f.text, unit)
  const cx = toEmu(width)
  const cy = toEmu(height)

  const oldRatio = initial.cx / initial.cy
  const newRatio = cx !== null && cy !== null ? cx / cy : oldRatio
  const aspectChanged =
    cx !== null &&
    cy !== null &&
    (cx !== initial.cx || cy !== initial.cy) &&
    Math.abs(newRatio - oldRatio) / oldRatio > 0.005

  const apply = () => {
    if (cx !== null && cy !== null) {
      onApply(cx, cy, aspectChanged ? scaleMode : 'ensureFit')
    }
  }

  // Switching units converts what is typed instead of reinterpreting the numbers
  const changeUnit = (next: SizeUnit) => {
    const convert = (f: { text: string; emu: number | null }) => {
      const emu = toEmu(f)
      return emu === null ? f : { text: emuToLength(emu, next), emu }
    }
    setWidth(convert(width))
    setHeight(convert(height))
    setUnit(next)
  }

  const lengthInput = (
    label: string,
    value: { text: string; emu: number | null },
    set: (v: { text: string; emu: number | null }) => void,
    focus = false,
  ) => (
    <label>
      {label}
      <input
        type="text"
        inputMode="decimal"
        value={value.text}
        autoFocus={focus}
        aria-invalid={toEmu(value) === null}
        onChange={(e) => set({ text: e.target.value, emu: null })}
        onKeyDown={(e) => e.key === 'Enter' && apply()}
      />
    </label>
  )

  const copy = scaleCopyFor(lang)
  const cardStyle = (active: boolean): CSSProperties => ({
    flex: 1,
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    textAlign: 'center',
    padding: '10px 8px',
    borderRadius: 'var(--radius-8)',
    border: active ? '1.5px solid var(--accent)' : '1px solid var(--border-strong)',
    background: active ? 'var(--accent-soft)' : 'var(--surface-subtle)',
    color: 'var(--text)',
    cursor: 'pointer',
    transition: 'border-color var(--transition-fast), background var(--transition-fast)',
  })

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonSlideSizeCustomTitle')}</h2>
        <div className="dlg-two-col">
          {lengthInput(t('ribbonSlideSizeWidth'), width, setWidth, true)}
          {lengthInput(t('ribbonSlideSizeHeight'), height, setHeight)}
        </div>
        <label>
          {t('ribbonSlideSizeUnits')}
          <select value={unit} onChange={(e) => changeUnit(e.target.value as SizeUnit)}>
            {UNITS.map((u) => (
              <option key={u} value={u}>
                {u}
              </option>
            ))}
          </select>
        </label>
        {aspectChanged && (
          <div style={{ margin: '12px 0 6px' }}>
            <div
              style={{
                fontSize: 12,
                color: 'var(--text-dim)',
                marginBottom: 8,
              }}
            >
              {copy.heading}
            </div>
            <div role="radiogroup" aria-label={copy.heading} style={{ display: 'flex', gap: 10 }}>
              {(
                [
                  { id: 'maximize', title: copy.maximizeTitle, desc: copy.maximizeDesc },
                  { id: 'ensureFit', title: copy.ensureFitTitle, desc: copy.ensureFitDesc },
                ] as const
              ).map((opt) => {
                const active = scaleMode === opt.id
                return (
                  <button
                    key={opt.id}
                    type="button"
                    role="radio"
                    aria-checked={active}
                    style={cardStyle(active)}
                    onClick={() => setScaleMode(opt.id)}
                  >
                    <ScalePreview mode={opt.id} fromRatio={oldRatio} toRatio={newRatio} />
                    <span style={{ fontSize: 13, fontWeight: 600, color: 'var(--text)' }}>
                      {opt.title}
                    </span>
                    <span style={{ fontSize: 11, color: 'var(--text-dim)', marginTop: 2 }}>
                      {opt.desc}
                    </span>
                  </button>
                )
              })}
            </div>
          </div>
        )}
        {(cx === null || cy === null) && (
          <p className="dlg-note" role="alert">
            {t('ribbonSlideSizeRange')}
          </p>
        )}
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={cx === null || cy === null}
            onClick={apply}
          >
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
