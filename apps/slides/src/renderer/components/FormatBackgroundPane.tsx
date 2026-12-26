/**
 * Format Background pane (PowerPoint's "Format Background"): solid / gradient / picture
 * background for the current slide, a "hide background graphics" toggle, plus
 * apply-to-all and reset-background. Shares the right dock with the other panes.
 *
 * Fill edits apply live to the current slide (like PowerPoint); "apply to all"
 * re-applies the current slide's background to every slide.
 */
import { useEffect, useRef, useState } from 'react'
import type { RenderSlide } from '@mifolio/pptx-render'
import { useI18n } from '../i18n/locale'
import { ColorWell } from './ColorWell'
import { IconSidebarCollapse } from './icons'
import { SpringTrack } from './SpringTrack'

export interface GradientStop {
  pos: number
  color: string
}

/** Background op without the fields App fills in (slideIndex / sourceSlideIndex / fitWidthPx). */
export type BgPaneOp =
  | { kind: 'solid'; color: string }
  | {
      kind: 'gradient'
      from: string
      to: string
      /** Full multi-stop gradient definition (colors may include #RRGGBBAA alpha) */
      stops?: GradientStop[]
      angleDeg?: number
      radial?: boolean
    }
  | { kind: 'image'; mode: 'stretch' | 'tile'; pick?: boolean }
  | { kind: 'reset' }
  | { kind: 'hideGraphics'; hidden: boolean }

interface Props {
  slide: RenderSlide | undefined
  /** Dispatch a background edit; allSlides=true targets every slide */
  onApply: (op: BgPaneOp, allSlides?: boolean) => void
  onCollapse: () => void
}

type FillMode = 'solid' | 'gradient' | 'image'

const GRADIENT_DIRECTIONS = [
  ['→', 0, false],
  ['↓', 90, false],
  ['↘', 45, false],
  ['◎', 0, true],
] as const

const DEFAULT_STOPS: GradientStop[] = [
  { pos: 0, color: '#4472c4' },
  { pos: 1, color: '#ffffff' },
]

/** Normalize an angle to [0, 360) rounded to 0.1 deg. */
export function normalizeBgAngle(deg: number): number {
  const n = ((deg % 360) + 360) % 360
  return Math.round(n * 10) / 10
}

/** Read alpha byte 0..255 from #RRGGBB or #RRGGBBAA. */
function alphaOf(color: string): number {
  const m = /^#?[0-9a-fA-F]{6}([0-9a-fA-F]{2})$/.exec(color)
  return m ? parseInt(m[1]!, 16) : 255
}

/** Combine #RRGGBB with transparency percentage (0..100) into #RRGGBB or #RRGGBBAA. */
function stopColorWithTransparency(hex: string, transparencyPct: number): string {
  const base = toHex6(hex)
  const clamped = Math.max(0, Math.min(100, Math.round(transparencyPct)))
  const alpha = Math.round(((100 - clamped) / 100) * 255)
  return alpha >= 255 ? base : `${base}${alpha.toString(16).padStart(2, '0')}`
}

/** Insert a new gradient stop midway between the selected stop and its neighbor, keeping sorted order. */
export function insertBgGradientStop(
  stops: readonly GradientStop[],
  selectedIdx: number,
): { stops: GradientStop[]; selectedIdx: number } {
  const safeIdx = Math.max(0, Math.min(stops.length - 1, selectedIdx))
  const a = stops[safeIdx] ?? DEFAULT_STOPS[0]!
  const b = stops[safeIdx + 1] ?? stops[safeIdx - 1] ?? a
  const pos = Math.round(((a.pos + b.pos) / 2) * 1000) / 1000
  const added: GradientStop = { pos, color: a.color }
  const next = [...stops, added].sort((x, y) => x.pos - y.pos)
  return { stops: next, selectedIdx: next.indexOf(added) }
}

/** Remove the selected stop (minimum 2 stops remain). */
export function removeBgGradientStop(
  stops: readonly GradientStop[],
  selectedIdx: number,
): { stops: GradientStop[]; selectedIdx: number } {
  if (stops.length <= 2) return { stops: [...stops], selectedIdx }
  const next = stops.filter((_, j) => j !== selectedIdx)
  return { stops: next, selectedIdx: Math.max(0, selectedIdx - 1) }
}

export function FormatBackgroundPane({ slide, onApply, onCollapse }: Props) {
  const { t } = useI18n()
  const bg = slide?.background
  const currentMode: FillMode =
    bg?.kind === 'gradient' ? 'gradient' : bg?.kind === 'image' ? 'image' : 'solid'
  // The tab the user picked (may differ from the slide's fill until an edit applies)
  const [pickedMode, setPickedMode] = useState<FillMode | null>(null)
  const mode = pickedMode ?? currentMode

  const solidColor = bg?.kind === 'solid' ? toHex6(bg.color) : '#ffffff'

  const modelStops: GradientStop[] =
    bg?.kind === 'gradient' && bg.stops.length >= 2
      ? bg.stops.map((s) => ({ pos: s.pos, color: s.color }))
      : DEFAULT_STOPS

  // Local gradient stop state so multi-stop additions/moves/transparency persist live
  // even when the host backend stores 2-stop or multi-stop gradients
  const [localStops, setLocalStops] = useState<GradientStop[] | null>(null)
  const [localAngle, setLocalAngle] = useState<number | null>(null)
  const [localRadial, setLocalRadial] = useState<boolean | null>(null)
  const [stopIdx, setStopIdx] = useState(0)

  // Reset local edits when switching slides
  const slideKey = slide?.partPath
  useEffect(() => {
    setLocalStops(null)
    setLocalAngle(null)
    setLocalRadial(null)
    setStopIdx(0)
  }, [slideKey])

  const gradStops = localStops ?? modelStops
  const selStopIdx = Math.min(stopIdx, gradStops.length - 1)
  const selStop = gradStops[selStopIdx] ?? DEFAULT_STOPS[0]!
  const selStopTransparency = Math.round(((255 - alphaOf(selStop.color)) / 255) * 100)

  const gradAngle = localAngle ?? (bg?.kind === 'gradient' ? normalizeBgAngle(bg.angleDeg) : 0)
  const gradRadial = localRadial ?? (bg?.kind === 'gradient' && !!bg.radial)
  const imageMode = bg?.kind === 'image' ? (bg.mode ?? 'stretch') : 'stretch'

  // The native color dialog fires change repeatedly while dragging; debounce before IPC
  const timer = useRef<number | null>(null)
  const debounced = (op: BgPaneOp) => {
    if (timer.current) window.clearTimeout(timer.current)
    timer.current = window.setTimeout(() => onApply(op), 160)
  }

  const dialTimer = useRef<number | null>(null)
  const stopDragged = useRef(false)
  const [dialDragging, setDialDragging] = useState(false)

  useEffect(
    () => () => {
      if (timer.current) window.clearTimeout(timer.current)
      if (dialTimer.current) window.clearTimeout(dialTimer.current)
    },
    [],
  )

  const gradientOp = (stops: GradientStop[], angleDeg: number, radial: boolean): BgPaneOp => {
    const sorted = [...stops].sort((a, b) => a.pos - b.pos)
    return {
      kind: 'gradient',
      from: toHex6(sorted[0]!.color),
      to: toHex6(sorted[sorted.length - 1]!.color),
      stops: sorted,
      angleDeg: normalizeBgAngle(angleDeg),
      ...(radial ? { radial: true } : {}),
    }
  }

  const commitGradient = (
    patch: Partial<{ stops: GradientStop[]; angleDeg: number; radial: boolean }>,
    useDebounce = false,
  ) => {
    const nextStops = patch.stops ?? gradStops
    const nextAngle = patch.angleDeg !== undefined ? normalizeBgAngle(patch.angleDeg) : gradAngle
    const nextRadial = patch.radial !== undefined ? patch.radial : gradRadial
    setLocalStops(nextStops)
    setLocalAngle(nextAngle)
    setLocalRadial(nextRadial)
    const op = gradientOp(nextStops, nextAngle, nextRadial)
    if (useDebounce) debounced(op)
    else onApply(op)
  }

  const setStop = (i: number, patch: Partial<GradientStop>, useDebounce = false) => {
    const next = gradStops.map((s, j) => (j === i ? { ...s, ...patch } : s))
    const moved = next[i]!
    next.sort((a, b) => a.pos - b.pos)
    setStopIdx(next.indexOf(moved))
    commitGradient({ stops: next }, useDebounce)
  }

  const addStop = () => {
    const res = insertBgGradientStop(gradStops, selStopIdx)
    setStopIdx(res.selectedIdx)
    commitGradient({ stops: res.stops })
  }

  const removeStop = () => {
    if (gradStops.length <= 2) return
    const res = removeBgGradientStop(gradStops, selStopIdx)
    setStopIdx(res.selectedIdx)
    commitGradient({ stops: res.stops })
  }

  /** Rotary angle dial pointer drag (0-360 deg). */
  const onDialDown = (e: React.PointerEvent<HTMLButtonElement>) => {
    if (gradRadial) return
    const dial = e.currentTarget
    const rect = dial.getBoundingClientRect()
    const cx = rect.left + rect.width / 2
    const cy = rect.top + rect.height / 2
    let pendingAngle = gradAngle

    const angleOf = (ev: PointerEvent | React.PointerEvent) => {
      const deg = (Math.atan2(ev.clientY - cy, ev.clientX - cx) * 180) / Math.PI
      return normalizeBgAngle(Math.round(deg))
    }

    const updateAngle = (deg: number, immediate: boolean) => {
      pendingAngle = deg
      setLocalAngle(deg)
      if (immediate) {
        if (dialTimer.current) window.clearTimeout(dialTimer.current)
        dialTimer.current = null
        commitGradient({ angleDeg: pendingAngle })
      } else if (!dialTimer.current) {
        dialTimer.current = window.setTimeout(() => {
          dialTimer.current = null
          commitGradient({ angleDeg: pendingAngle })
        }, 120)
      }
    }

    setDialDragging(true)
    updateAngle(angleOf(e), false)
    const onMove = (ev: PointerEvent) => updateAngle(angleOf(ev), false)
    const onUp = () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
      setDialDragging(false)
      updateAngle(pendingAngle, true)
    }
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
  }

  /** Drag a gradient stop handle along the stop bar. */
  const onStopDown = (e: React.PointerEvent<HTMLButtonElement>, i: number) => {
    setStopIdx(i)
    const btn = e.currentTarget
    const wrap = btn.parentElement
    const bar = wrap?.querySelector<HTMLElement>('.fp-gstops-bar')
    if (!wrap || !bar) return
    const rect = bar.getBoundingClientRect()
    if (rect.width <= 0) return
    let pos = gradStops[i]!.pos
    let moved = false
    const startX = e.clientX

    const onMove = (ev: PointerEvent) => {
      if (!moved && Math.abs(ev.clientX - startX) < 3) return
      moved = true
      pos = Math.max(0, Math.min(1, (ev.clientX - rect.left) / rect.width))
      btn.style.left = `${pos * 100}%`
      const preview = gradStops
        .map((s, j) => (j === i ? { ...s, pos } : s))
        .sort((a, b) => a.pos - b.pos)
      bar.style.background = `linear-gradient(90deg, ${preview
        .map((s) => `${s.color} ${Math.round(s.pos * 1000) / 10}%`)
        .join(', ')})`
    }
    const onUp = () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
      if (moved) {
        stopDragged.current = true
        setStop(i, { pos: Math.round(pos * 1000) / 1000 })
      }
    }
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
  }

  /** Re-apply the current slide's background fill (for "apply to all"). */
  const currentFillOp = (): BgPaneOp | null => {
    if (!bg) return null
    if (bg.kind === 'solid') return { kind: 'solid', color: toHex6(bg.color) }
    if (bg.kind === 'gradient') return gradientOp(gradStops, gradAngle, gradRadial)
    if (bg.kind === 'image') return { kind: 'image', mode: imageMode, pick: false }
    return null
  }

  const hasDoc = !!slide

  return (
    <aside className="format-pane">
      <div className="ai-panel-header">
        <span className="ai-panel-title">{t('paneBgTitle')}</span>
        <div className="ai-panel-header-actions">
          <button
            className="ai-header-btn"
            onClick={onCollapse}
            data-tip={t('paneFormatClose')}
            aria-label={t('paneFormatClose')}
          >
            <IconSidebarCollapse size={15} />
          </button>
        </div>
      </div>

      {!hasDoc ? (
        <div className="fp-empty">{t('paneBgEmpty')}</div>
      ) : (
        <div className="fp-body">
          <div className="fp-section">{t('paneFormatFill')}</div>
          <SpringTrack
            className="fp-row fp-seg-row"
            activeKey={mode}
            preset="segmented"
            hoverPreset="tabHover"
            itemSelector=".fp-btn"
            skipSelector=".active"
            indicatorClassName="spring-active-pill spring-active-fp"
            hoverClassName="spring-hover-pill spring-hover-fp"
          >
            <button
              data-spring-key="solid"
              className={`fp-btn fp-btn-wrap ${mode === 'solid' ? 'active' : ''}`}
              onClick={() => {
                setPickedMode('solid')
                if (currentMode !== 'solid') onApply({ kind: 'solid', color: solidColor })
              }}
            >
              {t('paneBgSolid')}
            </button>
            <button
              data-spring-key="gradient"
              className={`fp-btn fp-btn-wrap ${mode === 'gradient' ? 'active' : ''}`}
              onClick={() => {
                setPickedMode('gradient')
                if (currentMode !== 'gradient')
                  commitGradient({ stops: gradStops, angleDeg: gradAngle, radial: gradRadial })
              }}
            >
              {t('paneBgGradient')}
            </button>
            <button
              data-spring-key="image"
              className={`fp-btn fp-btn-wrap ${mode === 'image' ? 'active' : ''}`}
              onClick={() => {
                setPickedMode('image')
                if (currentMode !== 'image') onApply({ kind: 'image', mode: 'stretch', pick: true })
              }}
            >
              {t('paneBgImage')}
            </button>
          </SpringTrack>

          {mode === 'solid' && (
            <div className="fp-row">
              <ColorWell
                value={solidColor}
                label={t('paneFormatSolidFill')}
                onPick={(hex) => debounced({ kind: 'solid', color: hex })}
              />
            </div>
          )}

          {mode === 'gradient' && (
            <>
              <div className="fp-prow">
                <span>{t('paneGradientDir')}</span>
                <SpringTrack
                  className="fp-btnrow fp-seg-inline"
                  activeKey={
                    gradRadial
                      ? '◎'
                      : (GRADIENT_DIRECTIONS.find(
                          ([, deg, rad]) => !rad && Math.round(gradAngle) === deg,
                        )?.[0] ?? null)
                  }
                  preset="segmented"
                  hoverPreset="tabHover"
                  itemSelector=".fp-btn"
                  skipSelector=".active"
                  indicatorClassName="spring-active-pill spring-active-fp"
                  hoverClassName="spring-hover-pill spring-hover-fp"
                >
                  {GRADIENT_DIRECTIONS.map(([label, angleDeg, radial]) => (
                    <button
                      key={label}
                      data-spring-key={label}
                      type="button"
                      className={`fp-btn ${
                        (radial ? gradRadial : !gradRadial && Math.round(gradAngle) === angleDeg)
                          ? 'active'
                          : ''
                      }`}
                      data-tip={radial ? t('paneFormatGradientRadial') : `${angleDeg}°`}
                      aria-label={radial ? t('paneFormatGradientRadial') : `${angleDeg}°`}
                      onClick={() => commitGradient({ angleDeg, radial })}
                    >
                      {label}
                    </button>
                  ))}
                </SpringTrack>
              </div>

              {!gradRadial && (
                <div className="fp-prow">
                  <span>{t('paneGradientAngle')}</span>
                  <div className="fp-angle">
                    <button
                      type="button"
                      className={`fp-dial${dialDragging ? ' dragging' : ''}`}
                      aria-label={t('paneGradientAngle')}
                      onPointerDown={onDialDown}
                    >
                      <span
                        className="fp-dial-dot"
                        style={{ transform: `rotate(${gradAngle}deg) translateX(6px)` }}
                      />
                    </button>
                    <div className="fp-stepper">
                      <button
                        type="button"
                        aria-label="−10°"
                        onClick={() =>
                          commitGradient({ angleDeg: normalizeBgAngle(gradAngle - 10) })
                        }
                      >
                        −
                      </button>
                      <input
                        key={`bg-angle:${gradAngle}`}
                        type="number"
                        aria-label={t('paneGradientAngle')}
                        min={0}
                        max={359.9}
                        step={1}
                        defaultValue={gradAngle}
                        style={{
                          width: `${
                            String(gradAngle).replace(/[^0-9]/g, '').length +
                            (String(gradAngle).includes('.') ? 0.5 : 0) +
                            0.2
                          }ch`,
                        }}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                        }}
                        onBlur={(e) => {
                          const v = Number(e.target.value)
                          if (!Number.isNaN(v)) commitGradient({ angleDeg: normalizeBgAngle(v) })
                        }}
                      />
                      <span className="fp-stepper-deg">°</span>
                      <button
                        type="button"
                        aria-label="+10°"
                        onClick={() =>
                          commitGradient({ angleDeg: normalizeBgAngle(gradAngle + 10) })
                        }
                      >
                        ＋
                      </button>
                    </div>
                  </div>
                </div>
              )}

              <div className="fp-prow">
                <span>{t('paneGradientStops')}</span>
                <div className="fp-btnrow">
                  <button
                    type="button"
                    className="fp-btn"
                    onClick={addStop}
                    aria-label="Add gradient stop"
                  >
                    ＋
                  </button>
                  <button
                    type="button"
                    className="fp-btn"
                    disabled={gradStops.length <= 2}
                    onClick={removeStop}
                    aria-label="Remove gradient stop"
                  >
                    −
                  </button>
                </div>
              </div>

              <div className="fp-gstops">
                <div
                  className="fp-gstops-bar"
                  style={{
                    background: `linear-gradient(90deg, ${gradStops
                      .map((s) => `${s.color} ${Math.round(s.pos * 1000) / 10}%`)
                      .join(', ')})`,
                  }}
                />
                {gradStops.map((s, i) => (
                  <button
                    key={`${i}-${s.pos}`}
                    type="button"
                    className={`fp-gstop ${i === selStopIdx ? 'sel' : ''}`}
                    style={{ left: `${s.pos * 100}%`, background: toHex6(s.color) }}
                    aria-label={`${Math.round(s.pos * 100)}%`}
                    onPointerDown={(e) => onStopDown(e, i)}
                    onClick={() => {
                      if (stopDragged.current) {
                        stopDragged.current = false
                        return
                      }
                      setStopIdx(i)
                    }}
                  />
                ))}
              </div>

              <div className="fp-prow">
                <span>{t('paneGradientColor')}</span>
                <ColorWell
                  value={toHex6(selStop.color)}
                  label={t('paneGradientColor')}
                  onPick={(hex) =>
                    setStop(
                      selStopIdx,
                      { color: stopColorWithTransparency(hex, selStopTransparency) },
                      true,
                    )
                  }
                />
              </div>

              <div className="fp-prow">
                <span>{t('paneGradientPos')}</span>
                <div className="fp-stepper">
                  <button
                    type="button"
                    aria-label="Position −"
                    onClick={() =>
                      setStop(selStopIdx, {
                        pos: Math.max(0, Math.min(100, Math.round(selStop.pos * 100) - 5)) / 100,
                      })
                    }
                  >
                    −
                  </button>
                  <input
                    key={`bg-pos:${selStopIdx}:${Math.round(selStop.pos * 100)}`}
                    type="number"
                    aria-label={t('paneGradientPos')}
                    min={0}
                    max={100}
                    step={1}
                    defaultValue={Math.round(selStop.pos * 100)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                    }}
                    onBlur={(e) => {
                      const v = parseFloat(e.target.value)
                      if (!Number.isNaN(v)) {
                        setStop(selStopIdx, { pos: Math.max(0, Math.min(100, v)) / 100 })
                      }
                    }}
                  />
                  <span className="fp-stepper-deg">%</span>
                  <button
                    type="button"
                    aria-label="Position +"
                    onClick={() =>
                      setStop(selStopIdx, {
                        pos: Math.max(0, Math.min(100, Math.round(selStop.pos * 100) + 5)) / 100,
                      })
                    }
                  >
                    ＋
                  </button>
                </div>
              </div>

              <label className="fp-prow">
                <span>{t('ribbonTransparency')}</span>
                <div className="fp-stepper">
                  <input
                    type="range"
                    min={0}
                    max={100}
                    value={selStopTransparency}
                    aria-label={t('ribbonTransparency')}
                    onChange={(e) =>
                      setStop(
                        selStopIdx,
                        { color: stopColorWithTransparency(selStop.color, Number(e.target.value)) },
                        true,
                      )
                    }
                  />
                  <span className="fp-stepper-deg">{selStopTransparency}%</span>
                </div>
              </label>
            </>
          )}

          {mode === 'image' && (
            <>
              {bg?.kind === 'image' && bg.dataUrl && (
                <div className="fp-row">
                  <img className="fp-bg-preview" src={bg.dataUrl} alt="" />
                </div>
              )}
              <div className="fp-row">
                <button
                  className="fp-btn"
                  onClick={() => onApply({ kind: 'image', mode: imageMode, pick: true })}
                >
                  {t('paneBgPickImage')}
                </button>
                <SpringTrack
                  className="fp-seg-inline"
                  activeKey={bg?.kind === 'image' ? imageMode : null}
                  preset="segmented"
                  hoverPreset="tabHover"
                  itemSelector=".fp-btn"
                  skipSelector=".active"
                  indicatorClassName="spring-active-pill spring-active-fp"
                  hoverClassName="spring-hover-pill spring-hover-fp"
                >
                  {(
                    [
                      ['stretch', t('paneBgStretch')],
                      ['tile', t('paneBgTile')],
                    ] as const
                  ).map(([m, label]) => (
                    <button
                      key={m}
                      data-spring-key={m}
                      className={`fp-btn ${bg?.kind === 'image' && imageMode === m ? 'active' : ''}`}
                      disabled={bg?.kind !== 'image'}
                      onClick={() => onApply({ kind: 'image', mode: m, pick: false })}
                    >
                      {label}
                    </button>
                  ))}
                </SpringTrack>
              </div>
            </>
          )}

          <div className="fp-row">
            <label className="fp-check">
              <input
                type="checkbox"
                checked={!!slide?.bgGraphicsHidden}
                onChange={(e) => onApply({ kind: 'hideGraphics', hidden: e.target.checked })}
              />
              <span>{t('paneBgHideGraphics')}</span>
            </label>
          </div>

          <div className="fp-section">{t('paneFormatActions')}</div>
          <div className="fp-row">
            <button
              className="fp-btn"
              disabled={!currentFillOp()}
              onClick={() => {
                const op = currentFillOp()
                if (op) onApply(op, true)
              }}
            >
              {t('ribbonApplyToAll')}
            </button>
            <button
              className="fp-btn"
              disabled={!slide?.bgOwn}
              data-tip={t('paneBgResetTip')}
              onClick={() => {
                setPickedMode(null)
                setLocalStops(null)
                setLocalAngle(null)
                setLocalRadial(null)
                onApply({ kind: 'reset' })
              }}
            >
              {t('paneBgReset')}
            </button>
          </div>
        </div>
      )}
    </aside>
  )
}

function toHex6(c: string): string {
  const m = /^#?([0-9a-fA-F]{6})/.exec(c)
  return m ? `#${m[1]!.toLowerCase()}` : '#ffffff'
}
