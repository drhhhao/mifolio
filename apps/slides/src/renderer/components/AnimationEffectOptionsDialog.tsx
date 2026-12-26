/**
 * PowerPoint-style 3-tab Animation Effect Options dialog:
 *   1. Effect — smooth start/end, auto-reverse, sound, after-animation (dim/hide), animate text
 *   2. Timing — start trigger, delay, duration, repeat count, rewind when done playing
 *   3. Text Animation — group text sequence & by-word / by-letter stagger delay
 */
import { useState } from 'react'
import type { AnimAfterEffect, AnimRepeatCount, AnimTextAnimateBy } from '@mifolio/pptx-engine'
import type { AnimTrigger, AnimationItem } from '../../shared/ipc'
import type { AnimSequence } from '../animation-actions'
import { useI18n } from '../i18n/locale'
import { useModalDialog } from './modal-dialog'
import { SpringTrack } from './SpringTrack'
import './AnimationEffectOptionsDialog.css'

export interface AnimationEffectOptionsPatch {
  trigger: AnimTrigger
  durationMs: number
  delayMs: number
  repeatCount?: AnimRepeatCount
  rewind?: boolean
  smoothStartSec?: number
  smoothEndSec?: number
  autoReverse?: boolean
  afterAnimation?: AnimAfterEffect
  soundName?: string
  textAnimateBy?: AnimTextAnimateBy
  textAnimateDelayPct?: number
  textSequence?: AnimSequence
}

export type AnimationItemWithOptions = AnimationItem & Partial<AnimationEffectOptionsPatch>

export const BUILTIN_ANIM_SOUNDS: readonly string[] = [
  '',
  'Applause',
  'Arrow',
  'Bell',
  'Breeze',
  'Camera',
  'Cash Register',
  'Chime',
  'Click',
  'Coin',
  'Drum Roll',
  'Explosion',
  'Hammer',
  'Laser',
  'Push',
  'Suction',
  'Typewriter',
  'Voltage',
  'Whoosh',
  'Wind',
]

type RepeatChoice = 'none' | '2' | '3' | '4' | '5' | '10' | 'untilNextClick' | 'untilEndOfSlide'

type AfterChoice = 'none' | 'hideAfter' | 'hideOnNextClick' | 'dim'

function initialRepeatChoice(rc: AnimRepeatCount | undefined): RepeatChoice {
  if (rc === 'untilNextClick' || rc === 'untilEndOfSlide') return rc
  if (typeof rc === 'number' && rc > 1) {
    const s = String(Math.round(rc))
    if (s === '2' || s === '3' || s === '4' || s === '5' || s === '10') return s
  }
  return 'none'
}

function repeatChoiceToValue(choice: RepeatChoice): AnimRepeatCount | undefined {
  if (choice === 'none') return undefined
  if (choice === 'untilNextClick' || choice === 'untilEndOfSlide') return choice
  return Number(choice)
}

function initialAfterChoice(after: AnimAfterEffect | undefined): {
  mode: AfterChoice
  dimColor: string
} {
  if (after === 'hideAfter') return { mode: 'hideAfter', dimColor: '#808080' }
  if (after === 'hideOnNextClick') return { mode: 'hideOnNextClick', dimColor: '#808080' }
  if (after && typeof after === 'object' && after.dimColor) {
    const clean = after.dimColor.startsWith('#') ? after.dimColor : `#${after.dimColor}`
    return { mode: 'dim', dimColor: clean }
  }
  return { mode: 'none', dimColor: '#808080' }
}

export interface AnimationEffectOptionsDialogProps {
  item: AnimationItemWithOptions
  effectLabel: string
  onSave: (patch: AnimationEffectOptionsPatch) => void
  onClose: () => void
}

export function AnimationEffectOptionsDialog({
  item,
  effectLabel,
  onSave,
  onClose,
}: AnimationEffectOptionsDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()

  const [tab, setTab] = useState<'effect' | 'timing' | 'text'>('effect')

  // Effect tab state
  const [smoothStartSec, setSmoothStartSec] = useState(item.smoothStartSec ?? 0)
  const [smoothEndSec, setSmoothEndSec] = useState(item.smoothEndSec ?? 0)
  const [autoReverse, setAutoReverse] = useState(Boolean(item.autoReverse))
  const [soundName, setSoundName] = useState(item.soundName ?? '')
  const initAfter = initialAfterChoice(item.afterAnimation)
  const [afterMode, setAfterMode] = useState<AfterChoice>(initAfter.mode)
  const [dimColor, setDimColor] = useState(initAfter.dimColor)
  const [textAnimateBy, setTextAnimateBy] = useState<AnimTextAnimateBy>(item.textAnimateBy ?? 'all')
  const [textAnimateDelayPct, setTextAnimateDelayPct] = useState(item.textAnimateDelayPct ?? 10)

  // Timing tab state
  const [trigger, setTrigger] = useState<AnimTrigger>(item.trigger)
  const [delaySec, setDelaySec] = useState(Math.round((item.delayMs / 1000) * 100) / 100)
  const [durationSec, setDurationSec] = useState(Math.round((item.durationMs / 1000) * 100) / 100)
  const [repeatChoice, setRepeatChoice] = useState<RepeatChoice>(
    initialRepeatChoice(item.repeatCount),
  )
  const [rewind, setRewind] = useState(Boolean(item.rewind))

  // Text Animation tab state
  const [textSequence, setTextSequence] = useState<AnimSequence>(
    item.textSequence ?? (item.paragraph != null ? 'byParagraph' : 'asOne'),
  )

  const maxSmooth = Math.max(0.1, durationSec)

  const handleSave = () => {
    const durationMs = Math.max(0, Math.round(durationSec * 1000))
    const delayMs = Math.max(0, Math.round(delaySec * 1000))
    const clampedStart = Math.max(0, Math.min(durationSec, Math.round(smoothStartSec * 100) / 100))
    const clampedEnd = Math.max(
      0,
      Math.min(Math.max(0, durationSec - clampedStart), Math.round(smoothEndSec * 100) / 100),
    )
    const afterAnimation: AnimAfterEffect =
      afterMode === 'dim'
        ? { dimColor: dimColor.toUpperCase() }
        : afterMode === 'hideAfter'
          ? 'hideAfter'
          : afterMode === 'hideOnNextClick'
            ? 'hideOnNextClick'
            : 'none'
    const repeatCount = repeatChoiceToValue(repeatChoice)

    onSave({
      trigger,
      durationMs,
      delayMs,
      ...(repeatCount !== undefined ? { repeatCount } : {}),
      ...(rewind ? { rewind: true } : {}),
      ...(clampedStart > 0 ? { smoothStartSec: clampedStart } : {}),
      ...(clampedEnd > 0 ? { smoothEndSec: clampedEnd } : {}),
      ...(autoReverse ? { autoReverse: true } : {}),
      afterAnimation,
      ...(soundName.trim() ? { soundName: soundName.trim() } : {}),
      textAnimateBy,
      ...(textAnimateBy !== 'all'
        ? { textAnimateDelayPct: Math.max(0, Math.min(100, Math.round(textAnimateDelayPct))) }
        : {}),
      textSequence,
    })
  }

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div
        className="modal anim-opts-dlg"
        data-testid="anim-effect-options-dialog"
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id={titleId}>{effectLabel}</h2>

        <SpringTrack
          className="anim-opts-tabs"
          role="tablist"
          activeKey={tab}
          preset="segmented"
          hoverPreset="tabHover"
          itemSelector=".anim-opts-tab"
          skipSelector=".active"
        >
          <button
            type="button"
            role="tab"
            data-spring-key="effect"
            data-testid="anim-tab-effect"
            aria-selected={tab === 'effect'}
            className={`anim-opts-tab${tab === 'effect' ? ' active' : ''}`}
            onClick={() => setTab('effect')}
          >
            Effect
          </button>
          <button
            type="button"
            role="tab"
            data-spring-key="timing"
            data-testid="anim-tab-timing"
            aria-selected={tab === 'timing'}
            className={`anim-opts-tab${tab === 'timing' ? ' active' : ''}`}
            onClick={() => setTab('timing')}
          >
            Timing
          </button>
          <button
            type="button"
            role="tab"
            data-spring-key="text"
            data-testid="anim-tab-text"
            aria-selected={tab === 'text'}
            className={`anim-opts-tab${tab === 'text' ? ' active' : ''}`}
            onClick={() => setTab('text')}
          >
            Text Animation
          </button>
        </SpringTrack>

        {tab === 'effect' && (
          <div className="anim-opts-panel" role="tabpanel">
            <span className="anim-opts-section-title">Settings</span>
            <label className="anim-opts-row">
              <span>Smooth start</span>
              <div className="anim-opts-control">
                <input
                  type="range"
                  min={0}
                  max={maxSmooth}
                  step={0.05}
                  value={Math.min(smoothStartSec, maxSmooth)}
                  data-testid="anim-opt-smooth-start"
                  onChange={(e) => setSmoothStartSec(Number(e.target.value))}
                />
                <span className="anim-opts-unit">{smoothStartSec.toFixed(2)}s</span>
              </div>
            </label>
            <label className="anim-opts-row">
              <span>Smooth end</span>
              <div className="anim-opts-control">
                <input
                  type="range"
                  min={0}
                  max={maxSmooth}
                  step={0.05}
                  value={Math.min(smoothEndSec, maxSmooth)}
                  data-testid="anim-opt-smooth-end"
                  onChange={(e) => setSmoothEndSec(Number(e.target.value))}
                />
                <span className="anim-opts-unit">{smoothEndSec.toFixed(2)}s</span>
              </div>
            </label>
            <label className="anim-opts-check">
              <input
                type="checkbox"
                checked={autoReverse}
                data-testid="anim-opt-autoreverse"
                onChange={(e) => setAutoReverse(e.target.checked)}
              />
              <span>Auto-reverse</span>
            </label>

            <span className="anim-opts-section-title">Enhancements</span>
            <label className="anim-opts-row">
              <span>Sound</span>
              <div className="anim-opts-control">
                <select
                  value={soundName}
                  data-testid="anim-opt-sound"
                  onChange={(e) => setSoundName(e.target.value)}
                >
                  {BUILTIN_ANIM_SOUNDS.map((s) => (
                    <option key={s || '__none'} value={s}>
                      {s || '[No Sound]'}
                    </option>
                  ))}
                  {soundName && !BUILTIN_ANIM_SOUNDS.includes(soundName) && (
                    <option value={soundName}>{soundName}</option>
                  )}
                </select>
              </div>
            </label>
            <label className="anim-opts-row">
              <span>After animation</span>
              <div className="anim-opts-control">
                <select
                  value={afterMode}
                  data-testid="anim-opt-after"
                  onChange={(e) => setAfterMode(e.target.value as AfterChoice)}
                >
                  <option value="none">Don&apos;t Dim</option>
                  <option value="hideAfter">Hide After Animation</option>
                  <option value="hideOnNextClick">Hide on Next Mouse Click</option>
                  <option value="dim">Dim to Color</option>
                </select>
                {afterMode === 'dim' && (
                  <input
                    type="color"
                    className="anim-opts-dim-swatch"
                    data-testid="anim-opt-dim-color"
                    aria-label="Dim color"
                    value={dimColor}
                    onChange={(e) => setDimColor(e.target.value)}
                  />
                )}
              </div>
            </label>
            <label className="anim-opts-row">
              <span>Animate text</span>
              <div className="anim-opts-control">
                <select
                  value={textAnimateBy}
                  data-testid="anim-opt-text-by"
                  onChange={(e) => setTextAnimateBy(e.target.value as AnimTextAnimateBy)}
                >
                  <option value="all">All at once</option>
                  <option value="byWord">By word</option>
                  <option value="byLetter">By letter</option>
                </select>
              </div>
            </label>
            {textAnimateBy !== 'all' && (
              <label className="anim-opts-row">
                <span>% delay between {textAnimateBy === 'byWord' ? 'words' : 'letters'}</span>
                <div className="anim-opts-control">
                  <input
                    type="number"
                    min={0}
                    max={100}
                    step={5}
                    value={textAnimateDelayPct}
                    data-testid="anim-opt-text-delay-pct"
                    onChange={(e) => setTextAnimateDelayPct(Number(e.target.value))}
                  />
                  <span className="anim-opts-unit">%</span>
                </div>
              </label>
            )}
          </div>
        )}

        {tab === 'timing' && (
          <div className="anim-opts-panel" role="tabpanel">
            <label className="anim-opts-row">
              <span>Start</span>
              <div className="anim-opts-control">
                <select
                  value={trigger}
                  data-testid="anim-opt-trigger"
                  onChange={(e) => setTrigger(e.target.value as AnimTrigger)}
                >
                  <option value="onClick">On Click</option>
                  <option value="withPrev">With Previous</option>
                  <option value="afterPrev">After Previous</option>
                </select>
              </div>
            </label>
            <label className="anim-opts-row">
              <span>Delay</span>
              <div className="anim-opts-control">
                <input
                  type="number"
                  min={0}
                  max={60}
                  step={0.25}
                  value={delaySec}
                  data-testid="anim-opt-delay"
                  onChange={(e) => setDelaySec(Math.max(0, Number(e.target.value)))}
                />
                <span className="anim-opts-unit">sec</span>
              </div>
            </label>
            <label className="anim-opts-row">
              <span>Duration</span>
              <div className="anim-opts-control">
                <input
                  type="number"
                  min={0}
                  max={60}
                  step={0.25}
                  value={durationSec}
                  data-testid="anim-opt-duration"
                  onChange={(e) => setDurationSec(Math.max(0, Number(e.target.value)))}
                />
                <span className="anim-opts-unit">sec</span>
              </div>
            </label>
            <label className="anim-opts-row">
              <span>Repeat</span>
              <div className="anim-opts-control">
                <select
                  value={repeatChoice}
                  data-testid="anim-opt-repeat"
                  onChange={(e) => setRepeatChoice(e.target.value as RepeatChoice)}
                >
                  <option value="none">(None)</option>
                  <option value="2">2</option>
                  <option value="3">3</option>
                  <option value="4">4</option>
                  <option value="5">5</option>
                  <option value="10">10</option>
                  <option value="untilNextClick">Until Next Click</option>
                  <option value="untilEndOfSlide">Until End of Slide</option>
                </select>
              </div>
            </label>
            <label className="anim-opts-check">
              <input
                type="checkbox"
                checked={rewind}
                data-testid="anim-opt-rewind"
                onChange={(e) => setRewind(e.target.checked)}
              />
              <span>Rewind when done playing</span>
            </label>
          </div>
        )}

        {tab === 'text' && (
          <div className="anim-opts-panel" role="tabpanel">
            <label className="anim-opts-row">
              <span>Group text</span>
              <div className="anim-opts-control">
                <select
                  value={textSequence}
                  data-testid="anim-opt-text-sequence"
                  onChange={(e) => setTextSequence(e.target.value as AnimSequence)}
                >
                  <option value="asOne">As one object</option>
                  <option value="allAtOnce">All paragraphs at once</option>
                  <option value="byParagraph">By 1st level paragraphs</option>
                </select>
              </div>
            </label>
            <label className="anim-opts-row">
              <span>Animate text</span>
              <div className="anim-opts-control">
                <select
                  value={textAnimateBy}
                  onChange={(e) => setTextAnimateBy(e.target.value as AnimTextAnimateBy)}
                >
                  <option value="all">All at once</option>
                  <option value="byWord">By word</option>
                  <option value="byLetter">By letter</option>
                </select>
              </div>
            </label>
            {textAnimateBy !== 'all' && (
              <label className="anim-opts-row">
                <span>Stagger delay</span>
                <div className="anim-opts-control">
                  <input
                    type="number"
                    min={0}
                    max={100}
                    step={5}
                    value={textAnimateDelayPct}
                    onChange={(e) => setTextAnimateDelayPct(Number(e.target.value))}
                  />
                  <span className="anim-opts-unit">%</span>
                </div>
              </label>
            )}
          </div>
        )}

        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button
            type="button"
            className="primary"
            data-testid="anim-opt-save"
            onClick={handleSave}
          >
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
