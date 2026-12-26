/**
 * Animation pane (right side) — the current page's animation order list:
 * select, HTML5 drag-and-drop reorder, visual horizontal timeline bar with draggable
 * delay/duration edges and second ruler, delete, and Effect Options dialog.
 * The source of truth lives in the main process (the pptx <p:timing>); the list is owned by App
 * and written back wholesale (setAnimations overwrite-style); this only displays and sends back intents.
 */
import React, { useEffect, useRef, useState } from 'react'
import type { AnimEffectKind, AnimationItem } from '../../shared/ipc'
import { animGalleryLabel, motionPathLabel } from '../anim-gallery'
import { animPaneLines, movableAnimRows, pickAnimLine, type AnimLineOf } from '../animation-actions'
import { animClassOf, animGalleryKind } from '../animation-play'
import { useI18n, type StringKey } from '../i18n/locale'
import { IconSidebarCollapse } from './icons'
import { CollapseChevron, PresenceWrap, usePresenceValue } from './PresenceSlot'
import {
  AnimationEffectOptionsDialog,
  type AnimationEffectOptionsPatch,
  type AnimationItemWithOptions,
} from './AnimationEffectOptionsDialog'

// the pane's own names; every other effect goes by its gallery name
const EFFECT_KEY: Partial<Record<AnimEffectKind, StringKey>> = {
  appear: 'paneAnimEffAppear',
  fade: 'paneAnimEffFade',
  flyIn: 'paneAnimEffFlyIn',
  wipe: 'paneAnimEffWipe',
  wipeDown: 'paneAnimEffWipeDown',
  splitIn: 'paneAnimEffSplitIn',
  bounce: 'paneAnimEffBounce',
  flipIn: 'paneAnimEffFlipIn',
  pulse: 'paneAnimEffPulse',
  spin: 'paneAnimEffSpin',
  grow: 'paneAnimEffGrow',
  teeter: 'paneAnimEffTeeter',
  disappear: 'paneAnimEffDisappear',
  fadeOut: 'paneAnimEffFadeOut',
  flyOut: 'paneAnimEffFlyOut',
  wipeOut: 'paneAnimEffWipeOut',
  shrink: 'paneAnimEffShrink',
  motionPath: 'paneAnimEffMotionPath',
  mediaPlay: 'paneAnimEffMediaPlay',
  mediaPause: 'paneAnimEffMediaPause',
  mediaStop: 'paneAnimEffMediaStop',
}

const TRIGGER_GLYPH = { onClick: '🖱', withPrev: '⇉', afterPrev: '⏱' } as const
const TRIGGER_KEY = {
  onClick: 'paneAnimTrigOnClick',
  withPrev: 'paneAnimTrigWithPrev',
  afterPrev: 'paneAnimTrigAfterPrev',
} as const satisfies Record<string, StringKey>

// ── Visual timeline & drag-reorder pure math (exported for unit tests) ──

export interface TimelineBarLayout {
  startSec: number
  durationSec: number
  endSec: number
  leftPct: number
  widthPct: number
}

export interface TimelineLayout {
  totalSec: number
  ticks: number[]
  bars: TimelineBarLayout[]
}

const MIN_TIMELINE_SEC = 5

/**
 * Compute per-row visual timeline positions (in seconds and track percentages) plus the
 * second ruler ticks. Mirrors PowerPoint's click-group sequencing: `onClick` resets the
 * clock, `afterPrev` moves it to where everything before has ended, `withPrev` keeps it, and
 * each effect's delay counts from it.
 */
export function computeTimelineLayout(items: readonly AnimationItem[]): TimelineLayout {
  const raw: Array<{ startSec: number; durationSec: number; endSec: number }> = []
  let nodeStart = 0
  let allEnd = 0
  let maxEnd = 0

  for (const it of items) {
    const delaySec = Math.max(0, it.delayMs) / 1000
    const durSec = Math.max(0, it.durationMs) / 1000
    if (it.trigger === 'onClick' || raw.length === 0) {
      nodeStart = 0
      allEnd = 0
    } else if (it.trigger === 'afterPrev') nodeStart = allEnd
    const startSec = nodeStart + delaySec
    const visualDur = Math.max(durSec, 0.15)
    const endSec = startSec + durSec
    raw.push({ startSec, durationSec: durSec, endSec })
    allEnd = Math.max(allEnd, endSec)
    maxEnd = Math.max(maxEnd, startSec + visualDur)
  }

  const totalSec = Math.max(MIN_TIMELINE_SEC, Math.ceil(maxEnd + 0.5))
  const step = totalSec <= 8 ? 1 : totalSec <= 20 ? 2 : 5
  const ticks: number[] = []
  for (let s = 0; s <= totalSec; s += step) ticks.push(s)
  if (ticks[ticks.length - 1] !== totalSec) ticks.push(totalSec)

  const bars: TimelineBarLayout[] = raw.map((r) => {
    const leftPct = Math.max(0, Math.min(96, (r.startSec / totalSec) * 100))
    const visualDur = Math.max(r.durationSec, 0.15)
    const widthPct = Math.max(2.5, Math.min(100 - leftPct, (visualDur / totalSec) * 100))
    return {
      startSec: r.startSec,
      durationSec: r.durationSec,
      endSec: r.endSec,
      leftPct,
      widthPct,
    }
  })

  return { totalSec, ticks, bars }
}

/**
 * Compute updated `{ delayMs, durationMs }` when dragging the left edge (delay),
 * right edge (duration), or body (delay) of a timeline bar by `deltaPx`.
 * Snaps to 50 ms increments and clamps non-negative values.
 */
export function computeTimelineEdgeDrag(
  edge: 'left' | 'right' | 'body',
  initialDelayMs: number,
  initialDurationMs: number,
  deltaPx: number,
  trackWidthPx: number,
  totalSec: number,
): { delayMs: number; durationMs: number } {
  const safeWidth = Math.max(1, trackWidthPx)
  const deltaMsRaw = (deltaPx / safeWidth) * totalSec * 1000
  const snap50 = (ms: number) => Math.max(0, Math.round(ms / 50) * 50)

  if (edge === 'right') {
    return {
      delayMs: Math.max(0, Math.round(initialDelayMs)),
      durationMs: Math.max(100, snap50(initialDurationMs + deltaMsRaw)),
    }
  }
  if (edge === 'left') {
    const nextDelay = snap50(initialDelayMs + deltaMsRaw)
    const appliedDelta = nextDelay - initialDelayMs
    // Shifting the left edge moves start delay while keeping end time anchored if possible
    const nextDur = Math.max(100, snap50(initialDurationMs - appliedDelta))
    return { delayMs: nextDelay, durationMs: nextDur }
  }
  return {
    delayMs: snap50(initialDelayMs + deltaMsRaw),
    durationMs: Math.max(0, Math.round(initialDurationMs)),
  }
}

/** Compute the new index ordering after moving an item from `fromIdx` to `toIdx`. */
export function reorderAnimationList<T>(list: readonly T[], fromIdx: number, toIdx: number): T[] {
  if (
    fromIdx === toIdx ||
    fromIdx < 0 ||
    toIdx < 0 ||
    fromIdx >= list.length ||
    toIdx >= list.length
  ) {
    return [...list]
  }
  const next = [...list]
  const [moved] = next.splice(fromIdx, 1)
  next.splice(toIdx, 0, moved!)
  return next
}

interface Props {
  slideIndex: number
  items: AnimationItemWithOptions[]
  /** Pane selection (the timing controls bind to its last row) */
  selected: number[]
  onSelect: (rows: number[]) => void
  /** Move a row one position up/down; a row of the selection takes the selected rows along */
  onMove: (idx: number, dir: -1 | 1, lineOf: AnimLineOf) => void
  onDelete: (idx: number, lineOf: AnimLineOf) => void
  /** Play preview */
  onPreview: () => void
  onCollapse: () => void
  /** Optional drag-and-drop reorder callback (falls back to stepped onMove when omitted) */
  onReorder?: (fromIdx: number, toIdx: number) => void
  /** Optional timeline edge-drag timing callback */
  onTimingChange?: (idx: number, patch: { delayMs?: number; durationMs?: number }) => void
  /** Optional Effect Options dialog save callback */
  onEffectOptions?: (idx: number, patch: AnimationEffectOptionsPatch) => void
}

export function AnimationPane({
  slideIndex,
  items,
  selected,
  onSelect,
  onMove,
  onDelete,
  onPreview,
  onCollapse,
  onReorder,
  onTimingChange,
  onEffectOptions,
}: Props) {
  const { t } = useI18n()
  // Step numbering: onClick increments; withPrev/afterPrev share the previous entry's number (0 = auto-play)
  // an object's triggered effects count their own clicks, under that object's heading
  const stepNos: number[] = []
  const heads: boolean[] = []
  let no = 0
  items.forEach((it, i) => {
    const head = it.triggerId != null && it.triggerId !== items[i - 1]?.triggerId
    if (head) no = 0
    if (it.trigger === 'onClick' || head) no++
    stepNos.push(no)
    heads.push(head)
  })
  // PowerPoint lists an effect laid out by paragraph as one line until it is opened
  const [open, setOpen] = useState<ReadonlySet<string>>(new Set())
  const [dragFrom, setDragFrom] = useState<number | null>(null)
  const [dragOver, setDragOver] = useState<{ idx: number; pos: 'before' | 'after' } | null>(null)
  const [optionsRow, setOptionsRow] = useState<number | null>(null)
  const [ctxMenu, setCtxMenu] = useState<{ row: number; x: number; y: number } | null>(null)
  const ctxPresence = usePresenceValue(ctxMenu)
  const optionsPresence = usePresenceValue(
    optionsRow != null && items[optionsRow] ? { row: optionsRow, item: items[optionsRow]! } : null,
  )
  const [dragPreview, setDragPreview] = useState<{
    row: number
    delayMs: number
    durationMs: number
  } | null>(null)
  const dragPreviewRef = useRef(dragPreview)
  dragPreviewRef.current = dragPreview

  useEffect(() => {
    if (!ctxMenu) return
    const dismiss = () => setCtxMenu(null)
    window.addEventListener('pointerdown', dismiss)
    return () => window.removeEventListener('pointerdown', dismiss)
  }, [ctxMenu])

  const effectiveItems = dragPreview
    ? items.map((it, i) =>
        i === dragPreview.row
          ? { ...it, delayMs: dragPreview.delayMs, durationMs: dragPreview.durationMs }
          : it,
      )
    : items

  const timeline = computeTimelineLayout(effectiveItems)
  const lines = animPaneLines(effectiveItems, open)
  const collapsedGroups = animPaneLines(effectiveItems, new Set())
  const lineOf: AnimLineOf = (row) => lines.find((l) => row >= l.from && row <= l.to)
  const stuck = (i: number, dir: -1 | 1) =>
    movableAnimRows({ animations: items, selAnims: selected }, i, dir, lineOf).length === 0
  const toggle = (key: string) => {
    const next = new Set(open)
    if (!next.delete(key)) next.add(key)
    setOpen(next)
    // a folded effect is selected whole
    const line = animPaneLines(items, next).find((l) => l.key === key)
    if (line && line.to > line.from && selected.some((i) => i >= line.from && i <= line.to)) {
      onSelect(pickAnimLine(selected, line, {}))
    }
  }

  const labelForItem = (it: AnimationItem): string =>
    t(
      motionPathLabel(it) ??
        EFFECT_KEY[animGalleryKind(it)] ??
        animGalleryLabel(it.effect) ??
        'paneAnimEffMotionPath',
    )

  const handleDropReorder = (fromIdx: number, targetIdx: number) => {
    if (fromIdx === targetIdx || fromIdx < 0 || targetIdx < 0) return
    if (onReorder) {
      onReorder(fromIdx, targetIdx)
      return
    }
    // Fallback when caller has not wired onReorder: step via onMove
    const dir: -1 | 1 = targetIdx < fromIdx ? -1 : 1
    let cur = fromIdx
    while (cur !== targetIdx) {
      onMove(cur, dir, lineOf)
      cur += dir
    }
  }

  const startBarDrag = (e: React.PointerEvent, row: number, edge: 'left' | 'right' | 'body') => {
    e.stopPropagation()
    e.preventDefault()
    const track = (e.currentTarget as HTMLElement).closest(
      '.anim-timeline-track',
    ) as HTMLElement | null
    const trackWidth = track?.getBoundingClientRect().width || 160
    const startX = e.clientX
    const item = items[row]
    if (!item) return
    const initDelay = item.delayMs
    const initDur = item.durationMs
    const totalSec = timeline.totalSec

    const onMovePtr = (ev: PointerEvent) => {
      const next = computeTimelineEdgeDrag(
        edge,
        initDelay,
        initDur,
        ev.clientX - startX,
        trackWidth,
        totalSec,
      )
      setDragPreview({ row, delayMs: next.delayMs, durationMs: next.durationMs })
    }

    const onUpPtr = () => {
      window.removeEventListener('pointermove', onMovePtr)
      window.removeEventListener('pointerup', onUpPtr)
      const final = dragPreviewRef.current
      setDragPreview(null)
      if (final && final.row === row) {
        onTimingChange?.(row, { delayMs: final.delayMs, durationMs: final.durationMs })
      }
    }

    window.addEventListener('pointermove', onMovePtr)
    window.addEventListener('pointerup', onUpPtr)
  }

  const renderAnimRow = (
    i: number,
    line: { from: number; to: number; key?: string; open?: boolean },
  ) => {
    const it = effectiveItems[i]!
    const bar = timeline.bars[i]!
    const cls = animClassOf(it.effect)
    const folded = line.to > line.from
    const picked = selected.some((r) => r >= line.from && r <= line.to)
    const isOverBefore = dragOver?.idx === i && dragOver.pos === 'before'
    const isOverAfter = dragOver?.idx === i && dragOver.pos === 'after'
    return (
      <React.Fragment key={i}>
        {heads[i] && (
          <div className="anim-trigger-head">
            {t('ribbonAnimTriggerOf', { name: it.triggerName ?? '' })}
          </div>
        )}
        <div
          className={`anim-row anim-row-shell anim-${cls} ${picked ? 'selected' : ''} ${dragFrom === i ? 'dragging' : ''} ${isOverBefore ? 'drag-over-before' : ''} ${isOverAfter ? 'drag-over-after' : ''}`}
          data-anim-rows={line.to - line.from + 1}
          data-anim-index={i}
          draggable
          onDragStart={(e) => {
            setDragFrom(i)
            e.dataTransfer?.setData('text/plain', String(i))
            if (e.dataTransfer) e.dataTransfer.effectAllowed = 'move'
          }}
          onDragOver={(e) => {
            e.preventDefault()
            if (dragFrom == null || dragFrom === i) return
            const rect = (e.currentTarget as HTMLElement).getBoundingClientRect()
            const pos = e.clientY < rect.top + rect.height / 2 ? 'before' : 'after'
            setDragOver({ idx: i, pos })
          }}
          onDragLeave={() => {
            setDragOver((cur) => (cur?.idx === i ? null : cur))
          }}
          onDrop={(e) => {
            e.preventDefault()
            const fromRaw = dragFrom ?? Number(e.dataTransfer?.getData('text/plain') ?? NaN)
            setDragFrom(null)
            setDragOver(null)
            if (Number.isFinite(fromRaw) && fromRaw !== i) {
              handleDropReorder(fromRaw, i)
            }
          }}
          onDragEnd={() => {
            setDragFrom(null)
            setDragOver(null)
          }}
          onClick={(e) =>
            onSelect(
              pickAnimLine(selected, line, {
                range: e.shiftKey,
                toggle: e.metaKey || e.ctrlKey,
              }),
            )
          }
          onDoubleClick={() => setOptionsRow(i)}
          onContextMenu={(e) => {
            e.preventDefault()
            onSelect(pickAnimLine(selected, line, {}))
            setCtxMenu({ row: i, x: e.clientX, y: e.clientY })
          }}
          data-tip={`${t(TRIGGER_KEY[it.trigger])} · ${t('paneAnimSeconds', { sec: (it.durationMs / 1000).toFixed(2) })}${it.delayMs ? ` · ${t('paneAnimDelaySeconds', { sec: (it.delayMs / 1000).toFixed(2) })}` : ''}`}
        >
          <div className="anim-row-top">
            {line.key ? (
              <button
                className={`anim-row-twisty${line.open ? ' open' : ''}`}
                aria-expanded={!!line.open}
                aria-label={t(line.open ? 'paneAnimHideSteps' : 'paneAnimShowSteps')}
                onClick={(e) => {
                  e.stopPropagation()
                  toggle(line.key!)
                }}
              >
                <CollapseChevron size={10} />
              </button>
            ) : (
              <span className="anim-row-twisty" aria-hidden="true" />
            )}
            <span className="anim-row-no">{stepNos[i] || ''}</span>
            <span className="anim-row-trigger" data-tip={t(TRIGGER_KEY[it.trigger])}>
              {TRIGGER_GLYPH[it.trigger]}
            </span>
            <span className="anim-row-main">
              <span className="anim-row-effect">{labelForItem(it)}</span>
              <span className="anim-row-target">
                {it.targetName}
                {!folded &&
                  it.paragraph != null &&
                  ` · ${t('paneAnimParaN', { n: it.paragraph + 1 })}`}
              </span>
            </span>
            <span className="anim-row-actions" onClick={(e) => e.stopPropagation()}>
              <button
                data-testid={`anim-options-btn-${i}`}
                data-tip="Effect Options…"
                aria-label="Effect Options"
                onClick={() => setOptionsRow(i)}
              >
                ⋯
              </button>
              <button
                disabled={stuck(i, -1)}
                data-tip={t('paneMoveUp')}
                aria-label={t('paneMoveUp')}
                onClick={() => onMove(i, -1, lineOf)}
              >
                ▲
              </button>
              <button
                disabled={stuck(i, 1)}
                data-tip={t('paneMoveDown')}
                aria-label={t('paneMoveDown')}
                onClick={() => onMove(i, 1, lineOf)}
              >
                ▼
              </button>
              <button
                data-tip={t('paneAnimDelete')}
                aria-label={t('paneAnimDelete')}
                onClick={() => onDelete(i, lineOf)}
              >
                ✕
              </button>
            </span>
          </div>

          <div
            className="anim-timeline-track"
            data-testid={`anim-timeline-track-${i}`}
            onClick={(e) => e.stopPropagation()}
          >
            <div
              className={`anim-timeline-bar anim-bar-${cls}`}
              data-testid={`anim-timeline-bar-${i}`}
              style={{ left: `${bar.leftPct}%`, width: `${bar.widthPct}%` }}
              title={`${bar.startSec.toFixed(2)}s – ${bar.endSec.toFixed(2)}s`}
              onPointerDown={(e) => startBarDrag(e, i, 'body')}
            >
              <span
                className="anim-timeline-handle"
                data-timeline-handle="left"
                data-testid={`anim-timeline-left-${i}`}
                onPointerDown={(e) => startBarDrag(e, i, 'left')}
              />
              <span
                className="anim-timeline-handle"
                data-timeline-handle="right"
                data-testid={`anim-timeline-right-${i}`}
                onPointerDown={(e) => startBarDrag(e, i, 'right')}
              />
            </div>
          </div>
        </div>
      </React.Fragment>
    )
  }

  return (
    <aside
      className="comments-pane anim-pane"
      onKeyDown={(e) => {
        if ((e.key !== 'Delete' && e.key !== 'Backspace') || !selected.length) return
        // with the focus in the pane the key is the pane's, not the slide's
        e.preventDefault()
        e.stopPropagation()
        onDelete(selected[0]!, lineOf)
      }}
    >
      <div className="ai-panel-header">
        <span className="ai-panel-title">{t('paneAnimTitle', { n: slideIndex + 1 })}</span>
        <div className="ai-panel-header-actions">
          <button
            className="ai-header-btn"
            disabled={items.length === 0}
            onClick={onPreview}
            data-tip={t('paneAnimPreview')}
            aria-label={t('paneAnimPreview')}
          >
            ▶
          </button>
          <button
            className="ai-header-btn"
            onClick={onCollapse}
            data-tip={t('paneAnimCollapse')}
            aria-label={t('paneAnimCollapse')}
          >
            <IconSidebarCollapse size={15} />
          </button>
        </div>
      </div>

      {items.length > 0 && (
        <div className="anim-timeline-ruler" data-testid="anim-timeline-ruler" aria-hidden>
          {timeline.ticks.map((sec) => (
            <span key={sec}>{sec}s</span>
          ))}
        </div>
      )}

      <div className="comments-list" tabIndex={-1}>
        {items.length === 0 && (
          <div className="comments-empty">
            <p>{t('paneAnimEmpty')}</p>
            <p className="comments-empty-sub">{t('paneAnimEmptySub')}</p>
          </div>
        )}
        {collapsedGroups.map((group) => {
          if (!group.key || group.to === group.from) {
            return renderAnimRow(group.from, group)
          }
          const isOpen = open.has(group.key)
          const headLine = isOpen
            ? { from: group.from, to: group.from, key: group.key, open: true }
            : { from: group.from, to: group.to, key: group.key, open: false }
          const childIndices: number[] = []
          for (let k = group.from + 1; k <= group.to; k++) childIndices.push(k)
          return (
            <div key={group.key} className="anim-group">
              {renderAnimRow(group.from, headLine)}
              <div
                className="anim-group-children ui-motion-collapse"
                data-open={isOpen ? 'true' : 'false'}
                aria-hidden={!isOpen || undefined}
                inert={!isOpen ? true : undefined}
              >
                <div className="ui-motion-collapse-inner">
                  {childIndices.map((idx) => renderAnimRow(idx, { from: idx, to: idx }))}
                </div>
              </div>
            </div>
          )
        })}
      </div>

      {ctxPresence.present &&
        ctxPresence.value &&
        (() => {
          const menu = ctxPresence.value
          const left = Math.max(8, Math.min(menu.x, window.innerWidth - 180))
          const top = Math.max(8, Math.min(menu.y, window.innerHeight - 160))
          const origin = `${top < menu.y - 8 ? 'bottom' : 'top'}-${left < menu.x - 8 ? 'right' : 'left'}`
          return (
            <div
              className="anim-row-context"
              data-testid="anim-row-context"
              data-origin={origin}
              data-state={ctxPresence.dataState}
              aria-hidden={ctxPresence.closing || undefined}
              style={{ left, top }}
              onPointerDown={(e) => e.stopPropagation()}
            >
              <button
                type="button"
                data-testid="anim-ctx-effect-options"
                onClick={() => {
                  const r = menu.row
                  setCtxMenu(null)
                  setOptionsRow(r)
                }}
              >
                Effect Options…
              </button>
              <button
                type="button"
                onClick={() => {
                  const r = menu.row
                  setCtxMenu(null)
                  onDelete(r, lineOf)
                }}
              >
                {t('paneAnimDelete')}
              </button>
            </div>
          )
        })()}

      <PresenceWrap
        open={optionsRow != null && !!items[optionsRow]}
        className="slides-modal-presence"
      >
        {optionsPresence.value && (
          <AnimationEffectOptionsDialog
            item={optionsPresence.value.item}
            effectLabel={labelForItem(optionsPresence.value.item)}
            onSave={(patch) => {
              const r = optionsPresence.value!.row
              setOptionsRow(null)
              onEffectOptions?.(r, patch)
            }}
            onClose={() => setOptionsRow(null)}
          />
        )}
      </PresenceWrap>
    </aside>
  )
}
