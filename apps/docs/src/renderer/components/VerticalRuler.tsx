import { useRef, useState } from 'react'
import type { MouseEvent as ReactMouseEvent, KeyboardEvent as ReactKeyboardEvent } from 'react'
import type { Editor } from '@tiptap/core'
import type { SectionSettings } from '@mifolio/docx-engine'
import { t } from '../i18n/locale'
import { useMeasurement } from '../use-measurement'
import { GAP_BAND, HIDE_WS_GAP_BAND, PAGE_TURN_SEL } from '../editor/pagination-gaps'
import { useRulerFollow } from './ruler-follow'
import {
  INDENT_SNAP_TWIPS,
  MAX_RULER_INCHES,
  MIN_BODY_TWIPS,
  buildRulerAltSegments,
  clampMarginDrag,
  rulerTicks,
  snapIndentTwips,
  type RulerAltSegment,
} from './Ruler'

const twipsToPx = (twips: number) => (twips / 1440) * 96

/** strip width, CSS px before zoom */
export const VRULER_WIDTH = 20

/** the strip with its 2px gutters: it scales with the document zoom, as the scale inside does */
export const VRULER_BAR_UNIT = VRULER_WIDTH + 4
export const vrulerBarWidth = (zoom: number): number => Math.ceil(VRULER_BAR_UNIT * zoom)

export interface VerticalRulerDims {
  pageHeight: number
  /** magnitudes in twips; a negative w:top/w:bottom (Word's "exact" margin) keeps its sign on write-back */
  marginTop: number
  marginBottom: number
  topSign: 1 | -1
  bottomSign: 1 | -1
}

/** Section geometry arrives from the file: coerce to finite, in-range dims. */
export function verticalRulerDims(section: SectionSettings): VerticalRulerDims {
  const finite = (v: unknown, fallback: number): number =>
    typeof v === 'number' && Number.isFinite(v) ? v : fallback
  const pageHeight = Math.min(
    Math.max(finite(section.pageHeight, 15840), 0),
    MAX_RULER_INCHES * 1440,
  )
  const top = finite(section.marginTop, 1440)
  const bottom = finite(section.marginBottom, 1440)
  return {
    pageHeight,
    marginTop: Math.min(Math.abs(top), pageHeight),
    marginBottom: Math.min(Math.abs(bottom), pageHeight),
    topSign: top < 0 ? -1 : 1,
    bottomSign: bottom < 0 ? -1 : 1,
  }
}

/** Margin drag target for the top or bottom edge, keeping MIN_BODY_TWIPS of body. */
export function clampVerticalMarginDrag(
  side: 'top' | 'bottom',
  abs: number,
  dims: Pick<VerticalRulerDims, 'pageHeight' | 'marginTop' | 'marginBottom'>,
): number {
  return clampMarginDrag(side === 'top' ? 'left' : 'right', abs, {
    pageWidth: dims.pageHeight,
    marginLeft: dims.marginTop,
    marginRight: dims.marginBottom,
  })
}

/**
 * Paper tops on screen, page by page, from the canvas DOM: the first page
 * starts at the editor's top edge, every later one a gray band below the
 * bottom margin of the page-turn gap that opens it. Screen px.
 */
export function pageTopsOnScreen(
  pmTop: number,
  gaps: readonly { top: number; marginBottomPx: number; bandPx?: number }[],
  factor: number,
): number[] {
  const tops = [pmTop]
  for (const g of gaps) tops.push(g.top + (g.marginBottomPx + (g.bandPx ?? GAP_BAND)) * factor)
  return tops.sort((a, b) => a - b)
}

/** index of the page whose paper starts at or above `y` (the caret's line top) */
export function pageIndexAt(tops: readonly number[], y: number): number {
  let idx = 0
  for (let i = 0; i < tops.length; i++) if (tops[i]! <= y + 0.5) idx = i
  return idx
}

/**
 * The page the vertical ruler measures: the caret's page while any of it is in
 * view (Word's ruler follows the insertion point), else the page a third of
 * the way down the view, so the scale never scrolls away with the caret.
 */
export function rulerPageIndex(
  tops: readonly number[],
  caretY: number,
  viewTop: number,
  viewBottom: number,
): number {
  const caret = pageIndexAt(tops, caretY)
  const next = tops[caret + 1] ?? Infinity
  if (tops[caret]! < viewBottom && next > viewTop) return caret
  return pageIndexAt(tops, viewTop + (viewBottom - viewTop) / 3)
}

/**
 * Visible body height (unzoomed px) of the active page when white space is
 * hidden: every page before the last ends at the seam below it (not the full
 * page body height), matching Word's clipped vertical ruler. Returns null for
 * the last page.
 */
export function hiddenRulerBodyHeight(
  tops: readonly number[],
  pageIdx: number,
  zoom: number,
  bandPx = HIDE_WS_GAP_BAND,
): number | null {
  const cur = tops[pageIdx]
  const next = tops[pageIdx + 1]
  if (cur === undefined || next === undefined || !(zoom > 0)) return null
  return Math.max(0, (next - cur) / zoom - bandPx)
}

interface RulerPagePos {
  top: number
  /** unzoomed visible body height on a shortened hidden-whitespace page, else null */
  maxBodyH: number | null
}

/**
 * Top of the caret's page relative to the ruler's bar, in the bar's zoomed
 * coordinates (screen px / zoom), or null before the editor is laid out.
 */
function measurePageTop(
  bar: HTMLElement,
  editor: Editor | null,
  zoom: number,
  bodyTops: boolean,
): RulerPagePos | null {
  if (!editor || editor.isDestroyed) return null
  const pm = editor.view.dom as HTMLElement
  if (!pm.isConnected) return null
  const barRect = bar.getBoundingClientRect()
  const pmRect = pm.getBoundingClientRect()
  const gaps = Array.from(pm.querySelectorAll<HTMLElement>(PAGE_TURN_SEL)).map((g) => ({
    top: g.getBoundingClientRect().top,
    marginBottomPx: Number.parseFloat(g.style.getPropertyValue('--gap-mb')) || 0,
    bandPx: Number.parseFloat(g.style.getPropertyValue('--gap-band')) || GAP_BAND,
  }))
  const tops = pageTopsOnScreen(pmRect.top, gaps, zoom)
  // with white space hidden every other entry is a body top, so page 1 is too
  if (bodyTops) tops[0] = pmRect.top + (parseFloat(getComputedStyle(pm).paddingTop) || 0) * zoom
  let caretY = pmRect.top
  try {
    caretY = editor.view.coordsAtPos(editor.state.selection.head).top
  } catch {
    /* position not laid out yet: stay on the first page */
  }
  const idx = rulerPageIndex(tops, caretY, barRect.top, barRect.bottom)
  return {
    top: (tops[idx]! - barRect.top) / zoom,
    maxBodyH: bodyTops ? hiddenRulerBodyHeight(tops, idx, zoom) : null,
  }
}

/** a dotted line across the window at the dragged margin */
function dragGuide(rulerRect: DOMRect) {
  const el = document.createElement('div')
  el.className = 'ruler-drag-guide ruler-drag-guide-h'
  el.style.left = `${rulerRect.right}px`
  el.style.width = `${Math.max(0, window.innerWidth - rulerRect.right)}px`
  document.body.appendChild(el)
  return {
    moveTo(clientY: number) {
      el.style.top = `${clientY}px`
    },
    remove() {
      el.remove()
    },
  }
}

/**
 * Word's vertical ruler: a fixed strip at the left of the document view whose
 * scale lines up with the page the caret is on, numbered from the top margin
 * outward, with gray top/bottom margin zones whose edges drag to set the
 * section's top and bottom margins. The scale follows the zoom; the strip
 * stays put while the pages scroll.
 */
export function VerticalRuler({
  section,
  editor,
  zoom = 1,
  top = 0,
  hideWhitespace = false,
  onMarginsChange,
  onOpenPageSetup,
}: {
  section: SectionSettings
  editor: Editor | null
  /** document zoom factor (1 = 100%) */
  zoom?: number
  /** where the strip starts in the document area (below the horizontal ruler), px */
  top?: number
  /** true when Print Layout hides top/bottom page white space */
  hideWhitespace?: boolean
  onMarginsChange?: (margins: { top: number; bottom: number }) => void
  /** Called when the user double-clicks the gray top or bottom margin zone. */
  onOpenPageSetup?: () => void
}) {
  const dims = verticalRulerDims(section)
  const measure = useMeasurement()
  const height = twipsToPx(dims.pageHeight)
  const marginTop = twipsToPx(dims.marginTop)
  const marginBottom = twipsToPx(dims.marginBottom)
  const barRef = useRef<HTMLDivElement>(null)
  const [pagePos, setPagePos] = useState<RulerPagePos | null>(null)
  const [altSegments, setAltSegments] = useState<RulerAltSegment[] | null>(null)
  useRulerFollow(editor, () => {
    const bar = barRef.current
    if (!bar) return
    const next = measurePageTop(bar, editor, zoom, hideWhitespace)
    setPagePos((prev) =>
      prev !== null &&
      next !== null &&
      Math.abs(prev.top - next.top) < 0.25 &&
      (prev.maxBodyH === next.maxBodyH ||
        (prev.maxBodyH !== null &&
          next.maxBodyH !== null &&
          Math.abs(prev.maxBodyH - next.maxBodyH) < 0.25))
        ? prev
        : next,
    )
  })

  const ticks = rulerTicks(dims.pageHeight, dims.marginTop, measure.unit)

  const zoneRefs = useRef<{ top: HTMLElement | null; bottom: HTMLElement | null }>({
    top: null,
    bottom: null,
  })
  const marginAbs = (side: 'top' | 'bottom', value: number) =>
    side === 'top' ? value : dims.pageHeight - value
  const commit = (side: 'top' | 'bottom', m: number) =>
    onMarginsChange?.({
      top: (side === 'top' ? m : dims.marginTop) * dims.topSign,
      bottom: (side === 'bottom' ? m : dims.marginBottom) * dims.bottomSign,
    })

  const handleMarginMouseDown = (e: ReactMouseEvent<HTMLElement>, side: 'top' | 'bottom') => {
    if (!onMarginsChange) return
    e.stopPropagation()
    e.preventDefault()
    const ruler = e.currentTarget.closest('.vruler') as HTMLElement
    const rect = ruler.getBoundingClientRect()
    if (!(rect.height > 0)) return
    const twipsPerPx = dims.pageHeight / rect.height
    const orig = side === 'top' ? dims.marginTop : dims.marginBottom
    const origAbs = marginAbs(side, orig)
    const startY = e.clientY
    let lastClientY = startY
    const guide = dragGuide(rect)
    // a plain click leaves an off-grid margin alone: only a moved pointer snaps
    const absAt = (clientY: number, altKey: boolean) =>
      clientY === startY
        ? origAbs
        : snapIndentTwips(origAbs + (clientY - startY) * twipsPerPx, !altKey)
    const preview = (m: number) => {
      const zone = zoneRefs.current[side]
      if (!zone) return
      if (side === 'top') zone.style.height = `${twipsToPx(m)}px`
      else {
        zone.style.top = `${height - twipsToPx(m)}px`
        zone.style.height = `${twipsToPx(m)}px`
      }
    }
    const updateAlt = (m: number, showAlt: boolean) => {
      if (!showAlt) {
        setAltSegments(null)
        return
      }
      const topM = side === 'top' ? m : dims.marginTop
      const botM = side === 'bottom' ? m : dims.marginBottom
      setAltSegments(
        buildRulerAltSegments([0, topM, dims.pageHeight - botM, dims.pageHeight], measure.format),
      )
    }
    const onMouseMove = (ev: MouseEvent) => {
      lastClientY = ev.clientY
      const m = clampVerticalMarginDrag(side, absAt(ev.clientY, ev.altKey), dims)
      preview(m)
      guide.moveTo(rect.top + marginAbs(side, m) / twipsPerPx)
      updateAlt(m, ev.altKey)
    }
    const onKeyToggle = (ev: KeyboardEvent) => {
      if (ev.key !== 'Alt') return
      const m = clampVerticalMarginDrag(side, absAt(lastClientY, ev.altKey), dims)
      preview(m)
      guide.moveTo(rect.top + marginAbs(side, m) / twipsPerPx)
      updateAlt(m, ev.altKey)
    }
    const onMouseUp = (ev: MouseEvent) => {
      document.removeEventListener('mousemove', onMouseMove)
      document.removeEventListener('mouseup', onMouseUp)
      window.removeEventListener('keydown', onKeyToggle)
      window.removeEventListener('keyup', onKeyToggle)
      guide.remove()
      setAltSegments(null)
      const m = clampVerticalMarginDrag(side, absAt(ev.clientY, ev.altKey), dims)
      if (m !== orig) commit(side, m)
      else preview(orig)
    }
    guide.moveTo(rect.top + origAbs / twipsPerPx)
    if (e.altKey) updateAlt(orig, true)
    document.addEventListener('mousemove', onMouseMove)
    document.addEventListener('mouseup', onMouseUp)
    window.addEventListener('keydown', onKeyToggle)
    window.addEventListener('keyup', onKeyToggle)
  }

  const handleMarginKeyDown = (e: ReactKeyboardEvent<HTMLElement>, side: 'top' | 'bottom') => {
    if (!onMarginsChange || (e.key !== 'ArrowUp' && e.key !== 'ArrowDown')) return
    e.preventDefault()
    const orig = side === 'top' ? dims.marginTop : dims.marginBottom
    const delta = (e.key === 'ArrowDown' ? 1 : -1) * (e.shiftKey ? 720 : INDENT_SNAP_TWIPS)
    const m = clampVerticalMarginDrag(side, snapIndentTwips(marginAbs(side, orig) + delta), dims)
    if (m !== orig) commit(side, m)
  }

  const marginHandle = (side: 'top' | 'bottom') => (
    <span
      className="vruler-margin-handle"
      data-side={side}
      style={{ top: side === 'top' ? marginTop : height - marginBottom }}
      role="slider"
      aria-orientation="vertical"
      tabIndex={0}
      aria-label={t(side === 'top' ? 'appRulerTopMargin' : 'appRulerBottomMargin')}
      data-tip={`${t(side === 'top' ? 'appRulerTopMargin' : 'appRulerBottomMargin')}: ${measure.format(
        side === 'top' ? dims.marginTop : dims.marginBottom,
      )}`}
      aria-valuemin={0}
      aria-valuemax={dims.pageHeight - MIN_BODY_TWIPS}
      aria-valuenow={side === 'top' ? dims.marginTop : dims.marginBottom}
      aria-valuetext={measure.format(side === 'top' ? dims.marginTop : dims.marginBottom)}
      onMouseDown={(e) => handleMarginMouseDown(e, side)}
      onKeyDown={(e) => handleMarginKeyDown(e, side)}
    />
  )

  return (
    <div className="vruler-bar" ref={barRef} style={{ top, width: vrulerBarWidth(zoom) }}>
      <div className="vruler-zoom" style={{ zoom }}>
        {pagePos !== null && (
          <div
            className="vruler"
            role="group"
            aria-label={t('appRulerVertical')}
            style={{
              top: hideWhitespace ? pagePos.top - marginTop : pagePos.top,
              height,
              ...(hideWhitespace
                ? {
                    clipPath: `inset(${marginTop}px 0 ${
                      pagePos.maxBodyH !== null
                        ? Math.max(marginBottom, height - marginTop - pagePos.maxBodyH)
                        : marginBottom
                    }px 0)`,
                  }
                : {}),
            }}
          >
            <div
              className="vruler-zone"
              ref={(el) => {
                zoneRefs.current.top = el
              }}
              style={{ top: 0, height: marginTop }}
              onDoubleClick={(e) => {
                e.stopPropagation()
                onOpenPageSetup?.()
              }}
            />
            <div
              className="vruler-zone"
              ref={(el) => {
                zoneRefs.current.bottom = el
              }}
              style={{ top: height - marginBottom, height: marginBottom }}
              onDoubleClick={(e) => {
                e.stopPropagation()
                onOpenPageSetup?.()
              }}
            />
            {ticks.map((tk) =>
              tk.kind === 'num' ? (
                <span key={tk.pos} className="vruler-num" style={{ top: twipsToPx(tk.pos) }}>
                  {tk.label}
                </span>
              ) : (
                <span
                  key={tk.pos}
                  className={tk.kind === 'mid' ? 'vruler-tick vruler-tick-mid' : 'vruler-tick'}
                  style={{ top: twipsToPx(tk.pos) }}
                />
              ),
            )}
            {altSegments && altSegments.length > 0 && (
              <div
                className="vruler-alt-readout"
                data-testid="vruler-alt-readout"
                aria-live="polite"
              >
                {altSegments.map((seg, i) => (
                  <span
                    key={i}
                    className="vruler-alt-seg"
                    style={{
                      top: Math.max(0, twipsToPx(seg.leftTwips)),
                      height: Math.max(0, twipsToPx(seg.widthTwips)),
                    }}
                  >
                    {seg.label}
                  </span>
                ))}
              </div>
            )}
            {onMarginsChange && marginHandle('top')}
            {onMarginsChange && marginHandle('bottom')}
          </div>
        )}
      </div>
    </div>
  )
}
