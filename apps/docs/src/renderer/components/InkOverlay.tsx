import { useCallback, useEffect, useRef, useState } from 'react'
import type { PointerEvent as ReactPointerEvent } from 'react'
import {
  isPenKind,
  nextInkId,
  strokeHitTest,
  strokeLayers,
  strokePathD,
  type InkAnnotation,
  type InkPoint,
  type InkStroke,
  type InkTool,
} from '../editor/ink'

/**
 * Transparent drawing layer covering the page (pen/highlighter/eraser). Lives inside
 * .page-wrap, which is inside the zoomed .doc-zoom container — pointer
 * coordinates are divided by the zoom factor so stroke geometry is stored at
 * 100% zoom, matching the engine's EMU offsets on save.
 *
 * Supports stylus pressure sensitivity (smoothed per-segment variable stroke
 * widths for pointerType === 'pen') and palm rejection (ignoring 'touch' input
 * when palm rejection is enabled or once a stylus/pen has been detected).
 *
 * Finished strokes are anchored to the nearest body paragraph (data-idx) and
 * stored relative to its top-left corner, so they follow the paragraph when
 * content above reflows.
 */

export interface InkOverlayProps {
  tool: InkTool
  /** hex without '#' */
  color: string
  width: number
  zoom: number
  annotations: InkAnnotation[]
  onAdd: (annotation: InkAnnotation) => void
  onRemove: (ids: string[]) => void
  /** Explicitly reject touch input so palm rests and finger scrolling never draw ink. */
  palmRejection?: boolean
}

/** overlay-relative top-left of every anchored paragraph, at 100% zoom */
type AnchorPositions = Map<number, InkPoint>

const ERASER_RADIUS = 6
const DEFAULT_PRESSURE = 0.5
const MIN_PEN_PRESSURE = 0.05
const MAX_PEN_PRESSURE = 1.0
const MIN_WIDTH_SCALE = 0.35
const MAX_WIDTH_SCALE = 1.75
const PRESSURE_SMOOTHING_ALPHA = 0.35

export interface PressureSegment {
  d: string
  width: number
}

/**
 * Determine whether a pointer event should be ignored by the ink overlay.
 * Touch events are ignored whenever palm rejection is enabled or a stylus has
 * been used in the current session, allowing palm rests and finger scrolling
 * without stray ink marks.
 */
export function shouldRejectInkPointer(
  pointerType: string,
  palmRejection: boolean,
  stylusDetected: boolean,
): boolean {
  return pointerType === 'touch' && (palmRejection || stylusDetected)
}

/** Normalize raw PointerEvent.pressure for a given pointerType. */
export function normalizePenPressure(pressure: number, pointerType: string): number {
  if (pointerType !== 'pen') return DEFAULT_PRESSURE
  if (!Number.isFinite(pressure) || pressure <= 0) return DEFAULT_PRESSURE
  return Math.max(MIN_PEN_PRESSURE, Math.min(MAX_PEN_PRESSURE, pressure))
}

/** Map normalized pen pressure [0..1] to an expressive stroke width around `baseWidth`. */
export function pressureToStrokeWidth(
  baseWidth: number,
  pressure: number,
  pointerType: string,
): number {
  if (pointerType !== 'pen') return baseWidth
  const clamped = normalizePenPressure(pressure, 'pen')
  const scale = MIN_WIDTH_SCALE + (MAX_WIDTH_SCALE - MIN_WIDTH_SCALE) * clamped
  return Math.round(baseWidth * scale * 100) / 100
}

/** Exponential moving average smoothing for raw digitizer pressure samples. */
export function smoothPenPressures(
  raw: readonly number[],
  alpha = PRESSURE_SMOOTHING_ALPHA,
): number[] {
  if (raw.length === 0) return []
  const out: number[] = [raw[0]!]
  for (let i = 1; i < raw.length; i++) {
    const prev = out[i - 1]!
    out.push(prev + alpha * (raw[i]! - prev))
  }
  return out
}

/**
 * Build per-segment variable-width SVG path data from points and smoothed pen
 * pressures so stylus strokes render with natural pressure tapering.
 */
export function buildPressureSegments(
  points: readonly InkPoint[],
  pressures: readonly number[],
  baseWidth: number,
): PressureSegment[] {
  if (points.length === 0) return []
  const smoothed = smoothPenPressures(pressures)
  if (points.length === 1) {
    const p = points[0]!
    const w = pressureToStrokeWidth(baseWidth, smoothed[0] ?? DEFAULT_PRESSURE, 'pen')
    return [{ d: `M ${p.x} ${p.y} L ${p.x + 0.01} ${p.y}`, width: w }]
  }
  const segments: PressureSegment[] = []
  for (let i = 1; i < points.length; i++) {
    const a = points[i - 1]!
    const b = points[i]!
    const pa = smoothed[i - 1] ?? DEFAULT_PRESSURE
    const pb = smoothed[i] ?? pa
    const midPressure = (pa + pb) / 2
    segments.push({
      d: `M ${a.x} ${a.y} L ${b.x} ${b.y}`,
      width: pressureToStrokeWidth(baseWidth, midPressure, 'pen'),
    })
  }
  return segments
}

function measureAnchors(overlay: HTMLElement, zoomFactor: number): AnchorPositions {
  const positions: AnchorPositions = new Map()
  const base = overlay.getBoundingClientRect()
  const blocks = overlay.parentElement?.querySelectorAll<HTMLElement>('.ProseMirror > [data-idx]')
  for (const el of blocks ? Array.from(blocks) : []) {
    const idx = parseInt(el.dataset.idx ?? '', 10)
    if (!Number.isFinite(idx)) continue
    const rect = el.getBoundingClientRect()
    positions.set(idx, {
      x: (rect.left - base.left) / zoomFactor,
      y: (rect.top - base.top) / zoomFactor,
    })
  }
  return positions
}

/** anchor for a stroke: the paragraph whose top is closest above its first point */
function pickAnchor(positions: AnchorPositions, start: InkPoint): number | null {
  let best: number | null = null
  let bestTop = -Infinity
  for (const [idx, pos] of positions) {
    if (pos.y <= start.y && pos.y > bestTop) {
      bestTop = pos.y
      best = idx
    }
  }
  if (best !== null) return best
  // stroke above every paragraph: fall back to the topmost one
  let top = Infinity
  for (const [idx, pos] of positions) {
    if (pos.y < top) {
      top = pos.y
      best = idx
    }
  }
  return best
}

export function InkOverlay({
  tool,
  color,
  width,
  zoom,
  annotations,
  onAdd,
  onRemove,
  palmRejection = false,
}: InkOverlayProps) {
  const overlayRef = useRef<HTMLDivElement>(null)
  const [anchors, setAnchors] = useState<AnchorPositions>(new Map())
  const [livePoints, setLivePoints] = useState<InkPoint[] | null>(null)
  const [livePressures, setLivePressures] = useState<number[] | null>(null)
  const [livePointerType, setLivePointerType] = useState<string>('mouse')

  const drawingRef = useRef<InkPoint[] | null>(null)
  const pressuresRef = useRef<number[] | null>(null)
  const activePointerIdRef = useRef<number | null>(null)
  const activePointerTypeRef = useRef<string>('mouse')
  const stylusDetectedRef = useRef(false)
  const erasedRef = useRef<Set<string>>(new Set())
  // Retain per-point pen pressures for finished strokes drawn during this session
  const pressuresByAnnIdRef = useRef<Map<string, number[]>>(new Map())

  const zoomFactor = zoom / 100
  const drawing = isPenKind(tool)

  const remeasure = useCallback(() => {
    const overlay = overlayRef.current
    if (overlay) setAnchors(measureAnchors(overlay, zoomFactor))
  }, [zoomFactor])

  // paragraph positions shift on every edit/zoom/resize; observe the page and
  // re-measure so anchored strokes stay glued to their paragraphs
  useEffect(() => {
    remeasure()
    const page = overlayRef.current?.parentElement
    if (!page) return
    const observer = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(remeasure) : null
    observer?.observe(page)
    const mutations = new MutationObserver(remeasure)
    mutations.observe(page, { childList: true, subtree: true, characterData: true })
    return () => {
      observer?.disconnect()
      mutations.disconnect()
    }
  }, [remeasure, annotations])

  // Prune pressure cache entries for annotations that have been erased
  useEffect(() => {
    const liveIds = new Set(annotations.map((ann) => ann.id))
    for (const key of pressuresByAnnIdRef.current.keys()) {
      if (!liveIds.has(key)) pressuresByAnnIdRef.current.delete(key)
    }
  }, [annotations])

  const localPoint = (e: ReactPointerEvent): InkPoint => {
    const rect = overlayRef.current!.getBoundingClientRect()
    return { x: (e.clientX - rect.left) / zoomFactor, y: (e.clientY - rect.top) / zoomFactor }
  }

  const eraseAt = useCallback(
    (point: InkPoint) => {
      const hits: string[] = []
      for (const ann of annotations) {
        if (erasedRef.current.has(ann.id)) continue
        const pos = anchors.get(ann.anchorIndex)
        if (!pos) continue
        const rel = { x: point.x - pos.x, y: point.y - pos.y }
        if (ann.stroke) {
          if (strokeHitTest(ann.stroke, rel, ERASER_RADIUS)) hits.push(ann.id)
        } else if (ann.image) {
          const { offsetXPx: x, offsetYPx: y, widthPx: w, heightPx: h } = ann.image
          if (rel.x >= x && rel.x <= x + w && rel.y >= y && rel.y <= y + h) hits.push(ann.id)
        }
      }
      if (hits.length > 0) {
        for (const id of hits) erasedRef.current.add(id)
        onRemove(hits)
      }
    },
    [annotations, anchors, onRemove],
  )

  const onPointerDown = (e: ReactPointerEvent) => {
    if (tool === 'select' || e.button !== 0) return

    const pointerType = e.pointerType || 'mouse'
    if (pointerType === 'pen') {
      stylusDetectedRef.current = true
    }

    // Palm rejection: ignore touch strokes when palm rejection is enabled or a stylus has been used
    if (shouldRejectInkPointer(pointerType, palmRejection, stylusDetectedRef.current)) {
      return
    }

    // Ignore secondary concurrent pointers while a stroke is already in progress
    if (activePointerIdRef.current !== null && activePointerIdRef.current !== e.pointerId) {
      return
    }

    e.preventDefault()
    ;(e.target as HTMLElement).setPointerCapture?.(e.pointerId)
    activePointerIdRef.current = e.pointerId
    activePointerTypeRef.current = pointerType

    const point = localPoint(e)
    if (tool === 'eraser') {
      erasedRef.current = new Set()
      drawingRef.current = [] // non-null marks "eraser drag active"
      pressuresRef.current = null
      eraseAt(point)
      return
    }

    const p = normalizePenPressure(e.pressure, pointerType)
    drawingRef.current = [point]
    pressuresRef.current = [p]
    setLivePointerType(pointerType)
    setLivePoints([point])
    setLivePressures([p])
  }

  const onPointerMove = (e: ReactPointerEvent) => {
    if (!drawingRef.current) return
    if (activePointerIdRef.current !== null && e.pointerId !== activePointerIdRef.current) return

    const pointerType = e.pointerType || activePointerTypeRef.current
    if (shouldRejectInkPointer(pointerType, palmRejection, stylusDetectedRef.current)) {
      return
    }

    const point = localPoint(e)
    if (tool === 'eraser') {
      eraseAt(point)
      return
    }
    const points = drawingRef.current
    const last = points[points.length - 1]!
    if (Math.hypot(point.x - last.x, point.y - last.y) < 0.8) return
    points.push(point)
    const p = normalizePenPressure(e.pressure, pointerType)
    const pressures = pressuresRef.current ?? []
    pressures.push(p)
    pressuresRef.current = pressures
    setLivePoints([...points])
    setLivePressures([...pressures])
  }

  const onPointerUp = (e: ReactPointerEvent) => {
    if (activePointerIdRef.current !== null && e.pointerId !== activePointerIdRef.current) return
    activePointerIdRef.current = null
    const pointerType = activePointerTypeRef.current
    const points = drawingRef.current
    const pressures = pressuresRef.current
    drawingRef.current = null
    pressuresRef.current = null
    if (!isPenKind(tool)) return
    setLivePoints(null)
    setLivePressures(null)
    if (!points || points.length === 0) return
    const anchorIndex = pickAnchor(anchors, points[0]!)
    if (anchorIndex === null) return
    const pos = anchors.get(anchorIndex)!
    const id = nextInkId()
    const smoothedPressures =
      pointerType === 'pen' && pressures && pressures.length === points.length
        ? smoothPenPressures(pressures)
        : null
    if (smoothedPressures) {
      pressuresByAnnIdRef.current.set(id, smoothedPressures)
    }
    const avgWidth = smoothedPressures
      ? pressureToStrokeWidth(
          width,
          smoothedPressures.reduce((sum, v) => sum + v, 0) / smoothedPressures.length,
          'pen',
        )
      : width
    const stroke: InkStroke = {
      tool,
      color,
      width: avgWidth,
      points: points.map((p) => ({ x: p.x - pos.x, y: p.y - pos.y })),
    }
    onAdd({ id, anchorIndex, stroke })
  }

  const strokePaths = (
    s: InkStroke,
    key: string,
    transform?: string,
    penPressures?: readonly number[] | null,
    baseWidthOverride?: number,
  ) => {
    const layers = strokeLayers(s)
    // Variable-width per-segment rendering for pressure-sensitive stylus strokes
    if (penPressures && penPressures.length === s.points.length && s.tool !== 'highlighter') {
      return layers.flatMap((layer, layerIdx) => {
        const layerBaseWidth =
          baseWidthOverride !== undefined && s.width > 0
            ? (layer.width / s.width) * baseWidthOverride
            : layer.width
        const segments = buildPressureSegments(layer.points, penPressures, layerBaseWidth)
        return segments.map((seg, segIdx) => (
          <path
            key={`${key}:${layerIdx}:${segIdx}`}
            d={seg.d}
            transform={transform}
            stroke={`#${s.color}`}
            strokeWidth={seg.width}
            strokeOpacity={layer.alpha}
            fill="none"
            strokeLinecap="round"
            strokeLinejoin="round"
            data-pressure-segment="1"
          />
        ))
      })
    }
    return layers.map((layer, i) => (
      <path
        key={`${key}:${i}`}
        d={strokePathD(layer.points)}
        transform={transform}
        stroke={`#${s.color}`}
        strokeWidth={layer.width}
        strokeOpacity={layer.alpha}
        fill="none"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    ))
  }

  return (
    <div
      ref={overlayRef}
      className={`ink-overlay ${tool !== 'select' ? `ink-active ink-tool-${tool}` : ''}`}
      data-palm-rejection={palmRejection || stylusDetectedRef.current ? 'on' : 'off'}
      onPointerDown={onPointerDown}
      onPointerMove={onPointerMove}
      onPointerUp={onPointerUp}
      onPointerCancel={onPointerUp}
    >
      <svg className="ink-svg" aria-hidden>
        {annotations.map((ann) => {
          const pos = anchors.get(ann.anchorIndex)
          if (!pos) return null
          if (ann.stroke) {
            return strokePaths(
              ann.stroke,
              ann.id,
              `translate(${pos.x} ${pos.y})`,
              pressuresByAnnIdRef.current.get(ann.id) ?? null,
            )
          }
          if (ann.image?.dataUrl) {
            return (
              <image
                key={ann.id}
                href={ann.image.dataUrl}
                x={pos.x + ann.image.offsetXPx}
                y={pos.y + ann.image.offsetYPx}
                width={ann.image.widthPx}
                height={ann.image.heightPx}
              />
            )
          }
          return null
        })}
        {livePoints &&
          drawing &&
          strokePaths(
            { tool, color, width, points: livePoints },
            'live',
            undefined,
            livePointerType === 'pen' ? livePressures : null,
            width,
          )}
      </svg>
    </div>
  )
}
