import React, { useCallback, useRef, useState } from 'react'
import type { PointerEvent as ReactPointerEvent } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import {
  inkNodeHitTest,
  inkNodesOf,
  inkSourceIds,
  isPenKind,
  strokeLayers,
  strokePathD,
  type InkPoint,
  type InkStroke,
  type InkTool,
} from './ink'
import { CANVAS_COLORS } from './canvas-colors'
import { ERASER_RADIUS, type EraserKind } from './ink-erase'

/**
 * Transparent drawing layer over the slide (pen/highlighter/eraser/lasso). Sits above the Konva
 * canvas (inside .stage-rel) and mounts only while a drawing tool is active. Committed
 * strokes are rendered by Konva as regular images; this layer only draws the stroke in
 * progress, and on pen-up passes the whole stroke back to App (rasterize + IPC into the package).
 *
 * Supports stylus palm rejection (ignoring stray touch contacts while a pen is active or
 * recently used, or oversized palm contacts) and pressure-sensitive variable stroke width
 * for Pen and Pencil tools.
 *
 * Coordinates: overlay size matches RenderSlide (fitWidth viewport px); the outer
 * .stage-scale zoom is divided back out via the getBoundingClientRect ratio.
 */

export const PALM_REJECTION_WINDOW_MS = 1500
export const PALM_CONTACT_MAX_PX = 30

export interface PressureInkPoint extends InkPoint {
  pressure: number
}

export interface PalmRejectionInput {
  pointerType: string
  width?: number
  height?: number
  nowMs: number
  lastPenMs: number | null
  activePointerType: string | null
  penOnly?: boolean
  palmRejection?: boolean
}

/**
 * Decide whether an incoming pointer event should be ignored as an unintended palm/touch
 * contact. Stylus (`pen`) and mouse events are never rejected; touch contacts are rejected
 * when `penOnly` is active, when a stylus is currently drawing or was used recently, or
 * when contact geometry exceeds `PALM_CONTACT_MAX_PX`.
 */
export function shouldRejectPalmPointer(input: PalmRejectionInput): boolean {
  if (input.pointerType !== 'touch') return false
  if (input.penOnly) return true
  if (input.palmRejection === false) return false
  if (input.activePointerType === 'pen') return true
  if (input.lastPenMs != null && input.nowMs - input.lastPenMs <= PALM_REJECTION_WINDOW_MS) {
    return true
  }
  if ((input.width ?? 0) > PALM_CONTACT_MAX_PX || (input.height ?? 0) > PALM_CONTACT_MAX_PX) {
    return true
  }
  return false
}

/** Normalize raw PointerEvent.pressure into [0.05, 1.0] for pens, or neutral 0.5 for mouse/touch. */
export function normalizePointerPressure(pointerType: string, pressure: number): number {
  if (pointerType !== 'pen') return 0.5
  if (!Number.isFinite(pressure) || pressure <= 0) return 0.5
  return Math.max(0.05, Math.min(1, pressure))
}

/**
 * Compute pressure-modulated stroke width for Pen and Pencil tools.
 * Neutral pressure (0.5) maps to 1.0x `baseWidth`; light touch narrows to 0.45x,
 * firm press widens up to 1.55x. Highlighter and non-pen tools stay uniform.
 */
export function pressureStrokeWidth(baseWidth: number, tool: InkTool, pressure: number): number {
  if (tool !== 'pen' && tool !== 'pencil') return baseWidth
  const p = Number.isFinite(pressure) ? Math.max(0.05, Math.min(1, pressure)) : 0.5
  const factor = p <= 0.5 ? 0.45 + ((p - 0.05) / 0.45) * 0.55 : 1 + ((p - 0.5) / 0.5) * 0.55
  return Math.max(0.5, Math.round(baseWidth * factor * 100) / 100)
}

export interface VariableWidthSegment {
  x1: number
  y1: number
  x2: number
  y2: number
  width: number
}

/** Convert pressure-sampled points into per-segment variable widths for live SVG rendering. */
export function buildVariableWidthSegments(
  points: readonly PressureInkPoint[],
  baseWidth: number,
  tool: InkTool,
): VariableWidthSegment[] {
  if (points.length === 0) return []
  if (points.length === 1) {
    const p = points[0]!
    return [
      {
        x1: p.x,
        y1: p.y,
        x2: p.x + 0.01,
        y2: p.y,
        width: pressureStrokeWidth(baseWidth, tool, p.pressure),
      },
    ]
  }
  const out: VariableWidthSegment[] = []
  for (let i = 1; i < points.length; i++) {
    const a = points[i - 1]!
    const b = points[i]!
    const avgP = (a.pressure + b.pressure) / 2
    out.push({
      x1: a.x,
      y1: a.y,
      x2: b.x,
      y2: b.y,
      width: pressureStrokeWidth(baseWidth, tool, avgP),
    })
  }
  return out
}

function hasVaryingPressure(points: readonly PressureInkPoint[]): boolean {
  if (points.length < 2) return false
  const first = points[0]!.pressure
  return points.some(
    (p) => Math.abs(p.pressure - first) > 0.02 || Math.abs(p.pressure - 0.5) > 0.02,
  )
}

interface InkOverlayProps {
  slide: RenderSlide
  tool: Exclude<InkTool, 'select'>
  /** hex without '#' */
  color: string
  width: number
  /** Commit a stroke on pen-up (page px coordinates) */
  onCommit: (stroke: InkStroke) => void
  /** Stroke Eraser hit: delete these elements (sourceId); `keep` is what else they held */
  onErase: (sourceIds: string[], keep: InkStroke[]) => void
  eraser: EraserKind
  /** A part eraser was lifted: the path it swept (page px) */
  onErasePath: (path: InkPoint[]) => void
  /** Lasso Select was lifted: the loop drawn (page px) */
  onLasso: (loop: InkPoint[]) => void
  /** Reject palm/touch contacts while using a stylus (default true) */
  palmRejection?: boolean
  /** Ignore all touch input even when no stylus has been detected (default false) */
  penOnly?: boolean
}

export function InkOverlay({
  slide,
  tool,
  color,
  width,
  onCommit,
  onErase,
  eraser,
  onErasePath,
  onLasso,
  palmRejection = true,
  penOnly = false,
}: InkOverlayProps) {
  // a part eraser and the lasso act when lifted; the path shows what they will take
  const gesture =
    tool === 'lasso' ? 'lasso' : tool === 'eraser' && eraser !== 'stroke' ? 'erase' : null
  const overlayRef = useRef<HTMLDivElement>(null)
  const [livePoints, setLivePoints] = useState<PressureInkPoint[] | null>(null)
  const drawingRef = useRef<PressureInkPoint[] | null>(null)
  const activePointerIdRef = useRef<number | null>(null)
  const activePointerTypeRef = useRef<string | null>(null)
  const lastPenMsRef = useRef<number | null>(null)
  const erasedRef = useRef<Set<string>>(new Set())

  const localPoint = (e: ReactPointerEvent): PressureInkPoint => {
    const rect = overlayRef.current!.getBoundingClientRect()
    // rect already includes the zoom; map back to RenderSlide px coordinates by ratio
    const scale = rect.width > 0 ? slide.widthPx / rect.width : 1
    return {
      x: (e.clientX - rect.left) * scale,
      y: (e.clientY - rect.top) * scale,
      pressure: normalizePointerPressure(e.pointerType, e.pressure),
    }
  }

  const eraseAt = useCallback(
    (point: InkPoint) => {
      const entries = inkNodesOf(slide).filter((e) => !erasedRef.current.has(e.node.sourceId))
      const hit = entries.filter((entry) => inkNodeHitTest(entry, point, ERASER_RADIUS.stroke))
      if (hit.length > 0) {
        const hits = inkSourceIds(hit)
        for (const id of hits) erasedRef.current.add(id)
        const keep = entries.filter((e) => hits.includes(e.node.sourceId) && !hit.includes(e))
        onErase(
          hits,
          keep.flatMap((e) => (e.page ? [e.page] : [])),
        )
      }
    },
    [slide, onErase],
  )

  const onPointerDown = (e: ReactPointerEvent) => {
    if (e.button !== 0 && e.pointerType === 'mouse') return
    const now = Date.now()
    if (e.pointerType === 'pen') {
      lastPenMsRef.current = now
    }
    if (
      shouldRejectPalmPointer({
        pointerType: e.pointerType,
        width: e.width,
        height: e.height,
        nowMs: now,
        lastPenMs: lastPenMsRef.current,
        activePointerType: activePointerTypeRef.current,
        penOnly,
        palmRejection,
      })
    ) {
      return
    }
    if (activePointerIdRef.current != null && activePointerIdRef.current !== e.pointerId) {
      return
    }
    activePointerIdRef.current = e.pointerId
    activePointerTypeRef.current = e.pointerType
    // no preventDefault: the ribbon dismisses its popups on bubbled mousedown
    ;(e.target as HTMLElement).setPointerCapture?.(e.pointerId)
    const point = localPoint(e)
    if (tool === 'eraser' && !gesture) {
      erasedRef.current = new Set()
      drawingRef.current = [] // Non-null marks "eraser drag in progress"
      eraseAt(point)
      return
    }
    drawingRef.current = [point]
    setLivePoints([point])
  }

  const onPointerMove = (e: ReactPointerEvent) => {
    if (e.pointerType === 'pen') {
      lastPenMsRef.current = Date.now()
    }
    if (!drawingRef.current) return
    if (activePointerIdRef.current != null && e.pointerId !== activePointerIdRef.current) return
    const point = localPoint(e)
    if (tool === 'eraser' && !gesture) {
      eraseAt(point)
      return
    }
    const points = drawingRef.current
    const last = points[points.length - 1]!
    if (Math.hypot(point.x - last.x, point.y - last.y) < 0.8) return
    points.push(point)
    setLivePoints([...points])
  }

  const onPointerUp = (e?: ReactPointerEvent) => {
    if (e && activePointerIdRef.current != null && e.pointerId !== activePointerIdRef.current) {
      return
    }
    const points = drawingRef.current
    drawingRef.current = null
    activePointerIdRef.current = null
    activePointerTypeRef.current = null
    if (!isPenKind(tool) && !gesture) return
    setLivePoints(null)
    if (!points || points.length === 0) return
    const plainPoints: InkPoint[] = points.map(({ x, y }) => ({ x, y }))
    if (gesture === 'lasso') onLasso(plainPoints)
    else if (gesture === 'erase') onErasePath(plainPoints)
    else if (isPenKind(tool)) {
      const avgPressure =
        points.reduce((sum, p) => sum + p.pressure, 0) / Math.max(1, points.length)
      const effectiveWidth =
        tool === 'pen' || tool === 'pencil' ? pressureStrokeWidth(width, tool, avgPressure) : width
      onCommit({ tool, color, width: effectiveWidth, points: plainPoints })
    }
  }

  const usePressureSegments =
    !!livePoints && (tool === 'pen' || tool === 'pencil') && hasVaryingPressure(livePoints)

  return (
    <div
      ref={overlayRef}
      className={`ink-overlay ink-active ink-tool-${tool}`}
      data-eraser={tool === 'eraser' ? eraser : undefined}
      style={{ touchAction: 'none' }}
      onPointerDown={onPointerDown}
      onPointerMove={onPointerMove}
      onPointerUp={onPointerUp}
      onPointerCancel={onPointerUp}
    >
      <svg className="ink-svg" viewBox={`0 0 ${slide.widthPx} ${slide.heightPx}`} aria-hidden>
        {livePoints &&
          isPenKind(tool) &&
          (usePressureSegments
            ? buildVariableWidthSegments(livePoints, width, tool).map((seg, i) => (
                <line
                  key={i}
                  x1={seg.x1}
                  y1={seg.y1}
                  x2={seg.x2}
                  y2={seg.y2}
                  stroke={`#${color}`}
                  strokeWidth={tool === 'pencil' ? seg.width * 0.75 : seg.width}
                  strokeOpacity={tool === 'pencil' ? 0.75 : 1}
                  strokeLinecap="round"
                />
              ))
            : strokeLayers({ tool, color, width, points: livePoints }).map((layer, i) => (
                <path
                  key={i}
                  d={strokePathD(layer.points)}
                  stroke={`#${color}`}
                  strokeWidth={layer.width}
                  strokeOpacity={layer.alpha}
                  fill="none"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              )))}
        {livePoints && gesture === 'erase' && (
          <path
            d={strokePathD(livePoints)}
            stroke={CANVAS_COLORS.inkGesture.eraser}
            strokeWidth={ERASER_RADIUS[eraser] * 2}
            fill="none"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        )}
        {livePoints && gesture === 'lasso' && (
          <path
            d={`${strokePathD(livePoints)} Z`}
            stroke={CANVAS_COLORS.inkGesture.lasso}
            strokeWidth={1.5}
            strokeDasharray="5 4"
            fill="none"
          />
        )}
      </svg>
    </div>
  )
}
