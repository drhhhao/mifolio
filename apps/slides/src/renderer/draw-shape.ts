/**
 * Geometry for the shape draw mode (PowerPoint/WPS parity): after picking a shape in
 * the ribbon gallery the cursor becomes a crosshair — a single click inserts the
 * PowerPoint default size (1x1 inch square), a drag draws a custom rectangle, and
 * holding Shift constrains shapes to a square / lines to 45-degree increments.
 * Coordinates are slide px in the FIT_WIDTH viewport (96px = 1 inch).
 */
import { PX_PER_INCH } from './app-constants'
import {
  custGeomXml,
  type CustGeomPath,
  type CustGeomPathCmd,
} from '@mifolio/pptx-engine/custgeom'

/** Inserted box + optional mirroring (lines only: connectors render top-left → bottom-right, flips restore the drag direction). */
export interface DrawRect {
  x: number
  y: number
  w: number
  h: number
  flipH?: boolean
  flipV?: boolean
  /** Plain click (no drag): the box is the kind's default size */
  click?: boolean
}

export const FREEFORM_SHAPE_KIND = 'freeformShape'
export const FREEFORM_SCRIBBLE_KIND = 'freeformScribble'
export const FREEFORM_CLOSE_RADIUS_PX = 10

const STRAIGHT_LINE_KINDS = new Set(['line', 'lineArrow', 'lineArrowDouble'])
const LINE_KINDS = new Set([...STRAIGHT_LINE_KINDS, 'lineBent', 'lineCurved'])
const FREEFORM_KINDS = new Set([FREEFORM_SHAPE_KIND, FREEFORM_SCRIBBLE_KIND])

export function isLineDrawKind(kind: string): boolean {
  return LINE_KINDS.has(kind)
}

export function isStraightLineKind(kind: string): boolean {
  return STRAIGHT_LINE_KINDS.has(kind)
}

export function isFreeformDrawKind(kind: string): boolean {
  return FREEFORM_KINDS.has(kind)
}

export function isFreeformShapeKind(kind: string): boolean {
  return kind === FREEFORM_SHAPE_KIND
}

export function isFreeformScribbleKind(kind: string): boolean {
  return kind === FREEFORM_SCRIBBLE_KIND
}

/** Single-click insert size: PowerPoint's predefined 1x1 inch (straight lines: 1 inch horizontal stroke). */
export function defaultDrawSize(kind: string): { w: number; h: number } {
  if (isStraightLineKind(kind)) return { w: PX_PER_INCH, h: 0 }
  return { w: PX_PER_INCH, h: PX_PER_INCH }
}

/**
 * Resolve a drag gesture (anchor x1/y1 -> pointer x2/y2) into the box to insert.
 * Shapes: Shift locks a square on the larger delta, growing in the drag direction.
 * When `fromCenter` is true (Ctrl held while dragging), the anchor acts as the center
 * and the box expands symmetrically in both directions.
 * Lines: Shift snaps the segment to the nearest 45 deg; the box spans the endpoints and
 * flipH/flipV mark drags that go left/up so the connector (and its arrowheads) keeps
 * the drawn direction.
 */
export function resolveDrawRect(
  kind: string,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  shift: boolean,
  fromCenter = false,
): DrawRect {
  let dx = x2 - x1
  let dy = y2 - y1
  if (isLineDrawKind(kind)) {
    if (shift) {
      const len = Math.hypot(dx, dy)
      const angle = (Math.round(Math.atan2(dy, dx) / (Math.PI / 4)) * Math.PI) / 4
      dx = Math.round(len * Math.cos(angle))
      dy = Math.round(len * Math.sin(angle))
      // Kill float noise on the axis-aligned snaps so horizontal/vertical are exact
      if (Math.abs(dx) < 1) dx = 0
      if (Math.abs(dy) < 1) dy = 0
    }
    const rect: DrawRect = fromCenter
      ? {
          x: x1 - Math.abs(dx),
          y: y1 - Math.abs(dy),
          w: Math.abs(dx) * 2,
          h: Math.abs(dy) * 2,
        }
      : {
          x: Math.min(x1, x1 + dx),
          y: Math.min(y1, y1 + dy),
          w: Math.abs(dx),
          h: Math.abs(dy),
        }
    if (dx < 0) rect.flipH = true
    if (dy < 0) rect.flipV = true
    return rect
  }
  if (shift) {
    const side = Math.max(Math.abs(dx), Math.abs(dy))
    dx = dx < 0 ? -side : side
    dy = dy < 0 ? -side : side
  }
  if (fromCenter) {
    return {
      x: x1 - Math.abs(dx),
      y: y1 - Math.abs(dy),
      w: Math.abs(dx) * 2,
      h: Math.abs(dy) * 2,
    }
  }
  return {
    x: Math.min(x1, x1 + dx),
    y: Math.min(y1, y1 + dy),
    w: Math.abs(dx),
    h: Math.abs(dy),
  }
}

// ── Freeform Shape (polygon + drag curves) & Freeform Scribble (RDP) ───

export interface FreeformPoint {
  x: number
  y: number
}

export type FreeformSegment =
  { kind: 'line'; to: FreeformPoint } | { kind: 'curve'; points: FreeformPoint[] }

export interface FreeformShapeDraft {
  start: FreeformPoint
  segments: FreeformSegment[]
  closed: boolean
}

export interface FreeformResult {
  box: DrawRect
  closed: boolean
  custGeom: CustGeomPath
  custGeomXml: string
  previewSvgPath: string
}

const GEOM_SCALE = 100

/** Perpendicular distance from point P to segment AB. */
function pointSegmentDistance(p: FreeformPoint, a: FreeformPoint, b: FreeformPoint): number {
  const dx = b.x - a.x
  const dy = b.y - a.y
  const lenSq = dx * dx + dy * dy
  if (lenSq === 0) return Math.hypot(p.x - a.x, p.y - a.y)
  const t = Math.max(0, Math.min(1, ((p.x - a.x) * dx + (p.y - a.y) * dy) / lenSq))
  return Math.hypot(p.x - (a.x + t * dx), p.y - (a.y + t * dy))
}

/**
 * Ramer-Douglas-Peucker polyline simplification.
 * Keeps start and end points while pruning intermediate points deviating by <= `epsilon` px.
 */
export function simplifyRdp(points: readonly FreeformPoint[], epsilon: number): FreeformPoint[] {
  if (points.length <= 2 || epsilon <= 0) return points.map((p) => ({ x: p.x, y: p.y }))
  let maxDist = -1
  let index = 0
  const first = points[0]!
  const last = points[points.length - 1]!
  for (let i = 1; i < points.length - 1; i++) {
    const d = pointSegmentDistance(points[i]!, first, last)
    if (d > maxDist) {
      maxDist = d
      index = i
    }
  }
  if (maxDist > epsilon) {
    const left = simplifyRdp(points.slice(0, index + 1), epsilon)
    const right = simplifyRdp(points.slice(index), epsilon)
    return [...left.slice(0, -1), ...right]
  }
  return [
    { x: first.x, y: first.y },
    { x: last.x, y: last.y },
  ]
}

/** Begin a new Freeform Shape polygon/curve draft at `pt`. */
export function startFreeformShape(pt: FreeformPoint): FreeformShapeDraft {
  return { start: { x: pt.x, y: pt.y }, segments: [], closed: false }
}

/** Whether clicking `pt` snaps to the start vertex to close the freeform polygon. */
export function shouldCloseFreeformAt(
  draft: FreeformShapeDraft,
  pt: FreeformPoint,
  radiusPx = FREEFORM_CLOSE_RADIUS_PX,
): boolean {
  if (draft.segments.length < 2) return false
  return Math.hypot(pt.x - draft.start.x, pt.y - draft.start.y) <= radiusPx
}

/** Append a straight vertex (click) to the Freeform Shape draft; closes if near start vertex. */
export function addFreeformVertex(
  draft: FreeformShapeDraft,
  pt: FreeformPoint,
  closeRadiusPx = FREEFORM_CLOSE_RADIUS_PX,
): FreeformShapeDraft {
  if (draft.closed) return draft
  if (shouldCloseFreeformAt(draft, pt, closeRadiusPx)) {
    return { ...draft, closed: true }
  }
  return {
    ...draft,
    segments: [...draft.segments, { kind: 'line', to: { x: pt.x, y: pt.y } }],
  }
}

/** Append a smooth dragged curve segment to the Freeform Shape draft (simplified via RDP). */
export function addFreeformDragCurve(
  draft: FreeformShapeDraft,
  strokePoints: readonly FreeformPoint[],
  epsilonPx = 2.0,
): FreeformShapeDraft {
  if (draft.closed || strokePoints.length < 2) return draft
  const simplified = simplifyRdp(strokePoints, epsilonPx)
  if (simplified.length < 2) return draft
  return {
    ...draft,
    segments: [...draft.segments, { kind: 'curve', points: simplified }],
  }
}

/** Convert an ordered chain of points into smooth Catmull-Rom cubic Bezier segments (clamped to anchor bounds to prevent sharp-corner overshoot). */
function pointsToCubicSegments(
  pts: readonly FreeformPoint[],
  tension = 0.5,
): Array<[FreeformPoint, FreeformPoint, FreeformPoint]> {
  if (pts.length < 2) return []
  let minX = Infinity
  let minY = Infinity
  let maxX = -Infinity
  let maxY = -Infinity
  for (const p of pts) {
    if (p.x < minX) minX = p.x
    if (p.y < minY) minY = p.y
    if (p.x > maxX) maxX = p.x
    if (p.y > maxY) maxY = p.y
  }
  const clamp = (v: number, lo: number, hi: number) => Math.max(lo, Math.min(hi, v))
  const out: Array<[FreeformPoint, FreeformPoint, FreeformPoint]> = []
  for (let i = 0; i < pts.length - 1; i++) {
    const p0 = pts[Math.max(0, i - 1)]!
    const p1 = pts[i]!
    const p2 = pts[i + 1]!
    const p3 = pts[Math.min(pts.length - 1, i + 2)]!
    const c1: FreeformPoint = {
      x: clamp(p1.x + ((p2.x - p0.x) / 6) * tension * 2, minX, maxX),
      y: clamp(p1.y + ((p2.y - p0.y) / 6) * tension * 2, minY, maxY),
    }
    const c2: FreeformPoint = {
      x: clamp(p2.x - ((p3.x - p1.x) / 6) * tension * 2, minX, maxX),
      y: clamp(p2.y - ((p3.y - p1.y) / 6) * tension * 2, minY, maxY),
    }
    out.push([c1, c2, p2])
  }
  return out
}

function buildFreeformResult(
  absCmds: Array<
    | { op: 'M'; p: FreeformPoint }
    | { op: 'L'; p: FreeformPoint }
    | { op: 'C'; c1: FreeformPoint; c2: FreeformPoint; p: FreeformPoint }
    | { op: 'Z' }
  >,
  closed: boolean,
): FreeformResult | null {
  const allPts: FreeformPoint[] = []
  for (const cmd of absCmds) {
    if (cmd.op === 'M' || cmd.op === 'L') allPts.push(cmd.p)
    else if (cmd.op === 'C') allPts.push(cmd.c1, cmd.c2, cmd.p)
  }
  if (allPts.length < 2) return null

  let minX = Infinity
  let minY = Infinity
  let maxX = -Infinity
  let maxY = -Infinity
  for (const p of allPts) {
    if (p.x < minX) minX = p.x
    if (p.y < minY) minY = p.y
    if (p.x > maxX) maxX = p.x
    if (p.y > maxY) maxY = p.y
  }
  const rawW = maxX - minX
  const rawH = maxY - minY
  const w = Math.max(1, rawW)
  const h = Math.max(1, rawH)
  const pathW = Math.max(1, Math.round(w * GEOM_SCALE))
  const pathH = Math.max(1, Math.round(h * GEOM_SCALE))

  const toLocal = (p: FreeformPoint): [number, number] => [
    Math.round(((p.x - minX) / w) * pathW),
    Math.round(((p.y - minY) / h) * pathH),
  ]

  const cmds: CustGeomPathCmd[] = []
  const svgParts: string[] = []
  const r2 = (v: number) => Math.round(v * 100) / 100

  for (const cmd of absCmds) {
    if (cmd.op === 'M') {
      cmds.push({ op: 'M', pts: toLocal(cmd.p) })
      svgParts.push(`M ${r2(cmd.p.x)} ${r2(cmd.p.y)}`)
    } else if (cmd.op === 'L') {
      cmds.push({ op: 'L', pts: toLocal(cmd.p) })
      svgParts.push(`L ${r2(cmd.p.x)} ${r2(cmd.p.y)}`)
    } else if (cmd.op === 'C') {
      const [x1, y1] = toLocal(cmd.c1)
      const [x2, y2] = toLocal(cmd.c2)
      const [x3, y3] = toLocal(cmd.p)
      cmds.push({ op: 'C', pts: [x1, y1, x2, y2, x3, y3] })
      svgParts.push(
        `C ${r2(cmd.c1.x)} ${r2(cmd.c1.y)} ${r2(cmd.c2.x)} ${r2(cmd.c2.y)} ${r2(cmd.p.x)} ${r2(cmd.p.y)}`,
      )
    } else if (cmd.op === 'Z') {
      cmds.push({ op: 'Z', pts: [] })
      svgParts.push('Z')
    }
  }

  const custGeom: CustGeomPath = { w: pathW, h: pathH, cmds }
  return {
    box: { x: minX, y: minY, w, h },
    closed,
    custGeom,
    custGeomXml: custGeomXml(custGeom),
    previewSvgPath: svgParts.join(' '),
  }
}

/**
 * Finalize a Freeform Shape draft (on double-click, Enter, or closing onto start vertex)
 * into a bounding box + `<a:custGeom>` XML.
 */
export function finishFreeformShape(
  draft: FreeformShapeDraft,
  forceClose?: boolean,
): FreeformResult | null {
  if (draft.segments.length === 0) return null
  const closed = forceClose ?? draft.closed
  const absCmds: Array<
    | { op: 'M'; p: FreeformPoint }
    | { op: 'L'; p: FreeformPoint }
    | { op: 'C'; c1: FreeformPoint; c2: FreeformPoint; p: FreeformPoint }
    | { op: 'Z' }
  > = [{ op: 'M', p: draft.start }]

  let cur = draft.start
  for (const seg of draft.segments) {
    if (seg.kind === 'line') {
      absCmds.push({ op: 'L', p: seg.to })
      cur = seg.to
    } else {
      const chain =
        Math.hypot(seg.points[0]!.x - cur.x, seg.points[0]!.y - cur.y) > 0.5
          ? [cur, ...seg.points]
          : seg.points
      for (const [c1, c2, p] of pointsToCubicSegments(chain)) {
        absCmds.push({ op: 'C', c1, c2, p })
      }
      cur = chain[chain.length - 1]!
    }
  }
  if (closed) absCmds.push({ op: 'Z' })
  return buildFreeformResult(absCmds, closed)
}

/**
 * Convert a continuous Freeform Scribble mouse/pen stroke into a smooth `<a:custGeom>`
 * shape by simplifying raw points with Ramer-Douglas-Peucker and fitting cubic Bezier curves.
 */
export function finalizeFreeformScribble(
  points: readonly FreeformPoint[],
  options: { epsilonPx?: number; smooth?: boolean; closeThresholdPx?: number } = {},
): FreeformResult | null {
  if (points.length < 2) return null
  const epsilon = options.epsilonPx ?? 2.2
  const smooth = options.smooth ?? true
  const closeThreshold = options.closeThresholdPx ?? FREEFORM_CLOSE_RADIUS_PX
  const simplified = simplifyRdp(points, epsilon)
  if (simplified.length < 2) return null

  const first = simplified[0]!
  const last = simplified[simplified.length - 1]!
  const closed =
    simplified.length >= 4 && Math.hypot(last.x - first.x, last.y - first.y) <= closeThreshold
  const pts = closed ? simplified.slice(0, -1) : simplified

  const absCmds: Array<
    | { op: 'M'; p: FreeformPoint }
    | { op: 'L'; p: FreeformPoint }
    | { op: 'C'; c1: FreeformPoint; c2: FreeformPoint; p: FreeformPoint }
    | { op: 'Z' }
  > = [{ op: 'M', p: pts[0]! }]

  if (smooth && pts.length >= 3) {
    for (const [c1, c2, p] of pointsToCubicSegments(pts)) {
      absCmds.push({ op: 'C', c1, c2, p })
    }
  } else {
    for (let i = 1; i < pts.length; i++) {
      absCmds.push({ op: 'L', p: pts[i]! })
    }
  }
  if (closed) absCmds.push({ op: 'Z' })
  return buildFreeformResult(absCmds, closed)
}
