import { useCallback, useEffect, useRef, useState } from 'react'
import './docs-objects.css'

export type CanvasCropHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'

export const CANVAS_CROP_HANDLES: readonly CanvasCropHandle[] = [
  'nw',
  'n',
  'ne',
  'e',
  'se',
  's',
  'sw',
  'w',
]

/** OOXML a:srcRect non-destructive crop fractions (0..1 from each source edge). */
export interface SrcRectCrop {
  l: number
  t: number
  r: number
  b: number
}

/** Named-edge mirror of SrcRectCrop for external callers and attribute serialization. */
export interface CropEdges {
  cropTop: number
  cropRight: number
  cropBottom: number
  cropLeft: number
}

export const ZERO_CROP: SrcRectCrop = { l: 0, t: 0, r: 0, b: 0 }

export function toCropEdges(crop: SrcRectCrop | null | undefined): CropEdges {
  return {
    cropTop: crop?.t ?? 0,
    cropRight: crop?.r ?? 0,
    cropBottom: crop?.b ?? 0,
    cropLeft: crop?.l ?? 0,
  }
}

export function toSrcRectCrop(edges: Partial<CropEdges> | null | undefined): SrcRectCrop {
  return {
    l: edges?.cropLeft ?? 0,
    t: edges?.cropTop ?? 0,
    r: edges?.cropRight ?? 0,
    b: edges?.cropBottom ?? 0,
  }
}

export function isZeroCrop(crop: SrcRectCrop | null | undefined): boolean {
  if (!crop) return true
  return (
    Math.abs(crop.l) < 1e-5 &&
    Math.abs(crop.t) < 1e-5 &&
    Math.abs(crop.r) < 1e-5 &&
    Math.abs(crop.b) < 1e-5
  )
}

export interface OnCanvasCropDragInput {
  handle: CanvasCropHandle
  startCrop: SrcRectCrop
  /** Current displayed cropped width in page px */
  startWidthPx: number
  /** Current displayed cropped height in page px */
  startHeightPx: number
  /** Pointer delta in page px */
  dxPx: number
  dyPx: number
  /** Minimum fraction of source image that must remain visible along each axis */
  minVisibleFraction?: number
}

export interface OnCanvasCropDragResult {
  crop: SrcRectCrop
  edges: CropEdges
  /** Updated cropped display width in page px */
  widthPx: number
  /** Updated cropped display height in page px */
  heightPx: number
  /** Top-left visual shift in page px so visible pixels stay stationary */
  shiftXPx: number
  shiftYPx: number
}

const clamp = (v: number, lo: number, hi: number): number => Math.min(hi, Math.max(lo, v))
const round4 = (v: number): number => Math.round(v * 10_000) / 10_000

/**
 * Pure non-destructive on-canvas crop math.
 * Preserves the full source scale so dragging a handle inward trims the edge
 * (increasing a:srcRect fractions) and dragging a previously cropped edge back
 * outward reveals the hidden pixels again without losing resolution.
 */
export function computeOnCanvasCropDrag(input: OnCanvasCropDragInput): OnCanvasCropDragResult {
  const {
    handle,
    startCrop,
    startWidthPx,
    startHeightPx,
    dxPx,
    dyPx,
    minVisibleFraction = 0.05,
  } = input

  const visW = Math.max(minVisibleFraction, 1 - startCrop.l - startCrop.r)
  const visH = Math.max(minVisibleFraction, 1 - startCrop.t - startCrop.b)
  const fullW = startWidthPx / visW
  const fullH = startHeightPx / visH

  let l = startCrop.l
  let r = startCrop.r
  let t = startCrop.t
  let b = startCrop.b

  if (handle.includes('w')) {
    l = clamp(startCrop.l + dxPx / fullW, 0, Math.max(0, 1 - startCrop.r - minVisibleFraction))
  }
  if (handle.includes('e')) {
    r = clamp(startCrop.r - dxPx / fullW, 0, Math.max(0, 1 - startCrop.l - minVisibleFraction))
  }
  if (handle.includes('n')) {
    t = clamp(startCrop.t + dyPx / fullH, 0, Math.max(0, 1 - startCrop.b - minVisibleFraction))
  }
  if (handle.includes('s')) {
    b = clamp(startCrop.b - dyPx / fullH, 0, Math.max(0, 1 - startCrop.t - minVisibleFraction))
  }

  const crop: SrcRectCrop = {
    l: round4(l),
    t: round4(t),
    r: round4(r),
    b: round4(b),
  }
  const shiftXPx = (crop.l - startCrop.l) * fullW
  const shiftYPx = (crop.t - startCrop.t) * fullH
  const widthPx = Math.max(8, fullW * Math.max(minVisibleFraction, 1 - crop.l - crop.r))
  const heightPx = Math.max(8, fullH * Math.max(minVisibleFraction, 1 - crop.t - crop.b))

  return {
    crop,
    edges: toCropEdges(crop),
    widthPx,
    heightPx,
    shiftXPx,
    shiftYPx,
  }
}

export interface CanvasCropOverlayProps {
  /** Image element rect in viewport client coordinates */
  targetRect: { left: number; top: number; width: number; height: number }
  /** Image source URL for ghosted uncropped preview */
  imageSrc: string
  /** Current canvas zoom factor */
  zoom: number
  /** Current display size in page px */
  startWidthPx: number
  startHeightPx: number
  /** Initial non-destructive crop */
  initialCrop: SrcRectCrop
  onCommit: (result: OnCanvasCropDragResult) => void
  onCancel: () => void
}

export function CanvasCropOverlay({
  targetRect,
  imageSrc,
  zoom,
  startWidthPx,
  startHeightPx,
  initialCrop,
  onCommit,
  onCancel,
}: CanvasCropOverlayProps) {
  const [state, setState] = useState<OnCanvasCropDragResult>(() => ({
    crop: { ...initialCrop },
    edges: toCropEdges(initialCrop),
    widthPx: startWidthPx,
    heightPx: startHeightPx,
    shiftXPx: 0,
    shiftYPx: 0,
  }))
  const stateRef = useRef(state)
  stateRef.current = state

  useEffect(() => {
    document.body.classList.add('docs-crop-active')
    return () => document.body.classList.remove('docs-crop-active')
  }, [])

  const commitNow = useCallback(() => {
    onCommit(stateRef.current)
  }, [onCommit])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault()
        e.stopPropagation()
        onCancel()
      } else if (e.key === 'Enter') {
        e.preventDefault()
        e.stopPropagation()
        commitNow()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [commitNow, onCancel])

  const startHandleDrag = (handle: CanvasCropHandle) => (e: React.MouseEvent) => {
    if (e.button !== 0) return
    e.preventDefault()
    e.stopPropagation()
    const startX = e.clientX
    const startY = e.clientY
    const snap = stateRef.current
    const onMove = (me: MouseEvent) => {
      const dxPx = (me.clientX - startX) / zoom
      const dyPx = (me.clientY - startY) / zoom
      const next = computeOnCanvasCropDrag({
        handle,
        startCrop: snap.crop,
        startWidthPx: snap.widthPx,
        startHeightPx: snap.heightPx,
        dxPx,
        dyPx,
      })
      setState({
        ...next,
        shiftXPx: snap.shiftXPx + next.shiftXPx,
        shiftYPx: snap.shiftYPx + next.shiftYPx,
      })
    }
    const onUp = () => {
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
  }

  const resetCrop = () => {
    const visW = Math.max(0.05, 1 - initialCrop.l - initialCrop.r)
    const visH = Math.max(0.05, 1 - initialCrop.t - initialCrop.b)
    const fullW = startWidthPx / visW
    const fullH = startHeightPx / visH
    setState({
      crop: { ...ZERO_CROP },
      edges: toCropEdges(ZERO_CROP),
      widthPx: fullW,
      heightPx: fullH,
      shiftXPx: -initialCrop.l * fullW,
      shiftYPx: -initialCrop.t * fullH,
    })
  }

  // Screen box of the live crop frame
  const left = targetRect.left + state.shiftXPx * zoom
  const top = targetRect.top + state.shiftYPx * zoom
  const width = state.widthPx * zoom
  const height = state.heightPx * zoom

  // Ghosted full image bounds relative to the live crop frame
  const visW = Math.max(0.05, 1 - state.crop.l - state.crop.r)
  const visH = Math.max(0.05, 1 - state.crop.t - state.crop.b)
  const ghostW = width / visW
  const ghostH = height / visH
  const ghostL = -state.crop.l * ghostW
  const ghostT = -state.crop.t * ghostH

  return (
    <div
      className="doc-canvas-crop-overlay"
      role="region"
      aria-label="Image Crop"
      style={{
        left: `${left}px`,
        top: `${top}px`,
        width: `${width}px`,
        height: `${height}px`,
      }}
      onMouseDown={(e) => e.stopPropagation()}
    >
      <div
        className="doc-canvas-crop-ghost"
        style={{
          left: `${ghostL}px`,
          top: `${ghostT}px`,
          width: `${ghostW}px`,
          height: `${ghostH}px`,
        }}
      >
        <img src={imageSrc} alt="" draggable={false} />
      </div>

      {CANVAS_CROP_HANDLES.map((handle) => (
        <span
          key={handle}
          className={`doc-canvas-crop-handle doc-canvas-crop-handle-${handle}`}
          data-crop-handle={handle}
          onMouseDown={startHandleDrag(handle)}
        />
      ))}

      <div className="doc-canvas-crop-bar">
        <button type="button" onClick={resetCrop}>
          Reset
        </button>
        <button type="button" onClick={onCancel}>
          Cancel
        </button>
        <button type="button" className="primary" onClick={commitNow}>
          Apply Crop
        </button>
      </div>
    </div>
  )
}
