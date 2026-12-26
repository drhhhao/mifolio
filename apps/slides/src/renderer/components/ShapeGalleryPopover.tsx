/**
 * Floating shape gallery for the "Change Shape" context-menu entry (WPS/PowerPoint
 * parity): opens at the click point, kept within the viewport; closes on outside
 * click / Escape / scroll. Picking a preset swaps the shape's geometry only.
 */
import React, { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { useEscOverlay } from '../esc-overlay'
import { isLineDrawKind } from '../draw-shape'
import { SHAPE_GALLERY } from '../insert-presets'
import { ShapePreview } from './gallery-previews'

// Line entries are insert-only: their kinds are aliases resolved at insert
// time (not valid <a:prstGeom> presets), and swapping a filled shape into a
// connector is not a geometry change. PowerPoint's Change Shape gallery
// excludes lines for the same reason. The original group objects are kept
// (not spread): their `group` title is a live getter that follows the UI
// language, so it must be read at render time.
const CHANGE_SHAPE_GALLERY = SHAPE_GALLERY.map((group) => ({
  group,
  shapes: group.shapes.filter((s) => !isLineDrawKind(s.prst)),
})).filter((entry) => entry.shapes.length > 0)

interface Props {
  x: number
  y: number
  onPick: (prst: string) => void
  onClose: () => void
}

/** Shared gallery body used by both the canvas context menu and Shape Tools ribbon. */
export function ShapeGalleryContent({
  onPick,
  includeLines = false,
}: Pick<Props, 'onPick'> & { includeLines?: boolean }) {
  // Both gallery shapes keep a live `group` getter (the title follows the UI
  // language); normalize to a title + shapes pair at render time so every read
  // re-evaluates it.
  const gallery = includeLines
    ? SHAPE_GALLERY
    : CHANGE_SHAPE_GALLERY.map(({ group, shapes }) => ({ group: group.group, shapes }))
  return (
    <div className="rb-shape-gallery">
      {gallery.map(({ group, shapes }, index) => (
        <div key={index}>
          <div className="rb-drop-title">{group}</div>
          <div className="rb-shape-grid">
            {shapes.map((s) => (
              <button
                key={s.prst}
                className="rb-shape-cell"
                data-prst={s.prst}
                data-tip={s.label}
                aria-label={s.label}
                onClick={() => onPick(s.prst)}
              >
                <ShapePreview prst={s.prst} size={18} />
              </button>
            ))}
          </div>
        </div>
      ))}
    </div>
  )
}

export function ShapeGalleryPopover({
  x,
  y,
  onPick,
  onClose,
  dataState = 'open',
}: Props & { dataState?: 'open' | 'closing' }) {
  useEscOverlay(dataState !== 'closing')
  const ref = useRef<HTMLDivElement>(null)
  const [pos, setPos] = useState({ x, y })
  const [origin, setOrigin] = useState<'top-left' | 'top-right' | 'bottom-left' | 'bottom-right'>(
    'top-left',
  )

  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const { innerWidth, innerHeight } = window
    const r = el.getBoundingClientRect()
    const nextX = Math.max(4, Math.min(x, innerWidth - r.width - 4))
    const nextY = Math.max(4, Math.min(y, innerHeight - r.height - 4))
    setPos({ x: nextX, y: nextY })
    const horiz = nextX < x - 8 ? 'right' : 'left'
    const vert = nextY < y - 8 ? 'bottom' : 'top'
    setOrigin(`${vert}-${horiz}`)
  }, [x, y])

  useEffect(() => {
    if (dataState === 'closing') return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose()
    }
    const onDown = (e: MouseEvent) => {
      if (!ref.current?.contains(e.target as Node)) onClose()
    }
    window.addEventListener('keydown', onKey)
    window.addEventListener('mousedown', onDown)
    window.addEventListener('blur', onClose)
    return () => {
      window.removeEventListener('keydown', onKey)
      window.removeEventListener('mousedown', onDown)
      window.removeEventListener('blur', onClose)
    }
  }, [onClose, dataState])

  return (
    <div
      ref={ref}
      className="ctx-menu shape-gallery-pop"
      data-origin={origin}
      data-state={dataState}
      style={{ left: pos.x, top: pos.y }}
      onContextMenu={(e) => e.preventDefault()}
    >
      <ShapeGalleryContent
        onPick={(prst) => {
          onClose()
          onPick(prst)
        }}
      />
    </div>
  )
}
