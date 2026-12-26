import { useEffect, useRef } from 'react'
import type { Editor } from '@tiptap/core'
import { SHAPE_INLINE_WRAP, setFloatingWrap } from '../editor/floating-z-order'
import './docs-objects.css'

export type LayoutWrapMode = 'inline' | 'square' | 'tight' | 'topBottom' | 'behind' | 'front'

export interface LayoutWrapOption {
  mode: LayoutWrapMode
  label: string
  /** Value passed to setFloatingWrap (null = inline) */
  wrapValue: string | null
  section: 'inline' | 'wrapping'
}

export const LAYOUT_WRAP_OPTIONS: readonly LayoutWrapOption[] = [
  { mode: 'inline', label: 'In Line with Text', wrapValue: null, section: 'inline' },
  { mode: 'square', label: 'Square', wrapValue: 'square-left', section: 'wrapping' },
  { mode: 'tight', label: 'Tight', wrapValue: 'tight-left', section: 'wrapping' },
  { mode: 'topBottom', label: 'Top and Bottom', wrapValue: 'topBottom', section: 'wrapping' },
  { mode: 'behind', label: 'Behind Text', wrapValue: 'behind', section: 'wrapping' },
  { mode: 'front', label: 'In Front of Text', wrapValue: 'front', section: 'wrapping' },
]

/** Map raw node wrap attribute to one of the six canonical Layout Options modes. */
export function normalizeActiveWrap(wrap: string | null | undefined): LayoutWrapMode {
  if (!wrap || wrap === SHAPE_INLINE_WRAP) return 'inline'
  if (wrap === 'behind') return 'behind'
  if (wrap === 'front') return 'front'
  if (wrap === 'topBottom') return 'topBottom'
  if (wrap.startsWith('tight') || wrap.startsWith('through')) return 'tight'
  if (wrap.startsWith('square')) return 'square'
  return 'inline'
}

/** Apply a Layout Options wrap mode cleanly to the currently selected image or shape. */
export function applyLayoutWrap(editor: Editor, mode: LayoutWrapMode): void {
  const option = LAYOUT_WRAP_OPTIONS.find((o) => o.mode === mode)
  if (!option) return
  setFloatingWrap(editor, option.wrapValue)
}

function WrapMiniIcon({ mode }: { mode: LayoutWrapMode }) {
  const line = (y: number, x1 = 3, x2 = 25) => (
    <line
      key={`${y}-${x1}-${x2}`}
      x1={x1}
      y1={y}
      x2={x2}
      y2={y}
      stroke="currentColor"
      strokeWidth="1.5"
      strokeLinecap="round"
    />
  )
  return (
    <svg width="28" height="24" viewBox="0 0 28 24" aria-hidden="true">
      {mode === 'inline' && (
        <>
          {line(4)}
          {line(16, 3, 8)}
          <rect
            x="10"
            y="9"
            width="8"
            height="8"
            rx="1"
            fill="var(--object-select)"
            opacity="0.85"
          />
          {line(16, 20, 25)}
          {line(20)}
        </>
      )}
      {mode === 'square' && (
        <>
          {line(4)}
          {line(9, 3, 8)}
          {line(14, 3, 8)}
          <rect
            x="10"
            y="7"
            width="8"
            height="9"
            rx="1"
            fill="var(--object-select)"
            opacity="0.85"
          />
          {line(9, 20, 25)}
          {line(14, 20, 25)}
          {line(20)}
        </>
      )}
      {mode === 'tight' && (
        <>
          {line(4)}
          {line(9, 3, 9)}
          {line(14, 3, 8)}
          <polygon points="14,7 19,12 14,17 9,12" fill="var(--object-select)" opacity="0.85" />
          {line(9, 19, 25)}
          {line(14, 20, 25)}
          {line(20)}
        </>
      )}
      {mode === 'topBottom' && (
        <>
          {line(4)}
          <rect
            x="8"
            y="8"
            width="12"
            height="8"
            rx="1"
            fill="var(--object-select)"
            opacity="0.85"
          />
          {line(20)}
        </>
      )}
      {mode === 'behind' && (
        <>
          <rect
            x="8"
            y="6"
            width="12"
            height="12"
            rx="1.5"
            fill="var(--object-select)"
            opacity="0.35"
          />
          {line(5)}
          {line(10)}
          {line(15)}
          {line(20)}
        </>
      )}
      {mode === 'front' && (
        <>
          {line(5)}
          {line(10)}
          {line(15)}
          {line(20)}
          <rect x="8" y="6" width="12" height="12" rx="1.5" fill="var(--object-select)" />
        </>
      )}
    </svg>
  )
}

export interface LayoutOptionsPopoverProps {
  /** Anchor position in viewport client coordinates */
  anchorRect: { left: number; top: number; right: number; bottom: number }
  activeWrap: LayoutWrapMode
  /** True when the selected object is an image (shows quick On-Canvas Crop action) */
  canCrop?: boolean
  /** Motion lifecycle state for smooth damped enter/exit. */
  dataState?: 'open' | 'closing'
  onSelectWrap: (mode: LayoutWrapMode) => void
  onStartCrop?: () => void
  onClose: () => void
}

export function LayoutOptionsPopover({
  anchorRect,
  activeWrap,
  canCrop = false,
  dataState = 'open',
  onSelectWrap,
  onStartCrop,
  onClose,
}: LayoutOptionsPopoverProps) {
  const ref = useRef<HTMLDivElement>(null)

  useEffect(() => {
    const onDown = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) onClose()
    }
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation()
        onClose()
      }
    }
    window.addEventListener('mousedown', onDown, true)
    window.addEventListener('keydown', onKey, true)
    return () => {
      window.removeEventListener('mousedown', onDown, true)
      window.removeEventListener('keydown', onKey, true)
    }
  }, [onClose])

  const vw = typeof window !== 'undefined' ? window.innerWidth : 1024
  const vh = typeof window !== 'undefined' ? window.innerHeight : 768
  const left = Math.max(8, Math.min(vw - 240, anchorRect.right + 6))
  const top = Math.max(8, Math.min(vh - 220, anchorRect.top))

  const inlineOption = LAYOUT_WRAP_OPTIONS[0]
  const wrappingOptions = LAYOUT_WRAP_OPTIONS.slice(1)

  return (
    <div
      ref={ref}
      className="doc-layout-popover ui-motion-pop ui-motion-pop--right"
      data-state={dataState}
      role="dialog"
      aria-label="Layout Options"
      style={{ left: `${left}px`, top: `${top}px` }}
      onMouseDown={(e) => e.stopPropagation()}
    >
      <div className="doc-layout-popover-title">Layout Options</div>
      <div className="doc-layout-popover-inline-row">
        <button
          type="button"
          className="doc-layout-popover-btn"
          data-wrap-mode={inlineOption.mode}
          aria-pressed={activeWrap === inlineOption.mode}
          onClick={() => {
            onSelectWrap(inlineOption.mode)
            onClose()
          }}
        >
          <WrapMiniIcon mode={inlineOption.mode} />
          <span>{inlineOption.label}</span>
        </button>
      </div>
      <div className="doc-layout-popover-section">With Text Wrapping</div>
      <div className="doc-layout-popover-grid">
        {wrappingOptions.map((opt) => (
          <button
            key={opt.mode}
            type="button"
            className="doc-layout-popover-btn"
            data-wrap-mode={opt.mode}
            aria-pressed={activeWrap === opt.mode}
            onClick={() => {
              onSelectWrap(opt.mode)
              onClose()
            }}
          >
            <WrapMiniIcon mode={opt.mode} />
            <span>{opt.label}</span>
          </button>
        ))}
      </div>
      {canCrop && onStartCrop && (
        <div className="doc-layout-popover-footer">
          <button
            type="button"
            className="doc-layout-popover-crop-btn"
            onClick={() => {
              onClose()
              onStartCrop()
            }}
          >
            Crop on Canvas
          </button>
        </div>
      )}
    </div>
  )
}
