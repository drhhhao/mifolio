import { memo, useCallback, useEffect, useRef, useState } from 'react'
import type { Ref } from 'react'
import { useDismissablePopover, usePresence, useSpringActiveGlide } from '@mifolio/ui'
import { useI18n } from '../i18n/locale'
import type { ComputedSnapshot } from '../preview/inspector-protocol'
import { ColorPop } from './ColorField'
import { backgroundPickStyles } from '../document/background-style'
import {
  flipImage,
  imageAlignOf,
  imageAlignStyles,
  parseImageTransform,
  rotateImage,
  transformStyles,
} from '../document/image-style'
import {
  IconAlignCenter,
  IconAlignJustify,
  IconAlignLeft,
  IconAlignRight,
  IconCopy,
  IconCrop,
  IconFlipH,
  IconFlipV,
  IconMoveDown,
  IconMoveUp,
  IconRemoveBg,
  IconReplacePicture,
  IconRotateLeft,
  IconRotateRight,
  IconSliders,
  IconTrash,
} from './icons'

export type StyleEdit = (styles: Record<string, string | null>) => void

interface Props {
  barRef?: Ref<HTMLDivElement>
  sid?: number
  left: number
  top: number
  below?: boolean
  dataState?: 'open' | 'closing'
  computed: ComputedSnapshot
  /** live pokes not yet written to the source; newer than the snapshot, which round-trips through the frame */
  pending: Record<string, string | null>
  /** the element has one editable text run */
  canEditText: boolean
  onStyle: StyleEdit
  onEditText: () => void
  onReplaceImage: () => void
  onCropImage: () => void
  onCutoutImage: () => void
  tag: string
  onMove: (dir: -1 | 1) => void
  onDuplicate: () => void
  onDelete: () => void
  panelOpen: boolean
  onTogglePanel: () => void
}

const FONT_STEP = 2
const MIN_FONT = 8

export function fontSizeNumber(computed: ComputedSnapshot): number {
  const n = Number(computed.fontSize)
  return Number.isFinite(n) && n > 0 ? n : 16
}

const stop = (e: React.MouseEvent) => e.preventDefault()

/** middle of the bar for text-bearing elements: B / I, font size, colours, text-align */
function TextTools(p: Props) {
  const { t } = useI18n()
  const [colorOpen, setColorOpen] = useState(false)
  const [colorTarget, setColorTarget] = useState<'text' | 'background'>('text')
  const colorPopPresence = usePresence(colorOpen)
  const colorRef = useRef<HTMLSpanElement>(null)
  const popRef = useRef<HTMLDivElement>(null)
  const colorTabsRef = useRef<HTMLDivElement>(null)
  const colorTabIndicatorRef = useRef<HTMLSpanElement>(null)
  const alignTrackRef = useRef<HTMLDivElement>(null)
  const alignIndicatorRef = useRef<HTMLSpanElement>(null)
  useEffect(() => {
    setColorOpen(false)
  }, [p.sid])
  useEffect(() => {
    if (p.dataState === 'closing') setColorOpen(false)
  }, [p.dataState])
  useDismissablePopover(colorOpen, () => setColorOpen(false), {
    inside: () => [colorRef.current, popRef.current],
  })

  const findColorTab = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('button[data-tab-key]')
    for (const el of items) {
      if (el.dataset.tabKey === key) return el
    }
    return null
  }, [])

  const findAlignBtn = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.hx-float-btn[data-align-key]')
    for (const el of items) {
      if (el.dataset.alignKey === key) return el
    }
    return null
  }, [])

  const activeTextAlign = ['left', 'center', 'right', 'justify'].includes(p.computed.textAlign)
    ? p.computed.textAlign
    : null

  useSpringActiveGlide({
    containerRef: colorTabsRef,
    indicatorRef: colorTabIndicatorRef,
    activeKey: colorPopPresence.present ? colorTarget : null,
    findElement: findColorTab,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })

  useSpringActiveGlide({
    containerRef: alignTrackRef,
    indicatorRef: alignIndicatorRef,
    activeKey: activeTextAlign,
    findElement: findAlignBtn,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })
  const bold = Number(p.computed.fontWeight) >= 600
  const italic = p.computed.fontStyle === 'italic'
  const size = fontSizeNumber(p.computed)
  return (
    <>
      <button
        type="button"
        className={`hx-float-btn${bold ? ' on' : ''}`}
        data-tip={t('fmtBold')}
        aria-label={t('fmtBold')}
        aria-pressed={bold}
        onMouseDown={stop}
        onClick={() => p.onStyle({ 'font-weight': bold ? '400' : '700' })}
      >
        <b>B</b>
      </button>
      <button
        type="button"
        className={`hx-float-btn${italic ? ' on' : ''}`}
        data-tip={t('fmtItalic')}
        aria-label={t('fmtItalic')}
        aria-pressed={italic}
        onMouseDown={stop}
        onClick={() => p.onStyle({ 'font-style': italic ? 'normal' : 'italic' })}
      >
        <i>I</i>
      </button>
      <span className="hx-float-sep" />
      <button
        type="button"
        className="hx-float-btn"
        data-tip={t('fontSizeDec')}
        aria-label={t('fontSizeDec')}
        onMouseDown={stop}
        onClick={() => p.onStyle({ 'font-size': `${Math.max(MIN_FONT, size - FONT_STEP)}px` })}
      >
        −
      </button>
      <span className="hx-float-size" aria-label={t('fontSize')}>
        {size}
      </span>
      <button
        type="button"
        className="hx-float-btn"
        data-tip={t('fontSizeInc')}
        aria-label={t('fontSizeInc')}
        onMouseDown={stop}
        onClick={() => p.onStyle({ 'font-size': `${size + FONT_STEP}px` })}
      >
        +
      </button>
      <span className="hx-float-sep" />
      <span className="hx-float-pop-host" ref={colorRef}>
        <button
          type="button"
          className={`hx-float-btn${colorOpen ? ' on' : ''}`}
          data-tip={t('color')}
          aria-label={t('color')}
          aria-expanded={colorOpen}
          onMouseDown={stop}
          onClick={() => setColorOpen((v) => !v)}
        >
          <span className="hx-float-dot" style={{ background: p.computed.color || '#000' }} />
        </button>
        {colorPopPresence.present && (
          <ColorPop
            dataState={colorPopPresence.dataState}
            popRef={popRef}
            track={`${p.left}:${p.top}`}
            anchor={colorRef.current}
            value={colorTarget === 'text' ? p.computed.color : p.computed.background}
            none={colorTarget === 'background'}
            onPick={(hex) =>
              colorTarget === 'text'
                ? hex && p.onStyle({ color: hex })
                : p.onStyle(backgroundPickStyles(hex, p.computed.backgroundImage))
            }
            onClose={() => setColorOpen(false)}
          >
            <div className="hx-color-tabs" role="tablist" ref={colorTabsRef}>
              <span
                className="hx-color-tab-indicator"
                ref={colorTabIndicatorRef}
                aria-hidden="true"
              />
              {(['text', 'background'] as const).map((target) => (
                <button
                  key={target}
                  type="button"
                  role="tab"
                  data-tab-key={target}
                  className={colorTarget === target ? 'on' : ''}
                  aria-selected={colorTarget === target}
                  onClick={() => setColorTarget(target)}
                >
                  {t(target === 'text' ? 'textLabel' : 'background')}
                </button>
              ))}
            </div>
          </ColorPop>
        )}
      </span>
      <span className="hx-float-sep" />
      <div className="hx-float-seg" ref={alignTrackRef}>
        <span className="hx-float-seg-indicator" ref={alignIndicatorRef} aria-hidden="true" />
        {(
          [
            ['left', 'alignLeft', IconAlignLeft],
            ['center', 'alignCenter', IconAlignCenter],
            ['right', 'alignRight', IconAlignRight],
            ['justify', 'alignJustify', IconAlignJustify],
          ] as const
        ).map(([value, key, Icon]) => (
          <button
            key={value}
            type="button"
            data-align-key={value}
            className={`hx-float-btn${p.computed.textAlign === value ? ' on' : ''}`}
            data-tip={t(key)}
            aria-label={t(key)}
            aria-pressed={p.computed.textAlign === value}
            onMouseDown={stop}
            onClick={() => p.onStyle({ 'text-align': value })}
          >
            <Icon size={16} />
          </button>
        ))}
      </div>
      <span className="hx-float-sep" />
    </>
  )
}

/** middle of the bar for <img>: replace, mirror, quarter-turn, block alignment */
function ImageTools(p: Props) {
  const { t } = useI18n()
  // rapid clicks must compose on what was just written, not on the snapshot still in flight
  const inline = (prop: string, snapshot: string) =>
    prop in p.pending ? (p.pending[prop] ?? '') : snapshot
  const current = parseImageTransform(inline('transform', p.computed.transform))
  const align = imageAlignOf(
    inline('margin-left', p.computed.marginLeft),
    inline('margin-right', p.computed.marginRight),
  )
  const alignTrackRef = useRef<HTMLDivElement>(null)
  const alignIndicatorRef = useRef<HTMLSpanElement>(null)

  const findAlignBtn = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.hx-float-btn[data-align-key]')
    for (const el of items) {
      if (el.dataset.alignKey === key) return el
    }
    return null
  }, [])

  useSpringActiveGlide({
    containerRef: alignTrackRef,
    indicatorRef: alignIndicatorRef,
    activeKey: align,
    findElement: findAlignBtn,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })
  const buttons = [
    ['imageFlipH', IconFlipH, () => p.onStyle(transformStyles(flipImage(current, 'h')))],
    ['imageFlipV', IconFlipV, () => p.onStyle(transformStyles(flipImage(current, 'v')))],
    ['imageRotateLeft', IconRotateLeft, () => p.onStyle(transformStyles(rotateImage(current, -1)))],
    [
      'imageRotateRight',
      IconRotateRight,
      () => p.onStyle(transformStyles(rotateImage(current, 1))),
    ],
  ] as const
  return (
    <>
      <button
        type="button"
        className="hx-float-btn"
        data-tip={t('imageReplace')}
        aria-label={t('imageReplace')}
        onMouseDown={stop}
        onClick={p.onReplaceImage}
      >
        <IconReplacePicture size={18} />
      </button>
      <button
        type="button"
        className="hx-float-btn"
        data-tip={t('imageCrop')}
        aria-label={t('imageCrop')}
        onMouseDown={stop}
        onClick={p.onCropImage}
      >
        <IconCrop size={16} />
      </button>
      <button
        type="button"
        className="hx-float-btn"
        data-tip={t('imageRemoveBg')}
        aria-label={t('imageRemoveBg')}
        onMouseDown={stop}
        onClick={p.onCutoutImage}
      >
        <IconRemoveBg size={16} />
      </button>
      <span className="hx-float-sep" />
      {buttons.map(([key, Icon, onClick]) => (
        <button
          key={key}
          type="button"
          className="hx-float-btn"
          data-tip={t(key)}
          aria-label={t(key)}
          onMouseDown={stop}
          onClick={onClick}
        >
          <Icon size={16} />
        </button>
      ))}
      <span className="hx-float-sep" />
      <div className="hx-float-seg" ref={alignTrackRef}>
        <span className="hx-float-seg-indicator" ref={alignIndicatorRef} aria-hidden="true" />
        {(
          [
            ['left', 'alignLeft', IconAlignLeft],
            ['center', 'alignCenter', IconAlignCenter],
            ['right', 'alignRight', IconAlignRight],
          ] as const
        ).map(([value, key, Icon]) => (
          <button
            key={value}
            type="button"
            data-align-key={value}
            className={`hx-float-btn${align === value ? ' on' : ''}`}
            data-tip={t(key)}
            aria-label={t(key)}
            aria-pressed={align === value}
            onMouseDown={stop}
            onClick={() => p.onStyle(imageAlignStyles(value))}
          >
            <Icon size={16} />
          </button>
        ))}
      </div>
      <span className="hx-float-sep" />
    </>
  )
}

/** floating toolbar over the selected preview element (MaxGen / AI Design style) */
export const FloatToolbar = memo(function FloatToolbar(p: Props) {
  const { t } = useI18n()
  const [gliding, setGliding] = useState(false)
  const state = p.dataState ?? 'open'

  // Snap to the initial selection coordinates on first paint, then enable light damped
  // coordinate gliding (160ms var(--ease-damped)) while already visible.
  useEffect(() => {
    let raf2 = 0
    const raf1 = window.requestAnimationFrame(() => {
      raf2 = window.requestAnimationFrame(() => setGliding(true))
    })
    return () => {
      window.cancelAnimationFrame(raf1)
      if (raf2) window.cancelAnimationFrame(raf2)
    }
  }, [])

  return (
    <div
      className={`hx-float-pos${gliding && state !== 'closing' ? ' is-gliding' : ''}`}
      style={{ transform: `translate3d(${p.left}px, ${p.top}px, 0)` }}
    >
      <div
        ref={p.barRef}
        className="hx-float ui-motion-pop"
        data-placement={p.below ? 'below' : 'above'}
        data-state={state}
        aria-hidden={state === 'closing' || undefined}
        role="toolbar"
        aria-label={t('elementToolbar')}
        onMouseDown={(e) => e.stopPropagation()}
      >
        {p.tag === 'img' ? <ImageTools {...p} /> : <TextTools {...p} />}
        {p.canEditText && (
          <button
            type="button"
            className="hx-float-btn text"
            onMouseDown={stop}
            onClick={p.onEditText}
          >
            {t('editText')}
          </button>
        )}
        <button
          type="button"
          className="hx-float-btn"
          data-tip={t('elementMoveUp')}
          aria-label={t('elementMoveUp')}
          onMouseDown={stop}
          onClick={() => p.onMove(-1)}
        >
          <IconMoveUp size={16} />
        </button>
        <button
          type="button"
          className="hx-float-btn"
          data-tip={t('elementMoveDown')}
          aria-label={t('elementMoveDown')}
          onMouseDown={stop}
          onClick={() => p.onMove(1)}
        >
          <IconMoveDown size={16} />
        </button>
        <button
          type="button"
          className="hx-float-btn"
          data-tip={t('elementDuplicate')}
          aria-label={t('elementDuplicate')}
          onMouseDown={stop}
          onClick={p.onDuplicate}
        >
          <IconCopy size={16} />
        </button>
        <button
          type="button"
          className="hx-float-btn danger"
          data-tip={t('elementDelete')}
          aria-label={t('elementDelete')}
          onMouseDown={stop}
          onClick={p.onDelete}
        >
          <IconTrash size={16} />
        </button>
        <span className="hx-float-sep" />
        <button
          type="button"
          className={`hx-float-btn${p.panelOpen ? ' on' : ''}`}
          data-tip={t('stylePanel')}
          aria-label={t('stylePanel')}
          aria-pressed={p.panelOpen}
          onMouseDown={stop}
          onClick={p.onTogglePanel}
        >
          <IconSliders size={16} />
        </button>
      </div>
    </div>
  )
})
