import { memo, useCallback, useLayoutEffect, useRef, useState } from 'react'
import type { RefObject } from 'react'
import {
  RibbonEdgeScroll,
  RibbonToggleButton,
  useDismissablePopover,
  usePresence,
  useRibbonCollapse,
  useSpringActiveGlide,
} from '@mifolio/ui'
import { useI18n } from '../i18n/locale'
import type { StringKey } from '../i18n/locale'
import type { InsertKind, InsertOptions } from '../document/insert-presets'
import {
  IconBullets,
  IconButton,
  IconChevronDown,
  IconCode,
  IconDivider,
  IconExpand,
  IconGlobe,
  IconHeading,
  IconPlay,
  IconPicture,
  IconPilcrow,
  IconPlus,
  IconPreview,
  IconRedo,
  IconSave,
  IconSearch,
  IconSection,
  IconSliders,
  IconSplitView,
  IconTable,
  IconUndo,
} from './icons'

export type ViewMode = 'preview' | 'split' | 'source'

export const VIEW_MODES: ViewMode[] = ['preview', 'split', 'source']

const VIEW_LABEL: Record<ViewMode, StringKey> = {
  preview: 'viewPreview',
  split: 'viewSplit',
  source: 'viewSource',
}

const VIEW_ICON: Record<ViewMode, (p: { size?: number }) => React.JSX.Element> = {
  preview: IconPreview,
  split: IconSplitView,
  source: IconCode,
}

interface Props {
  disabled: boolean
  dirty: boolean
  onSave: () => void
  onSaveAs: () => void
  onFind: () => void
  canUndo: boolean
  canRedo: boolean
  onUndo: () => void
  onRedo: () => void
  autoSave: boolean
  onToggleAutoSave: (on: boolean) => void
  view: ViewMode
  onView: (view: ViewMode) => void
  canInsert: boolean
  /** images come from a picked file by default; `url` places a remote image instead; tables take the picker's rows × cols */
  onInsert: (kind: InsertKind, opts?: InsertOptions) => void
  /** replace a still-blank page with the document skeleton, in the UI language */
  onInsertSkeleton: () => void
  /** false once the page has content: a skeleton would only duplicate the document */
  canInsertSkeleton: boolean
  canvasMode: CanvasMode
  onPresent: (kind: PresentKind) => void
  panelOpen?: boolean
  onTogglePanel?: () => void
}

export type CanvasMode = 'edit' | 'present'

/** tab = chrome-free in this view; fullscreen = tab + the whole screen; newTab = a separate present tab/window */
export type PresentKind = 'tab' | 'fullscreen' | 'newTab'
const PRESENT_ITEMS: Array<{
  kind: PresentKind
  label: StringKey
  Icon: (p: { size?: number }) => React.JSX.Element
}> = [
  { kind: 'tab', label: 'presentInTab', Icon: IconExpand },
  { kind: 'fullscreen', label: 'presentFullscreen', Icon: IconPlay },
  { kind: 'newTab', label: 'presentNewTab', Icon: IconGlobe },
]

const INSERT_LABEL: Record<InsertKind, StringKey> = {
  heading: 'insertHeading',
  paragraph: 'insertParagraph',
  list: 'insertList',
  button: 'insertButton',
  image: 'insertImage',
  table: 'insertTable',
  section: 'insertSection',
  divider: 'insertDivider',
}

type InsertIcon = (p: { size?: number }) => React.JSX.Element

/** the everyday kinds sit on the ribbon; the rest live under "More" */
const MORE_KINDS: Array<{ kind: InsertKind; Icon: InsertIcon }> = [
  { kind: 'list', Icon: IconBullets },
  { kind: 'button', Icon: IconButton },
  { kind: 'section', Icon: IconSection },
  { kind: 'divider', Icon: IconDivider },
]

/** which insert popover is open: the image-URL form, the table size grid or the "More" menu */
type InsertPopover = 'imageUrl' | 'table' | 'more'

const TABLE_PICKER_ROWS = 8
const TABLE_PICKER_COLS = 10

const ICON = 20

/** Keep a fixed ribbon menu/picker inside the viewport even when its trigger is
 *  partially scrolled past the left or right edge of .ribbon-body. */
function useClampFixedPopover(
  active: boolean,
  anchorRef: RefObject<HTMLElement | null>,
  popRef: RefObject<HTMLElement | null>,
  alignEnd = false,
): void {
  useLayoutEffect(() => {
    if (!active) return
    const place = () => {
      const el = popRef.current
      const anchor = anchorRef.current
      if (!el || !anchor) return
      const w = el.offsetWidth
      const h = el.offsetHeight
      if (w <= 0 || h <= 0) return
      const ar = anchor.getBoundingClientRect()
      const pad = 8
      const vw = window.innerWidth
      const vh = window.innerHeight
      let left = alignEnd ? ar.right - w : ar.left
      if (!alignEnd && left + w > vw - pad && ar.right - w >= pad) left = ar.right - w
      if (alignEnd && left < pad && ar.left + w <= vw - pad) left = ar.left
      left = Math.max(pad, Math.min(left, vw - pad - w))
      let top = ar.bottom + 5
      if (top + h > vh - pad && ar.top - 5 - h >= pad) top = ar.top - 5 - h
      top = Math.max(pad, Math.min(top, vh - pad - h))
      el.style.setProperty('position-anchor', 'auto')
      el.style.setProperty('position-try-fallbacks', 'none')
      el.style.setProperty('position-visibility', 'always')
      el.style.marginLeft = ''
      el.style.marginRight = ''
      el.style.marginTop = ''
      el.style.marginBottom = ''
      delete el.dataset.mifolioClampX
      delete el.dataset.mifolioClampXProp
      delete el.dataset.mifolioClampY
      delete el.dataset.mifolioClampYProp
      el.style.left = `${Math.round(left)}px`
      el.style.top = `${Math.round(top)}px`
      el.style.right = 'auto'
      el.style.bottom = 'auto'
    }
    place()
    window.addEventListener('resize', place)
    window.addEventListener('scroll', place, true)
    return () => {
      window.removeEventListener('resize', place)
      window.removeEventListener('scroll', place, true)
    }
  }, [active, anchorRef, popRef, alignEnd])
}

export const Ribbon = memo(function Ribbon(p: Props) {
  const { t } = useI18n()
  const collapse = useRibbonCollapse('htmlapp.ribbonCollapsed', {
    collapse: t('ribbonCollapse'),
    expand: t('ribbonExpand'),
  })
  const [presentOpen, setPresentOpen] = useState(false)
  const presentRef = useRef<HTMLDivElement>(null)
  const presentPopRef = useRef<HTMLDivElement>(null)
  const viewTrackRef = useRef<HTMLDivElement>(null)
  const viewIndicatorRef = useRef<HTMLSpanElement>(null)

  const findViewItem = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.seg-pill-item[data-seg-key]')
    for (const el of items) {
      if (el.dataset.segKey === key) return el
    }
    return null
  }, [])

  useSpringActiveGlide({
    containerRef: viewTrackRef,
    indicatorRef: viewIndicatorRef,
    activeKey: p.view,
    findElement: findViewItem,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })
  useDismissablePopover(presentOpen, () => setPresentOpen(false), {
    inside: () => [presentRef.current],
    escape: true,
  })
  const presentPresence = usePresence(presentOpen)
  useClampFixedPopover(presentPresence.present, presentRef, presentPopRef, true)

  const [insertPop, setInsertPop] = useState<InsertPopover | null>(null)
  const [imageUrl, setImageUrl] = useState('')
  /** hovered table size in the picker grid; 0 × 0 = nothing hovered */
  const [grid, setGrid] = useState({ r: 0, c: 0 })
  const imageRef = useRef<HTMLDivElement>(null)
  const tableRef = useRef<HTMLDivElement>(null)
  const moreRef = useRef<HTMLDivElement>(null)
  const imagePopRef = useRef<HTMLFormElement>(null)
  const tablePopRef = useRef<HTMLDivElement>(null)
  const morePopRef = useRef<HTMLDivElement>(null)
  const closeInsert = () => {
    setInsertPop(null)
  }
  const toggleInsert = (pop: InsertPopover) => {
    if (insertPop === pop) {
      closeInsert()
      return
    }
    if (pop === 'imageUrl') setImageUrl('')
    if (pop === 'table') setGrid({ r: 0, c: 0 })
    setInsertPop(pop)
  }
  useDismissablePopover(insertPop !== null, closeInsert, {
    inside: () => [imageRef.current, tableRef.current, moreRef.current],
    escape: true,
  })
  const imageUrlPresence = usePresence(insertPop === 'imageUrl')
  const tablePresence = usePresence(insertPop === 'table')
  const morePresence = usePresence(insertPop === 'more')
  useClampFixedPopover(imageUrlPresence.present, imageRef, imagePopRef)
  useClampFixedPopover(tablePresence.present, tableRef, tablePopRef)
  useClampFixedPopover(morePresence.present, moreRef, morePopRef)
  const submitImageUrl = () => {
    const url = imageUrl.trim()
    if (!url) return
    closeInsert()
    p.onInsert('image', { url })
  }
  const insert = (kind: InsertKind, opts?: InsertOptions) => {
    closeInsert()
    p.onInsert(kind, opts)
  }

  const off = p.disabled
  const insertOff = off || !p.canInsert

  return (
    <div className={`ribbon ${collapse.rootClass}`} ref={collapse.rootRef}>
      <div className="ribbon-tabs">
        <div className="ribbon-tabs-left">
          <div className="qat-bar">
            <button
              type="button"
              className="qa-btn"
              data-tip={t('save')}
              aria-label={t('save')}
              disabled={off || !p.dirty}
              onMouseDown={(e) => e.preventDefault()}
              onClick={p.onSave}
            >
              <IconSave size={15} />
            </button>
            <button
              type="button"
              className="qa-btn qa-save-as"
              data-tip={t('saveAs')}
              aria-label={t('saveAs')}
              disabled={off}
              onMouseDown={(e) => e.preventDefault()}
              onClick={p.onSaveAs}
            >
              {t('saveAs')}
            </button>
            <span className="qat-sep" aria-hidden="true" />
            <button
              type="button"
              className="qa-btn"
              data-tip={t('undo')}
              aria-label={t('undo')}
              disabled={off || !p.canUndo}
              onMouseDown={(e) => e.preventDefault()}
              onClick={p.onUndo}
            >
              <IconUndo size={15} />
            </button>
            <button
              type="button"
              className="qa-btn"
              data-tip={t('redo')}
              aria-label={t('redo')}
              disabled={off || !p.canRedo}
              onMouseDown={(e) => e.preventDefault()}
              onClick={p.onRedo}
            >
              <IconRedo size={15} />
            </button>
            <button
              type="button"
              className="qa-btn"
              data-tip={t('findTip')}
              aria-label={t('findTip')}
              disabled={off}
              onMouseDown={(e) => e.preventDefault()}
              onClick={p.onFind}
            >
              <IconSearch size={15} />
            </button>
            <span className="qat-sep" aria-hidden="true" />
            <label
              className={`autosave-toggle${p.autoSave ? ' on' : ''}`}
              data-tip={t('autoSaveTip')}
            >
              <span className="autosave-knob" />
              <span className="autosave-text">{t('autoSave')}</span>
              <input
                type="checkbox"
                checked={p.autoSave}
                onChange={(e) => p.onToggleAutoSave(e.target.checked)}
              />
            </label>
          </div>

          <div
            className="seg-pill-track"
            role="tablist"
            aria-label={t('viewPreview')}
            ref={viewTrackRef}
          >
            <span className="seg-pill-indicator" ref={viewIndicatorRef} aria-hidden="true" />
            {VIEW_MODES.map((mode) => {
              const Icon = VIEW_ICON[mode]
              return (
                <button
                  key={mode}
                  type="button"
                  role="tab"
                  data-seg-key={mode}
                  className={`rb-view seg-pill-item${p.view === mode ? ' active' : ''}`}
                  aria-selected={p.view === mode}
                  data-tip={t(VIEW_LABEL[mode])}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => p.onView(mode)}
                >
                  <Icon size={14} />
                  <span>{t(VIEW_LABEL[mode])}</span>
                </button>
              )
            })}
          </div>
        </div>

        <div className="ribbon-right-meta">
          <div className="rb-menu-wrap" ref={presentRef}>
            <button
              type="button"
              className={`cta-pill-sm${p.canvasMode === 'present' ? ' active' : ''}`}
              data-tip={t('modePresent')}
              aria-haspopup="menu"
              aria-expanded={presentOpen}
              disabled={off}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => setPresentOpen((v) => !v)}
            >
              <IconPlay size={13} />
              <span>{t('modePresent')}</span>
              <IconChevronDown size={12} className="ui-motion-caret" />
            </button>
            {presentPresence.present && (
              <div
                ref={presentPopRef}
                className="rb-menu rb-menu-end ui-motion-pop"
                data-origin="top-right"
                data-state={presentPresence.dataState}
                aria-hidden={presentPresence.closing || undefined}
                role="menu"
              >
                {PRESENT_ITEMS.map(({ kind, label, Icon }) => (
                  <button
                    key={kind}
                    type="button"
                    role="menuitem"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      setPresentOpen(false)
                      p.onPresent(kind)
                    }}
                  >
                    <Icon size={16} />
                    {t(label)}
                  </button>
                ))}
              </div>
            )}
          </div>
          <RibbonToggleButton
            state={collapse}
            collapseLabel={t('ribbonCollapse')}
            expandLabel={t('ribbonExpand')}
          />
        </div>
      </div>

      <div className="ribbon-body" data-ribbon-body="">
        <div className="ribbon-group">
          <div className="ribbon-group-items">
            {/* the ribbon has no Insert tab: the row itself says what these buttons do */}
            <span className="rb-group-lead" aria-hidden="true">
              {t('ribbonGroupInsert')}
            </span>
            <button
              type="button"
              className="rb-btn rb-view"
              data-tip={t('insertHeading')}
              disabled={insertOff}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => insert('heading')}
            >
              <IconHeading size={ICON} />
              <span>{t('insertHeading')}</span>
            </button>
            <button
              type="button"
              className="rb-btn rb-view"
              data-tip={t('insertParagraph')}
              disabled={insertOff}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => insert('paragraph')}
            >
              <IconPilcrow size={ICON} />
              <span>{t('insertParagraph')}</span>
            </button>
            <div className="rb-menu-wrap rb-split" ref={imageRef}>
              <button
                type="button"
                className="rb-btn rb-view rb-split-main"
                data-tip={t('insertImage')}
                disabled={insertOff}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => insert('image')}
              >
                <IconPicture size={ICON} />
                <span>{t('insertImage')}</span>
              </button>
              <button
                type="button"
                className={`rb-btn rb-split-caret${insertPop === 'imageUrl' ? ' active' : ''}`}
                data-tip={t('insertImageUrl')}
                aria-label={t('insertImageUrl')}
                aria-haspopup="dialog"
                aria-expanded={insertPop === 'imageUrl'}
                disabled={insertOff}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => toggleInsert('imageUrl')}
              >
                <IconChevronDown size={14} className="ui-motion-caret" />
              </button>
              {imageUrlPresence.present && (
                <form
                  ref={imagePopRef}
                  className="rb-menu rb-url-form ui-motion-pop"
                  data-state={imageUrlPresence.dataState}
                  aria-hidden={imageUrlPresence.closing || undefined}
                  onSubmit={(e) => {
                    e.preventDefault()
                    submitImageUrl()
                  }}
                >
                  <input
                    type="url"
                    autoFocus
                    placeholder="https://"
                    value={imageUrl}
                    onChange={(e) => setImageUrl(e.target.value)}
                  />
                  <button type="submit" className="rb-url-submit" disabled={!imageUrl.trim()}>
                    {t('insertConfirm')}
                  </button>
                </form>
              )}
            </div>
            <div className="rb-menu-wrap" ref={tableRef}>
              <button
                type="button"
                className={`rb-btn rb-view${insertPop === 'table' ? ' active' : ''}`}
                data-tip={t('insertTable')}
                aria-haspopup="dialog"
                aria-expanded={insertPop === 'table'}
                disabled={insertOff}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => toggleInsert('table')}
              >
                <IconTable size={ICON} />
                <span>{t('insertTable')}</span>
                <IconChevronDown size={14} className="ui-motion-caret" />
              </button>
              {tablePresence.present && (
                <div
                  ref={tablePopRef}
                  className="table-picker ui-motion-pop"
                  data-state={tablePresence.dataState}
                  aria-hidden={tablePresence.closing || undefined}
                  role="dialog"
                  aria-label={t('insertTablePickSize')}
                  onMouseLeave={() => {
                    if (!tablePresence.closing) setGrid({ r: 0, c: 0 })
                  }}
                >
                  <div className="table-picker-title">
                    {grid.r > 0
                      ? t('insertTableSize', { r: grid.r, c: grid.c })
                      : t('insertTablePickSize')}
                  </div>
                  <div className="table-picker-grid">
                    {Array.from({ length: TABLE_PICKER_ROWS }, (_, ri) =>
                      Array.from({ length: TABLE_PICKER_COLS }, (_, ci) => (
                        <button
                          key={`${ri}-${ci}`}
                          type="button"
                          className={`table-cell${ri < grid.r && ci < grid.c ? ' hot' : ''}`}
                          aria-label={t('insertTableSize', { r: ri + 1, c: ci + 1 })}
                          onMouseEnter={() => setGrid({ r: ri + 1, c: ci + 1 })}
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => insert('table', { rows: ri + 1, cols: ci + 1 })}
                        />
                      )),
                    )}
                  </div>
                </div>
              )}
            </div>
            <div className="rb-menu-wrap" ref={moreRef}>
              <button
                type="button"
                className={`rb-btn rb-view${insertPop === 'more' ? ' active' : ''}`}
                data-tip={t('insertMore')}
                aria-haspopup="menu"
                aria-expanded={insertPop === 'more'}
                disabled={insertOff}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => toggleInsert('more')}
              >
                <IconPlus size={ICON} />
                <span>{t('insertMore')}</span>
                <IconChevronDown size={14} className="ui-motion-caret" />
              </button>
              {morePresence.present && (
                <div
                  ref={morePopRef}
                  className="rb-menu ui-motion-pop"
                  data-state={morePresence.dataState}
                  aria-hidden={morePresence.closing || undefined}
                  role="menu"
                >
                  {MORE_KINDS.map(({ kind, Icon }) => (
                    <button
                      key={kind}
                      type="button"
                      role="menuitem"
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() => insert(kind)}
                    >
                      <Icon size={16} />
                      {t(INSERT_LABEL[kind])}
                    </button>
                  ))}
                  <button
                    type="button"
                    role="menuitem"
                    disabled={!p.canInsertSkeleton}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      closeInsert()
                      p.onInsertSkeleton()
                    }}
                  >
                    <IconCode size={16} />
                    {t('insertSkeleton')}
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>

        {p.onTogglePanel && (
          <div className="ribbon-group ribbon-group-end">
            <div className="ribbon-group-items">
              <button
                type="button"
                className={`html-style-toggle${p.panelOpen ? ' active' : ''}`}
                data-tip={t('stylePanel')}
                aria-label={t('stylePanel')}
                aria-pressed={!!p.panelOpen}
                disabled={off}
                onMouseDown={(e) => e.preventDefault()}
                onClick={p.onTogglePanel}
              >
                <IconSliders size={14} />
                <span>{t('stylePanel')}</span>
              </button>
            </div>
          </div>
        )}
      </div>
      <RibbonEdgeScroll />
    </div>
  )
})
