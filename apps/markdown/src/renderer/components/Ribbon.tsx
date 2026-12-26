import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { ReactNode, RefObject } from 'react'
import type { Editor } from '@tiptap/core'
import { useEditorState } from '@tiptap/react'
import {
  Dropdown,
  RibbonEdgeScroll,
  RibbonToggleButton,
  useDismissablePopover,
  usePresence,
  useRibbonCollapse,
  useSpringActiveGlide,
} from '@mifolio/ui'
import { useI18n } from '../i18n/locale'
import { MARKDOWN_THEME_IDS, type MarkdownTheme } from '../../shared/markdown-theme'
import type { MarkdownPageSize } from '../../shared/markdown-page'
import type { StringKey } from '../i18n/locale'
import { uiOp, type BlockType, type ListKind, type StylableMark } from '../editor/ops'
import { installRibbonFit } from './ribbon-fit'
import {
  IconBullets,
  IconHr,
  IconInlineCode,
  IconLink,
  IconNumbered,
  IconOutlineView,
  IconPicture,
  IconCloudUpload,
  IconProperties,
  IconRedo,
  IconSave,
  IconSearch,
  IconSourceCode,
  IconBacklinks,
  IconBlockLink,
  IconTag,
  IconGraph,
  IconSpellcheck,
  IconTable,
  IconTaskList,
  IconUndo,
  IconPalette,
} from './icons'

interface Props {
  editor: Editor | null
  disabled: boolean
  dirty: boolean
  onSave: () => void
  onSaveAs: () => void
  onFind: () => void
  autoSave: boolean
  onToggleAutoSave: (on: boolean) => void
  imageEnabled: boolean
  onInsertImage: () => void
  /** open the image host configuration (mifolio#388) */
  onImageHost: () => void
  frontmatterOpen: boolean
  onToggleFrontmatter: () => void
  /** the markdown source view, distinct from the .txt/.json `sourceMode` */
  sourceViewOpen: boolean
  onToggleSource: () => void
  outlineOpen: boolean
  onToggleOutline: () => void
  hasOutline: boolean
  backlinksOpen: boolean
  tagsOpen: boolean
  onToggleTags: () => void
  onToggleBacklinks: () => void
  graphOpen?: boolean
  onOpenGraph: () => void
  /** put a `[[Note#^id]]` for the block at the caret on the clipboard */
  onCopyBlockLink: () => void
  spellcheck: boolean
  onToggleSpellcheck: () => void
  mdTheme: MarkdownTheme
  onMarkdownTheme: (theme: MarkdownTheme) => void
  mdPageSize: MarkdownPageSize
  onMarkdownPageSize: (size: MarkdownPageSize) => void
  /**
   * A .txt/.json is edited as source, so every button that formats a block
   * document is hidden rather than left there to act on a document that does
   * not exist. Save, find and autosave still apply.
   */
  sourceMode?: boolean
  /** source mode: history lives in CodeMirror, not the TipTap editor */
  sourceHistory?: { canUndo: boolean; canRedo: boolean; undo(): void; redo(): void }
}

type BlockStyle = 'paragraph' | 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'h6' | 'quote' | 'codeBlock'

const STYLE_LABEL: Record<BlockStyle, StringKey> = {
  paragraph: 'styleParagraph',
  h1: 'styleH1',
  h2: 'styleH2',
  h3: 'styleH3',
  h4: 'styleH4',
  h5: 'styleH5',
  h6: 'styleH6',
  quote: 'styleQuote',
  codeBlock: 'styleCodeBlock',
}

function applyBlockStyle(editor: Editor, style: BlockStyle): void {
  const type: BlockType =
    style === 'quote'
      ? 'blockquote'
      : style === 'paragraph' || style === 'codeBlock'
        ? style
        : 'heading'
  const level = type === 'heading' ? Number(style.slice(1)) : undefined
  uiOp(editor, { op: 'setBlockType', target: 'selection', type, ...(level ? { level } : {}) })
}

const toggleStyle = (editor: Editor | null, style: StylableMark) =>
  editor && uiOp(editor, { op: 'setStyle', target: 'selection', style, mode: 'toggle' })

const toggleList = (editor: Editor | null, list: ListKind) =>
  editor && uiOp(editor, { op: 'toggleList', target: 'selection', list })

const MARKDOWN_THEME_LABELS: Record<Exclude<MarkdownTheme, 'default'>, string> = {
  'notion-light': 'Notion Light',
  'notion-dark': 'Notion Dark',
  'drake-dark': 'Drake Dark',
  blubook: 'Blubook',
  nord: 'Nord',
  newsprint: 'Newsprint',
}

/** Keep a fixed ribbon popover inside the viewport even when its trigger is
 *  partially scrolled past the left or right edge of .ribbon-body. */
function useClampFixedPopover(
  active: boolean,
  anchorRef: RefObject<HTMLElement | null>,
  popRef: RefObject<HTMLElement | null>,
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
      let left = ar.left
      if (left + w > vw - pad && ar.right - w >= pad) left = ar.right - w
      left = Math.max(pad, Math.min(left, vw - pad - w))
      let top = ar.bottom + 6
      if (top + h > vh - pad && ar.top - 6 - h >= pad) top = ar.top - 6 - h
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
  }, [active, anchorRef, popRef])
}

/** Paper theme picker: a ribbon button with a small theme list. Selecting a
 *  theme persists through the caller and re-scopes the paper via
 *  data-markdown-theme (see markdown-themes.css). */
function ThemePicker({
  mdTheme,
  disabled,
  onPick,
}: {
  mdTheme: MarkdownTheme
  disabled?: boolean
  onPick: (theme: MarkdownTheme) => void
}) {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const menuPresence = usePresence(open)
  const wrapRef = useRef<HTMLDivElement | null>(null)
  const popRef = useRef<HTMLDivElement | null>(null)
  useClampFixedPopover(menuPresence.present, wrapRef, popRef)
  useDismissablePopover(open, () => setOpen(false), {
    inside: () => [wrapRef.current],
  })
  return (
    <div className="md-theme-wrap" ref={wrapRef}>
      <IconBtn
        title={t('mdThemeTitle')}
        active={open}
        disabled={disabled}
        ariaHaspopup="menu"
        ariaExpanded={open}
        onClick={() => setOpen((v) => !v)}
      >
        <IconPalette size={18} />
      </IconBtn>
      {menuPresence.present && (
        <div
          ref={popRef}
          className="md-theme-menu ui-motion-pop"
          data-state={menuPresence.dataState}
          aria-hidden={menuPresence.closing || undefined}
          role="menu"
          aria-label={t('mdThemeTitle')}
        >
          {(
            ['default', ...MARKDOWN_THEME_IDS.filter((id) => id !== 'default')] as MarkdownTheme[]
          ).map((id) => (
            <button
              key={id}
              type="button"
              role="menuitemradio"
              aria-checked={mdTheme === id}
              className={`md-theme-item${mdTheme === id ? ' on' : ''}`}
              onClick={() => {
                setOpen(false)
                if (id !== mdTheme) onPick(id)
              }}
            >
              {id === 'default' ? t('mdThemeDefault') : MARKDOWN_THEME_LABELS[id]}
              {mdTheme === id && <span className="md-theme-check">✓</span>}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}

/** Page geometry (mifolio#2950): the reading width follows the picked sheet and the
    PDF export prints on it. 'auto' keeps the stock reading width. */
function PageSizePicker({
  mdPageSize,
  disabled,
  onPick,
}: {
  mdPageSize: MarkdownPageSize
  disabled?: boolean
  onPick: (size: MarkdownPageSize) => void
}) {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const menuPresence = usePresence(open)
  const wrapRef = useRef<HTMLDivElement | null>(null)
  const popRef = useRef<HTMLDivElement | null>(null)
  useClampFixedPopover(menuPresence.present, wrapRef, popRef)
  useDismissablePopover(open, () => setOpen(false), {
    inside: () => [wrapRef.current],
  })
  const items: Array<{ id: MarkdownPageSize; label: string }> = [
    { id: 'auto', label: t('mdPageSizeAuto') },
    { id: 'a4', label: `A4 · ${t('mdPageSizePortrait')}` },
    { id: 'a4-landscape', label: `A4 · ${t('mdPageSizeLandscape')}` },
    { id: 'letter', label: `Letter · ${t('mdPageSizePortrait')}` },
    { id: 'letter-landscape', label: `Letter · ${t('mdPageSizeLandscape')}` },
  ]
  return (
    <div className="md-theme-wrap" ref={wrapRef}>
      <IconBtn
        title={t('mdPageSizeTitle')}
        active={open}
        disabled={disabled}
        ariaHaspopup="menu"
        ariaExpanded={open}
        onClick={() => setOpen((v) => !v)}
      >
        <IconProperties size={18} />
      </IconBtn>
      {menuPresence.present && (
        <div
          ref={popRef}
          className="md-theme-menu ui-motion-pop"
          data-state={menuPresence.dataState}
          aria-hidden={menuPresence.closing || undefined}
          role="menu"
          aria-label={t('mdPageSizeTitle')}
        >
          {items.map(({ id, label }) => (
            <button
              key={id}
              type="button"
              role="menuitemradio"
              aria-checked={mdPageSize === id}
              className={`md-theme-item${mdPageSize === id ? ' on' : ''}`}
              onClick={() => {
                setOpen(false)
                if (id !== mdPageSize) onPick(id)
              }}
            >
              {label}
              {mdPageSize === id && <span className="md-theme-check">✓</span>}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}

function IconBtn({
  title,
  active,
  disabled,
  ariaHaspopup,
  ariaExpanded,
  onClick,
  children,
}: {
  title: string
  active?: boolean
  disabled?: boolean
  ariaHaspopup?: 'menu' | 'dialog' | 'listbox' | 'true'
  ariaExpanded?: boolean
  onClick: () => void
  children: ReactNode
}) {
  return (
    <button
      type="button"
      className={`rb-btn${active ? ' active' : ''}`}
      data-tip={title}
      aria-label={title}
      aria-haspopup={ariaHaspopup}
      aria-expanded={ariaExpanded}
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      {children}
    </button>
  )
}

export function Ribbon({
  editor,
  disabled,
  dirty,
  onSave,
  onSaveAs,
  onFind,
  autoSave,
  onToggleAutoSave,
  imageEnabled,
  onInsertImage,
  onImageHost,
  frontmatterOpen,
  onToggleFrontmatter,
  sourceViewOpen,
  onToggleSource,
  outlineOpen,
  onToggleOutline,
  hasOutline,
  backlinksOpen,
  tagsOpen,
  onToggleTags,
  onToggleBacklinks,
  graphOpen = false,
  onOpenGraph,
  onCopyBlockLink,
  spellcheck,
  onToggleSpellcheck,
  mdTheme,
  onMarkdownTheme,
  mdPageSize,
  onMarkdownPageSize,
  sourceMode = false,
  sourceHistory,
}: Props) {
  const { t } = useI18n()
  const collapse = useRibbonCollapse('mdapp.ribbonCollapsed', {
    collapse: t('ribbonCollapse'),
    expand: t('ribbonExpand'),
  })
  // a narrow window takes spacing, then the big captions, before the band scrolls
  const ribbonRoot = collapse.rootRef
  const modeTrackRef = useRef<HTMLDivElement>(null)
  const modeIndicatorRef = useRef<HTMLSpanElement>(null)
  const activeModeKey = sourceMode ? null : graphOpen ? 'graph' : sourceViewOpen ? 'source' : 'rich'

  const findSegItem = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.md-seg-item[data-seg-key]')
    for (const el of items) {
      if (el.dataset.segKey === key) return el
    }
    return null
  }, [])

  useSpringActiveGlide({
    containerRef: modeTrackRef,
    indicatorRef: modeIndicatorRef,
    activeKey: activeModeKey,
    findElement: findSegItem,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })
  useEffect(() => {
    const root = ribbonRoot.current
    return root ? installRibbonFit(root) : undefined
  }, [ribbonRoot])

  const [linkOpen, setLinkOpen] = useState(false)
  const linkPresence = usePresence(linkOpen)
  const [linkUrl, setLinkUrl] = useState('')
  const linkInputRef = useRef<HTMLInputElement>(null)
  const linkAnchorRef = useRef<HTMLSpanElement>(null)
  const linkPopRef = useRef<HTMLSpanElement>(null)
  useClampFixedPopover(linkPresence.present, linkAnchorRef, linkPopRef)

  const state = useEditorState({
    editor,
    selector: ({ editor: e }) => {
      if (!e) return null
      const style: BlockStyle = e.isActive('codeBlock')
        ? 'codeBlock'
        : e.isActive('blockquote')
          ? 'quote'
          : e.isActive('heading')
            ? (`h${e.getAttributes('heading').level}` as BlockStyle)
            : 'paragraph'
      return {
        style,
        empty: e.isEmpty,
        bold: e.isActive('bold'),
        italic: e.isActive('italic'),
        strike: e.isActive('strike'),
        highlight: e.isActive('highlight'),
        code: e.isActive('code'),
        link: e.isActive('link'),
        bullet: e.isActive('bulletList'),
        ordered: e.isActive('orderedList'),
        task: e.isActive('taskList'),
        canUndo: e.can().undo(),
        canRedo: e.can().redo(),
      }
    },
  })

  useEffect(() => {
    if (linkOpen) linkInputRef.current?.focus()
  }, [linkOpen])

  useDismissablePopover(linkOpen, () => setLinkOpen(false), {
    inside: () => [linkAnchorRef.current],
  })

  // editor-shaped commands stand down while the pane hides the selection;
  // Save As never does, and Find only while the source view hides its target
  const off = disabled || sourceMode || sourceViewOpen || !editor || !state
  const findOff = disabled || sourceViewOpen

  const openLink = () => {
    if (!editor) return
    setLinkUrl(String(editor.getAttributes('link').href ?? ''))
    setLinkOpen((v) => !v)
  }

  const applyLink = () => {
    if (!editor) return
    uiOp(editor, { op: 'setLink', target: 'selection', href: linkUrl.trim() || null })
    setLinkOpen(false)
  }

  // 16px inline-row rendering inside the compact v3 glass command strip
  const ICON = 16

  return (
    <div className={`ribbon ${collapse.rootClass}`} ref={collapse.rootRef}>
      {/* quick-access row above the toolbar (QAT tray + v3 Orbit mode switcher) */}
      <div className="ribbon-tabs">
        <div className="md-ribbon-top-left">
          <div className="md-qat-bar">
            <button
              type="button"
              className="qa-btn"
              data-tip={t('save')}
              aria-label={t('save')}
              disabled={disabled || !dirty}
              onMouseDown={(e) => e.preventDefault()}
              onClick={onSave}
            >
              <IconSave size={15} />
            </button>
            <button
              type="button"
              className="qa-btn qa-save-as"
              data-tip={t('saveAs')}
              aria-label={t('saveAs')}
              disabled={disabled}
              onMouseDown={(e) => e.preventDefault()}
              onClick={onSaveAs}
            >
              {t('saveAs')}
            </button>
            <span className="md-qat-sep" aria-hidden="true" />
            <button
              type="button"
              className="qa-btn"
              data-tip={t('undo')}
              aria-label={t('undo')}
              disabled={sourceHistory ? !sourceHistory.canUndo : off || !state?.canUndo}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() =>
                sourceHistory ? sourceHistory.undo() : editor?.chain().focus().undo().run()
              }
            >
              <IconUndo size={15} />
            </button>
            <button
              type="button"
              className="qa-btn"
              data-tip={t('redo')}
              aria-label={t('redo')}
              disabled={sourceHistory ? !sourceHistory.canRedo : off || !state?.canRedo}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() =>
                sourceHistory ? sourceHistory.redo() : editor?.chain().focus().redo().run()
              }
            >
              <IconRedo size={15} />
            </button>
            <button
              type="button"
              className="qa-btn qa-find"
              data-tip={t('findTip')}
              aria-label={t('findTip')}
              disabled={findOff}
              onMouseDown={(e) => e.preventDefault()}
              onClick={onFind}
            >
              <IconSearch size={15} />
            </button>
            <span className="md-qat-sep" aria-hidden="true" />
            <label
              className={`autosave-toggle${autoSave ? ' on' : ''}`}
              data-tip={t('autoSaveTip')}
            >
              <span className="autosave-knob" />
              <span className="autosave-text">{t('autoSave')}</span>
              <input
                type="checkbox"
                checked={autoSave}
                onChange={(e) => onToggleAutoSave(e.target.checked)}
              />
            </label>
          </div>

          {!sourceMode && (
            <div className="md-seg-track md-mode-orbit" role="tablist" ref={modeTrackRef}>
              <span className="md-seg-indicator" ref={modeIndicatorRef} aria-hidden="true" />
              <button
                type="button"
                role="tab"
                data-seg-key="rich"
                aria-selected={!sourceViewOpen && !graphOpen}
                className={`md-seg-item${!sourceViewOpen && !graphOpen ? ' active' : ''}`}
                disabled={disabled}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  if (sourceViewOpen) onToggleSource()
                }}
              >
                {t('modeRich')}
              </button>
              <button
                type="button"
                role="tab"
                data-seg-key="source"
                aria-selected={sourceViewOpen && !graphOpen}
                className={`md-seg-item${sourceViewOpen && !graphOpen ? ' active' : ''}`}
                disabled={disabled}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  if (!sourceViewOpen) onToggleSource()
                }}
              >
                {t('sourceView')}
              </button>
              <button
                type="button"
                role="tab"
                data-seg-key="graph"
                aria-selected={graphOpen}
                className={`md-seg-item${graphOpen ? ' active' : ''}`}
                disabled={disabled}
                onMouseDown={(e) => e.preventDefault()}
                onClick={onOpenGraph}
              >
                {t('graph')}
              </button>
            </div>
          )}
        </div>
        <RibbonToggleButton
          state={collapse}
          collapseLabel={t('ribbonCollapse')}
          expandLabel={t('ribbonExpand')}
        />
      </div>

      <div className="ribbon-body" data-ribbon-body="">
        {!sourceMode && (
          <div className="ribbon-group">
            <div className="ribbon-group-items">
              <Dropdown
                className="rb-style"
                value={state?.style ?? 'paragraph'}
                disabled={off}
                options={(Object.keys(STYLE_LABEL) as BlockStyle[]).map((s) => ({
                  value: s,
                  label: t(STYLE_LABEL[s]),
                }))}
                onPick={(s) => editor && applyBlockStyle(editor, s)}
              />
            </div>
          </div>
        )}

        {!sourceMode && <div className="rb-sep" />}

        {!sourceMode && (
          <div className="ribbon-group">
            <div className="ribbon-group-items">
              <IconBtn
                title={t('bold')}
                active={state?.bold}
                disabled={off}
                onClick={() => toggleStyle(editor, 'bold')}
              >
                <b>B</b>
              </IconBtn>
              <IconBtn
                title={t('italic')}
                active={state?.italic}
                disabled={off}
                onClick={() => toggleStyle(editor, 'italic')}
              >
                <i>I</i>
              </IconBtn>
              <IconBtn
                title={t('strike')}
                active={state?.strike}
                disabled={off}
                onClick={() => toggleStyle(editor, 'strike')}
              >
                <s>ab</s>
              </IconBtn>
              <IconBtn
                title={t('highlight')}
                active={state?.highlight}
                disabled={off}
                onClick={() => toggleStyle(editor, 'highlight')}
              >
                <mark>ab</mark>
              </IconBtn>
              <IconBtn
                title={t('inlineCode')}
                active={state?.code}
                disabled={off}
                onClick={() => toggleStyle(editor, 'code')}
              >
                <IconInlineCode size={ICON} />
              </IconBtn>
              <span className="rb-link-anchor" ref={linkAnchorRef}>
                <IconBtn
                  title={t('link')}
                  active={state?.link || linkOpen}
                  disabled={off}
                  ariaHaspopup="dialog"
                  ariaExpanded={linkOpen}
                  onClick={openLink}
                >
                  <IconLink size={ICON} />
                </IconBtn>
                {linkPresence.present && (
                  <span
                    ref={linkPopRef}
                    className="rb-link-pop ui-motion-pop"
                    data-state={linkPresence.dataState}
                    aria-hidden={linkPresence.closing || undefined}
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    <input
                      ref={linkInputRef}
                      value={linkUrl}
                      placeholder={t('linkPlaceholder')}
                      onChange={(e) => setLinkUrl(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' && linkUrl.trim()) applyLink()
                        if (e.key === 'Escape') setLinkOpen(false)
                      }}
                    />
                    <button type="button" disabled={!linkUrl.trim()} onClick={applyLink}>
                      {t('linkApply')}
                    </button>
                  </span>
                )}
              </span>
              <IconBtn title={t('blockLink')} disabled={off} onClick={onCopyBlockLink}>
                <IconBlockLink size={ICON} />
              </IconBtn>
            </div>
          </div>
        )}

        {!sourceMode && <div className="rb-sep" />}

        {!sourceMode && (
          <div className="ribbon-group">
            <div className="ribbon-group-items">
              <IconBtn
                title={t('bulletList')}
                active={state?.bullet}
                disabled={off}
                onClick={() => toggleList(editor, 'bullet')}
              >
                <IconBullets size={ICON} />
              </IconBtn>
              <IconBtn
                title={t('orderedList')}
                active={state?.ordered}
                disabled={off}
                onClick={() => toggleList(editor, 'ordered')}
              >
                <IconNumbered size={ICON} />
              </IconBtn>
              <IconBtn
                title={t('taskList')}
                active={state?.task}
                disabled={off}
                onClick={() => toggleList(editor, 'task')}
              >
                <IconTaskList size={ICON} />
              </IconBtn>
            </div>
          </div>
        )}

        {!sourceMode && <div className="rb-sep" />}

        {!sourceMode && (
          <div className="ribbon-group">
            <div className="ribbon-group-items">
              <IconBtn
                title={t('insertTable')}
                disabled={off}
                onClick={() => editor && uiOp(editor, { op: 'insertTable', after: 'selection' })}
              >
                <IconTable size={ICON} />
              </IconBtn>
              <IconBtn
                title={t('insertImage')}
                disabled={off || !imageEnabled}
                onClick={onInsertImage}
              >
                <IconPicture size={ICON} />
              </IconBtn>
              <IconBtn title={t('imageHostTitle')} onClick={onImageHost}>
                <IconCloudUpload size={ICON} />
              </IconBtn>
              <IconBtn
                title={t('insertHr')}
                disabled={off}
                onClick={() =>
                  editor && uiOp(editor, { op: 'insertHorizontalRule', after: 'selection' })
                }
              >
                <IconHr size={ICON} />
              </IconBtn>
            </div>
          </div>
        )}

        <div className="rb-spacer" />

        <div className="ribbon-group">
          <div className="ribbon-group-items">
            {!sourceMode && (
              <IconBtn
                title={t('sourceView')}
                active={sourceViewOpen}
                disabled={disabled}
                onClick={onToggleSource}
              >
                <IconSourceCode size={ICON} />
              </IconBtn>
            )}
            {!sourceMode && (
              <IconBtn
                title={t('fmProperties')}
                active={frontmatterOpen}
                disabled={disabled}
                onClick={onToggleFrontmatter}
              >
                <IconProperties size={ICON} />
              </IconBtn>
            )}
            {!sourceMode && (
              <IconBtn
                title={t('outline')}
                active={outlineOpen}
                disabled={disabled || (!hasOutline && !outlineOpen)}
                onClick={onToggleOutline}
              >
                <IconOutlineView size={ICON} />
              </IconBtn>
            )}
            <ThemePicker
              mdTheme={mdTheme}
              disabled={disabled || sourceMode || sourceViewOpen}
              onPick={onMarkdownTheme}
            />
            <PageSizePicker
              mdPageSize={mdPageSize}
              disabled={disabled || sourceMode || sourceViewOpen}
              onPick={onMarkdownPageSize}
            />
            {!sourceMode && (
              <IconBtn
                title={t('backlinks')}
                active={backlinksOpen}
                disabled={disabled}
                onClick={onToggleBacklinks}
              >
                <IconBacklinks size={ICON} />
              </IconBtn>
            )}
            {!sourceMode && (
              <IconBtn
                title={t('tags')}
                active={tagsOpen}
                disabled={disabled}
                onClick={onToggleTags}
              >
                <IconTag size={ICON} />
              </IconBtn>
            )}
            {!sourceMode && (
              <IconBtn title={t('graph')} disabled={disabled} onClick={onOpenGraph}>
                <IconGraph size={ICON} />
              </IconBtn>
            )}
            <IconBtn
              title={t('spellcheck')}
              active={spellcheck}
              disabled={disabled}
              onClick={onToggleSpellcheck}
            >
              <IconSpellcheck size={ICON} />
            </IconBtn>
          </div>
        </div>
      </div>
      <RibbonEdgeScroll />
    </div>
  )
}
