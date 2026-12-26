import {
  captureMarkdownSource,
  roundTripMarkdownEnabled,
  serializeMarkdown,
  type MarkdownSourceSnapshot,
} from './markdown/roundtripSerializer'
import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { CSSProperties, PointerEvent as ReactPointerEvent, ReactNode } from 'react'
import {
  ExternalReloadToast,
  ImageViewer,
  clampZoom,
  createZoomWheelClassifier,
  officeZoomStepPct,
  useAutoSavePref,
  usePresence,
  useSpringActiveGlide,
  IS_MAC_PLATFORM,
  isCommandKey,
  publishViewState,
  registerSidebarMotionTarget,
  type TextBlockSnapshot,
} from '@mifolio/ui'
import { pollUntilReady, runHeadlessRendererExport } from '@mifolio/electron-utils/headless-export'
import { EditorContent, useEditor } from '@tiptap/react'
import {
  FindPanel,
  useStorageFollow,
  type FindFocusRequest,
  type FindPanelStrings,
} from '@mifolio/ui'
import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { exportImages } from './export/imageExport'
import type { StringKey } from './i18n/locale'
import { countWords } from '../../../docs/src/renderer/word-count'
import { t as translate, useI18n } from './i18n/locale'
import {
  buildFrontmatterRaw,
  frontmatterInner,
  parseDocText,
  stripLegacyFencedDivs,
  type DocEnvelope,
} from './markdown/docText'
import { buildSourceMap, spliceMarkdown, type SourceMap } from './markdown/sourceSplice'
import { applySourceText } from './markdown/sourceView'
import { isSourceMode, textModeForPath, type TextMode } from '../shared/text-mode'
import { renameAction } from '../shared/rename-mode'
import { readSourceText, writeSourceText, type SourceTextFormat } from '../shared/source-text'
import { PlainTextEditor, type PlainTextEditorHandle } from './source/PlainTextEditor'
import { buildExtensions } from './editor/extensions'
import {
  applyExternalChangeReview,
  clearExternalChangeReview,
  extractPmTextBlocks,
} from './editor/externalChangeReview'
import { tiptapFindTarget } from './editor/findTarget'
import { collectOutline, type OutlineItem } from './editor/outline'
import { buildSlashItems } from './editor/slashCommand'
import type { SlashController, SlashMenuState } from './editor/slashCommand'
import { linkFragmentPosition } from './editor/linkFollow'
import { wikiTargetOf } from './editor/wikilink'
import type { WikiSuggestController, WikiSuggestState } from './editor/wikiSuggest'
import { invalidateWikiHeads } from './editor/wikiSuggest'
import { dirOf, setImageBaseDir, VIEW_IMAGE_EVENT } from './editor/localImage'
import { Ribbon } from './components/Ribbon'
import { deriveAutoFileName } from './auto-file-name'
import type { MarkdownTheme } from '../shared/markdown-theme'
import { pageSizeInches, pageViewWidthPx, type MarkdownPageSize } from '../shared/markdown-page'
import { ImageHostDialog } from './components/ImageHostDialog'
import { clampOutlineWidth, OutlinePane } from './components/OutlinePane'
import { SourcePane } from './components/SourcePane'
import { SlashMenu, type SlashMenuHandle } from './components/SlashMenu'
import { WikiSuggestMenu, type WikiSuggestMenuHandle } from './components/WikiSuggestMenu'
import { BacklinksPane } from './components/BacklinksPane'
import { TagsPane } from './components/TagsPane'
import { GraphView } from './components/GraphView'
import { ToastHost } from './components/toast'
import { showToast } from './components/toast-bus'
import { TableMenu } from './components/TableMenu'
import { FrontmatterPanel } from './components/FrontmatterPanel'
import { DOCX_MAX_IMAGE_PX, exportDocxBytes } from './export/docxExport'
import { decodeImageDataUrl, toDocxImage } from './export/exportImage'
import { buildPrintHtml } from './export/printHtml'
import { diagramSvgToPng, renderDiagram } from './editor/diagrams'
import type { DiagramLanguage } from './editor/diagrams'
import type { ExportFormat, SaveMode } from '../shared/ipc'
import { uiOp } from './editor/ops'
import { serializeCurrentDocument } from './current-file-text'

type LoadStatus = 'loading' | 'ready' | 'error'
type SaveState = 'idle' | 'saving' | 'saved' | 'failed'

const MIN_ZOOM = 50
const MAX_ZOOM = 400
const SOURCE_APPLY_DEBOUNCE_MS = 150
const LINK_UNFOLLOWED_KEY = {
  unsaved: 'linkNeedsSave',
  fragment: 'linkFragmentMissing',
  missing: 'wikiLinkUnresolved',
  refused: 'linkNotOpened',
} as const

const EMPTY_ENVELOPE: DocEnvelope = {
  frontmatter: '',
  body: '',
  eol: '\n',
  trailingNewline: true,
  bom: false,
}

function sameFilePath(a: string | null | undefined, b: string | null | undefined): boolean {
  if (!a || !b) return false
  if (a === b) return true
  const norm = (p: string) => {
    const slashed = p.replace(/\\/g, '/')
    return /^[a-zA-Z]:\//.test(slashed) ? slashed.toLowerCase() : slashed
  }
  return norm(a) === norm(b)
}

function bytesToBase64(bytes: Uint8Array): string {
  let binary = ''
  const CHUNK = 0x8000
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK))
  }
  return btoa(binary)
}

function imageSourcesFromEditor(editor: Editor): string[] {
  const sources: string[] = []
  editor.state.doc.descendants((node) => {
    if (node.type.name === 'image' && typeof node.attrs.src === 'string') {
      sources.push(node.attrs.src)
    }
  })
  return sources
}

function applyImageRewrites(
  editor: Editor,
  rewrites: ReadonlyArray<{ from: string; to: string }>,
): void {
  const bySource = new Map(rewrites.map(({ from, to }) => [from, to]))
  if (bySource.size === 0) return
  let transaction = editor.state.tr
  let changed = false
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name !== 'image') return
    const replacement = bySource.get(String(node.attrs.src ?? ''))
    if (!replacement || replacement === node.attrs.src) return
    transaction = transaction.setNodeMarkup(pos, undefined, { ...node.attrs, src: replacement })
    changed = true
  })
  if (!changed) return
  transaction.setMeta('addToHistory', false).setMeta('uiOnly', true)
  editor.view.dispatch(transaction)
}

/** Measure a document image via the DOM (the editor already displays it) */
export { deriveAutoFileName } from './auto-file-name'

/** Persistent sidebar shell keeping the segmented switcher mounted and smoothly squeezing the editor. */
function MarkdownSideShell({
  open,
  sidePane,
  onSelectPane,
  width,
  onResize,
  children,
}: {
  open: boolean
  sidePane: 'outline' | 'backlinks' | 'tags'
  onSelectPane: (pane: 'outline' | 'backlinks' | 'tags') => void
  width?: number
  onResize: (width: number) => void
  children: ReactNode
}) {
  const { t } = useI18n()
  const [dragging, setDragging] = useState(false)
  const drag = useRef<{ x: number; width: number } | null>(null)
  const current = clampOutlineWidth(width ?? 220)
  const trackRef = useRef<HTMLDivElement>(null)
  const indicatorRef = useRef<HTMLSpanElement>(null)

  const findSegItem = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.md-seg-item[data-seg-key]')
    for (const el of items) {
      if (el.dataset.segKey === key) return el
    }
    return null
  }, [])

  useSpringActiveGlide({
    containerRef: trackRef,
    indicatorRef,
    activeKey: open ? sidePane : null,
    findElement: findSegItem,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })

  const onPointerDown = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (e.button !== 0 || !open) return
    drag.current = { x: e.clientX, width: current }
    e.currentTarget.setPointerCapture(e.pointerId)
    setDragging(true)
  }
  const onPointerMove = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (!drag.current) return
    onResize(clampOutlineWidth(drag.current.width + e.clientX - drag.current.x))
  }
  const onPointerUp = () => {
    drag.current = null
    setDragging(false)
  }

  const labelKey =
    sidePane === 'outline' ? 'outline' : sidePane === 'backlinks' ? 'backlinks' : 'tags'

  return (
    <>
      <div
        className={`md-side-drawer ui-motion-drawer ui-motion-drawer--left${open ? ' is-open' : ''}${dragging ? ' is-resizing' : ''}`}
        style={{ '--ui-drawer-width': `${current}px` } as CSSProperties}
        aria-hidden={!open || undefined}
      >
        <aside
          className={`md-side-shell ui-motion-drawer-inner ${sidePane === 'outline' ? 'md-outline' : 'md-backlinks'}`}
          aria-label={t(labelKey)}
        >
          <div className="md-side-switcher">
            <div className="md-seg-track" role="tablist" ref={trackRef}>
              <span className="md-seg-indicator" ref={indicatorRef} aria-hidden="true" />
              <button
                type="button"
                role="tab"
                data-seg-key="outline"
                aria-selected={sidePane === 'outline'}
                tabIndex={open ? undefined : -1}
                className={`md-seg-item${sidePane === 'outline' ? ' active' : ''}`}
                onClick={() => onSelectPane('outline')}
              >
                {t('outline')}
              </button>
              <button
                type="button"
                role="tab"
                data-seg-key="backlinks"
                aria-selected={sidePane === 'backlinks'}
                tabIndex={open ? undefined : -1}
                className={`md-seg-item${sidePane === 'backlinks' ? ' active' : ''}`}
                onClick={() => onSelectPane('backlinks')}
              >
                {t('backlinks')}
              </button>
              <button
                type="button"
                role="tab"
                data-seg-key="tags"
                aria-selected={sidePane === 'tags'}
                tabIndex={open ? undefined : -1}
                className={`md-seg-item${sidePane === 'tags' ? ' active' : ''}`}
                onClick={() => onSelectPane('tags')}
              >
                {t('tags')}
              </button>
            </div>
          </div>
          <div className="md-side-pane-body" key={sidePane}>
            {children}
          </div>
        </aside>
      </div>
      <div
        className={`md-outline-resizer${dragging ? ' dragging' : ''}${!open ? ' is-hidden' : ''}`}
        role="separator"
        aria-orientation="vertical"
        aria-label={t('outlineResize')}
        aria-hidden={!open || undefined}
        onPointerDown={onPointerDown}
        onPointerMove={onPointerMove}
        onPointerUp={onPointerUp}
        onPointerCancel={onPointerUp}
      />
    </>
  )
}

export default function App() {
  const { lang, t } = useI18n()
  const [status, setStatus] = useState<LoadStatus>('loading')
  const [filePath, setFilePath] = useState<string | null>(null)
  // a .txt/.json has no block document behind it: it is edited as source so
  // that saving cannot reinterpret it as markdown
  const [textMode, setTextMode] = useState<TextMode>('markdown')
  const textModeRef = useRef<TextMode>('markdown')
  const sourceRef = useRef<PlainTextEditorHandle | null>(null)
  const sourceTextRef = useRef('')
  const sourceFormatRef = useRef<SourceTextFormat>({ bom: false, eol: '\n', trailingNewline: true })
  const sourceMode = isSourceMode(textMode)
  // bumped on every CodeMirror doc change so the ribbon's undo/redo state re-renders
  const [sourceRev, setSourceRev] = useState(0)

  const [dirty, setDirty] = useState(false)
  const [saveState, setSaveState] = useState<SaveState>('idle')
  const exportingImagesRef = useRef(false)
  const [imageExportStatus, setImageExportStatus] = useState<{
    key: StringKey
    params?: Record<string, string | number>
  } | null>(null)
  const [slashState, setSlashState] = useState<SlashMenuState | null>(null)
  const [wikiSuggestState, setWikiSuggestState] = useState<WikiSuggestState | null>(null)
  const [fmOpen, setFmOpen] = useState(false)
  const [fmText, setFmText] = useState('')
  const [autoSave, setAutoSave] = useAutoSavePref('mdapp.autoSave', window.markdownApi)
  const [showFind, setShowFind] = useState(false)
  const [findFocus, setFindFocus] = useState<FindFocusRequest>({ field: 'find', nonce: 0 })
  const [sidePane, setSidePane] = useState<'outline' | 'backlinks' | 'tags' | null>(null)
  const [lastSidePane, setLastSidePane] = useState<'outline' | 'backlinks' | 'tags' | null>(null)
  useEffect(() => {
    if (sidePane !== null) setLastSidePane(sidePane)
  }, [sidePane])
  const renderedSidePane = sidePane ?? lastSidePane ?? 'outline'
  const hasEverOpenedSide = sidePane !== null || lastSidePane !== null
  const outlineOpen = sidePane === 'outline'
  const backlinksOpen = sidePane === 'backlinks'
  const tagsOpen = sidePane === 'tags'
  const [outlineWidth, setOutlineWidth] = useState(
    () => Number(localStorage.getItem('mdapp.outlineWidth')) || undefined,
  )
  const [activeOutlinePos, setActiveOutlinePos] = useState<number | null>(null)
  const [graphOpen, setGraphOpen] = useState(false)
  const [sourceViewOpen, setSourceViewOpen] = useState(false)
  const [sourceText, setSourceText] = useState('')
  const sourceViewOpenRef = useRef(false)
  const pendingSourceRef = useRef<string | null>(null)
  const sourceApplyTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const syncSourceFromEditorRef = useRef<() => void>(() => {})
  const [spellcheck, setSpellcheck] = useState(
    () => localStorage.getItem('mdapp.spellcheck') !== '0',
  )
  // paper theme (markdown-themes.css scopes the palette on data-markdown-theme)
  const [mdTheme, setMdTheme] = useState<MarkdownTheme>('default')
  useEffect(() => {
    window.markdownApi
      .getMarkdownTheme?.()
      .then(setMdTheme)
      .catch(() => {})
  }, [])
  const pickMarkdownTheme = (theme: MarkdownTheme): void => {
    setMdTheme(theme)
    // the boot path sets this once; live picks re-scope it here
    if (theme === 'default') document.documentElement.removeAttribute('data-markdown-theme')
    else document.documentElement.setAttribute('data-markdown-theme', theme)
    window.markdownApi.setMarkdownTheme(theme).catch(() => {})
  }
  // page geometry (mifolio#2950): the view shows the picked sheet, the PDF exports on it
  const [mdPageSize, setMdPageSize] = useState<MarkdownPageSize>('auto')
  useEffect(() => {
    window.markdownApi
      .getMarkdownPageSize?.()
      .then(setMdPageSize)
      .catch(() => {})
  }, [])
  const pickMarkdownPageSize = (size: MarkdownPageSize): void => {
    setMdPageSize(size)
    window.markdownApi.setMarkdownPageSize(size).catch(() => {})
  }
  const mdPageWidthPx = pageViewWidthPx(mdPageSize)
  const [viewImage, setViewImage] = useState<string | null>(null)
  useEffect(() => {
    const onEvent = (e: Event) => setViewImage((e as CustomEvent<{ src: string }>).detail.src)
    window.addEventListener(VIEW_IMAGE_EVENT, onEvent)
    const off = window.markdownApi.onViewImage((src) => setViewImage(src))
    return () => {
      window.removeEventListener(VIEW_IMAGE_EVENT, onEvent)
      off()
    }
  }, [])
  const [outlineItems, setOutlineItems] = useState<OutlineItem[]>([])
  const [zoom, setZoom] = useState(100)

  const statusRef = useRef<LoadStatus>('loading')
  const dirtyRef = useRef(false)
  const savingRef = useRef(false)
  const [roundTripEnabled] = useState(roundTripMarkdownEnabled)
  const originalSourceRef = useRef<MarkdownSourceSnapshot | undefined>(undefined)
  const envelopeRef = useRef<DocEnvelope>(EMPTY_ENVELOPE)
  const editorRef = useRef<Editor | null>(null)
  // blocks of the text on disk paired with the editor's nodes; null until a
  // file is loaded or saved, and whenever the pairing could not be established
  const sourceMapRef = useRef<SourceMap | null>(null)
  /** the body a save writes: unchanged blocks verbatim from disk, edited runs re-serialized */
  const bodyMarkdown = useCallback((current: Editor): string => {
    const map = sourceMapRef.current
    return map ? spliceMarkdown(current, current.state.doc, map) : current.getMarkdown()
  }, [])
  const filePathRef = useRef<string | null>(null)
  /** text last read from or written to disk; a watcher tick that reads the same text is a touch, not an edit */
  const diskTextRef = useRef<string | null>(null)
  const overwriteRef = useRef(false)
  const [diskNotice, setDiskNoticeState] = useState<'changed' | 'conflict' | null>(null)
  const diskNoticeRef = useRef<'changed' | 'conflict' | null>(null)
  const [hostedByShell, setHostedByShell] = useState(false)
  const [externalReloadedAt, setExternalReloadedAt] = useState<number | null>(null)
  /** Cumulative baseline captured before the first unacknowledged external reload. */
  const externalReviewBaseRef = useRef<{
    blocks?: TextBlockSnapshot[]
    sourceText?: string
  } | null>(null)
  const acknowledgeExternalReview = useCallback(() => {
    externalReviewBaseRef.current = null
    setExternalReloadedAt(null)
    if (editorRef.current && !editorRef.current.isDestroyed) {
      clearExternalChangeReview(editorRef.current)
    }
    sourceRef.current?.clearExternalReview()
    window.markdownApi.setExternalReviewActive?.(false)
  }, [])
  const setDiskNotice = (next: 'changed' | 'conflict' | null) => {
    diskNoticeRef.current = next
    setDiskNoticeState(next)
  }
  const slashMenuRef = useRef<SlashMenuHandle>(null)
  const wikiSuggestMenuRef = useRef<WikiSuggestMenuHandle>(null)
  const scrollRef = useRef<HTMLDivElement>(null)

  const zoomOut = useCallback(
    () => setZoom((value) => officeZoomStepPct(value, -1, MIN_ZOOM, MAX_ZOOM)),
    [],
  )
  const zoomIn = useCallback(
    () => setZoom((value) => officeZoomStepPct(value, 1, MIN_ZOOM, MAX_ZOOM)),
    [],
  )

  const markDirty = useCallback(() => {
    if (statusRef.current !== 'ready' || dirtyRef.current) return
    dirtyRef.current = true
    setDirty(true)
    setSaveState('idle')
    window.markdownApi.setDirty(true)
  }, [])

  const [imageHostOpen, setImageHostOpen] = useState(false)

  const insertImage = useCallback(() => {
    void (async () => {
      const relPath = await window.markdownApi.pickImage()
      const current = editorRef.current
      if (relPath && current) uiOp(current, { op: 'insertImage', after: 'selection', src: relPath })
    })()
  }, [])

  /**
   * Land on the heading a wiki link pointed at. The fragment waited in main
   * for this path — the shell activates an open tab without waking anything —
   * so it is taken here, once the note is actually on screen.
   */
  const jumpToWikiFragment = useCallback((path: string): void => {
    const current = editorRef.current
    if (!current) return
    // The browser test harness stubs markdownApi without the Electron-only
    // wiki channels; a missing API here means nothing to jump to, not a
    // failed load.
    if (typeof window.markdownApi.takeWikiFragment !== 'function') return
    void window.markdownApi.takeWikiFragment(path).then((fragment) => {
      if (!fragment || filePathRef.current !== path) return
      const pos = linkFragmentPosition(current.state.doc, fragment)
      if (pos === null) return
      const selection = TextSelection.near(current.state.doc.resolve(pos))
      current.view.dispatch(current.state.tr.setSelection(selection).scrollIntoView())
      current.view.focus()
    })
  }, [])

  /**
   * Close an unresolved `[[link]]` the Obsidian way: create the note it names
   * and open it. Main decides where the file lands (beside this document, or
   * under the vault root when the target carries a directory) and never
   * overwrites; the answer carries the `#fragment`, so opening rides the same
   * path every resolved link takes and no document text has to change.
   */
  const createWikiNoteAndOpen = useCallback(
    (target: string): void => {
      // The browser test harness stubs markdownApi without the Electron-only
      // wiki channels; a missing API leaves the link as written.
      if (typeof window.markdownApi.createWikiNote !== 'function') return
      void window.markdownApi.createWikiNote({ target }).then((result) => {
        if (!result.ok) {
          showToast(translate('wikiLinkUnresolved', { target }), 'error')
          return
        }
        void window.markdownApi.rememberWikiFragment(result.path, result.fragment)
        void window.markdownApi.openSourcePath(result.path)
        // a link into the note already on screen opens no tab; jump here
        if (filePathRef.current === result.path) jumpToWikiFragment(result.path)
      })
    },
    [jumpToWikiFragment],
  )

  const extensions = useMemo(() => {
    const controller: SlashController = {
      onOpen: setSlashState,
      onUpdate: setSlashState,
      onKeyDown: (event) => slashMenuRef.current?.handleKey(event) ?? false,
      onClose: () => setSlashState(null),
    }
    const wikiSuggestController: WikiSuggestController = {
      onOpen: setWikiSuggestState,
      onUpdate: setWikiSuggestState,
      onKeyDown: (event) => wikiSuggestMenuRef.current?.handleKey(event) ?? false,
      onClose: () => setWikiSuggestState(null),
    }
    return buildExtensions({
      slashController: controller,
      slashItems: () =>
        buildSlashItems({ insertImage: filePathRef.current ? insertImage : undefined }),
      wikiSuggestController,
      wikiLink: {
        getDocumentPath: () => filePathRef.current ?? '',
        onOpen: (path, fragment) => {
          void window.markdownApi.rememberWikiFragment(path, fragment)
          const opening = window.markdownApi.openSourcePath(path)
          // a link into the note already on screen opens no tab; jump here
          if (filePathRef.current === path) jumpToWikiFragment(path)
          return opening
        },
        // the module-level `t`, not the hook's: this memo holds the closure for
        // the life of the editor, and the hook's `t` is a new function each render
        onUnresolved: (target, embed) => {
          // an embed of a missing file usually names a picture, which an empty
          // note cannot stand in for; only a link creates its note
          if (embed) {
            showToast(translate('wikiLinkUnresolved', { target }), 'error')
            return
          }
          createWikiNoteAndOpen(wikiTargetOf(target))
        },
      },
      onLinkUnfollowed: (reason, href) =>
        showToast(translate(LINK_UNFOLLOWED_KEY[reason], { href, target: href }), 'error'),
      blockLink: {
        getDocumentPath: () => filePathRef.current ?? '',
        onCopied: (link) => showToast(translate('blockLinkCopied', { link })),
        onNothing: () => showToast(translate('blockLinkNone'), 'error'),
      },
    })
  }, [createWikiNoteAndOpen, insertImage, jumpToWikiFragment])

  // status-bar text statistics: Word's CJK counting rule (asian chars count
  // one by one, non-asian words by whitespace) shared with the docs status bar
  const [docStats, setDocStats] = useState<{ words: number; chars: number } | null>(null)
  const statsOf = (text: string) => ({
    words: countWords(text),
    chars: Array.from(text).length,
  })

  const editor = useEditor({
    extensions,
    content: '',
    autofocus: true,
    editorProps: { attributes: { class: 'doc-editor', spellcheck: String(spellcheck) } },
    // uiOnly transactions (toggle fold state) and automated load/fixup
    // transactions never represent user edits — keep pristine files clean.
    onUpdate: ({ editor: updated, transaction }) => {
      const isAutomatedNonEdit =
        transaction.getMeta('uiOnly') ||
        (transaction.getMeta('addToHistory') === false && !dirtyRef.current) ||
        (Boolean(transaction.getMeta('appendedTransaction')) && !dirtyRef.current)
      if (!isAutomatedNonEdit) markDirty()
      setOutlineItems(collectOutline(updated))
      setDocStats(statsOf(updated.getText()))
      syncSourceFromEditorRef.current()
    },
  })
  editorRef.current = editor
  filePathRef.current = filePath

  // a machine-wide toggle: written on the user's click only (an effect that
  // wrote on every editor change put this tab's copy back over another tab's
  // newer choice), and another Markdown tab's change is followed live
  useStorageFollow('mdapp.spellcheck', () =>
    setSpellcheck(localStorage.getItem('mdapp.spellcheck') !== '0'),
  )
  useEffect(() => {
    editor?.setOptions({
      editorProps: { attributes: { class: 'doc-editor', spellcheck: String(spellcheck) } },
    })
  }, [editor, spellcheck])

  useEffect(() => {
    if (outlineWidth) localStorage.setItem('mdapp.outlineWidth', String(outlineWidth))
  }, [outlineWidth])

  // Track which heading the caret currently sits under for the v3 Outline tree highlight
  useEffect(() => {
    if (!editor) return
    const syncActive = () => {
      const from = editor.state.selection.from
      let current: number | null = null
      for (const item of outlineItems) {
        if (item.pos <= from) current = item.pos
        else break
      }
      setActiveOutlinePos(current ?? outlineItems[0]?.pos ?? null)
    }
    syncActive()
    editor.on('selectionUpdate', syncActive)
    return () => {
      editor.off('selectionUpdate', syncActive)
    }
  }, [editor, outlineItems])
  const tiptapTarget = useMemo(() => (editor ? tiptapFindTarget(editor) : null), [editor])
  // source mode searches the buffer the user is actually looking at
  const findTarget = sourceMode ? (sourceRef.current?.findTarget() ?? null) : tiptapTarget

  useEffect(() => {
    setImageBaseDir(filePath ? dirOf(filePath) : null)
  }, [filePath])

  /**
   * Read `path` and put it on the surface its extension calls for. Shared by
   * the initial load and by a rename that crossed surfaces, so a file cannot
   * end up on one surface because of the path it happened to be renamed to.
   */
  const loadFromPath = useCallback(
    (path: string, raw: string): boolean => {
      const currentEditor = editorRef.current ?? editor
      diskTextRef.current = raw
      overwriteRef.current = false
      setDiskNotice(null)
      filePathRef.current = path
      const mode = textModeForPath(path)
      textModeRef.current = mode
      setTextMode(mode)
      if (sourceApplyTimerRef.current) clearTimeout(sourceApplyTimerRef.current)
      sourceApplyTimerRef.current = null
      pendingSourceRef.current = null
      setSourceViewOpen(false)
      if (isSourceMode(mode)) {
        // source files keep their own bytes; the block editor never sees them
        const { text, format } = readSourceText(raw)
        sourceTextRef.current = text
        sourceFormatRef.current = format
        setDocStats(statsOf(text))
        setFilePath(path)
        setFmText('')
        setFmOpen(false)
        setOutlineItems([])
        return true
      }
      if (!currentEditor || currentEditor.isDestroyed) return false
      const envelope = parseDocText(raw)
      envelopeRef.current = envelope
      setImageBaseDir(dirOf(path))
      // the initial load must not be undoable — Cmd+Z right after opening
      // would otherwise blank the document (and Cmd+S overwrite the file)
      const body = stripLegacyFencedDivs(envelope.body)
      const applied = currentEditor
        .chain()
        .setMeta('addToHistory', false)
        .setMeta('uiOnly', true)
        .setMeta('skipTrailingNode', true)
        .setMeta('preventAutolink', true)
        .setContent(body, { contentType: 'markdown' })
        .run()
      if (!applied) return false
      try {
        currentEditor
          .chain()
          .setMeta('addToHistory', false)
          .setMeta('uiOnly', true)
          .setTextSelection(1)
          .run()
      } catch {
        /* non-textblock leading node: keep ProseMirror's default valid selection */
      }
      sourceMapRef.current = buildSourceMap(currentEditor, currentEditor.state.doc, body)
      originalSourceRef.current = roundTripEnabled
        ? captureMarkdownSource(raw, envelope, currentEditor.state.doc)
        : undefined
      setFilePath(path)
      const inner = frontmatterInner(envelope.frontmatter)
      setFmText(inner)
      setFmOpen(inner !== '')
      return true
    },
    [editor, roundTripEnabled],
  )

  useEffect(() => {
    if (!editor) return
    let cancelled = false
    const applyPrepared = async (path: string, prefetchedText: string | null) => {
      try {
        const raw = prefetchedText ?? (await window.markdownApi.readFile(path))
        if (cancelled) return
        statusRef.current = 'loading'
        try {
          acknowledgeExternalReview()
          loadFromPath(path, raw)
        } finally {
          statusRef.current = 'ready'
        }
        dirtyRef.current = false
        setDirty(false)
        window.markdownApi.setDirty(false)
        setSaveState('idle')
        setStatus('ready')
        if (scrollRef.current) scrollRef.current.scrollTop = 0
        jumpToWikiFragment(path)
      } catch (err) {
        console.error('[markdown] prepared load failed:', err)
        if (!cancelled) {
          statusRef.current = 'error'
          setStatus('error')
        }
      }
    }
    const offOpenPrepared = window.markdownApi.onOpenPrepared?.((payload) => {
      void applyPrepared(payload.path, payload.text)
    })
    void (async () => {
      try {
        if (window.markdownApi.consumePendingWithText) {
          const pending = await window.markdownApi.consumePendingWithText()
          if (cancelled) return
          if (pending) {
            const raw = pending.text ?? (await window.markdownApi.readFile(pending.path))
            if (cancelled) return
            loadFromPath(pending.path, raw)
            jumpToWikiFragment(pending.path)
          } else {
            envelopeRef.current = { ...EMPTY_ENVELOPE }
          }
        } else {
          const path = await window.markdownApi.consumePending()
          if (cancelled) return
          if (path) {
            const raw = await window.markdownApi.readFile(path)
            if (cancelled) return
            loadFromPath(path, raw)
            jumpToWikiFragment(path)
          } else {
            envelopeRef.current = { ...EMPTY_ENVELOPE }
          }
        }
        dirtyRef.current = false
        setDirty(false)
        window.markdownApi.setDirty(false)
        statusRef.current = 'ready'
        setStatus('ready')
      } catch (err) {
        console.error('[markdown] load failed:', err)
        if (!cancelled) {
          statusRef.current = 'error'
          setStatus('error')
        }
      }
    })()
    return () => {
      cancelled = true
      offOpenPrepared?.()
    }
  }, [editor, roundTripEnabled, loadFromPath, jumpToWikiFragment, acknowledgeExternalReview])

  const onFrontmatterChange = useCallback(
    (inner: string) => {
      setFmText(inner)
      envelopeRef.current.frontmatter = buildFrontmatterRaw(inner)
      markDirty()
    },
    [markDirty],
  )

  /**
   * Write a source-mode file. The text goes to disk exactly as the editor
   * holds it, with the file's own BOM and line endings restored — no markdown
   * serialization, no image extraction, no trailing-newline fixups.
   */
  const doSaveSource = useCallback(async (mode: SaveMode): Promise<boolean> => {
    if (statusRef.current !== 'ready' || savingRef.current) return false
    if (diskNoticeRef.current && !overwriteRef.current) {
      // the user has not chosen between the two versions yet; autosave must not pick for them
      setDiskNotice('conflict')
      return false
    }
    savingRef.current = true
    setSaveState('saving')
    const textAtSave = sourceTextRef.current
    try {
      const written = writeSourceText(textAtSave, sourceFormatRef.current)
      const result = await window.markdownApi.save({
        text: written,
        imageSources: [],
        mode,
        overwrite: overwriteRef.current,
      })
      if (result.ok && 'path' in result) {
        diskTextRef.current = written
        overwriteRef.current = false
        setDiskNotice(null)
        // an edit that landed mid-write is still unsaved
        const unchanged = sourceTextRef.current === textAtSave
        setFilePath(result.path)
        if (unchanged) {
          dirtyRef.current = false
          setDirty(false)
          window.markdownApi.setDirty(false)
          setSaveState('saved')
        } else {
          dirtyRef.current = true
          setDirty(true)
          window.markdownApi.setDirty(true)
          setSaveState('idle')
        }
        return true
      }
      if (!result.ok && result.conflict) {
        if (result.hostedByShell) setHostedByShell(true)
        setDiskNotice('conflict')
      }
      setSaveState(result.ok ? 'idle' : 'failed')
      return false
    } catch (err) {
      console.error('[markdown] save failed:', err)
      setSaveState('failed')
      return false
    } finally {
      savingRef.current = false
    }
  }, [])

  /** Push the pane's pending text into the editor now (the keystroke path is debounced). */
  const flushSource = useCallback(() => {
    if (sourceApplyTimerRef.current) clearTimeout(sourceApplyTimerRef.current)
    sourceApplyTimerRef.current = null
    const text = pendingSourceRef.current
    if (text === null) return
    pendingSourceRef.current = null
    const current = editorRef.current
    if (!current || statusRef.current !== 'ready') return
    const hadFrontmatter = envelopeRef.current.frontmatter !== ''
    const applied = applySourceText(current, text)
    envelopeRef.current = applied.envelope
    sourceMapRef.current = applied.sourceMap
    const inner = frontmatterInner(applied.envelope.frontmatter)
    setFmText(inner)
    // surface a frontmatter block that just appeared, but leave a panel the
    // user closed on purpose closed
    if (inner && !hadFrontmatter) setFmOpen(true)
  }, [])

  /** The exact text a save would write right now; null before the document is ready. */
  const currentFileText = useCallback(
    (options?: { flushSource?: boolean }): string | null =>
      serializeCurrentDocument({
        status: statusRef.current,
        textMode: textModeRef.current,
        sourceText: sourceTextRef.current,
        sourceFormat: sourceFormatRef.current,
        editor: editorRef.current,
        getEnvelope: () => envelopeRef.current,
        bodyMarkdown,
        getOriginalSource: () => originalSourceRef.current,
        flushPendingSource: options?.flushSource ? flushSource : undefined,
      }),
    [bodyMarkdown, flushSource],
  )

  const openSource = useCallback(() => {
    if (isSourceMode(textModeRef.current)) return
    const text = currentFileText()
    if (text === null) return
    setSourceText(text)
    // the Find panel drives a selection in the canvas the user can no longer see
    setShowFind(false)
    setSourceViewOpen(true)
  }, [currentFileText])

  const closeSource = useCallback(() => {
    flushSource()
    setSourceViewOpen(false)
  }, [flushSource])

  const toggleSource = useCallback(() => {
    if (sourceViewOpenRef.current) closeSource()
    else openSource()
  }, [closeSource, openSource])

  // reading position kept across tab sleep (shell/src/main/tab-view-state.ts)
  useEffect(() => {
    // whichever of the three surfaces is showing the text does the scrolling
    const scroller = (): HTMLElement | null =>
      sourceMode
        ? document.querySelector<HTMLElement>('.source-editor .cm-scroller')
        : sourceViewOpen
          ? document.querySelector<HTMLElement>('.source-textarea')
          : scrollRef.current
    publishViewState<{ source: boolean; zoom: number; scrollTop: number }>({
      capture: () => {
        const el = scroller()
        if (status !== 'ready' || !el) return null
        return { source: sourceViewOpen, zoom, scrollTop: el.scrollTop }
      },
      apply: (state) => {
        if (status !== 'ready') return null
        if (!sourceMode && state.source !== sourceViewOpen) toggleSource()
        setZoom(state.zoom)
        const el = scroller()
        if (!el) return null
        el.scrollTop = state.scrollTop
        return `${sourceViewOpen}:${zoom}:${el.scrollHeight}:${el.scrollTop}`
      },
    })
  })

  // App-owned centered paper FLIP target for workspace sidebar native transitions.
  useEffect(() => {
    return registerSidebarMotionTarget({
      getElements: () => {
        const scroller = scrollRef.current
        if (!scroller || scroller.classList.contains('source-off')) return []
        const page = scroller.querySelector<HTMLElement>('.doc-page')
        return page && page.offsetWidth > 0 ? [page] : []
      },
    })
  }, [])

  // A keystroke is re-parsed into the editor rather than saved, so save,
  // autosave, the AI tools and the outline keep reading one document. The
  // re-parse is debounced; the pane itself updates immediately.
  const onSourceChange = useCallback(
    (text: string) => {
      setSourceText(text)
      pendingSourceRef.current = text
      setDocStats(statsOf(text))
      markDirty()
      if (sourceApplyTimerRef.current) clearTimeout(sourceApplyTimerRef.current)
      sourceApplyTimerRef.current = setTimeout(flushSource, SOURCE_APPLY_DEBOUNCE_MS)
    },
    [flushSource, markDirty],
  )

  const onSourceFocusChange = useCallback(() => {
    flushSource()
    const text = currentFileText()
    if (text !== null) setSourceText(text)
  }, [currentFileText, flushSource])

  // An AI run or external reload landing while the pane is open must show up
  // there; while the textarea is focused the user's own half-typed text wins.
  syncSourceFromEditorRef.current = () => {
    if (!sourceViewOpenRef.current || pendingSourceRef.current !== null) return
    if (document.activeElement?.classList.contains('source-textarea')) return
    const text = currentFileText()
    if (text !== null) setSourceText(text)
  }

  useEffect(() => {
    sourceViewOpenRef.current = sourceViewOpen
  }, [sourceViewOpen])

  useEffect(() => () => clearTimeout(sourceApplyTimerRef.current ?? undefined), [])

  /** Serialize and write to disk; false when canceled/failed (caller keeps the tab open) */
  const doSave = useCallback(
    async (mode: SaveMode, suggestedName?: string, proposedName?: string): Promise<boolean> => {
      if (isSourceMode(textModeRef.current)) return doSaveSource(mode)
      flushSource()
      const current = editorRef.current
      if (!current || statusRef.current !== 'ready' || savingRef.current) return false
      if (diskNoticeRef.current && !overwriteRef.current) {
        setDiskNotice('conflict')
        return false
      }
      savingRef.current = true
      setSaveState('saving')
      try {
        // edits landing while the write is in flight (AI streaming, fast typing)
        // must keep the document dirty — compare doc identity after the await
        const docAtSave = current.state.doc
        const fmAtSave = envelopeRef.current.frontmatter
        const sourceAtSave = originalSourceRef.current
        let body: string | undefined
        const text = serializeMarkdown(
          envelopeRef.current,
          current.state.doc,
          () => (body = bodyMarkdown(current)),
          sourceAtSave,
        )
        const imageSources = imageSourcesFromEditor(current)
        // A never-saved document is offered a name derived from its own
        // content: its first heading, else its first words. It prefills the
        // save dialog rather than replacing it — the reader still chooses where
        // the file goes.
        const defaultName =
          proposedName ||
          (!filePathRef.current && !suggestedName
            ? deriveAutoFileName(current) || undefined
            : undefined)
        const result = await window.markdownApi.save({
          text,
          imageSources,
          mode,
          suggestedName,
          overwrite: overwriteRef.current,
          ...(defaultName ? { defaultName } : {}),
        })
        if (result.ok && 'path' in result) {
          diskTextRef.current = result.writtenText ?? text
          overwriteRef.current = false
          setDiskNotice(null)
          // what this note offers `[[...#` has just changed on disk
          invalidateWikiHeads()
          const unchanged =
            editorRef.current?.state.doc === docAtSave &&
            envelopeRef.current.frontmatter === fmAtSave
          // Save As can rewrite sources absent from the visual projection (e.g. HTML).
          // Never reuse a snapshot containing paths from the previous location.
          if (result.imageRewrites?.length) originalSourceRef.current = undefined
          if (result.imageRewrites?.length && editorRef.current) {
            applyImageRewrites(editorRef.current, result.imageRewrites)
          }
          // the next save splices against what is now on disk: after image
          // rewrites that is writtenText paired with the rewritten document
          if (result.writtenText === undefined) {
            sourceMapRef.current = buildSourceMap(
              current,
              docAtSave,
              body ?? stripLegacyFencedDivs(parseDocText(text).body),
            )
          } else {
            sourceMapRef.current =
              unchanged && editorRef.current
                ? buildSourceMap(
                    editorRef.current,
                    editorRef.current.state.doc,
                    stripLegacyFencedDivs(parseDocText(result.writtenText).body),
                  )
                : null
          }
          if (
            unchanged &&
            sourceAtSave?.source === text &&
            result.writtenText !== undefined &&
            editorRef.current
          ) {
            originalSourceRef.current = captureMarkdownSource(
              result.writtenText,
              envelopeRef.current,
              editorRef.current.state.doc,
            )
          }
          setImageBaseDir(dirOf(result.path))
          setFilePath(result.path)
          if (unchanged) {
            dirtyRef.current = false
            setDirty(false)
            window.markdownApi.setDirty(false)
            setSaveState('saved')
          } else {
            // the main process cleared its dirty flag on write — re-assert it
            dirtyRef.current = true
            setDirty(true)
            window.markdownApi.setDirty(true)
            setSaveState('idle')
          }
          return true
        }
        if (!result.ok && result.conflict) {
          if (result.hostedByShell) setHostedByShell(true)
          setDiskNotice('conflict')
        }
        setSaveState(result.ok ? 'idle' : 'failed')
        return false
      } catch (err) {
        console.error('[markdown] save failed:', err)
        setSaveState('failed')
        return false
      } finally {
        savingRef.current = false
      }
    },
    [bodyMarkdown, flushSource, doSaveSource],
  )

  /** another program wrote the file: swap the text in, keep caret and scroll, leave undo history alone */
  const reloadFromDisk = useCallback(
    (path: string, raw: string, opts?: { showToast?: boolean }): boolean => {
      const current = editorRef.current
      const caret = current?.state.selection.from ?? 1
      const scrollTop = scrollRef.current?.scrollTop ?? 0
      const wasSourceViewOpen = sourceViewOpenRef.current
      const isSource = isSourceMode(textModeForPath(path))
      if (!externalReviewBaseRef.current) {
        if (isSource) {
          externalReviewBaseRef.current = { sourceText: sourceTextRef.current }
        } else if (current && !current.isDestroyed) {
          externalReviewBaseRef.current = { blocks: extractPmTextBlocks(current.state.doc) }
        }
      }
      // loadFromPath replaces the content; with the status parked the resulting update is not an edit
      statusRef.current = 'loading'
      let applied: boolean
      try {
        applied = loadFromPath(path, raw)
        if (applied) {
          if (isSource) {
            sourceRef.current?.setDoc(readSourceText(raw).text)
          } else if (wasSourceViewOpen) {
            setSourceViewOpen(true)
            setSourceText(raw)
          }
        }
      } finally {
        statusRef.current = 'ready'
      }
      if (!applied) return false
      if (current && !current.isDestroyed && !isSource) {
        try {
          current
            .chain()
            .setMeta('addToHistory', false)
            .setMeta('uiOnly', true)
            .setTextSelection(Math.min(caret, current.state.doc.content.size))
            .run()
        } catch {
          /* ignore out-of-range caret on reshaped document */
        }
      }
      const baseline = externalReviewBaseRef.current
      if (baseline) {
        if (isSource && typeof baseline.sourceText === 'string') {
          sourceRef.current?.setExternalReview(baseline.sourceText)
        } else if (!isSource && current && !current.isDestroyed && baseline.blocks) {
          applyExternalChangeReview(current, baseline.blocks)
        }
      }
      requestAnimationFrame(() => {
        if (scrollRef.current) scrollRef.current.scrollTop = scrollTop
      })
      dirtyRef.current = false
      setDirty(false)
      window.markdownApi.setDirty(false)
      setSaveState('idle')
      if (opts?.showToast) {
        setExternalReloadedAt(Date.now())
        window.markdownApi.setExternalReviewActive?.(true)
      }
      return true
    },
    [loadFromPath],
  )

  const reloadNow = useCallback(async () => {
    const path = filePathRef.current
    if (!path) return
    try {
      const raw = await window.markdownApi.readFile(path)
      reloadFromDisk(path, raw, { showToast: true })
      window.markdownApi.ackFileChangedOnDisk({ reloaded: true })
    } catch (err) {
      console.error('[markdown] reload from disk failed:', err)
    }
  }, [reloadFromDisk])

  const keepMine = useCallback(() => {
    overwriteRef.current = true
    setDiskNotice(null)
    window.markdownApi.ackFileChangedOnDisk()
  }, [])

  const overwriteNow = useCallback(() => {
    overwriteRef.current = true
    setDiskNotice(null)
    void doSave('save')
  }, [doSave])

  /** `outPath` (headless export only) skips the save dialog; resolves true when a file was written. */
  const runExport = useCallback(
    async (format: ExportFormat, outPath?: string) => {
      // a source file has no rendered document to export
      if (sourceMode) return false
      const current = editorRef.current
      if (!current || statusRef.current !== 'ready') return false
      const suggestedName =
        (filePathRef.current
          ? filePathRef.current.replace(/^.*[/\\]/, '').replace(/\.(md|markdown)$/i, '')
          : deriveAutoFileName(current)) || 'Untitled'
      if (format === 'png') {
        if (exportingImagesRef.current) return false
        exportingImagesRef.current = true
        setImageExportStatus({ key: 'appExportingImages' })
        try {
          await document.fonts.ready
          await Promise.all(
            [
              ...current.view.dom.querySelectorAll<HTMLImageElement>(
                'img[src]:not(.ProseMirror-separator)',
              ),
            ].map((image) => image.decode().catch(() => {})),
          )
          const result = await exportImages(
            buildPrintHtml(current.view.dom, suggestedName),
            suggestedName,
            (count) => setImageExportStatus({ key: 'appExportImagesProgress', params: { count } }),
          )
          if (!result.ok) throw new Error(result.error)
          if ('canceled' in result) {
            setImageExportStatus(null)
            return false
          }
          setImageExportStatus({
            key: 'appExportImagesDone',
            params: { count: result.count ?? 0, dir: result.path },
          })
          return true
        } catch (err) {
          setImageExportStatus({
            key: 'appExportImagesFailed',
            params: { error: err instanceof Error ? err.message : String(err) },
          })
          return false
        } finally {
          exportingImagesRef.current = false
        }
      }
      try {
        if (format === 'pdf') {
          const html = buildPrintHtml(current.view.dom, suggestedName)
          const sheet = pageSizeInches(mdPageSize)
          const result = await window.markdownApi.exportPdf({
            html,
            suggestedName,
            ...(outPath ? { outPath } : {}),
            ...(sheet ? { pageSize: sheet } : {}),
          })
          if (!result.ok) console.error('[markdown] pdf export failed:', result.error)
          return result.ok && !('canceled' in result)
        }
        const loadImage = async (src: string) => {
          const data = decodeImageDataUrl(src) ?? (await window.markdownApi.readImage(src))
          return data ? toDocxImage(data, DOCX_MAX_IMAGE_PX) : null
        }
        const rasterizeDiagram = async (source: string, language: DiagramLanguage) => {
          const result = await renderDiagram(language, source)
          return result.ok ? diagramSvgToPng(result.svg, DOCX_MAX_IMAGE_PX) : null
        }
        const bytes = await exportDocxBytes(current.getJSON(), loadImage, rasterizeDiagram)
        const result = await window.markdownApi.exportDocx({
          base64: bytesToBase64(bytes),
          suggestedName,
          mode: format === 'docs' ? 'openInDocs' : 'dialog',
        })
        if (!result.ok) console.error('[markdown] docx export failed:', result.error)
        return result.ok && !('canceled' in result)
      } catch (err) {
        console.error('[markdown] export failed:', err)
        return false
      }
    },
    [sourceMode, mdPageSize],
  )

  // Headless export mode (--headless-export): this renderer lives in a hidden
  // window whose only job is to run the File menu's PDF export against a path
  // the CLI chose, then report back so the main process can quit.
  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const outPath = await window.markdownApi.consumeHeadlessExport()
      if (!outPath) return
      const report = await runHeadlessRendererExport(
        outPath,
        () =>
          pollUntilReady(() => {
            if (statusRef.current === 'error') throw new Error('the input document did not open')
            return statusRef.current === 'ready'
          }, 'no document opened'),
        (target) => runExport('pdf', target),
      )
      window.markdownApi.headlessExportDone(report)
    })()
  }, [runExport])

  /**
   * Print through the same self-contained HTML the PDF export uses, loaded into a
   * hidden same-session iframe (md-asset:// images keep resolving) — printing the
   * live page would drag the ribbon/panels along, and Electron has no built-in
   * preview to crop them out.
   */
  const sourceHistory = useMemo(
    () => ({
      canUndo: sourceRef.current?.canUndo() ?? false,
      canRedo: sourceRef.current?.canRedo() ?? false,
      undo: () => {
        sourceRef.current?.undo()
        sourceRef.current?.focus()
      },
      redo: () => {
        sourceRef.current?.redo()
        sourceRef.current?.focus()
      },
    }),
    // sourceRev is the change signal; the ref itself is stable
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [sourceRev, sourceMode],
  )

  const printingRef = useRef(false)
  const printDoc = useCallback(async () => {
    const current = editorRef.current
    if (!current || statusRef.current !== 'ready' || printingRef.current) return
    printingRef.current = true
    const title =
      (filePathRef.current
        ? filePathRef.current.replace(/^.*[/\\]/, '').replace(/\.(md|markdown|txt|json)$/i, '')
        : deriveAutoFileName(current)) || 'Untitled'
    let printRoot: HTMLElement = current.view.dom
    if (sourceMode) {
      printRoot = document.createElement('div')
      const pre = document.createElement('pre')
      pre.textContent = sourceTextRef.current
      printRoot.appendChild(pre)
    }
    const frame = document.createElement('iframe')
    frame.style.position = 'fixed'
    frame.style.right = '100%'
    frame.style.bottom = '100%'
    frame.style.width = '0'
    frame.style.height = '0'
    frame.style.border = '0'
    try {
      await new Promise<void>((resolve) => {
        frame.onload = () => resolve()
        frame.srcdoc = buildPrintHtml(printRoot, title)
        document.body.appendChild(frame)
      })
      const fdoc = frame.contentDocument
      const fwin = frame.contentWindow
      if (!fdoc || !fwin) return
      // the export path passes printToPDF margins instead; the dialog needs @page
      const pageStyle = fdoc.createElement('style')
      pageStyle.textContent = '@page { margin: 0.6in; }'
      fdoc.head.appendChild(pageStyle)
      await Promise.all([...fdoc.images].map((img) => img.decode().catch(() => {})))
      // resolve on afterprint so the frame survives until the dialog closes (cancel included)
      await new Promise<void>((resolve) => {
        fwin.addEventListener('afterprint', () => resolve())
        fwin.print()
      })
    } catch (err) {
      console.error('[markdown] print failed:', err)
    } finally {
      frame.remove()
      printingRef.current = false
    }
  }, [sourceMode])

  useEffect(() => {
    const offExport = window.markdownApi.onExportRequest((format) => void runExport(format))
    const offPrint = window.markdownApi.onPrintRequest(() => void printDoc())
    return () => {
      offExport()
      offPrint()
    }
  }, [runExport, printDoc])

  const openFind = useCallback((replace: boolean) => {
    if (statusRef.current !== 'ready') return
    setShowFind(true)
    setFindFocus((f) => ({ field: replace ? 'replace' : 'find', nonce: f.nonce + 1 }))
  }, [])

  useEffect(() => {
    const offSave = window.markdownApi.onSaveRequest((mode) => {
      void (async () => {
        // same as the close-save path: wait out an in-flight autosave instead of
        // answering false, or an MCP save-and-close during a blur autosave fails
        while (savingRef.current) {
          await new Promise((resolve) => setTimeout(resolve, 50))
        }
        window.markdownApi.sendSaveRequestAck(await doSave(mode))
      })()
    })
    // MCP read of this open document: hand back the same serialization a save
    // would write, so unsaved edits are included. Staying silent while the
    // editor is still loading keeps the main process retrying its request
    // instead of failing on a document that is merely not ready yet.
    const offReadText = window.markdownApi.onReadTextRequest(() => {
      try {
        const text = currentFileText({ flushSource: true })
        if (text === null) return
        window.markdownApi.sendReadTextResult({ text })
      } catch (err) {
        window.markdownApi.sendReadTextResult({
          error: err instanceof Error ? err.message : String(err),
        })
      }
    })
    const offClose = window.markdownApi.onCloseSaveRequest(() => {
      void (async () => {
        // A close-save arriving during an in-flight autosave must wait for it
        // instead of failing (the old immediate `false` from `savingRef` made
        // "Save and close" silently give up during a blur autosave — the same
        // bug the docs app fixed with its save serializer).
        while (savingRef.current) {
          await new Promise((resolve) => setTimeout(resolve, 50))
        }
        // The in-flight save may have already persisted everything.
        if (!dirtyRef.current) {
          window.markdownApi.sendCloseSaveResult(true)
          return
        }
        const ok = await doSave('save')
        window.markdownApi.sendCloseSaveResult(ok)
      })()
    })
    const offDisk = window.markdownApi.onFileChangedOnDisk((event) => {
      const changedPath = typeof event === 'string' ? event : event.path
      const hosted = typeof event === 'string' ? false : event.hostedByShell
      setHostedByShell(hosted)
      // the watcher keeps refusing saves until the change is acknowledged; a
      // change parked behind the conflict bar stays unacknowledged until the user decides,
      // and a transient read/loading miss asks the watcher to retry instead of swallowing it
      let outcome: 'ack' | 'reloaded' | 'conflict' | 'retry' = 'retry'
      void (async () => {
        try {
          if (!sameFilePath(changedPath, filePathRef.current) || statusRef.current !== 'ready') {
            return
          }
          const raw = await window.markdownApi.readFile(changedPath)
          if (!sameFilePath(changedPath, filePathRef.current)) return
          if (raw === diskTextRef.current) {
            outcome = 'ack'
            return
          }
          // Guard against phantom dirty flags from non-user transactions: if the
          // live document still matches the last-known disk text verbatim, the
          // user has no unsaved edits and we should hot-reload silently.
          const prevDisk = diskTextRef.current
          let hasRealLocalEdits = dirtyRef.current
          if (hasRealLocalEdits && prevDisk !== null && pendingSourceRef.current === null) {
            const liveText = currentFileText()
            if (liveText !== null && liveText === prevDisk) {
              hasRealLocalEdits = false
              dirtyRef.current = false
              setDirty(false)
              window.markdownApi.setDirty(false)
            }
          }
          const dirtyNow = hasRealLocalEdits || savingRef.current
          if (dirtyNow) {
            diskTextRef.current = raw
            setExternalReloadedAt(null)
            setDiskNotice('changed')
            window.markdownApi.reportExternalConflict?.(changedPath)
            outcome = 'conflict'
            return
          }
          if (reloadFromDisk(changedPath, raw, { showToast: true })) {
            outcome = 'reloaded'
          }
        } catch (err) {
          console.error('[markdown] reload after external change failed:', err)
        } finally {
          if (outcome === 'reloaded') {
            window.markdownApi.ackFileChangedOnDisk({ reloaded: true })
          } else if (outcome === 'ack') {
            window.markdownApi.ackFileChangedOnDisk()
          } else if (outcome === 'retry') {
            window.markdownApi.ackFileChangedOnDisk({ retry: true })
          }
        }
      })()
    })
    const offExternalSync = window.markdownApi.onExternalSyncCommand?.((command) => {
      void (async () => {
        if (command.action === 'keepMine') {
          overwriteRef.current = true
          setDiskNotice(null)
          window.markdownApi.sendExternalSyncResult({ requestId: command.requestId, ok: true })
          return
        }
        const path = command.path ?? filePathRef.current
        if (!path || statusRef.current !== 'ready') {
          window.markdownApi.sendExternalSyncResult({ requestId: command.requestId, ok: false })
          return
        }
        if (!command.force && (dirtyRef.current || savingRef.current)) {
          window.markdownApi.sendExternalSyncResult({ requestId: command.requestId, ok: false })
          return
        }
        try {
          const raw =
            typeof command.text === 'string'
              ? command.text
              : await window.markdownApi.readFile(path)
          const ok = reloadFromDisk(path, raw, { showToast: true })
          window.markdownApi.sendExternalSyncResult({ requestId: command.requestId, ok })
        } catch (err) {
          console.error('[markdown] forced reload from disk failed:', err)
          window.markdownApi.sendExternalSyncResult({ requestId: command.requestId, ok: false })
        }
      })()
    })
    const offRenamed = window.markdownApi.onFileRenamed((newPath) => {
      // A rename that changes the extension changes what the file is, so the
      // open document has to follow it onto the matching surface. Reloading
      // throws away unsaved edits, so a dirty document is refused instead —
      // the file on disk is untouched and the tab stays open.
      const action = renameAction(filePathRef.current, newPath, dirtyRef.current)
      if (action === 'keep') {
        setFilePath(newPath)
        return
      }
      if (action === 'block-dirty') {
        showToast(translate('renameNeedsSave'), 'error')
        return
      }
      void (async () => {
        try {
          const raw = await window.markdownApi.readFile(newPath)
          // loadFromPath replaces the content with addToHistory off, so the
          // old surface's undo stack cannot walk back into a document that
          // has a different shape now
          loadFromPath(newPath, raw)
        } catch (err) {
          console.error('[markdown] reload after rename failed:', err)
        }
      })()
    })
    const onKeyDown = (event: KeyboardEvent) => {
      const key = event.key.toLowerCase()
      // ⌘ on the Mac, Ctrl elsewhere; on the Mac, Word's ⌃H Replace is the one
      // Control chord (⌘H is the system Hide role)
      const macReplace = IS_MAC_PLATFORM && event.ctrlKey && !event.metaKey && key === 'h'
      if (event.altKey || !(isCommandKey(event) || macReplace)) return
      if (key === 's') {
        event.preventDefault()
        void doSave(event.shiftKey ? 'saveAs' : 'save')
      } else if (key === 'p' && !event.shiftKey) {
        event.preventDefault()
        void printDoc()
      } else if (key === 'f' && !event.shiftKey) {
        event.preventDefault()
        openFind(false)
      } else if (key === 'h' && !event.shiftKey) {
        // Word's replace shortcut: Ctrl+H on Windows/Linux, Control+H on macOS —
        // its ⌘H belongs to the system Hide role, so the menu keeps that key
        event.preventDefault()
        openFind(true)
      } else if (key === 'e' && !event.shiftKey) {
        // Obsidian's edit/preview toggle: the source view
        event.preventDefault()
        toggleSource()
      } else if (key === '=' || key === '+') {
        event.preventDefault()
        zoomIn()
      } else if (key === '-' || key === '_') {
        event.preventDefault()
        zoomOut()
      } else if (key === '0') {
        event.preventDefault()
        setZoom(100)
      }
    }
    window.addEventListener('keydown', onKeyDown, true)
    return () => {
      offSave()
      offReadText()
      offClose()
      offDisk()
      offExternalSync?.()
      offRenamed()
      window.removeEventListener('keydown', onKeyDown, true)
    }
  }, [
    currentFileText,
    doSave,
    printDoc,
    zoomIn,
    zoomOut,
    openFind,
    toggleSource,
    loadFromPath,
    reloadFromDisk,
  ])

  // Chromium reports trackpad pinch as ctrl+wheel. Also support Cmd/Ctrl+scroll
  // while the pointer is over the document canvas.
  useEffect(() => {
    const classifier = createZoomWheelClassifier()
    const onWheel = (event: WheelEvent) => {
      if (!event.ctrlKey && !event.metaKey) return
      if (!(event.target as HTMLElement | null)?.closest?.('.editor-scroll')) return
      event.preventDefault()
      const intent = classifier.feed(event, event.timeStamp || performance.now())
      if (intent === 'pinch') {
        setZoom((value) => clampZoom(Math.round(value - event.deltaY * 0.6), MIN_ZOOM, MAX_ZOOM))
      } else if (intent === 'zoom-in') {
        setZoom((value) => officeZoomStepPct(value, 1, MIN_ZOOM, MAX_ZOOM))
      } else if (intent === 'zoom-out') {
        setZoom((value) => officeZoomStepPct(value, -1, MIN_ZOOM, MAX_ZOOM))
      }
    }
    window.addEventListener('wheel', onWheel, { passive: false })
    return () => window.removeEventListener('wheel', onWheel)
  }, [])

  // autosave: every 30s and on window blur, silently persist pending changes
  // (same policy as the docs app; untitled documents are skipped — the first
  // save must go through the explicit save path that names the file)
  useEffect(() => {
    if (!autoSave || !filePath) return
    const tick = () => {
      if (!dirtyRef.current) return
      if (editorRef.current?.view.composing) return // don't interrupt IME input
      void doSave('save')
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [autoSave, filePath, doSave])

  /** outline click: move the cursor into the heading and scroll it into view */
  const jumpToOutline = useCallback((pos: number): void => {
    const current = editorRef.current
    if (!current) return
    const selection = TextSelection.near(current.state.doc.resolve(pos))
    current.view.dispatch(current.state.tr.setSelection(selection).scrollIntoView())
    current.view.focus()
  }, [])

  const fileName = filePath ? filePath.replace(/^.*[/\\]/, '') : null
  const statusText =
    saveState === 'saving'
      ? t('saving')
      : saveState === 'failed'
        ? t('saveFailed')
        : dirty
          ? t('unsaved')
          : saveState === 'saved'
            ? t('savedOk')
            : ''

  const findStrings: FindPanelStrings = {
    findPlaceholder: t('findPlaceholder'),
    replacePlaceholder: t('replacePlaceholder'),
    matchCase: t('matchCase'),
    wholeWord: t('wholeWord'),
    noResults: t('noResults'),
    prevMatch: t('prevMatch'),
    nextMatch: t('nextMatch'),
    closeEsc: t('closeEsc'),
    replace: t('replace'),
    replaceAll: t('replaceAll'),
  }

  const fmPresence = usePresence(fmOpen, 200)
  const sourcePresence = usePresence(sourceViewOpen, 140)
  const diskNoticeVisible = Boolean(diskNotice && !hostedByShell)
  const diskNoticePresence = usePresence(diskNoticeVisible, 160)
  const lastDiskNoticeRef = useRef<'changed' | 'conflict' | null>(null)
  if (diskNotice) lastDiskNoticeRef.current = diskNotice
  const activeDiskNotice = diskNotice ?? lastDiskNoticeRef.current
  const graphPresence = usePresence(graphOpen)
  const imageHostPresence = usePresence(imageHostOpen)
  const findPresence = usePresence(Boolean(showFind && findTarget))
  const lastViewImageRef = useRef<string | null>(null)
  if (viewImage) lastViewImageRef.current = viewImage
  const viewImagePresence = usePresence(Boolean(viewImage))
  const activeViewImage = viewImage ?? lastViewImageRef.current

  if (status === 'error') {
    return (
      <div className="app">
        <div className="center-note">{t('loadError')}</div>
      </div>
    )
  }

  return (
    <div className="app">
      <Ribbon
        editor={editor}
        disabled={status !== 'ready'}
        dirty={dirty}
        onSave={() => void doSave('save')}
        onSaveAs={() => void doSave('saveAs')}
        onFind={() => openFind(false)}
        autoSave={autoSave}
        onToggleAutoSave={setAutoSave}
        imageEnabled={Boolean(filePath)}
        mdTheme={mdTheme}
        onMarkdownTheme={pickMarkdownTheme}
        mdPageSize={mdPageSize}
        onMarkdownPageSize={pickMarkdownPageSize}
        onInsertImage={insertImage}
        onImageHost={() => setImageHostOpen(true)}
        frontmatterOpen={fmOpen}
        onToggleFrontmatter={() => setFmOpen((v) => !v)}
        sourceViewOpen={sourceViewOpen}
        onToggleSource={toggleSource}
        outlineOpen={outlineOpen}
        onToggleOutline={() => setSidePane((v) => (v === 'outline' ? null : 'outline'))}
        hasOutline={outlineItems.length > 0}
        backlinksOpen={backlinksOpen}
        tagsOpen={tagsOpen}
        onToggleBacklinks={() => setSidePane((v) => (v === 'backlinks' ? null : 'backlinks'))}
        onToggleTags={() => setSidePane((v) => (v === 'tags' ? null : 'tags'))}
        graphOpen={graphOpen}
        onOpenGraph={() => setGraphOpen(true)}
        onCopyBlockLink={() => editor?.commands.copyBlockLink()}
        spellcheck={spellcheck}
        onToggleSpellcheck={() => {
          const next = !spellcheck
          setSpellcheck(next)
          localStorage.setItem('mdapp.spellcheck', next ? '1' : '0')
        }}
        sourceMode={sourceMode}
        sourceHistory={sourceMode ? sourceHistory : undefined}
      />
      {status === 'loading' && <div className="center-note">{t('loading')}</div>}
      <div className="app-main" style={status === 'ready' ? undefined : { display: 'none' }}>
        {!sourceMode && (
          <MarkdownSideShell
            open={sidePane !== null}
            sidePane={renderedSidePane}
            onSelectPane={setSidePane}
            width={outlineWidth}
            onResize={setOutlineWidth}
          >
            {hasEverOpenedSide ? (
              renderedSidePane === 'outline' ? (
                <OutlinePane
                  embedded
                  items={outlineItems}
                  activePos={activeOutlinePos}
                  onJump={jumpToOutline}
                  onResize={setOutlineWidth}
                />
              ) : renderedSidePane === 'backlinks' ? (
                <BacklinksPane
                  embedded
                  path={filePath}
                  onOpen={(path) => void window.markdownApi.openSourcePath(path)}
                />
              ) : (
                <TagsPane
                  embedded
                  onOpen={(path) => void window.markdownApi.openSourcePath(path)}
                />
              )
            ) : null}
          </MarkdownSideShell>
        )}
        <div className="app-content">
          <ExternalReloadToast
            reloadedAt={externalReloadedAt}
            lang={lang}
            onAcknowledge={acknowledgeExternalReview}
          />
          <div
            className="disk-notice-wrap ui-motion-collapse"
            data-open={diskNoticeVisible ? 'true' : 'false'}
            aria-hidden={!diskNoticeVisible || undefined}
          >
            <div className="ui-motion-collapse-inner">
              {diskNoticePresence.present && activeDiskNotice && (
                <div
                  className="disk-notice"
                  data-state={diskNoticePresence.dataState}
                  role="status"
                >
                  <span>
                    {t(activeDiskNotice === 'changed' ? 'diskChangedMsg' : 'diskConflictMsg')}
                  </span>
                  <button type="button" onClick={() => void reloadNow()}>
                    {t('diskReload')}
                  </button>
                  <button
                    type="button"
                    onClick={activeDiskNotice === 'changed' ? keepMine : overwriteNow}
                  >
                    {t(activeDiskNotice === 'changed' ? 'diskKeepMine' : 'diskOverwrite')}
                  </button>
                </div>
              )}
            </div>
          </div>
          {findPresence.present && findTarget && (
            <FindPanel
              target={findTarget}
              strings={findStrings}
              onClose={() => setShowFind(false)}
              focusRequest={findFocus}
              dataState={findPresence.dataState}
            />
          )}
          {/* Two different things, three branches. A .txt/.json has no block
              document behind it at all, so its source text replaces the canvas
              outright. The markdown source view is a different case: there the
              editor still owns a live ProseMirror view, and unmounting
              EditorContent tears it down, so the canvas stays mounted and only
              hidden while SourcePane sits beside it. */}
          {sourceMode ? (
            <div className="source-editor">
              <PlainTextEditor
                ref={sourceRef}
                initialText={sourceTextRef.current}
                mode={textMode === 'json' ? 'json' : 'plain'}
                spellcheck={spellcheck}
                onChange={(text) => {
                  sourceTextRef.current = text
                  setSourceRev((n) => n + 1)
                  markDirty()
                }}
              />
            </div>
          ) : (
            <div className="md-surface-stage">
              <div
                className={`editor-scroll${sourceViewOpen ? ' source-off' : ''}${sourcePresence.closing ? ' source-returning' : ''}`}
                ref={scrollRef}
              >
                <div
                  className="doc-page"
                  style={{
                    zoom: zoom / 100,
                    ...(mdPageWidthPx ? { '--md-page-width': `${mdPageWidthPx}px` } : {}),
                  }}
                >
                  <div
                    className="fm-reveal ui-motion-collapse"
                    data-open={fmOpen ? 'true' : 'false'}
                    aria-hidden={!fmOpen || undefined}
                  >
                    <div className="fm-reveal-inner ui-motion-collapse-inner">
                      {fmPresence.present && (
                        <FrontmatterPanel value={fmText} onChange={onFrontmatterChange} />
                      )}
                    </div>
                  </div>
                  <EditorContent editor={editor} />
                </div>
              </div>
              {sourcePresence.present && (
                <SourcePane
                  value={sourceText}
                  onChange={onSourceChange}
                  onFocusChange={onSourceFocusChange}
                  dataState={sourcePresence.dataState}
                />
              )}
            </div>
          )}
          <footer className="status-bar">
            <div className="status-left">
              {imageExportStatus && (
                <span className="status-item status-export" role="status">
                  {t(imageExportStatus.key, imageExportStatus.params)}
                </span>
              )}
              {fileName && <span className="status-item status-file">{fileName}</span>}
              {fileName && docStats && (
                <span className="status-item status-stats">
                  {t('statusWords', { n: docStats.words })} ·{' '}
                  {t('statusChars', {
                    n: docStats.chars,
                  })}
                </span>
              )}
            </div>
            <div className="status-right">
              {statusText && (
                <span className={`status-save status-${saveState}`}>{statusText}</span>
              )}
              <div className="status-zoom">
                <button
                  type="button"
                  className="zoom-btn"
                  aria-label={t('zoomOut')}
                  data-tip={t('zoomOut')}
                  onClick={zoomOut}
                  disabled={zoom <= MIN_ZOOM}
                >
                  <svg width="12" height="12" viewBox="0 0 12 12" fill="none" aria-hidden="true">
                    <path
                      d="M2.5 6h7"
                      stroke="currentColor"
                      strokeWidth="1.4"
                      strokeLinecap="round"
                    />
                  </svg>
                </button>
                <div className="zoom-slider-wrap">
                  <input
                    className="zoom-slider"
                    type="range"
                    min={MIN_ZOOM}
                    max={MAX_ZOOM}
                    step={1}
                    value={Math.round(zoom)}
                    aria-label={t('zoom')}
                    onChange={(event) => setZoom(Number(event.target.value))}
                  />
                </div>
                <button
                  type="button"
                  className="zoom-btn"
                  aria-label={t('zoomIn')}
                  data-tip={t('zoomIn')}
                  onClick={zoomIn}
                  disabled={zoom >= MAX_ZOOM}
                >
                  <svg width="12" height="12" viewBox="0 0 12 12" fill="none" aria-hidden="true">
                    <path
                      d="M6 2.5v7M2.5 6h7"
                      stroke="currentColor"
                      strokeWidth="1.4"
                      strokeLinecap="round"
                    />
                  </svg>
                </button>
                <button
                  type="button"
                  className="zoom-value"
                  aria-label="100%"
                  data-tip="100%"
                  onClick={() => setZoom(100)}
                >
                  {Math.round(zoom)}%
                </button>
              </div>
            </div>
          </footer>
        </div>
      </div>
      {!sourceMode && (
        <SlashMenu ref={slashMenuRef} state={slashState} onDismiss={() => setSlashState(null)} />
      )}
      {!sourceMode && (
        <WikiSuggestMenu
          ref={wikiSuggestMenuRef}
          state={wikiSuggestState}
          onDismiss={() => setWikiSuggestState(null)}
        />
      )}
      <ToastHost />
      {graphPresence.present && (
        <GraphView
          current={filePath}
          dataState={graphPresence.dataState}
          onClose={() => setGraphOpen(false)}
          onOpen={(path) => {
            setGraphOpen(false)
            void window.markdownApi.openSourcePath(path)
          }}
        />
      )}
      {imageHostPresence.present && (
        <ImageHostDialog
          dataState={imageHostPresence.dataState}
          onClose={() => setImageHostOpen(false)}
          onSaved={() => {}}
        />
      )}
      {viewImagePresence.present && activeViewImage && (
        <ImageViewer
          src={activeViewImage}
          lang={lang}
          dataState={viewImagePresence.dataState}
          labels={{
            zoomIn: t('zoomIn'),
            zoomOut: t('zoomOut'),
            actualSize: t('imageActualSize'),
            fitToWindow: t('imageFitWindow'),
            save: t('saveImageAs'),
            close: t('closeEsc'),
          }}
          onClose={() => setViewImage(null)}
          onSave={() => void window.markdownApi.saveImageAs(activeViewImage)}
        />
      )}
      {!sourceMode && <TableMenu editor={editor} scrollRef={scrollRef} zoom={zoom} />}
    </div>
  )
}
