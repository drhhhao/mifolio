import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
} from 'react'
import {
  ExternalReloadToast,
  FindPanel,
  type FindFocusRequest,
  clampZoom,
  createZoomWheelClassifier,
  officeZoomStepPct,
  useAutoSavePref,
  usePresence,
  useSpringActiveGlide,
  type FindPanelStrings,
  type FindTarget,
  IS_MAC_PLATFORM,
  isCommandKey,
  publishViewState,
  registerSidebarMotionTarget,
  type SidebarMotionRuntime,
} from '@mifolio/ui'
import { pollUntilReady, runHeadlessRendererExport } from '@mifolio/electron-utils/headless-export'
import { useI18n } from './i18n/locale'
import { parseDocText, serializeDocText, type Envelope } from './document/envelope'
import { SourceEditor, type CursorInfo, type SourceEditorHandle } from './source/SourceEditor'
import { PreviewFrame, type PreviewFrameHandle } from './preview/PreviewFrame'
import { instrumentForPreview } from './preview/instrument'
import type { ComputedSnapshot, ElementRect, FromInspector } from './preview/inspector-protocol'
import inspectorSource from './preview/inspector.js?raw'
import { Breadcrumb, type NodeState } from './components/Breadcrumb'
import {
  Ribbon,
  type PresentKind,
  VIEW_MODES,
  type CanvasMode,
  type ViewMode,
} from './components/Ribbon'
import { CropDialog, CutoutDialog, type ImageDialogLabels } from '@mifolio/ui'
import { FloatToolbar } from './components/FloatToolbar'
import {
  insertOp,
  insertPresetHtml,
  type InsertOptions,
  TEXT_INSERT_KINDS,
  type InsertKind,
} from './document/insert-presets'
import { isDocEmpty } from './document/blank'
import { documentSkeleton } from './document/skeleton'
import { moveTarget } from './document/move-target'
import { StylePanel } from './components/StylePanel'
import { floatPosition, parseDeclarations } from './document/float-position'
import {
  buildParseMap,
  childrenOf,
  elementCovering,
  sourceText,
  type ParseMap,
} from './document/parse-map'
import { compileOps, type HtmlOp, type OpError } from './document/ops'
import { applyPatches } from './document/patch'
import { adoptImageRewrites } from './document/image-rewrites'
import { deriveAutoFileName, derivePageTitleName } from './document/auto-name'
import { runGuardedPrint } from './print-guard'
import type { ExportFormat, SaveMode } from '../shared/ipc'

type LoadStatus = 'loading' | 'ready' | 'error'
type SaveState = 'idle' | 'saving' | 'saved' | 'failed'

interface TextSel {
  sid: number
  textNodeIndex: number
  start: number
  end: number
}

const MIN_ZOOM = 50
const MAX_ZOOM = 400
const inTextField = (target: EventTarget | null) =>
  target instanceof HTMLElement &&
  !!target.closest('.cm-editor, input, textarea, [contenteditable=""], [contenteditable="true"]')
const PREVIEW_DEBOUNCE_MS = 150
const LARGE_HTML_CHARS = 300_000
const PREVIEW_DEBOUNCE_LARGE_MS = 450
const DEFAULT_ENVELOPE: Envelope = { bom: false, eol: '\n', trailingNewline: true }
/** live style pokes are written to the source as one set_style op this long after the last change */
const STYLE_COMMIT_MS = 600
type Device = 'desktop' | 'tablet' | 'mobile'
const DEVICES: Device[] = ['desktop', 'tablet', 'mobile']
/** document scaffolding: selectable in the source, never a target for element ops */
const STRUCTURAL = new Set(['html', 'head', 'body'])
const IS_MAC = /Mac/i.test(navigator.platform)

function readViewMode(): ViewMode {
  const stored = localStorage.getItem('htmlapp.viewMode')
  return VIEW_MODES.includes(stored as ViewMode) ? (stored as ViewMode) : 'preview'
}

function isDarkTheme(): boolean {
  const explicit = document.documentElement.getAttribute('data-theme')
  if (explicit === 'dark') return true
  if (explicit === 'light') return false
  return window.matchMedia('(prefers-color-scheme: dark)').matches
}

/** picture bytes as a data URL: inline data, a remote URL through the main-process fetcher, or a file next to the document */
async function loadImageDataUrl(src: string): Promise<string | null> {
  if (/^data:image\//i.test(src)) return src
  if (/^https?:/i.test(src)) {
    const r = await window.htmlApi.fetchImage(src)
    return r ? `data:${r.mime};base64,${r.base64}` : null
  }
  if (/^[a-z][a-z0-9+.-]*:/i.test(src)) return null
  const r = await window.htmlApi.readImage(src)
  return r ? `data:${r.mime};base64,${r.base64}` : null
}

export default function App() {
  const { lang, t } = useI18n()
  const [status, setStatus] = useState<LoadStatus>('loading')
  const [path, setPath] = useState<string | null>(null)
  const [text, setText] = useState('')
  const [savedText, setSavedText] = useState('')
  const [saveState, setSaveState] = useState<SaveState>('idle')
  const [view, setView] = useState<ViewMode>(readViewMode)
  const [canvasMode, setCanvasModeState] = useState<CanvasMode>('edit')
  /** Present → Fullscreen: the presenting view also takes the whole screen */
  const [presentFull, setPresentFull] = useState(false)
  const [zoom, setZoom] = useState(100)
  const zoomWheelClassifierRef = useRef<ReturnType<typeof createZoomWheelClassifier> | null>(null)
  const applyWheelZoom = useCallback(
    (ev: Pick<WheelEvent, 'deltaY' | 'deltaMode' | 'ctrlKey' | 'metaKey'>, now: number) => {
      zoomWheelClassifierRef.current ??= createZoomWheelClassifier()
      const intent = zoomWheelClassifierRef.current.feed(ev, now)
      if (intent === 'pinch') {
        setZoom((z) => clampZoom(Math.round(z - ev.deltaY * 0.6), MIN_ZOOM, MAX_ZOOM))
      } else if (intent === 'zoom-in') {
        setZoom((z) => officeZoomStepPct(z, 1, MIN_ZOOM, MAX_ZOOM))
      } else if (intent === 'zoom-out') {
        setZoom((z) => officeZoomStepPct(z, -1, MIN_ZOOM, MAX_ZOOM))
      }
    },
    [],
  )
  const [autoSave, setAutoSave] = useAutoSavePref('htmlapp.autoSave', window.htmlApi)
  const [findTarget, setFindTarget] = useState<FindTarget | null>(null)
  const [findFocus, setFindFocus] = useState<FindFocusRequest>({ field: 'find', nonce: 0 })
  const [cursor, setCursor] = useState<CursorInfo>({ line: 1, col: 1, pos: 0 })
  const [previewUrl, setPreviewUrl] = useState<string | null>(null)
  const [previewNonce, setPreviewNonce] = useState(0)
  const [historyState, setHistoryState] = useState({ undo: false, redo: false })
  const [selectedSid, setSelectedSid] = useState<number | null>(null)
  const [selectedState, setSelectedState] = useState<NodeState>('static')
  const [textSel, setTextSel] = useState<TextSel | null>(null)
  const wrapSelectionRef = useRef<(tag: string) => void>(() => {})
  const moveSelectedRef = useRef<(dir: -1 | 1) => void>(() => {})
  // selected element as the preview sees it: drives the floating toolbar and the style panel
  const [selRect, setSelRect] = useState<ElementRect | null>(null)
  const [selComputed, setSelComputed] = useState<ComputedSnapshot | null>(null)
  const [selText, setSelText] = useState<{
    run: string | null
    index: number
    /** the element edits inline (single run or rich phrasing content) */
    editable: boolean
  }>({
    run: null,
    index: -1,
    editable: false,
  })
  const [pendingCount, setPendingCount] = useState(0)
  const [barSize, setBarSize] = useState({ w: 440, h: 32 })
  const [stageTick, setStageTick] = useState(0)
  const [device, setDevice] = useState<Device>(() => {
    const stored = localStorage.getItem('htmlapp.device')
    return DEVICES.includes(stored as Device) ? (stored as Device) : 'desktop'
  })
  const deviceTrackRef = useRef<HTMLDivElement>(null)
  const deviceIndicatorRef = useRef<HTMLSpanElement>(null)

  const findDeviceItem = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.sb-device-item[data-device-key]')
    for (const el of items) {
      if (el.dataset.deviceKey === key) return el
    }
    return null
  }, [])

  useSpringActiveGlide({
    containerRef: deviceTrackRef,
    indicatorRef: deviceIndicatorRef,
    activeKey: status === 'ready' ? device : null,
    findElement: findDeviceItem,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })
  const [panelOpen, setPanelOpen] = useState(
    () => localStorage.getItem('htmlapp.stylePanel') !== '0',
  )
  const [panelDismissedSid, setPanelDismissedSid] = useState<number | null>(null)
  const [notice, setNotice] = useState<string | null>(null)
  /** a resize / reorder drag is in progress inside the frame: the floating chrome would only get in the way */
  const [dragging, setDragging] = useState(false)
  /** freshly inserted text element: opens for typing once the reloaded frame reports ready */
  const editAfterLoadRef = useRef<number | null>(null)
  const insertedSidRef = useRef<number | null>(null)
  const previewStyleRef = useRef<(styles: Record<string, string | null>) => void>(() => {})
  // a release over the host chrome (or a window switch) never reaches the frame's listeners
  useEffect(() => {
    if (!dragging) return
    const end = () => previewRef.current?.post({ type: 'gx:endDrag' })
    window.addEventListener('mouseup', end, true)
    window.addEventListener('blur', end)
    return () => {
      window.removeEventListener('mouseup', end, true)
      window.removeEventListener('blur', end)
    }
  }, [dragging])
  const [pictureDialog, setPictureDialog] = useState<{
    kind: 'crop' | 'cutout'
    sid: number
    /** authored src at open time: the result only lands on an <img> that still carries it */
    src: string
    image: string
  } | null>(null)

  const editorRef = useRef<SourceEditorHandle>(null)
  const previewRef = useRef<PreviewFrameHandle>(null)
  const envelopeRef = useRef<Envelope>(DEFAULT_ENVELOPE)
  const textRef = useRef('')
  const savedTextRef = useRef('')
  /** text last read from or written to disk; a watcher tick that reads the same text is a touch, not an edit */
  const diskTextRef = useRef<string | null>(null)
  const overwriteRef = useRef(false)
  const [diskNotice, setDiskNoticeState] = useState<'changed' | 'conflict' | null>(null)
  const diskNoticeRef = useRef<'changed' | 'conflict' | null>(null)
  const [hostedByShell, setHostedByShell] = useState(false)
  const [externalReloadedAt, setExternalReloadedAt] = useState<number | null>(null)
  const setDiskNotice = (next: 'changed' | 'conflict' | null) => {
    diskNoticeRef.current = next
    setDiskNoticeState(next)
  }
  const savingRef = useRef(false)
  const statusRef = useRef<LoadStatus>('loading')
  const pushedTextRef = useRef<string | null>(null)
  const previewTimerRef = useRef<number | null>(null)
  /** parse-map version of the copy currently served to the preview; messages from older copies are ignored */
  const pushedVersionRef = useRef(-1)
  /** versions whose sids the running frame still describes: the loaded copy plus every in-place commit since
   * (style / text edits the frame already showed; they leave the element structure, and so the sids, alone) */
  const frameVersionsRef = useRef<Set<number>>(new Set())
  /** window scroll of the running frame, restored after an edit reloads it */
  const frameScrollRef = useRef<number | null>(null)
  /** bumped on every text change so the parse-map cache stays coherent */
  const versionRef = useRef(0)
  const mapRef = useRef<ParseMap | null>(null)
  const mapSourceRef = useRef('')
  const pathRef = useRef<string | null>(null)
  const selectedSidRef = useRef<number | null>(null)
  const canvasModeRef = useRef<CanvasMode>('edit')
  const pendingStylesRef = useRef<Record<string, string | null>>({})
  const styleTimerRef = useRef<number | null>(null)
  const flushingStylesRef = useRef(false)
  const stageRef = useRef<HTMLDivElement>(null)
  const barRef = useRef<HTMLDivElement>(null)
  const viewRef = useRef<ViewMode>(view)
  const stageBoxRef = useRef({ width: 0, offsetX: 0, offsetY: 0 })
  pathRef.current = path
  textRef.current = text
  viewRef.current = view
  canvasModeRef.current = canvasMode
  savedTextRef.current = savedText
  statusRef.current = status
  selectedSidRef.current = selectedSid
  const dirty = text !== savedText

  const getMap = useCallback((): ParseMap => {
    const cached = mapRef.current
    // the initial load swaps the text without bumping the version, so the source itself is part of the key
    if (cached && cached.version === versionRef.current && mapSourceRef.current === textRef.current)
      return cached
    const next = buildParseMap(textRef.current, versionRef.current, cached)
    mapRef.current = next
    mapSourceRef.current = textRef.current
    return next
  }, [])

  useEffect(() => {
    let cancelled = false
    void (async () => {
      try {
        const [pending, info] = await Promise.all([
          window.htmlApi.consumePending(),
          window.htmlApi.getPreviewInfo(),
        ])
        const raw = pending ? await window.htmlApi.readFile(pending) : ''
        if (cancelled) return
        diskTextRef.current = raw
        const doc = parseDocText(raw)
        envelopeRef.current = doc.envelope
        textRef.current = doc.text
        // the frame must never race the first push: serve the buffer before the URL is known to React
        const map0 = getMap()
        window.htmlApi.updatePreview(instrumentForPreview(doc.text, map0, inspectorSource))
        pushedTextRef.current = doc.text
        pushedVersionRef.current = map0.version
        frameVersionsRef.current = new Set([map0.version])
        frameScrollRef.current = null
        setPath(pending)
        setText(doc.text)
        setSavedText(doc.text)
        setPreviewUrl(info.url)
        setStatus('ready')
      } catch (err) {
        console.error('[html] open failed:', err)
        if (!cancelled) setStatus('error')
      }
    })()
    return () => {
      cancelled = true
    }
  }, [getMap])

  // mirror dirtiness to the main process (close prompt) — untitled blank docs never count
  useEffect(() => {
    if (status !== 'ready') return
    window.htmlApi.setDirty(dirty || pendingCount > 0)
  }, [dirty, pendingCount, status])

  /**
   * Serve the current source to html-preview://. `reload` = false for a commit the frame already
   * displays (a style poke or an inline text edit it made itself): the buffer is refreshed so the
   * next real reload and exports see it, but the running frame stays, without the flash and the
   * scroll jump of a reload, and keeps talking under its own (older) version.
   */
  const pushPreview = useCallback(
    (nextText: string, reload = true) => {
      if (previewTimerRef.current !== null) {
        window.clearTimeout(previewTimerRef.current)
        previewTimerRef.current = null
      }
      if (pushedTextRef.current === nextText) return
      const map = getMap()
      window.htmlApi.updatePreview(instrumentForPreview(nextText, map, inspectorSource))
      pushedTextRef.current = nextText
      pushedVersionRef.current = map.version
      if (reload) {
        frameVersionsRef.current = new Set([map.version])
        setPreviewNonce((n) => n + 1)
      } else frameVersionsRef.current.add(map.version)
    },
    [getMap],
  )
  // push the instrumented buffer to html-preview:// and reload the frame, debounced per keystroke
  useEffect(() => {
    if (status !== 'ready' || view === 'source' || pushedTextRef.current === text) return
    if (previewTimerRef.current !== null) window.clearTimeout(previewTimerRef.current)
    const delay = text.length >= LARGE_HTML_CHARS ? PREVIEW_DEBOUNCE_LARGE_MS : PREVIEW_DEBOUNCE_MS
    previewTimerRef.current = window.setTimeout(() => {
      previewTimerRef.current = null
      pushPreview(text)
    }, delay)
    return () => {
      if (previewTimerRef.current !== null) {
        window.clearTimeout(previewTimerRef.current)
        previewTimerRef.current = null
      }
    }
  }, [text, view, status, pushPreview])

  useEffect(() => {
    localStorage.setItem('htmlapp.viewMode', view)
  }, [view])
  // reading position kept across tab sleep (shell/src/main/tab-view-state.ts);
  // the view mode itself is already remembered above
  useEffect(() => {
    const source = () => document.querySelector<HTMLElement>('.source-editor .cm-scroller')
    publishViewState<{ zoom: number; frameY: number; sourceTop: number }>({
      capture: () =>
        status === 'ready'
          ? { zoom, frameY: frameScrollRef.current ?? 0, sourceTop: source()?.scrollTop ?? 0 }
          : null,
      apply: (state) => {
        if (status !== 'ready') return null
        setZoom(state.zoom)
        // the frame is cross-origin: what it last reported is all there is to check
        const reported = frameScrollRef.current
        frameScrollRef.current = state.frameY
        previewRef.current?.post({ type: 'gx:scrollTo', y: state.frameY })
        const code = source()
        if (code) code.scrollTop = state.sourceTop
        return `${zoom}:${reported}:${code?.scrollTop}:${code?.scrollHeight}`
      },
    })
  })
  const frameMode = (mode: CanvasMode) => (mode === 'edit' ? 'inspect' : 'browse')
  const prevCanvasModeRef = useRef(canvasMode)
  useEffect(() => {
    // a presentation lets links navigate the frame; coming back reloads the instrumented document
    if (prevCanvasModeRef.current === 'present' && canvasMode !== 'present')
      setPreviewNonce((n) => n + 1)
    prevCanvasModeRef.current = canvasMode
    previewRef.current?.post({ type: 'gx:setMode', mode: frameMode(canvasMode) })
  }, [canvasMode])

  useEffect(() => {
    localStorage.setItem('htmlapp.device', device)
  }, [device])

  useEffect(() => {
    localStorage.setItem('htmlapp.stylePanel', panelOpen ? '1' : '0')
  }, [panelOpen])

  const measureStage = useCallback(() => {
    const stage = stageRef.current?.getBoundingClientRect()
    const host = stageRef.current?.querySelector('.preview-host')?.getBoundingClientRect()
    const width = stage?.width ?? 0
    const offsetX = stage && host ? host.left - stage.left : 0
    const offsetY = stage && host ? host.top - stage.top : 0
    const prev = stageBoxRef.current
    if (prev.width === width && prev.offsetX === offsetX && prev.offsetY === offsetY) return
    stageBoxRef.current = { width, offsetX, offsetY }
    setStageTick((n) => n + 1)
  }, [])

  // the device host is centred in the stage: any stage resize (split view, AI dock, device) moves it
  useEffect(() => {
    const stage = stageRef.current
    if (!stage || status !== 'ready') return
    const ro = new ResizeObserver(measureStage)
    ro.observe(stage)
    return () => ro.disconnect()
  }, [status, measureStage])

  const sidebarMotionPendingRef = useRef<Map<number, (ok: boolean) => void>>(new Map())
  const sidebarMotionReqSeqRef = useRef(0)

  // App-owned FLIP target for workspace sidebar transitions:
  //  - tablet/mobile: compensates centered `.preview-host` directly
  //  - desktop: delegates to the sandboxed preview iframe (`inspector.js`) so
  //    centered user pages (`margin: 0 auto`, flex/grid) glide smoothly with 0 jump
  //    while left-aligned pages skip compensation automatically.
  useEffect(() => {
    const callIframe = (action: string, args: unknown[] = [], timeoutMs = 45): Promise<boolean> => {
      const frame = previewRef.current
      if (!frame) return Promise.resolve(false)
      const reqId = ++sidebarMotionReqSeqRef.current
      return new Promise<boolean>((resolve) => {
        const timer = window.setTimeout(() => {
          sidebarMotionPendingRef.current.delete(reqId)
          resolve(false)
        }, timeoutMs)
        sidebarMotionPendingRef.current.set(reqId, (ok) => {
          window.clearTimeout(timer)
          resolve(ok)
        })
        frame.post({ type: 'gx:sidebarMotion', reqId, action, args })
      })
    }
    const iframeDelegate: SidebarMotionRuntime = {
      hasTarget: () => Boolean(previewRef.current),
      setTransitionActive: () => true,
      armCollapseLock: (panelW = 0) => callIframe('armCollapseLock', [panelW]),
      waitCollapseLock: (timeoutMs) => callIframe('waitCollapseLock', [timeoutMs], timeoutMs + 25),
      startCollapseGlide: (durationMs, easing, delayMs = 0) =>
        callIframe('startCollapseGlide', [durationMs, easing, delayMs]),
      armCollapseCommitClear: () => false,
      prepareExpand: (panelW, skipRaf = false) =>
        callIframe('prepareExpand', [panelW, skipRaf], 45),
      startPreparedExpand: (durationMs, easing, delayMs = 0) =>
        callIframe('startPreparedExpand', [durationMs, easing, delayMs]),
      reverseToClosed: (durationMs, easing, delayMs = 0) =>
        callIframe('reverseToClosed', [durationMs, easing, delayMs]),
      armExpandCommitClear: () => callIframe('armExpandCommitClear'),
      clear: () => callIframe('clear'),
    }
    return registerSidebarMotionTarget({
      getDelegate: () => {
        if (canvasModeRef.current !== 'present' && viewRef.current === 'source') return null
        const stage = stageRef.current
        if (!stage) return null
        const dev = stage.getAttribute('data-device')
        if (dev === 'tablet' || dev === 'mobile') return null
        return previewRef.current ? iframeDelegate : null
      },
      getElements: () => {
        if (canvasModeRef.current !== 'present' && viewRef.current === 'source') return []
        const stage = stageRef.current
        if (!stage) return []
        const dev = stage.getAttribute('data-device')
        if (dev !== 'tablet' && dev !== 'mobile') return []
        const host = stage.querySelector<HTMLElement>('.preview-host')
        return host && host.offsetWidth > 0 ? [host] : []
      },
    })
  }, [])

  useLayoutEffect(() => {
    measureStage()
  }, [status, view, device, zoom, panelOpen, panelDismissedSid, selectedSid, measureStage])

  useLayoutEffect(() => {
    const el = barRef.current
    if (!el) return
    const w = el.offsetWidth
    const h = el.offsetHeight
    if (w && (w !== barSize.w || h !== barSize.h)) setBarSize({ w, h })
  }, [selRect, selText.run, barSize.w, barSize.h])

  useEffect(() => {
    if (!notice) return
    const id = window.setTimeout(() => setNotice(null), 4000)
    return () => window.clearTimeout(id)
  }, [notice])

  const refreshHistory = useCallback(() => {
    const editor = editorRef.current
    if (!editor) return
    const undo = editor.canUndo()
    const redo = editor.canRedo()
    setHistoryState((prev) => (prev.undo === undo && prev.redo === redo ? prev : { undo, redo }))
  }, [])

  /** every text change goes through here so the version counter and the map cache stay coherent */
  const commitText = useCallback(
    (next: string, preservePending = false) => {
      textRef.current = next
      versionRef.current += 1
      // text-range coordinates never survive a document change
      setTextSel(null)
      // any other document change reloads the preview and drops the live pokes; forget them too rather than
      // committing them later against sids the rebuilt parse map may have reassigned
      if (!flushingStylesRef.current && !preservePending) {
        if (styleTimerRef.current !== null) window.clearTimeout(styleTimerRef.current)
        styleTimerRef.current = null
        pendingStylesRef.current = {}
        setPendingCount(0)
      }
      setText(next)
      refreshHistory()
    },
    [refreshHistory],
  )

  const onEditorChange = useCallback(
    (next: string) => {
      commitText(next)
    },
    [commitText],
  )

  /** compile + apply one batch */
  const applyOps = useCallback(
    (
      ops: HtmlOp[],
    ): { ok: true; ranges: Array<[number, number]> } | { ok: false; errors: OpError[] } => {
      const base = textRef.current
      const compiled = compileOps(base, getMap(), ops)
      if (compiled.errors.length > 0) return { ok: false, errors: compiled.errors }
      const editor = editorRef.current
      const ranges = editor
        ? editor.applyPatches(compiled.patches, false)
        : compiled.patches.map((p) => [p.from, p.from + p.text.length] as [number, number])
      commitText(applyPatches(base, compiled.patches))
      return { ok: true, ranges }
    },
    [commitText, getMap],
  )

  const flushStylesRef = useRef<(() => void) | null>(null)
  const flushDraftsRef = useRef<(() => void) | null>(null)
  /** land live style pokes and open panel drafts in the source before anything reads, saves or edits it */
  const flushPending = useCallback(() => {
    flushDraftsRef.current?.()
    flushStylesRef.current?.()
  }, [])

  const replaceAll = useCallback(
    (html: string) => {
      flushPending()
      editorRef.current?.replaceDoc(html, false)
      // a new page, not an edit of the one on screen: it opens at the top
      frameScrollRef.current = null
      commitText(html)
    },
    [commitText, flushPending],
  )

  /** apply a toolbar/inspector batch; the selection follows the edited element (or clears when it is gone) */
  const runManual = useCallback(
    (
      ops: HtmlOp[],
      follow: 'reselect' | 'clear' | 'keep' | 'inserted' = 'reselect',
      opts: {
        /** the frame already shows exactly this result (its own inline edit / live style): no reload */
        inPlace?: boolean
      } = {},
    ) => {
      // live style pokes and open panel drafts are written first, while their sid still names the element they were made on
      flushPending()
      const before = selectedSidRef.current
      const r = applyOps(ops)
      if (!r.ok) {
        setNotice(r.errors[0]?.message ?? 'edit rejected')
        return false
      }
      if (opts.inPlace) pushPreview(textRef.current, false)
      if (follow === 'clear') {
        selectSidRef.current?.(null, {})
        return true
      }
      if (follow === 'inserted' || (follow === 'reselect' && before !== null)) {
        const map = getMap()
        // sids are matched by path, so after a move / rename / replace the old sid may now name the
        // sibling that took the old position; re-derive the target from the largest applied range
        const relocates = ops.some(
          (o) => o.op === 'move' || o.op === 'set_tag' || o.op === 'replace_element',
        )
        const widest = r.ranges.reduce<[number, number] | null>(
          (best, cur) => (!best || cur[1] - cur[0] > best[1] - best[0] ? cur : best),
          null,
        )
        // moved chunks carry their line's indentation and newline; trim so the covering
        // element is the moved element itself, not its parent
        const trimmed = (() => {
          if (!widest) return null
          const src = textRef.current
          let [a, b] = widest
          while (a < b && /\s/.test(src[a]!)) a++
          while (b > a && /\s/.test(src[b - 1]!)) b--
          return [a, b] as [number, number]
        })()
        const covering = trimmed ? elementCovering(map, trimmed[0], trimmed[1]) : null
        if (follow === 'inserted') {
          const target = covering && !STRUCTURAL.has(covering.tag) ? covering.sid : null
          insertedSidRef.current = target
          selectSidRef.current?.(target, { reveal: true })
          return true
        }
        if (relocates && trimmed) {
          selectSidRef.current?.(covering && !STRUCTURAL.has(covering.tag) ? covering.sid : null, {
            reveal: true,
          })
        } else if (before !== null && !map.bySid.has(before)) {
          selectSidRef.current?.(covering && !STRUCTURAL.has(covering.tag) ? covering.sid : null, {
            reveal: true,
          })
        }
      }
      return true
    },
    [applyOps, getMap, flushPending, pushPreview],
  )

  // ── selection model: one current element shared by the preview, the source pane and the toolbar ──

  const selectSidRef = useRef<
    | ((
        sid: number | null,
        opts: { reveal?: boolean; toPreview?: boolean; state?: NodeState },
      ) => void)
    | null
  >(null)

  const selectSid = useCallback(
    (
      sid: number | null,
      opts: { reveal?: boolean; toPreview?: boolean; state?: NodeState } = {},
    ) => {
      if (sid !== selectedSidRef.current) flushPending()
      setSelectedSid(sid)
      setSelectedState(opts.state ?? 'static')
      setTextSel(null)
      // geometry, styles and text run all belong to the previous element; the frame re-reports them via gx:rect
      setSelRect(null)
      setSelComputed(null)
      setSelText({ run: null, index: -1, editable: false })
      if (opts.toPreview !== false) previewRef.current?.post({ type: 'gx:select', sid })
      if (sid !== null && opts.reveal) {
        const e = getMap().bySid.get(sid)
        if (e) editorRef.current?.revealRange(e.range[0], e.range[1], false)
      }
    },
    [getMap, flushPending],
  )
  selectSidRef.current = selectSid

  const onInspectorMessage = useCallback(
    (msg: FromInspector) => {
      if (msg.type === 'gx:sidebarMotionAck') {
        const resolve = sidebarMotionPendingRef.current.get(msg.reqId)
        if (resolve) {
          sidebarMotionPendingRef.current.delete(msg.reqId)
          resolve(msg.ok)
        }
        return
      }
      // a click that lands while the frame is reloading carries sids from the previous copy
      if (!frameVersionsRef.current.has(msg.version)) return
      switch (msg.type) {
        case 'gx:ready': {
          previewRef.current?.post({ type: 'gx:theme', dark: isDarkTheme() })
          previewRef.current?.post({ type: 'gx:setMode', mode: frameMode(canvasModeRef.current) })
          // an edit reloaded the page under the reader: put it back where it was before selecting
          if (frameScrollRef.current !== null)
            previewRef.current?.post({ type: 'gx:scrollTo', y: frameScrollRef.current })
          const sid = selectedSidRef.current
          if (sid !== null) previewRef.current?.post({ type: 'gx:select', sid })
          if (editAfterLoadRef.current !== null && editAfterLoadRef.current === sid)
            previewRef.current?.post({ type: 'gx:beginTextEdit', sid })
          editAfterLoadRef.current = null
          return
        }
        case 'gx:select': {
          if (!msg.element || msg.dynamic || msg.element.sid === null) {
            if (msg.element) {
              flushPending()
              setSelectedSid(null)
              setSelectedState('dynamic')
              setNotice(t('nodeDynamic'))
            } else selectSid(null, { toPreview: false })
            return
          }
          const map = getMap()
          const e = map.bySid.get(msg.element.sid)
          if (!e) {
            selectSid(null, { toPreview: false })
            return
          }
          const src = textRef.current
          const tag = src.slice(e.startTag[0], e.startTag[1])
          const cls = (/\sclass\s*=\s*["']([^"']*)["']/i.exec(tag)?.[1] ?? '')
            .trim()
            .split(/\s+/)
            .filter(Boolean)
            .sort()
            .join(' ')
          const liveCls = msg.element.className.trim().split(/\s+/).filter(Boolean).sort().join(' ')
          const srcText = sourceText(src, e)
          const liveText = msg.element.text
          const textMatches =
            srcText.length > 400 ? srcText.startsWith(liveText.slice(0, 380)) : srcText === liveText
          const dirty =
            cls !== liveCls ||
            childrenOf(map, e.sid).length !== msg.element.childElementCount ||
            !textMatches
          selectSid(e.sid, { reveal: true, toPreview: false, state: dirty ? 'dirty' : 'static' })
          setSelRect(msg.element.rect)
          setSelComputed(msg.element.computed)
          setSelText({
            run: msg.element.textRun,
            index: msg.element.textRunIndex,
            editable: msg.element.inlineEditable,
          })
          return
        }
        case 'gx:hover':
          return
        case 'gx:rect':
          if (msg.sid !== selectedSidRef.current) return
          setSelRect((prev) =>
            prev &&
            prev.x === msg.rect.x &&
            prev.y === msg.rect.y &&
            prev.width === msg.rect.width &&
            prev.height === msg.rect.height
              ? prev
              : msg.rect,
          )
          if (msg.computed !== undefined) setSelComputed(msg.computed)
          if (msg.textRun !== undefined) {
            const run = msg.textRun
            const index = msg.textRunIndex ?? -1
            const editable = !!msg.inlineEditable
            setSelText((prev) =>
              prev.run === run && prev.index === index && prev.editable === editable
                ? prev
                : { run, index, editable },
            )
          }
          return
        case 'gx:textSelect':
          setTextSel({
            sid: msg.sid,
            textNodeIndex: msg.textNodeIndex,
            start: msg.start,
            end: msg.end,
          })
          return
        case 'gx:textEditCommit':
          runManual(
            [{ op: 'set_text_node', sid: msg.sid, index: msg.textNodeIndex, text: msg.newText }],
            'reselect',
            { inPlace: true },
          )
          return
        case 'gx:scroll':
          frameScrollRef.current = msg.y
          return
        case 'gx:htmlEditCommit':
          runManual([{ op: 'set_inner_html', sid: msg.sid, html: msg.html }])
          return
        case 'gx:textEditCancel':
          return
        case 'gx:zoom':
          if (canvasModeRef.current !== 'present') {
            applyWheelZoom(
              {
                deltaY: msg.delta,
                deltaMode: msg.deltaMode ?? 0,
                ctrlKey: msg.ctrlKey ?? true,
                metaKey: msg.metaKey ?? false,
              },
              performance.now(),
            )
          }
          return
        case 'gx:keyCommand': {
          if (canvasModeRef.current === 'present') {
            if (msg.command === 'escape') setCanvasModeState('edit')
            return
          }
          if (msg.command === 'undo' || msg.command === 'redo') {
            editorRef.current?.[msg.command]()
            return
          }
          if (msg.command === 'zoomIn' || msg.command === 'zoomOut') {
            const dir = msg.command === 'zoomIn' ? 1 : -1
            setZoom((z) => officeZoomStepPct(z, dir, MIN_ZOOM, MAX_ZOOM))
            return
          }
          if (msg.command === 'zoomReset') {
            setZoom(100)
            return
          }
          const sid = selectedSidRef.current
          if (sid === null) return
          const map = getMap()
          const e = map.bySid.get(sid)
          if (!e) return
          if (msg.command === 'moveUp' || msg.command === 'moveDown')
            moveSelectedRef.current(msg.command === 'moveUp' ? -1 : 1)
          else if (msg.command === 'delete') runManual([{ op: 'remove', sid }], 'clear')
          else if (msg.command === 'escape') selectSid(null)
          else if (msg.command === 'bold') wrapSelectionRef.current('strong')
          else if (msg.command === 'italic') wrapSelectionRef.current('em')
          else if (msg.command === 'parent' && e.parentSid !== null) {
            const parent = map.bySid.get(e.parentSid)
            if (parent && parent.tag !== 'body' && parent.tag !== 'html')
              selectSid(parent.sid, { reveal: true })
          } else if (msg.command === 'child') {
            const first = childrenOf(map, sid)[0]
            if (first) selectSid(first.sid, { reveal: true })
          } else if (msg.command === 'next' || msg.command === 'prev') {
            const siblings = e.parentSid !== null ? childrenOf(map, e.parentSid) : []
            const i = siblings.findIndex((s) => s.sid === sid)
            const target = siblings[msg.command === 'next' ? i + 1 : i - 1]
            if (target) selectSid(target.sid, { reveal: true })
          }
          return
        }
        case 'gx:navigateBlocked':
          window.open(msg.href)
          setNotice(t('openExternal'))
          return
        case 'gx:resize':
          if (msg.sid === selectedSidRef.current) previewStyleRef.current(msg.styles)
          return
        case 'gx:moveTo':
          if (msg.sid === selectedSidRef.current)
            runManual([{ op: 'move', sid: msg.sid, position: msg.position, ref_sid: msg.ref_sid }])
          return
        case 'gx:drag':
          setDragging(msg.active)
          return
        default:
          return
      }
    },
    [getMap, runManual, selectSid, t, flushPending, applyWheelZoom],
  )

  // the source cursor picks the covering element (no reveal: the user is already there)
  const onCursor = useCallback(
    (c: CursorInfo) => {
      if (viewRef.current !== 'preview') {
        setCursor((prev) =>
          prev.line === c.line && prev.col === c.col && prev.pos === c.pos ? prev : c,
        )
      }
      if (
        viewRef.current === 'source' &&
        (c.contentLength ?? textRef.current.length) >= LARGE_HTML_CHARS
      ) {
        if (selectedSidRef.current !== null) selectSid(null, { toPreview: false })
        return
      }
      // [pos, pos+1): a cursor sitting on a boundary belongs to the element that starts there
      const e = elementCovering(getMap(), c.pos, Math.min(c.pos + 1, textRef.current.length))
      const sid = e && !STRUCTURAL.has(e.tag) ? e.sid : null
      if (sid !== selectedSidRef.current) selectSid(sid, { toPreview: true })
    },
    [getMap, selectSid],
  )

  const selectedEntry = selectedSid !== null ? getMap().bySid.get(selectedSid) : undefined

  const duplicateSelected = () => {
    if (!selectedEntry) return
    const html = textRef.current.slice(selectedEntry.range[0], selectedEntry.range[1])
    runManual([{ op: 'insert_html', sid: selectedEntry.sid, position: 'after', html: `\n${html}` }])
  }
  const moveSelected = (dir: -1 | 1) => {
    if (!selectedEntry) return
    const target = moveTarget(getMap(), selectedEntry.sid, dir)
    if (target) runManual([{ op: 'move', sid: selectedEntry.sid, ...target }])
  }
  moveSelectedRef.current = moveSelected
  const wrapSelection = (tag: string, attrs?: Record<string, string>) => {
    if (!textSel) return
    if (runManual([{ op: 'wrap_text', ...textSel, index: textSel.textNodeIndex, tag, attrs }]))
      setTextSel(null)
  }
  wrapSelectionRef.current = wrapSelection
  const setAttr = (name: string, value: string | null) => {
    // may run from the panel's unmount after the element was deleted
    if (selectedEntry && getMap().bySid.has(selectedEntry.sid))
      runManual([{ op: 'set_attr', sid: selectedEntry.sid, name, value }])
  }
  /** picks a file, copies it into the document's assets/ and points src at it; needs a saved document */
  const replaceImage = async () => {
    if (!selectedEntry) return
    if (!pathRef.current) {
      setNotice(t('imageNeedsSave'))
      return
    }
    const sid = selectedEntry.sid
    const rel = await window.htmlApi.pickImage()
    if (rel && selectedSidRef.current === sid)
      runManual([{ op: 'set_attr', sid, name: 'src', value: rel }])
  }
  /** ribbon Insert > Insert skeleton: a standards-mode page in the UI language, for a still-blank document */
  const insertSkeleton = useCallback(() => {
    // the menu is disabled once the page has content, and re-checked here so
    // the action cannot fire from a stale render (a keyboard path, a queued click)
    if (!isDocEmpty(textRef.current)) return
    replaceAll(documentSkeleton(lang))
  }, [lang, replaceAll])

  /** ribbon Insert menu: a starter element after the selection (or at the end of the body), then straight into editing */
  const insertElement = async (kind: InsertKind, opts: InsertOptions = {}) => {
    let imageSrc: string | undefined
    if (kind === 'image' && opts.url) {
      imageSrc = opts.url
    } else if (kind === 'image') {
      if (!pathRef.current) {
        setNotice(t('imageNeedsSave'))
        return
      }
      const rel = await window.htmlApi.pickImage()
      if (!rel) return
      imageSrc = rel
    }
    flushPending()
    const map = getMap()
    const selected =
      selectedSidRef.current !== null ? map.bySid.get(selectedSidRef.current) : undefined
    const html = insertPresetHtml(
      kind,
      {
        heading: t('insertPlaceholderHeading'),
        paragraph: t('insertPlaceholderParagraph'),
        listItem: t('insertPlaceholderListItem'),
        button: t('insertPlaceholderButton'),
        sectionTitle: t('insertPlaceholderHeading'),
        sectionBody: t('insertPlaceholderParagraph'),
        imageAlt: '',
        tableHeaders: Array.from({ length: Math.max(1, opts.cols ?? 3) }, (_, i) =>
          t('insertPlaceholderTableHeader', { n: i + 1 }),
        ),
        tableCell: t('insertPlaceholderTableCell'),
      },
      { imageSrc, tableBodyRows: Math.max(1, (opts.rows ?? 3) - 1) },
    )
    const op = insertOp(map, selected, html)
    if (!op) {
      setNotice(t('insertNoBody'))
      return
    }
    insertedSidRef.current = null
    if (runManual([op], 'inserted') && TEXT_INSERT_KINDS.has(kind))
      editAfterLoadRef.current = insertedSidRef.current
  }
  /** crop / remove background edit the pixels: read the picture, open the dialog, write a new asset */
  const openPictureDialog = async (kind: 'crop' | 'cutout') => {
    const src = selComputed?.image?.src
    if (!selectedEntry || !src) return
    if (!pathRef.current) {
      setNotice(t('imageNeedsSave'))
      return
    }
    const sid = selectedEntry.sid
    const image = await loadImageDataUrl(src).catch(() => null)
    if (selectedSidRef.current !== sid) return
    if (!image) {
      setNotice(t('imageLoadFail'))
      return
    }
    setPictureDialog({ kind, sid, src, image })
  }
  const applyPictureBytes = async (sid: number, src: string, png: string) => {
    setPictureDialog(null)
    const rel = await window.htmlApi.saveImage({ base64: png, ext: 'png' })
    // sids are matched by path, so after an edit during the write the sid may name another
    // element: the target must still be the <img> with the src the dialog was opened on
    const entry = rel ? getMap().bySid.get(sid) : undefined
    // compare through the same attribute decoding the frame used (entities such as &amp; in the query)
    const authoredSrc =
      entry?.tag === 'img'
        ? new DOMParser()
            .parseFromString(
              textRef.current.slice(entry.startTag[0], entry.startTag[1]),
              'text/html',
            )
            .querySelector('img')
            ?.getAttribute('src')
        : null
    const stillThere = authoredSrc === src
    if (!rel || !stillThere) {
      // an unreferenced pending asset is discarded by the save-time reconciliation
      setNotice(t('imageProcessFail'))
      return
    }
    runManual([{ op: 'set_attr', sid, name: 'src', value: rel }])
  }
  const imageDialogLabels = useMemo<ImageDialogLabels>(
    () => ({
      cancel: t('cancel'),
      apply: t('imageApply'),
      applying: t('imageProcessing'),
      loading: t('imageLoading'),
      loadFailed: t('imageLoadFail'),
      processFailed: t('imageProcessFail'),
      cutoutTitle: t('imageRemoveBg'),
      tolerance: t('imageCutoutTolerance'),
      cutoutHint: (pct) => t('imageCutoutHint', { pct }),
      cropTitle: t('imageCrop'),
      cropHint: t('imageCropHint'),
    }),
    [t],
  )

  // ── live style editing: poke the preview DOM now, write one set_style op to the source shortly after ──
  const flushStyles = useCallback(() => {
    if (styleTimerRef.current !== null) window.clearTimeout(styleTimerRef.current)
    styleTimerRef.current = null
    const styles = pendingStylesRef.current
    pendingStylesRef.current = {}
    setPendingCount(0)
    const sid = selectedSidRef.current
    if (sid === null || Object.keys(styles).length === 0) return
    flushingStylesRef.current = true
    try {
      // every poke went to the frame as gx:previewStyle: it already shows the committed state
      runManual([{ op: 'set_style', sid, styles }], 'reselect', { inPlace: true })
    } finally {
      flushingStylesRef.current = false
    }
  }, [runManual])
  flushStylesRef.current = flushStyles

  const previewStyle = (styles: Record<string, string | null>) => {
    const sid = selectedSidRef.current
    if (sid === null) return
    previewRef.current?.post({ type: 'gx:previewStyle', sid, styles })
    pendingStylesRef.current = { ...pendingStylesRef.current, ...styles }
    setPendingCount(Object.keys(pendingStylesRef.current).length)
    if (styleTimerRef.current !== null) window.clearTimeout(styleTimerRef.current)
    styleTimerRef.current = window.setTimeout(flushStyles, STYLE_COMMIT_MS)
  }

  previewStyleRef.current = previewStyle

  /** drop uncommitted previews: reload the frame from the last pushed source */
  const revertStyles = () => {
    if (styleTimerRef.current !== null) window.clearTimeout(styleTimerRef.current)
    styleTimerRef.current = null
    pendingStylesRef.current = {}
    setPendingCount(0)
    setPreviewNonce((n) => n + 1)
  }

  const setCanvasMode = useCallback(
    (mode: CanvasMode) => {
      setCanvasModeState((prev) => {
        if (prev === mode) return prev
        if (mode === 'present') selectSid(null)
        return mode
      })
      flushPending()
    },
    [flushPending, selectSid],
  )
  useEffect(() => {
    if (canvasMode !== 'present') return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setCanvasMode('edit')
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [canvasMode, setCanvasMode])

  const startPresent = useCallback(
    (kind: PresentKind) => {
      // html-preview:// is presented as it stands, and Source view skips the debounced push
      flushPending()
      pushPreview(textRef.current)
      if (kind === 'newTab') {
        void window.htmlApi.presentInNewTab(path?.split(/[\\/]/).pop() ?? '')
        return
      }
      setPresentFull(kind === 'fullscreen')
      setCanvasMode('present')
      // HTML fullscreen needs the click's user activation; macOS snaps via simpleFullScreen instead
      if (kind === 'fullscreen' && !IS_MAC)
        void document.documentElement.requestFullscreen?.().catch(() => {})
    },
    [path, setCanvasMode, flushPending, pushPreview],
  )

  // a link navigation inside the presented frame keeps focus in a document without our
  // inspector; hand it back to the app so Esc still ends the presentation
  const onPreviewLoad = useCallback(() => {
    if (canvasModeRef.current !== 'present') return
    const active = document.activeElement
    if (active instanceof HTMLIFrameElement) active.blur()
  }, [])

  // Same shape as the slides show: the main process snaps the window (tab-strip bleed,
  // macOS simpleFullScreen without the Space animation), HTML fullscreen only elsewhere.
  // Entry is read from fullscreenchange, not the request promise, and only a loss that
  // sticks (not a strict-mode remount blip) ends the presentation.
  useEffect(() => {
    if (canvasMode !== 'present' || !presentFull) return
    let entered = !!document.fullscreenElement
    let exitTimer = 0
    void window.htmlApi.setPresentFullScreen(true).catch(() => {})
    const onFsChange = () => {
      if (document.fullscreenElement) {
        entered = true
        window.clearTimeout(exitTimer)
        return
      }
      if (!entered) return
      window.clearTimeout(exitTimer)
      exitTimer = window.setTimeout(() => {
        if (!document.fullscreenElement) setCanvasMode('edit')
      }, 150)
    }
    document.addEventListener('fullscreenchange', onFsChange)
    return () => {
      window.clearTimeout(exitTimer)
      document.removeEventListener('fullscreenchange', onFsChange)
      if (document.fullscreenElement) void document.exitFullscreen().catch(() => {})
      void window.htmlApi.setPresentFullScreen(false).catch(() => {})
    }
  }, [canvasMode, presentFull, setCanvasMode])

  const setRunText = (text: string) => {
    if (!selectedEntry || selText.index < 0 || !getMap().bySid.has(selectedEntry.sid)) return
    runManual([{ op: 'set_text_node', sid: selectedEntry.sid, index: selText.index, text }])
  }

  const doSave = useCallback(
    async (mode: SaveMode, suggestedName?: string, proposedName?: string): Promise<boolean> => {
      if (statusRef.current !== 'ready') return false
      if (diskNoticeRef.current && !overwriteRef.current) {
        // the user has not chosen between the two versions yet; autosave must not pick for them
        setDiskNotice('conflict')
        return false
      }
      // uncommitted live style pokes belong to the document being saved
      flushPending()
      // a menu save or ⌘S during an autosave queues behind it instead of being dropped;
      // the main-process waiter is resolved by the save() call that follows
      while (savingRef.current) await new Promise((r) => setTimeout(r, 50))
      savingRef.current = true
      setSaveState('saving')
      try {
        const textAtSave = textRef.current
        const serialized = serializeDocText({ text: textAtSave, envelope: envelopeRef.current })
        // A page that has never been saved is offered a name derived from its
        // own content: the model's, when the reader asked for one, and the
        // page's own title otherwise. It prefills the save dialog rather than
        // replacing it — the reader still chooses where the file goes. A plain
        // Save of a page that already has a path needs no name at all, and a
        // Save As of one opens on the file's own name: a name the reader asked
        // for arrives as `proposedName`, before the save begins, and a prompt
        // left over from an earlier request is nobody's default.
        const untitled = !pathRef.current
        const defaultName = proposedName
          ? proposedName
          : untitled
            ? derivePageTitleName(textAtSave) || deriveAutoFileName(textAtSave)
            : undefined
        const result = await window.htmlApi.save({
          text: serialized,
          imageSources: [],
          mode,
          suggestedName,
          defaultName,
          overwrite: overwriteRef.current,
        })
        if (result.ok && 'path' in result) {
          diskTextRef.current = serialized
          overwriteRef.current = false
          setDiskNotice(null)
          const adopted = adoptImageRewrites(textAtSave, textRef.current, result.imageRewrites)
          if (adopted.liveText !== textRef.current) {
            editorRef.current?.setDoc(adopted.liveText)
            commitText(adopted.liveText, true)
          }
          setPath((previous) => {
            if (previous !== result.path) setPreviewNonce((n) => n + 1)
            return result.path
          })
          savedTextRef.current = adopted.savedText
          setSavedText(adopted.savedText)
          const saved = adopted.liveText === adopted.savedText
          setSaveState(saved ? 'saved' : 'idle')
          if (!saved) window.htmlApi.setDirty(true)
          pushPreview(adopted.liveText)
          return true
        }
        if (!result.ok && result.conflict) {
          if (result.hostedByShell) setHostedByShell(true)
          setDiskNotice('conflict')
        }
        setSaveState(result.ok ? 'idle' : 'failed')
        return false
      } catch (err) {
        console.error('[html] save failed:', err)
        setSaveState('failed')
        return false
      } finally {
        savingRef.current = false
      }
    },
    [commitText, flushPending, pushPreview],
  )

  /** another program wrote the file: swap the text in and show it as the saved state */
  const reloadFromDisk = useCallback(
    (raw: string, opts?: { showToast?: boolean }) => {
      diskTextRef.current = raw
      overwriteRef.current = false
      setDiskNotice(null)
      pendingStylesRef.current = {}
      setPendingCount(0)
      const doc = parseDocText(raw)
      envelopeRef.current = doc.envelope
      editorRef.current?.setDoc(doc.text)
      commitText(doc.text)
      savedTextRef.current = doc.text
      setSavedText(doc.text)
      setSaveState('idle')
      pushPreview(doc.text)
      window.htmlApi.setDirty(false)
      if (opts?.showToast) setExternalReloadedAt(Date.now())
    },
    [commitText, pushPreview],
  )

  const reloadNow = useCallback(async () => {
    const current = pathRef.current
    if (!current) return
    try {
      const raw = await window.htmlApi.readFile(current)
      reloadFromDisk(raw, { showToast: true })
      window.htmlApi.ackFileChangedOnDisk({ reloaded: true })
    } catch (err) {
      console.error('[html] reload from disk failed:', err)
    }
  }, [reloadFromDisk])

  const keepMine = useCallback(() => {
    overwriteRef.current = true
    setDiskNotice(null)
    window.htmlApi.ackFileChangedOnDisk()
  }, [])

  const overwriteNow = useCallback(() => {
    overwriteRef.current = true
    setDiskNotice(null)
    void doSave('save')
  }, [doSave])

  const zoomIn = useCallback(() => setZoom((z) => officeZoomStepPct(z, 1, MIN_ZOOM, MAX_ZOOM)), [])
  const zoomOut = useCallback(
    () => setZoom((z) => officeZoomStepPct(z, -1, MIN_ZOOM, MAX_ZOOM)),
    [],
  )
  const cycleView = useCallback(
    () => setView((v) => VIEW_MODES[(VIEW_MODES.indexOf(v) + 1) % VIEW_MODES.length]!),
    [],
  )

  const openFind = useCallback((replace: boolean) => {
    if (statusRef.current !== 'ready' || canvasModeRef.current === 'present') return
    const target = editorRef.current?.findTarget()
    if (!target) return
    setFindTarget(target)
    setFindFocus((f) => ({ field: replace ? 'replace' : 'find', nonce: f.nonce + 1 }))
    // hits live in the source pane, so it must be on screen
    setView((v) => (v === 'preview' ? 'split' : v))
  }, [])
  const closeFind = useCallback(() => setFindTarget(null), [])
  useEffect(() => {
    if (canvasMode === 'present') closeFind()
  }, [canvasMode, closeFind])

  const exportingRef = useRef(false)
  /** `outPath` (headless export only) skips the save dialog; resolves true when a file was written. */
  const runExport = useCallback(async (format: ExportFormat, outPath?: string) => {
    if (statusRef.current !== 'ready' || exportingRef.current) return false
    exportingRef.current = true
    try {
      flushPending()
      const html = textRef.current
      const suggestedName =
        pathRef.current?.replace(/^.*[/\\]/, '').replace(/\.html?$/i, '') ||
        deriveAutoFileName(html) ||
        ''
      const request = { html, suggestedName, ...(outPath ? { outPath } : {}) }
      const result =
        format === 'pdf'
          ? await window.htmlApi.exportPdf(request)
          : format === 'html'
            ? await window.htmlApi.exportHtml(request)
            : await window.htmlApi.exportDocx(request)
      if (!result.ok) {
        console.error('[html] export failed:', result.error)
        setNotice(t('exportFailed'))
        return false
      }
      if ('skipped' in result && result.skipped?.length) {
        setNotice(
          t('exportHtmlSkipped', { count: result.skipped.length, first: result.skipped[0]! }),
        )
      }
      return !('canceled' in result)
    } finally {
      exportingRef.current = false
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps -- t is not referentially stable
  }, [])

  const printingRef = useRef(false)
  const runPrint = useCallback(async () => {
    if (statusRef.current !== 'ready') return false
    return runGuardedPrint(
      printingRef,
      async () => {
        // serialize inside the gate so a throw still releases the flag
        flushPending()
        return window.htmlApi.printHtml({
          html: serializeDocText({ text: textRef.current, envelope: envelopeRef.current }),
        })
      },
      (error) => {
        console.error('[html] print failed:', error)
        setNotice(t('printFailed', { error }))
      },
    )
    // eslint-disable-next-line react-hooks/exhaustive-deps -- t is not referentially stable
  }, [])

  // Headless export mode (--headless-export): this renderer lives in a hidden
  // window whose only job is to run the File menu's PDF or Word export against
  // a path the CLI chose, then report back so the main process can quit.
  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const target = await window.htmlApi.consumeHeadlessExport()
      if (!target) return
      const report = await runHeadlessRendererExport(
        target.outPath,
        () =>
          pollUntilReady(() => {
            if (statusRef.current === 'error') throw new Error('the input document did not open')
            return statusRef.current === 'ready'
          }, 'no document opened'),
        (outPath) => runExport(target.format === 'docx' ? 'docx' : 'pdf', outPath),
      )
      window.htmlApi.headlessExportDone(report)
    })()
  }, [runExport])

  useEffect(() => {
    const offSave = window.htmlApi.onSaveRequest((mode) => {
      if (statusRef.current !== 'ready') {
        window.htmlApi.sendSaveRequestAck(false)
        return
      }
      void doSave(mode)
    })
    // MCP read of this open document: hand back the same serialization a save
    // would write, so uncommitted edits are included. Staying silent while the
    // editor is still loading keeps the main process retrying its request
    // instead of failing on a document that is merely not ready yet.
    const offReadText = window.htmlApi.onReadTextRequest(() => {
      if (statusRef.current !== 'ready') return
      try {
        flushPending()
        const serialized = serializeDocText({
          text: textRef.current,
          envelope: envelopeRef.current,
        })
        window.htmlApi.sendReadTextResult({ text: serialized })
      } catch (err) {
        window.htmlApi.sendReadTextResult({
          error: err instanceof Error ? err.message : String(err),
        })
      }
    })
    const offClose = window.htmlApi.onCloseSaveRequest(() => {
      void (async () => {
        while (savingRef.current) await new Promise((r) => setTimeout(r, 50))
        flushPending()
        if (textRef.current === savedTextRef.current) {
          window.htmlApi.sendCloseSaveResult(true)
          return
        }
        window.htmlApi.sendCloseSaveResult(await doSave('save'))
      })()
    })
    const offRenamed = window.htmlApi.onFileRenamed((next) => setPath(next))
    const samePath = (a: string | null | undefined, b: string | null | undefined): boolean => {
      if (!a || !b) return false
      if (a === b) return true
      const norm = (p: string) => {
        const slashed = p.replace(/\\/g, '/')
        return /^[a-zA-Z]:\//.test(slashed) ? slashed.toLowerCase() : slashed
      }
      return norm(a) === norm(b)
    }
    const offDisk = window.htmlApi.onFileChangedOnDisk((event) => {
      const changedPath = typeof event === 'string' ? event : event.path
      const hosted = typeof event === 'string' ? false : event.hostedByShell
      setHostedByShell(hosted)
      // the watcher keeps refusing saves until the change is acknowledged; a
      // change parked behind the conflict bar stays unacknowledged until the user decides,
      // and a transient read/loading miss asks the watcher to retry instead of swallowing it
      let outcome: 'ack' | 'reloaded' | 'conflict' | 'retry' = 'retry'
      void (async () => {
        try {
          if (!samePath(changedPath, pathRef.current) || statusRef.current !== 'ready') return
          const raw = await window.htmlApi.readFile(changedPath)
          if (!samePath(changedPath, pathRef.current)) return
          if (raw === diskTextRef.current) {
            outcome = 'ack'
            return
          }
          // uncommitted style pokes are edits too, even though the text still equals the saved text
          const dirtyNow =
            textRef.current !== savedTextRef.current ||
            Object.keys(pendingStylesRef.current).length > 0 ||
            savingRef.current
          if (dirtyNow) {
            diskTextRef.current = raw
            setDiskNotice('changed')
            window.htmlApi.reportExternalConflict?.(changedPath)
            outcome = 'conflict'
            return
          }
          reloadFromDisk(raw, { showToast: true })
          outcome = 'reloaded'
        } catch (err) {
          console.error('[html] reload after external change failed:', err)
        } finally {
          if (outcome === 'reloaded') {
            window.htmlApi.ackFileChangedOnDisk({ reloaded: true })
          } else if (outcome === 'ack') {
            window.htmlApi.ackFileChangedOnDisk()
          } else if (outcome === 'retry') {
            window.htmlApi.ackFileChangedOnDisk({ retry: true })
          }
        }
      })()
    })
    const offExternalSync = window.htmlApi.onExternalSyncCommand?.((command) => {
      void (async () => {
        if (command.action === 'keepMine') {
          overwriteRef.current = true
          setDiskNotice(null)
          window.htmlApi.sendExternalSyncResult({ requestId: command.requestId, ok: true })
          return
        }
        const current = command.path ?? pathRef.current
        if (!current || statusRef.current !== 'ready') {
          window.htmlApi.sendExternalSyncResult({ requestId: command.requestId, ok: false })
          return
        }
        const dirtyNow =
          textRef.current !== savedTextRef.current ||
          Object.keys(pendingStylesRef.current).length > 0 ||
          savingRef.current
        if (!command.force && dirtyNow) {
          window.htmlApi.sendExternalSyncResult({ requestId: command.requestId, ok: false })
          return
        }
        try {
          const raw =
            typeof command.text === 'string' ? command.text : await window.htmlApi.readFile(current)
          reloadFromDisk(raw, { showToast: true })
          window.htmlApi.sendExternalSyncResult({ requestId: command.requestId, ok: true })
        } catch (err) {
          console.error('[html] forced reload from disk failed:', err)
          window.htmlApi.sendExternalSyncResult({ requestId: command.requestId, ok: false })
        }
      })()
    })
    const offExport = window.htmlApi.onExportRequest((format) => void runExport(format))
    // Shell menu Print / ⌘P. The menu owns the accelerator, so this subscription
    // is the only route the keystroke takes; without it ⌘P did nothing at all.
    const offPrint = window.htmlApi.onPrintRequest(() => void runPrint())
    const offTheme = window.htmlApi.onThemeChanged(() => {
      // let main.tsx flip data-theme first
      window.setTimeout(
        () => previewRef.current?.post({ type: 'gx:theme', dark: isDarkTheme() }),
        0,
      )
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
      } else if (key === '\\') {
        event.preventDefault()
        cycleView()
      } else if (key === 'f' && !event.shiftKey) {
        event.preventDefault()
        openFind(false)
      } else if (key === 'h' && !event.shiftKey) {
        // Word's replace shortcut: Ctrl+H on Windows/Linux, Control+H on macOS —
        // its ⌘H belongs to the system Hide role, so the menu keeps that key
        event.preventDefault()
        openFind(true)
      } else if (key === '=' || key === '+') {
        event.preventDefault()
        zoomIn()
      } else if (key === '-' || key === '_') {
        event.preventDefault()
        zoomOut()
      } else if (key === '0') {
        event.preventDefault()
        setZoom(100)
      } else if (key === 'b' || key === 'i') {
        if (inTextField(event.target)) return
        event.preventDefault()
        wrapSelectionRef.current(key === 'b' ? 'strong' : 'em')
      } else if (key === 'z' || (key === 'y' && !event.shiftKey)) {
        // CodeMirror and form fields keep their own history
        if (inTextField(event.target)) return
        event.preventDefault()
        if (key === 'z' && !event.shiftKey) editorRef.current?.undo()
        else editorRef.current?.redo()
      }
    }
    window.addEventListener('keydown', onKeyDown, true)
    return () => {
      offSave()
      offReadText()
      offClose()
      offRenamed()
      offDisk()
      offExternalSync?.()
      offExport()
      offPrint()
      offTheme()
      window.removeEventListener('keydown', onKeyDown, true)
    }
  }, [
    doSave,
    runExport,
    runPrint,
    cycleView,
    zoomIn,
    zoomOut,
    flushPending,
    openFind,
    reloadFromDisk,
  ])

  // pinch / ctrl+wheel over the stage chrome around the frame; wheel inside the frame arrives as gx:zoom
  useEffect(() => {
    const onWheel = (event: WheelEvent) => {
      if (!event.ctrlKey && !event.metaKey) return
      if (canvasModeRef.current === 'present') return
      if (!(event.target as HTMLElement | null)?.closest?.('.preview-stage')) return
      event.preventDefault()
      applyWheelZoom(event, event.timeStamp || performance.now())
    }
    window.addEventListener('wheel', onWheel, { passive: false })
    return () => window.removeEventListener('wheel', onWheel)
  }, [applyWheelZoom])

  // autosave: every 30s and on window blur; untitled documents wait for an explicit first save
  useEffect(() => {
    if (!autoSave || !path) return
    const tick = () => {
      // a native Save As dialog blurs the window: autosave must not queue a write behind
      // a user-driven save, only explicit saves do
      if (savingRef.current) return
      flushPending()
      if (textRef.current === savedTextRef.current) return
      void doSave('save')
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [autoSave, path, doSave, flushPending])

  const docEmpty = useMemo(() => isDocEmpty(text), [text])

  const statusText = useMemo(() => {
    if (saveState === 'saving') return t('saving')
    if (saveState === 'failed') return t('saveFailedStatus')
    if (dirty) return t('unsaved')
    if (saveState === 'saved') return t('savedOk')
    return ''
  }, [saveState, dirty, t])

  const findStrings = useMemo<FindPanelStrings>(
    () => ({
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
    }),
    [t],
  )

  const effectiveView: ViewMode = canvasMode === 'present' ? 'preview' : view
  const prevEffectiveViewRef = useRef<ViewMode>(effectiveView)
  const viewDirRef = useRef<'expand' | 'collapse'>('expand')
  if (prevEffectiveViewRef.current !== effectiveView) {
    viewDirRef.current =
      prevEffectiveViewRef.current === 'split' && effectiveView !== 'split' ? 'collapse' : 'expand'
    prevEffectiveViewRef.current = effectiveView
  }

  const sourceVisible = status === 'ready' && effectiveView !== 'preview'
  const sourcePresence = usePresence(sourceVisible, 200)

  const diskNoticeVisible = status === 'ready' && Boolean(diskNotice && !hostedByShell)
  const diskNoticePresence = usePresence(diskNoticeVisible, 200)
  const lastDiskNoticeRef = useRef<'changed' | 'conflict' | null>(null)
  if (diskNotice) lastDiskNoticeRef.current = diskNotice
  const activeDiskNotice =
    diskNotice ?? (diskNoticePresence.present ? lastDiskNoticeRef.current : null)

  const findPresence = usePresence(status === 'ready' && findTarget !== null)
  const lastFindTargetRef = useRef<FindTarget | null>(null)
  if (findTarget) lastFindTargetRef.current = findTarget
  const activeFindTarget = findTarget ?? (findPresence.present ? lastFindTargetRef.current : null)

  const crumbsVisible = status === 'ready' && effectiveView !== 'preview'
  const crumbsPresence = usePresence(crumbsVisible, 200)

  const presentExitPresence = usePresence(status === 'ready' && canvasMode === 'present')

  const hasElement = !!selectedEntry && !STRUCTURAL.has(selectedEntry.tag)
  const panelShown = panelOpen && selectedEntry?.sid !== panelDismissedSid

  const floatActive =
    status === 'ready' &&
    canvasMode === 'edit' &&
    !dragging &&
    hasElement &&
    !!selectedEntry &&
    !!selRect &&
    !!selComputed
  const floatPresence = usePresence(floatActive)
  const lastFloatRef = useRef<{
    sid: number
    tag: string
    left: number
    top: number
    below: boolean
    computed: ComputedSnapshot
    pending: Record<string, string | null>
    canEditText: boolean
  } | null>(null)

  const stylePanelActive =
    status === 'ready' &&
    canvasMode === 'edit' &&
    hasElement &&
    !!selectedEntry &&
    !!selComputed &&
    panelShown
  const stylePanelPresence = usePresence(stylePanelActive, 200)
  const lastStylePanelRef = useRef<{
    sid: number
    tag: string
    computed: ComputedSnapshot
    textRun: string | null
    pending: boolean
  } | null>(null)
  const closingDraftRef = useRef<(() => void) | null>(null)

  const pictureDialogPresence = usePresence(status === 'ready' && pictureDialog !== null)
  const lastPictureDialogRef = useRef<typeof pictureDialog>(null)
  if (pictureDialog) lastPictureDialogRef.current = pictureDialog
  const activePictureDialog =
    pictureDialog ?? (pictureDialogPresence.present ? lastPictureDialogRef.current : null)

  if (status === 'error') return <div className="center-note">{t('loadFailed')}</div>
  if (status === 'loading') return <div className="center-note">{t('loading')}</div>

  /** stage geometry for the floating toolbar: frame coordinates scale with the CSS zoom and shift by the centred device host */
  const floatLayout = () => {
    void stageTick
    const { width, offsetX, offsetY } = stageBoxRef.current
    return {
      zoom,
      offsetX,
      offsetY,
      // the style panel floats over the right edge of the stage
      stageWidth: Math.max(0, width - (panelShown && hasElement ? 280 : 0)),
      barWidth: barSize.w,
      barHeight: barSize.h,
    }
  }

  if (floatActive && selectedEntry && selRect && selComputed) {
    const pos = floatPosition(selRect, floatLayout())
    lastFloatRef.current = {
      sid: selectedEntry.sid,
      tag: selectedEntry.tag,
      left: pos.left,
      top: pos.top,
      below: pos.below,
      computed: selComputed,
      pending: pendingStylesRef.current,
      canEditText: selText.editable,
    }
  }
  const activeFloat = floatPresence.present ? lastFloatRef.current : null

  if (stylePanelActive && selectedEntry && selComputed) {
    lastStylePanelRef.current = {
      sid: selectedEntry.sid,
      tag: selectedEntry.tag,
      computed: selComputed,
      textRun: selText.run,
      pending: pendingCount > 0,
    }
  }
  const activeStylePanel = stylePanelPresence.present ? lastStylePanelRef.current : null
  const noop = () => {}

  const toggleStylePanel = () => {
    if (panelShown) {
      flushPending()
      setPanelOpen(false)
    } else {
      setPanelDismissedSid(null)
      setPanelOpen(true)
    }
  }

  return (
    <div
      className={`app${canvasMode === 'present' ? ` present${presentFull ? ' present-full' : ''}` : ''}`}
    >
      <Ribbon
        disabled={status !== 'ready'}
        dirty={dirty}
        onSave={() => void doSave('save')}
        onSaveAs={() => void doSave('saveAs')}
        onFind={() => openFind(false)}
        canUndo={historyState.undo}
        canRedo={historyState.redo}
        onUndo={() => {
          editorRef.current?.undo()
          editorRef.current?.focus()
        }}
        onRedo={() => {
          editorRef.current?.redo()
          editorRef.current?.focus()
        }}
        autoSave={autoSave}
        onToggleAutoSave={setAutoSave}
        view={view}
        onView={setView}
        canInsert={canvasMode === 'edit'}
        onInsert={(kind, opts) => void insertElement(kind, opts)}
        onInsertSkeleton={insertSkeleton}
        canInsertSkeleton={canvasMode === 'edit' && docEmpty}
        canvasMode={canvasMode}
        onPresent={startPresent}
        panelOpen={panelShown}
        onTogglePanel={toggleStylePanel}
      />

      <div className="app-main">
        <div className="app-content">
          <div
            className="disk-notice-drawer ui-motion-drawer-y ui-motion-drawer-y--top"
            data-open={diskNoticeVisible ? 'true' : 'false'}
            aria-hidden={!diskNoticeVisible || undefined}
            style={{ '--ui-drawer-height': '36px' } as CSSProperties}
          >
            {diskNoticePresence.present && activeDiskNotice && (
              <div className="disk-notice ui-motion-drawer-y-inner" role="status">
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
          {findPresence.present && activeFindTarget && (
            <FindPanel
              target={activeFindTarget}
              strings={findStrings}
              onClose={closeFind}
              focusRequest={findFocus}
              dataState={findPresence.dataState}
            />
          )}
          <div
            className="crumbs-drawer ui-motion-drawer-y ui-motion-drawer-y--top"
            data-open={crumbsVisible ? 'true' : 'false'}
            aria-hidden={!crumbsVisible || undefined}
            style={{ '--ui-drawer-height': '30px' } as CSSProperties}
          >
            {crumbsPresence.present && (
              <div className="crumbs-drawer-inner ui-motion-drawer-y-inner">
                <Breadcrumb
                  text={text}
                  map={selectedSid !== null ? getMap() : null}
                  sid={selectedSid}
                  state={selectedState}
                  onSelect={(sid) => selectSid(sid, { reveal: true })}
                />
              </div>
            )}
          </div>
          <div className={`workspace view-${effectiveView}`} data-view-dir={viewDirRef.current}>
            <div
              className="pane pane-preview"
              aria-hidden={effectiveView === 'source' || undefined}
            >
              <div
                className="preview-stage"
                ref={stageRef}
                data-device={device}
                onPointerDown={(e) => {
                  if (e.target === e.currentTarget) selectSid(null)
                }}
              >
                <PreviewFrame
                  ref={previewRef}
                  url={previewUrl}
                  nonce={previewNonce}
                  zoom={zoom}
                  onMessage={onInspectorMessage}
                  onLoad={onPreviewLoad}
                />
                {presentExitPresence.present && (
                  <button
                    type="button"
                    className="present-exit ui-motion-pop"
                    data-origin="top-right"
                    data-state={presentExitPresence.dataState}
                    aria-hidden={presentExitPresence.closing || undefined}
                    onClick={() => setCanvasMode('edit')}
                  >
                    {t('presentExit')}
                  </button>
                )}
                {activeFloat && (
                  <FloatToolbar
                    barRef={barRef}
                    sid={activeFloat.sid}
                    left={activeFloat.left}
                    top={activeFloat.top}
                    below={activeFloat.below}
                    dataState={floatPresence.dataState}
                    computed={activeFloat.computed}
                    pending={activeFloat.pending}
                    canEditText={activeFloat.canEditText}
                    onStyle={floatPresence.closing ? noop : previewStyle}
                    onEditText={
                      floatPresence.closing
                        ? noop
                        : () =>
                            previewRef.current?.post({
                              type: 'gx:beginTextEdit',
                              sid: activeFloat.sid,
                            })
                    }
                    onReplaceImage={floatPresence.closing ? noop : replaceImage}
                    onCropImage={
                      floatPresence.closing ? noop : () => void openPictureDialog('crop')
                    }
                    onCutoutImage={
                      floatPresence.closing ? noop : () => void openPictureDialog('cutout')
                    }
                    tag={activeFloat.tag}
                    onMove={floatPresence.closing ? noop : moveSelected}
                    onDuplicate={floatPresence.closing ? noop : duplicateSelected}
                    onDelete={
                      floatPresence.closing
                        ? noop
                        : () => runManual([{ op: 'remove', sid: activeFloat.sid }], 'clear')
                    }
                    panelOpen={panelShown}
                    onTogglePanel={floatPresence.closing ? noop : toggleStylePanel}
                  />
                )}
                {activeStylePanel && (
                  <div
                    className="hx-panel-host"
                    data-state={stylePanelPresence.dataState}
                    aria-hidden={stylePanelPresence.closing || undefined}
                  >
                    <StylePanel
                      key={activeStylePanel.sid}
                      tag={activeStylePanel.tag}
                      computed={activeStylePanel.computed}
                      textRun={activeStylePanel.textRun}
                      onStyle={stylePanelPresence.closing ? noop : previewStyle}
                      onText={stylePanelPresence.closing ? noop : setRunText}
                      onAttr={stylePanelPresence.closing ? noop : setAttr}
                      draftRef={stylePanelPresence.closing ? closingDraftRef : flushDraftsRef}
                      onCustomCss={
                        stylePanelPresence.closing
                          ? noop
                          : (css) => {
                              const decls = parseDeclarations(css)
                              if (Object.keys(decls).length) previewStyle(decls)
                            }
                      }
                      pending={activeStylePanel.pending}
                      onRevert={stylePanelPresence.closing ? noop : revertStyles}
                      onClose={() => {
                        flushPending()
                        setPanelDismissedSid(activeStylePanel.sid)
                      }}
                    />
                  </div>
                )}
              </div>
            </div>
            <div
              className="pane pane-source"
              aria-hidden={effectiveView === 'preview' || undefined}
            >
              <SourceEditor
                ref={editorRef}
                className="source-editor"
                initialText={text}
                onChange={onEditorChange}
                onCursor={onCursor}
                onBeforeReplace={flushPending}
                visible={sourcePresence.present}
              />
            </div>
          </div>

          <footer className="status-bar">
            <div className="status-left">
              {notice ? (
                <span className="status-item status-notice">{notice}</span>
              ) : (
                !path && <span className="status-item status-hint">{t('previewNeedsSave')}</span>
              )}
            </div>
            <div className="status-right">
              {statusText && (
                <span className={`status-save status-${saveState}`}>{statusText}</span>
              )}
              {view !== 'preview' && (
                <span className="status-item">
                  {t('cursorPos', { line: cursor.line, col: cursor.col })}
                </span>
              )}
              <span className="status-item">{t('charCount', { n: text.length })}</span>
              <div
                className="sb-device-seg"
                role="group"
                aria-label={t('device')}
                ref={deviceTrackRef}
              >
                <span className="sb-device-indicator" ref={deviceIndicatorRef} aria-hidden="true" />
                {DEVICES.map((d) => (
                  <button
                    key={d}
                    type="button"
                    data-device-key={d}
                    className={`sb-device-item${device === d ? ' active' : ''}`}
                    aria-pressed={device === d}
                    onClick={() => setDevice(d)}
                  >
                    {t(d === 'desktop' ? 'devDesktop' : d === 'tablet' ? 'devTablet' : 'devPhone')}
                  </button>
                ))}
              </div>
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
      {activePictureDialog?.kind === 'cutout' && (
        <CutoutDialog
          labels={imageDialogLabels}
          image={activePictureDialog.image}
          dataState={pictureDialogPresence.dataState}
          onApply={
            pictureDialogPresence.closing
              ? noop
              : (png) =>
                  void applyPictureBytes(activePictureDialog.sid, activePictureDialog.src, png)
          }
          onCancel={pictureDialogPresence.closing ? noop : () => setPictureDialog(null)}
        />
      )}
      {activePictureDialog?.kind === 'crop' && (
        <CropDialog
          labels={imageDialogLabels}
          lang={lang}
          image={activePictureDialog.image}
          dataState={pictureDialogPresence.dataState}
          onApply={
            pictureDialogPresence.closing
              ? noop
              : (png) =>
                  void applyPictureBytes(activePictureDialog.sid, activePictureDialog.src, png)
          }
          onCancel={pictureDialogPresence.closing ? noop : () => setPictureDialog(null)}
        />
      )}
      <ExternalReloadToast reloadedAt={externalReloadedAt} lang={lang} />
    </div>
  )
}
