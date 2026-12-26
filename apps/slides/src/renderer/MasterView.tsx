/**
 * Slide master editing view (modeled on PowerPoint View → Slide Master).
 * Full-screen overlay: [master, ...layouts] thumbnails on the left, editable canvas for the
 * current part on the right. All edits go through slides:master-* IPC; App only mounts it and
 * refreshes all slides after exit.
 */
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { RenderFill, RenderNode, RenderSlide, ShapeRenderNode } from '@mifolio/pptx-render'
import { useEscapeLayer } from '@mifolio/ui'
import { SlideCanvas } from './SlideCanvas'
import { SlideThumb } from './SlideThumb'
import { TextEditOverlay } from './TextEditOverlay'
import { armColorInput } from './color-input'
import { ContextMenu, type CtxItem } from './components/ContextMenu'
import { ShapeGalleryContent } from './components/ShapeGalleryPopover'
import { IconPageSize, IconRedo, IconShapes, IconTextBox, IconUndo } from './components/icons'
import { CaretChevron, PresenceWrap, usePresenceValue } from './components/PresenceSlot'
import { SpringTrack } from './components/SpringTrack'
import './w2a-enhancements.css'
import { CompressPicturesDialog } from './components/RibbonPictureMenus'
import { takesCompress } from './picture-format-actions'
import { defaultShapeStyle } from './default-shape'
import { isLineDrawKind, type DrawRect } from './draw-shape'
import { textBoxInsertSpec } from './textbox-insert'
import type {
  EditParagraph,
  GradientFillSpec,
  HandoutSetup,
  MasterAddElementOp,
  MasterPartItem,
  MasterViewKind,
  PageMasterPlaceholder,
  ViewGuide,
} from '../shared/ipc'
import type { CommandId } from '../shared/commands'
import { GuideLines } from './components/GuideLines'
import { guideMenuItems } from './context-menu-items'
import { newGuidePosition } from './use-grid-guides'
import { t, type StringKey } from './i18n/locale'
import { setImageSource } from './image-loader'
import { HANDOUT_PICKS, handoutSlideBoxes, type HandoutPick } from '../shared/handout-page'
import type {
  LayoutPlaceholderKind,
  MasterTextStylePatch,
  MasterTextStyleRole,
} from '@mifolio/pptx-engine'

export const MASTER_PLACEHOLDER_CHOICES: ReadonlyArray<{
  kind: LayoutPlaceholderKind
  label: string
}> = [
  { kind: 'body', label: 'Content' },
  { kind: 'title', label: 'Title' },
  { kind: 'pic', label: 'Picture' },
  { kind: 'tbl', label: 'Table' },
  { kind: 'chart', label: 'Chart' },
]

interface Props {
  view: MasterViewKind
  /** width / height of the deck's slides: the handout master outlines them */
  slideRatio: number
  /** Handout Master's Slides Per Page: kept for the session, not in the file, as in PowerPoint */
  slidesPerPage: HandoutPick
  onSlidesPerPage: (pick: HandoutPick) => void
  initialItems: MasterPartItem[]
  onClose: () => void
  /** Without a menu bar the master bar itself moves between the three masters */
  onSwitch?: (view: MasterViewKind) => void
  /** View > Guides: the open master's or layout's guides are drawn */
  showGuides: boolean
  /** while the slide master is open, the guide commands act on the part shown here */
  guideActions: React.RefObject<MasterGuideActions | null>
  runCommand: (id: CommandId, payload?: string) => void
  /** Optional structural management callbacks wired by Wave 3B IPC */
  onInsertLayout?: (masterPartPath: string, name?: string) => Promise<MasterPartItem[] | null>
  onDuplicateLayout?: (layoutPartPath: string) => Promise<MasterPartItem[] | null>
  onRenameLayout?: (layoutPartPath: string, newName: string) => Promise<MasterPartItem[] | null>
  onDeleteLayout?: (layoutPartPath: string) => Promise<MasterPartItem[] | null>
  onInsertPlaceholder?: (
    layoutPartPath: string,
    kind: LayoutPlaceholderKind,
  ) => Promise<RenderSlide | null>
  onEditMasterTextStyle?: (
    masterPartPath: string,
    role: MasterTextStyleRole,
    level: number,
    patch: MasterTextStylePatch,
  ) => Promise<MasterPartItem[] | null>
}

export interface MasterGuideActions {
  /** `step`: how far past the last guide of its orientation, as a fraction of the page */
  add: (axis: 'v' | 'h', step: number) => void
  deleteGuide: (index: number) => void
  setGuideColor: (index: number, color: string) => void
}

/** Width the master is drawn at: the slide's, or one that keeps a portrait notes page on screen */
export const masterFitWidth = (view: MasterViewKind): number => (view === 'slide' ? 1280 : 540)

/** PowerPoint's order in View > Master Views */
const MASTER_VIEWS: readonly MasterViewKind[] = ['slide', 'handout', 'notes']

const TITLE: Record<MasterViewKind, StringKey> = {
  slide: 'appMasterTitle',
  notes: 'appMasterTitleNotes',
  handout: 'appMasterTitleHandout',
}

/** The Placeholders check boxes of each page master, in PowerPoint's column order */
export const MASTER_PLACEHOLDERS: Record<
  Exclude<MasterViewKind, 'slide'>,
  ReadonlyArray<readonly [PageMasterPlaceholder, StringKey]>
> = {
  notes: [
    ['hdr', 'appMasterPhHeader'],
    ['sldImg', 'appMasterPhSlideImage'],
    ['ftr', 'appMasterPhFooter'],
    ['dt', 'appMasterPhDate'],
    ['body', 'appMasterPhBody'],
    ['sldNum', 'appMasterPhPageNumber'],
  ],
  handout: [
    ['hdr', 'appMasterPhHeader'],
    ['ftr', 'appMasterPhFooter'],
    ['dt', 'appMasterPhDate'],
    ['sldNum', 'appMasterPhPageNumber'],
  ],
}

/** Labels of the placeholders that show no text of their own on a page master */
const EMPTY_LABEL: Partial<Record<string, StringKey>> = {
  hdr: 'appMasterPhHeader',
  ftr: 'appMasterPhFooter',
  sldImg: 'appMasterPhSlideImage',
}

const hasText = (node: RenderNode): boolean =>
  'text' in node && !!node.text?.lines.some((l) => l.runs.some((r) => r.text.trim()))

export interface MasterUndoEntry {
  partPath: string
  /** Structural entries manage part list, selection, and masterOpen sync directly. */
  structural?: boolean
  undo: () => Promise<RenderSlide | null>
  redo: () => Promise<RenderSlide | null>
}

export interface MasterHistoryState {
  undoStack: MasterUndoEntry[]
  redoStack: MasterUndoEntry[]
}

const MAX_MASTER_HISTORY = 100

/** Push a new master undo entry, clearing redo history and capping stack length. */
export function pushMasterHistory(
  state: MasterHistoryState,
  entry: MasterUndoEntry,
): MasterHistoryState {
  const nextUndo = [...state.undoStack, entry]
  if (nextUndo.length > MAX_MASTER_HISTORY) {
    nextUndo.splice(0, nextUndo.length - MAX_MASTER_HISTORY)
  }
  return { undoStack: nextUndo, redoStack: [] }
}

/** Pop the top undo entry and move it onto the redo stack. */
export function popMasterUndo(
  state: MasterHistoryState,
): { entry: MasterUndoEntry; next: MasterHistoryState } | null {
  if (!state.undoStack.length) return null
  const entry = state.undoStack[state.undoStack.length - 1]!
  return {
    entry,
    next: {
      undoStack: state.undoStack.slice(0, -1),
      redoStack: [...state.redoStack, entry],
    },
  }
}

/** Pop the top redo entry and move it back onto the undo stack. */
export function popMasterRedo(
  state: MasterHistoryState,
): { entry: MasterUndoEntry; next: MasterHistoryState } | null {
  if (!state.redoStack.length) return null
  const entry = state.redoStack[state.redoStack.length - 1]!
  return {
    entry,
    next: {
      undoStack: [...state.undoStack, entry],
      redoStack: state.redoStack.slice(0, -1),
    },
  }
}

/** Extract editable paragraphs from a RenderNode's laid-out text for undo snapshots. */
function paragraphsFromRenderNode(node: RenderNode | undefined, scale: number): EditParagraph[] {
  if (!node || !('text' in node) || !node.text?.lines.length) {
    return [{ runs: [{ text: '' }] }]
  }
  const norm = scale * (node.text.fontScale ?? 1) || 1
  const grouped: Array<typeof node.text.lines> = []
  for (const line of node.text.lines) {
    if (line.paraStart === false && grouped.length) grouped[grouped.length - 1]!.push(line)
    else grouped.push([line])
  }
  return grouped.map((paraLines, pi) => {
    const first = paraLines[0]!
    const runs = paraLines.flatMap((ln) =>
      ln.runs
        .filter((r) => !r.isBullet)
        .map((r) => ({
          text: r.srcText ?? r.text,
          bold: r.bold,
          italic: r.italic,
          underline: r.underline,
          ...(r.strike ? { strike: true } : {}),
          ...(r.color ? { color: r.color } : {}),
          ...(r.srcFontFamily ? { fontFamily: r.srcFontFamily } : {}),
          fontSize: Math.round(((r.fontSizePx * 72) / (96 * norm)) * 2) / 2,
          ...(r.srcRunIdx != null ? { srcRun: r.srcRunIdx } : {}),
        })),
    )
    return {
      runs: runs.length ? runs : [{ text: '' }],
      ...(first.align ? { align: first.align } : {}),
      ...(first.level ? { level: first.level } : {}),
      srcPara: pi,
    }
  })
}

function renderFillToMasterFill(fill: RenderFill | undefined): string | GradientFillSpec {
  if (!fill || fill.kind === 'none') return 'none'
  if (fill.kind === 'solid') return fill.color
  if (fill.kind === 'gradient' && fill.stops.length >= 2) {
    return {
      gradient: {
        from: fill.stops[0]!.color,
        to: fill.stops[fill.stops.length - 1]!.color,
        stops: fill.stops.map((s) => ({ pos: s.pos, color: s.color })),
        angleDeg: fill.angleDeg,
        ...(fill.radial ? { radial: true } : {}),
      },
    }
  }
  return 'none'
}

function nodeToAddSpec(node: RenderNode, scale: number, fitWidthPx: number): MasterAddElementOp {
  const shape = node.type === 'shape' || node.type === 'text' ? (node as ShapeRenderNode) : null
  const kind = shape?.presetGeometry ?? (node.type === 'text' ? 'textbox' : 'rect')
  const fillColor = shape?.fill.kind === 'solid' ? shape.fill.color : undefined
  const stroke = shape?.stroke
    ? { color: shape.stroke.color, widthPt: shape.stroke.widthPt }
    : undefined
  const paragraphs = shape?.text ? paragraphsFromRenderNode(shape, scale) : undefined
  return {
    kind,
    xPx: Math.round(node.box.x),
    yPx: Math.round(node.box.y),
    wPx: Math.round(node.box.w),
    hPx: Math.round(node.box.h),
    fitWidthPx,
    ...(paragraphs ? { paragraphs } : {}),
    ...(fillColor ? { fillColor } : {}),
    ...(stroke ? { stroke } : {}),
  }
}

export function MasterView({
  view,
  slideRatio,
  slidesPerPage,
  onSlidesPerPage,
  initialItems,
  onClose,
  onSwitch,
  showGuides,
  guideActions,
  runCommand,
  onInsertLayout,
  onDuplicateLayout,
  onRenameLayout,
  onDeleteLayout,
  onInsertPlaceholder,
  onEditMasterTextStyle,
}: Props) {
  const fitWidthPx = masterFitWidth(view)
  const [handout, setHandout] = useState<HandoutSetup | null>(null)
  useEffect(() => {
    if (view === 'handout') void window.slidesApi.handoutSetup().then(setHandout)
  }, [view])
  const [items, setItems] = useState(initialItems)
  const [sel, setSel] = useState(0)
  const [selectedIds, setSelectedIds] = useState<string[]>([])
  const [editing, setEditing] = useState<{
    sourceId: string
    caret?: { x: number; y: number }
  } | null>(null)
  const [ctxMenu, setCtxMenu] = useState<{
    x: number
    y: number
    targetId: string | null
    guide?: number
  } | null>(null)
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(new Map())
  const [drawKind, setDrawKind] = useState<string | null>(null)
  const [shapesOpen, setShapesOpen] = useState(false)
  const [phMenuOpen, setPhMenuOpen] = useState(false)
  const [renameOpen, setRenameOpen] = useState(false)
  const [renameDraft, setRenameDraft] = useState('')
  const [textStyleOpen, setTextStyleOpen] = useState(false)
  const [styleRole, setStyleRole] = useState<MasterTextStyleRole>('titleStyle')
  const [styleLevel, setStyleLevel] = useState(1)
  const [styleFont, setStyleFont] = useState('Calibri')
  const [styleSizePt, setStyleSizePt] = useState(32)
  const [styleBold, setStyleBold] = useState(false)
  const [styleItalic, setStyleItalic] = useState(false)
  const [styleColor, setStyleColor] = useState('#242424')
  const [switchOpen, setSwitchOpen] = useState(false)
  const switchRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (!switchOpen) return
    const close = (e: Event) => {
      if (!switchRef.current?.contains(e.target as Node)) setSwitchOpen(false)
    }
    document.addEventListener('pointerdown', close, true)
    return () => document.removeEventListener('pointerdown', close, true)
  }, [switchOpen])
  useEscapeLayer(shapesOpen || switchOpen || phMenuOpen || renameOpen || textStyleOpen, () => {
    setShapesOpen(false)
    setSwitchOpen(false)
    setPhMenuOpen(false)
    setRenameOpen(false)
    setTextStyleOpen(false)
  })
  const colorInputRef = useRef<HTMLInputElement>(null)
  const colorTargetRef = useRef<{ kind: 'fill' | 'stroke'; sourceId: string } | null>(null)
  const drawKindRef = useRef<string | null>(null)
  const toolsRef = useRef<HTMLDivElement>(null)

  const slide = items[sel]?.slide

  // Snapshot-backed undo/redo stack for Master View edits (supports cross-part master/layout undo)
  const [history, setHistory] = useState<MasterHistoryState>({ undoStack: [], redoStack: [] })
  const historyRef = useRef(history)
  historyRef.current = history
  const historyBusyRef = useRef(false)
  const itemsRef = useRef(items)
  itemsRef.current = items
  const selRef = useRef(sel)
  selRef.current = sel
  const transformStartRef = useRef<
    Map<string, { x: number; y: number; w: number; h: number; rotationDeg: number }>
  >(new Map())

  const recordUndo = useCallback((entry: MasterUndoEntry) => {
    setHistory((prev) => pushMasterHistory(prev, entry))
  }, [])

  const applyForPart = useCallback((targetPartPath: string, updated: RenderSlide | null) => {
    if (!updated) return
    setItems((prev) =>
      prev.map((it) => (it.partPath === targetPartPath ? { ...it, slide: updated } : it)),
    )
  }, [])

  const ensurePartOpen = useCallback(async (targetPartPath: string) => {
    const idx = itemsRef.current.findIndex((it) => it.partPath === targetPartPath)
    if (idx >= 0 && idx !== selRef.current) {
      const rs = await window.slidesApi.masterOpen(targetPartPath)
      if (rs) {
        setItems((prev) => prev.map((it, i) => (i === idx ? { ...it, slide: rs } : it)))
      }
      setSel(idx)
    }
  }, [])

  const applyStructuralItems = useCallback(
    async (nextItems: MasterPartItem[], preferPartPath?: string, fallbackIdx?: number) => {
      if (!nextItems.length) return
      const matchedIdx = preferPartPath
        ? nextItems.findIndex((it) => it.partPath === preferPartPath)
        : -1
      const targetIdx =
        matchedIdx >= 0
          ? matchedIdx
          : Math.max(0, Math.min(fallbackIdx ?? selRef.current, nextItems.length - 1))
      const target = nextItems[targetIdx]
      setItems(nextItems)
      setSel(targetIdx)
      setSelectedIds([])
      setEditing(null)
      if (target && window.slidesApi?.masterOpen) {
        const rs = await window.slidesApi.masterOpen(target.partPath)
        if (rs) {
          setItems((prev) =>
            prev.map((it) => (it.partPath === target.partPath ? { ...it, slide: rs } : it)),
          )
        }
      }
    },
    [],
  )

  // Replay main-process deck snapshot history for structural ops without a direct inverse IPC
  const replayMainHistory = useCallback(
    async (
      dir: 'undo' | 'redo',
      preferPartPath?: string,
      fallbackIdx?: number,
    ): Promise<boolean> => {
      const api = window.slidesApi
      if (!api?.masterClose || !api?.masterEnter) return false
      const step = dir === 'undo' ? api.undo : api.redo
      if (!step) return false
      await api.masterClose()
      const stepped = await step()
      const reentered = await api.masterEnter(fitWidthPx, view)
      if (reentered?.items.length) {
        await applyStructuralItems(reentered.items, preferPartPath, fallbackIdx)
      }
      return stepped !== null
    },
    [applyStructuralItems, fitWidthPx, view],
  )

  const undoMaster = useCallback(async () => {
    if (historyBusyRef.current) return
    const popped = popMasterUndo(historyRef.current)
    if (!popped) return
    historyBusyRef.current = true
    setHistory(popped.next)
    setEditing(null)
    setSelectedIds([])
    try {
      if (!popped.entry.structural) await ensurePartOpen(popped.entry.partPath)
      const updated = await popped.entry.undo()
      applyForPart(popped.entry.partPath, updated)
    } finally {
      historyBusyRef.current = false
    }
  }, [ensurePartOpen, applyForPart])

  const redoMaster = useCallback(async () => {
    if (historyBusyRef.current) return
    const popped = popMasterRedo(historyRef.current)
    if (!popped) return
    historyBusyRef.current = true
    setHistory(popped.next)
    setEditing(null)
    setSelectedIds([])
    try {
      if (!popped.entry.structural) await ensurePartOpen(popped.entry.partPath)
      const updated = await popped.entry.redo()
      applyForPart(popped.entry.partPath, updated)
    } finally {
      historyBusyRef.current = false
    }
  }, [ensurePartOpen, applyForPart])

  // the guides of the part on show, and under a layout's the ones of its master
  const partPath = items[sel]?.partPath
  const partKind = items[sel]?.kind ?? 'master'
  const [guides, setGuides] = useState<ViewGuide[]>([])
  const [masterGuides, setMasterGuides] = useState<ViewGuide[]>([])
  const guidesRef = useRef(guides)
  guidesRef.current = guides
  useEffect(() => {
    if (view !== 'slide' || !partPath) return
    let live = true
    setGuides([])
    setMasterGuides([])
    void window.slidesApi.masterGuides().then((found) => live && setGuides(found))
    void window.slidesApi
      .inheritedGuides(partPath)
      .then((found) => live && setMasterGuides(found.master))
    return () => {
      live = false
    }
  }, [view, partPath])
  const commitGuides = useCallback(
    (next: ViewGuide[]) => {
      const prev = guidesRef.current
      const targetPart = itemsRef.current[selRef.current]?.partPath ?? ''
      setGuides(next)
      void window.slidesApi.masterSetGuides(next)
      if (targetPart) {
        recordUndo({
          partPath: targetPart,
          undo: async () => {
            setGuides(prev)
            await window.slidesApi.masterSetGuides(prev)
            return null
          },
          redo: async () => {
            setGuides(next)
            await window.slidesApi.masterSetGuides(next)
            return null
          },
        })
      }
    },
    [recordUndo],
  )
  useEffect(() => {
    if (view !== 'slide') return
    guideActions.current = {
      add: (axis, step) =>
        commitGuides([
          ...guidesRef.current,
          { axis, pos: newGuidePosition(guidesRef.current, axis, step) },
        ]),
      deleteGuide: (index) => commitGuides(guidesRef.current.filter((_, i) => i !== index)),
      setGuideColor: (index, color) =>
        commitGuides(guidesRef.current.map((g, i) => (i === index ? { ...g, color } : g))),
    }
    return () => {
      guideActions.current = null
    }
  }, [view, guideActions, commitGuides])

  const applyCurrent = useCallback(
    (updated: RenderSlide | null) => {
      if (updated)
        setItems((prev) => prev.map((it, i) => (i === sel ? { ...it, slide: updated } : it)))
    },
    [sel],
  )

  // Lazy image loading (picture elements + picture fills + background images; including the decoration layer)
  useEffect(() => {
    const urls = new Set<string>()
    const addFill = (fill: RenderFill | undefined) => {
      if (fill && fill.kind === 'image' && fill.dataUrl) urls.add(fill.dataUrl)
    }
    const walk = (nodes: readonly RenderNode[]) => {
      for (const n of nodes) {
        if (n.type === 'picture' && n.dataUrl) urls.add(n.dataUrl)
        if ((n.type === 'shape' || n.type === 'text') && n.fill) addFill(n.fill)
        if (n.type === 'group' && Array.isArray(n.children)) walk(n.children)
      }
    }
    for (const it of items) {
      addFill(it.slide.background)
      walk(it.slide.nodes)
    }
    urls.forEach((u) => {
      if (images.has(u)) return
      const img = new Image()
      img.onload = () => setImages((prev) => new Map(prev).set(u, img))
      setImageSource(img, u)
    })
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [items])

  const [compressOpen, setCompressOpen] = useState(false)
  const compressible = useMemo(() => {
    const holds = (n: RenderNode): boolean =>
      takesCompress(n) || (n.type === 'group' && n.children.some(holds))
    return !!slide?.nodes.some((n) => selectedIds.includes(n.sourceId) && holds(n))
  }, [slide, selectedIds])
  const compressPictures = async (choice: {
    ppi: number | null
    deleteCropped: boolean
    selectedOnly: boolean
    original?: true
  }): Promise<void> => {
    setCompressOpen(false)
    const r = await window.slidesApi.compressPictures({
      slideIndex: 0,
      ppi: choice.ppi,
      deleteCropped: choice.deleteCropped,
      ...(choice.original ? { original: true } : {}),
      ...(choice.selectedOnly ? { sourceIds: selectedIds } : {}),
    })
    const shown = r?.master && new Map(r.master.map((m) => [m.partPath, m.slide]))
    if (shown)
      setItems((prev) => prev.map((it) => ({ ...it, slide: shown.get(it.partPath) ?? it.slide })))
  }

  const selectPart = useCallback(
    async (i: number) => {
      if (i === sel) return
      const it = items[i]
      if (!it) return
      setEditing(null)
      setSelectedIds([])
      const rs = await window.slidesApi.masterOpen(it.partPath)
      if (rs) {
        setItems((prev) => prev.map((x, k) => (k === i ? { ...x, slide: rs } : x)))
        setSel(i)
      }
    },
    [sel, items],
  )

  const onTransform = useCallback(
    async (
      sourceId: string,
      box: { x: number; y: number; w: number; h: number; rotationDeg: number },
      preview?: boolean,
    ) => {
      const curItem = itemsRef.current[selRef.current]
      if (!transformStartRef.current.has(sourceId)) {
        const existing = curItem?.slide.nodes.find((n) => n.sourceId === sourceId)
        if (existing) {
          transformStartRef.current.set(sourceId, {
            x: existing.box.x,
            y: existing.box.y,
            w: existing.box.w,
            h: existing.box.h,
            rotationDeg: existing.box.rotationDeg,
          })
        }
      }
      const updated = await window.slidesApi.masterEditTransform({
        sourceId,
        xPx: box.x,
        yPx: box.y,
        wPx: box.w,
        hPx: box.h,
        rotationDeg: box.rotationDeg,
        fitWidthPx,
        ...(preview ? { preview: true } : {}),
      })
      applyCurrent(updated)
      if (!preview) {
        const before = transformStartRef.current.get(sourceId)
        transformStartRef.current.delete(sourceId)
        if (updated && before && curItem) {
          const after = { ...box }
          const changed =
            Math.abs(before.x - after.x) > 0.01 ||
            Math.abs(before.y - after.y) > 0.01 ||
            Math.abs(before.w - after.w) > 0.01 ||
            Math.abs(before.h - after.h) > 0.01 ||
            Math.abs(before.rotationDeg - after.rotationDeg) > 0.01
          if (changed) {
            const targetPart = curItem.partPath
            recordUndo({
              partPath: targetPart,
              undo: () =>
                window.slidesApi.masterEditTransform({
                  sourceId,
                  xPx: before.x,
                  yPx: before.y,
                  wPx: before.w,
                  hPx: before.h,
                  rotationDeg: before.rotationDeg,
                  fitWidthPx,
                }),
              redo: () =>
                window.slidesApi.masterEditTransform({
                  sourceId,
                  xPx: after.x,
                  yPx: after.y,
                  wPx: after.w,
                  hPx: after.h,
                  rotationDeg: after.rotationDeg,
                  fitWidthPx,
                }),
            })
          }
        }
      }
    },
    [applyCurrent, fitWidthPx, recordUndo],
  )

  const onTransformCancel = useCallback(
    async (
      sourceId: string,
      startBox: { x: number; y: number; w: number; h: number; rotationDeg: number },
    ) => {
      transformStartRef.current.delete(sourceId)
      applyCurrent(
        await window.slidesApi.masterEditTransform({
          sourceId,
          xPx: startBox.x,
          yPx: startBox.y,
          wPx: startBox.w,
          hPx: startBox.h,
          rotationDeg: startBox.rotationDeg,
          fitWidthPx,
        }),
      )
    },
    [applyCurrent, fitWidthPx],
  )

  const commitEdit = useCallback(
    async (paragraphs: EditParagraph[]) => {
      if (!editing) return
      const curItem = itemsRef.current[selRef.current]
      const targetId = editing.sourceId
      const existing = curItem?.slide.nodes.find((n) => n.sourceId === targetId)
      const beforeParagraphs = paragraphsFromRenderNode(existing, curItem?.slide.scale ?? 1)
      const updated = await window.slidesApi.masterEditText({ sourceId: targetId, paragraphs })
      applyCurrent(updated)
      if (updated && curItem) {
        const afterParagraphs = paragraphs
        recordUndo({
          partPath: curItem.partPath,
          undo: () =>
            window.slidesApi.masterEditText({ sourceId: targetId, paragraphs: beforeParagraphs }),
          redo: () =>
            window.slidesApi.masterEditText({ sourceId: targetId, paragraphs: afterParagraphs }),
        })
      }
      setEditing(null)
      setSelectedIds([targetId])
    },
    [editing, applyCurrent, recordUndo],
  )

  const deleteSelected = useCallback(async () => {
    const curItem = itemsRef.current[selRef.current]
    if (!curItem || !selectedIds.length) return
    const specs: Array<{ idRef: { id: string }; spec: MasterAddElementOp }> = []
    let latest: RenderSlide | null = null
    for (const id of selectedIds) {
      const existing = curItem.slide.nodes.find((n) => n.sourceId === id)
      const updated = await window.slidesApi.masterDeleteElement({ sourceId: id })
      if (updated) {
        latest = updated
        if (existing) {
          specs.push({
            idRef: { id },
            spec: nodeToAddSpec(existing, curItem.slide.scale, fitWidthPx),
          })
        }
      }
    }
    if (latest) {
      applyCurrent(latest)
      if (specs.length) {
        recordUndo({
          partPath: curItem.partPath,
          undo: async () => {
            let s: RenderSlide | null = null
            for (const item of specs) {
              const added = await window.slidesApi.masterAddElement(item.spec)
              if (added) {
                item.idRef.id = added.sourceId
                s = added.slide
              }
            }
            return s
          },
          redo: async () => {
            let s: RenderSlide | null = null
            for (const item of specs) {
              const deleted = await window.slidesApi.masterDeleteElement({
                sourceId: item.idRef.id,
              })
              if (deleted) s = deleted
            }
            return s
          },
        })
      }
    }
    setSelectedIds([])
  }, [selectedIds, applyCurrent, fitWidthPx, recordUndo])

  const applyMasterFill = useCallback(
    async (sourceId: string, nextFill: string | GradientFillSpec) => {
      const curItem = itemsRef.current[selRef.current]
      const existing = curItem?.slide.nodes.find((n) => n.sourceId === sourceId)
      const prevFill =
        existing && (existing.type === 'shape' || existing.type === 'text')
          ? renderFillToMasterFill(existing.fill)
          : 'none'
      const updated = await window.slidesApi.masterEditFill({ sourceId, fill: nextFill })
      applyCurrent(updated)
      if (updated && curItem) {
        recordUndo({
          partPath: curItem.partPath,
          undo: () => window.slidesApi.masterEditFill({ sourceId, fill: prevFill }),
          redo: () => window.slidesApi.masterEditFill({ sourceId, fill: nextFill }),
        })
      }
    },
    [applyCurrent, recordUndo],
  )

  const applyMasterStroke = useCallback(
    async (sourceId: string, nextStroke: { color: string; widthPt: number } | null) => {
      const curItem = itemsRef.current[selRef.current]
      const existing = curItem?.slide.nodes.find((n) => n.sourceId === sourceId)
      const prevStroke =
        existing && (existing.type === 'shape' || existing.type === 'text') && existing.stroke
          ? { color: existing.stroke.color, widthPt: existing.stroke.widthPt }
          : null
      const updated = await window.slidesApi.masterEditStroke({ sourceId, stroke: nextStroke })
      applyCurrent(updated)
      if (updated && curItem) {
        recordUndo({
          partPath: curItem.partPath,
          undo: () => window.slidesApi.masterEditStroke({ sourceId, stroke: prevStroke }),
          redo: () => window.slidesApi.masterEditStroke({ sourceId, stroke: nextStroke }),
        })
      }
    },
    [applyCurrent, recordUndo],
  )

  const pickColor = useCallback((kind: 'fill' | 'stroke', sourceId: string) => {
    colorTargetRef.current = { kind, sourceId }
    if (colorInputRef.current) {
      armColorInput(colorInputRef.current)
      colorInputRef.current.click()
    }
  }, [])

  const onColorPicked = useCallback(
    async (hex: string) => {
      const target = colorTargetRef.current
      if (!target) return
      colorTargetRef.current = null
      if (target.kind === 'fill') {
        await applyMasterFill(target.sourceId, hex)
      } else {
        await applyMasterStroke(target.sourceId, { color: hex, widthPt: 1 })
      }
    },
    [applyMasterFill, applyMasterStroke],
  )

  const setDraw = useCallback((kind: string | null) => {
    drawKindRef.current = kind
    setDrawKind(kind)
  }, [])

  // Draw-mode commit: text box / shape / line onto the current part. A text box
  // opens straight into typing like the slide path; shapes take the install's
  // default shape style, lines a plain black stroke.
  const commitDraw = useCallback(
    async (rect: DrawRect) => {
      const kind = drawKindRef.current
      setDraw(null)
      const curItem = itemsRef.current[selRef.current]
      if (!kind || !slide || !curItem) return
      const box = kind === 'textbox' ? textBoxInsertSpec(rect) : null
      const spec = box ?? rect
      const addOp: MasterAddElementOp = {
        kind,
        xPx: Math.round(spec.x),
        yPx: Math.round(spec.y),
        wPx: Math.round(spec.w),
        hPx: Math.round(spec.h),
        fitWidthPx,
        ...(isLineDrawKind(kind)
          ? { themeStyle: true }
          : kind === 'textbox'
            ? { bodyPr: box!.bodyPr }
            : defaultShapeStyle()),
      }
      const r = await window.slidesApi.masterAddElement(addOp)
      if (!r) return
      applyCurrent(r.slide)
      setSelectedIds([r.sourceId])
      const idRef = { id: r.sourceId }
      recordUndo({
        partPath: curItem.partPath,
        undo: () => window.slidesApi.masterDeleteElement({ sourceId: idRef.id }),
        redo: async () => {
          const added = await window.slidesApi.masterAddElement(addOp)
          if (!added) return null
          idRef.id = added.sourceId
          return added.slide
        },
      })
      if (kind === 'textbox') setEditing({ sourceId: r.sourceId })
    },
    [applyCurrent, setDraw, slide, fitWidthPx, recordUndo],
  )

  // Close the shapes dropdown on any click outside the toolbar
  useEffect(() => {
    if (!shapesOpen) return
    const onDown = (ev: MouseEvent) => {
      if (toolsRef.current && !toolsRef.current.contains(ev.target as Node)) setShapesOpen(false)
    }
    document.addEventListener('mousedown', onDown)
    return () => document.removeEventListener('mousedown', onDown)
  }, [shapesOpen])

  // Keyboard shortcuts: Undo/Redo (Ctrl/Cmd+Z, Ctrl/Cmd+Y, Ctrl/Cmd+Shift+Z) and Delete/Backspace
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (editing) return
      const el = e.target as HTMLElement | null
      if (el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable))
        return
      const mod = e.ctrlKey || e.metaKey
      if (mod && !e.altKey) {
        const k = e.key.toLowerCase()
        if (k === 'z') {
          e.preventDefault()
          e.stopPropagation()
          if (e.shiftKey) void redoMaster()
          else void undoMaster()
          return
        }
        if (k === 'y' && !e.shiftKey) {
          e.preventDefault()
          e.stopPropagation()
          void redoMaster()
          return
        }
      }
      if (!selectedIds.length) return
      if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault()
        void deleteSelected()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [editing, selectedIds, deleteSelected, undoMaster, redoMaster])

  const editNode = useMemo(() => {
    if (!editing || !slide) return null
    return (
      (slide.nodes.find((n) => n.sourceId === editing.sourceId) as ShapeRenderNode | undefined) ??
      null
    )
  }, [editing, slide])

  const ctxItems = useMemo<Array<CtxItem | null>>(() => {
    if (!ctxMenu?.targetId)
      return view !== 'slide'
        ? []
        : [
            {
              label: t('appCtxGridAndGuides'),
              sub: [
                { label: t('appCtxAddVGuide'), onClick: () => runCommand('add-guide', 'v') },
                { label: t('appCtxAddHGuide'), onClick: () => runCommand('add-guide', 'h') },
                null,
                {
                  label: t('ribbonGuides'),
                  checked: showGuides,
                  onClick: () => runCommand('toggle-guides'),
                },
              ],
            },
          ]
    const id = ctxMenu.targetId
    const node = slide?.nodes.find((n) => n.sourceId === id)
    const textual = node && (node.type === 'text' || node.type === 'shape')
    return [
      ...(textual
        ? [{ label: t('appCtxEditText'), onClick: () => setEditing({ sourceId: id }) } as CtxItem]
        : []),
      ...(textual
        ? [
            { label: t('appMasterFill'), onClick: () => pickColor('fill', id) },
            {
              label: t('appMasterFillNone'),
              onClick: () => void applyMasterFill(id, 'none'),
            },
            { label: t('appMasterStroke'), onClick: () => pickColor('stroke', id) },
            {
              label: t('appMasterStrokeNone'),
              onClick: () => void applyMasterStroke(id, null),
            },
          ]
        : []),
      null,
      { label: t('appCtxDelete'), hint: '⌫', danger: true, onClick: () => void deleteSelected() },
    ]
  }, [
    ctxMenu,
    slide,
    pickColor,
    applyMasterFill,
    applyMasterStroke,
    deleteSelected,
    view,
    showGuides,
    runCommand,
  ])

  // Current owning master path (either the selected master or the nearest preceding master)
  const currentMasterPath = useMemo(() => {
    for (let k = sel; k >= 0; k--) {
      if (items[k]?.kind === 'master') return items[k]!.partPath
    }
    return items.find((it) => it.kind === 'master')?.partPath ?? ''
  }, [items, sel])

  const ctxPresence = usePresenceValue(ctxMenu)

  if (!slide) return null

  const shown = new Set(slide.nodes.map((n) => ('placeholder' in n ? n.placeholder : undefined)))
  const turnHandout = async (orientation: HandoutSetup['orientation']) => {
    const prevOrientation = handout?.orientation ?? 'portrait'
    const curItem = itemsRef.current[selRef.current]
    setEditing(null)
    setSelectedIds([])
    const updated = await window.slidesApi.masterSetHandoutSetup({ orientation })
    applyCurrent(updated)
    setHandout(await window.slidesApi.handoutSetup())
    if (updated && curItem && prevOrientation !== orientation) {
      recordUndo({
        partPath: curItem.partPath,
        undo: async () => {
          const rs = await window.slidesApi.masterSetHandoutSetup({ orientation: prevOrientation })
          setHandout(await window.slidesApi.handoutSetup())
          return rs
        },
        redo: async () => {
          const rs = await window.slidesApi.masterSetHandoutSetup({ orientation })
          setHandout(await window.slidesApi.handoutSetup())
          return rs
        },
      })
    }
  }
  const setPlaceholder = async (placeholder: PageMasterPlaceholder, visible: boolean) => {
    const curItem = itemsRef.current[selRef.current]
    setEditing(null)
    setSelectedIds([])
    const updated = await window.slidesApi.masterSetPlaceholder({ placeholder, visible })
    applyCurrent(updated)
    if (updated && curItem) {
      recordUndo({
        partPath: curItem.partPath,
        undo: () => window.slidesApi.masterSetPlaceholder({ placeholder, visible: !visible }),
        redo: () => window.slidesApi.masterSetPlaceholder({ placeholder, visible }),
      })
    }
  }

  const currentItem = items[sel]

  const handleInsertLayout = async () => {
    if (!onInsertLayout || !currentMasterPath) return
    const prevItems = itemsRef.current
    const prevIdx = selRef.current
    const prevPartPath = prevItems[prevIdx]?.partPath ?? currentMasterPath
    const masterPath = currentMasterPath
    const updated = await onInsertLayout(masterPath)
    if (!updated?.length) return
    const prevPaths = new Set(prevItems.map((it) => it.partPath))
    const created =
      updated.find((it) => !prevPaths.has(it.partPath)) ?? updated[updated.length - 1]!
    const createdIdx = updated.findIndex((it) => it.partPath === created.partPath)
    setItems(updated)
    setSel(createdIdx >= 0 ? createdIdx : updated.length - 1)
    setSelectedIds([])
    setEditing(null)
    const createdRef = { partPath: created.partPath, name: created.name }
    recordUndo({
      partPath: createdRef.partPath,
      structural: true,
      undo: async () => {
        if (onDeleteLayout) {
          const reverted = await onDeleteLayout(createdRef.partPath)
          if (reverted?.length) {
            await applyStructuralItems(reverted, prevPartPath, prevIdx)
            return null
          }
        }
        await replayMainHistory('undo', prevPartPath, prevIdx)
        return null
      },
      redo: async () => {
        const beforePaths = new Set(itemsRef.current.map((it) => it.partPath))
        const recreated = await onInsertLayout(masterPath, createdRef.name)
        if (recreated?.length) {
          const nextCreated =
            recreated.find((it) => !beforePaths.has(it.partPath)) ??
            recreated[recreated.length - 1]!
          createdRef.partPath = nextCreated.partPath
          createdRef.name = nextCreated.name
          await applyStructuralItems(recreated, nextCreated.partPath, recreated.length - 1)
        } else {
          await replayMainHistory('redo', createdRef.partPath)
        }
        return null
      },
    })
  }

  const handleDuplicateLayout = async () => {
    if (!onDuplicateLayout || !currentItem || currentItem.kind !== 'layout') return
    const prevItems = itemsRef.current
    const prevIdx = selRef.current
    const sourcePath = currentItem.partPath
    const updated = await onDuplicateLayout(sourcePath)
    if (!updated?.length) return
    const prevPaths = new Set(prevItems.map((it) => it.partPath))
    const created =
      updated.find((it) => !prevPaths.has(it.partPath)) ?? updated[updated.length - 1]!
    const createdIdx = updated.findIndex((it) => it.partPath === created.partPath)
    setItems(updated)
    setSel(createdIdx >= 0 ? createdIdx : updated.length - 1)
    setSelectedIds([])
    setEditing(null)
    const createdRef = { partPath: created.partPath }
    recordUndo({
      partPath: createdRef.partPath,
      structural: true,
      undo: async () => {
        if (onDeleteLayout) {
          const reverted = await onDeleteLayout(createdRef.partPath)
          if (reverted?.length) {
            await applyStructuralItems(reverted, sourcePath, prevIdx)
            return null
          }
        }
        await replayMainHistory('undo', sourcePath, prevIdx)
        return null
      },
      redo: async () => {
        const beforePaths = new Set(itemsRef.current.map((it) => it.partPath))
        const recreated = await onDuplicateLayout(sourcePath)
        if (recreated?.length) {
          const nextCreated =
            recreated.find((it) => !beforePaths.has(it.partPath)) ??
            recreated[recreated.length - 1]!
          createdRef.partPath = nextCreated.partPath
          await applyStructuralItems(recreated, nextCreated.partPath, recreated.length - 1)
        } else {
          await replayMainHistory('redo', createdRef.partPath)
        }
        return null
      },
    })
  }

  const handleOpenRename = () => {
    if (!currentItem || currentItem.kind !== 'layout') return
    setRenameDraft(currentItem.name)
    setRenameOpen((v) => !v)
    setPhMenuOpen(false)
    setTextStyleOpen(false)
  }

  const handleCommitRename = async () => {
    if (!onRenameLayout || !currentItem || currentItem.kind !== 'layout') return
    const nextName = renameDraft.trim()
    if (!nextName) return
    const prevName = currentItem.name
    const layoutPath = currentItem.partPath
    setRenameOpen(false)
    if (nextName === prevName) return
    const updated = await onRenameLayout(layoutPath, nextName)
    if (!updated?.length) return
    setItems(updated)
    recordUndo({
      partPath: layoutPath,
      structural: true,
      undo: async () => {
        const reverted = await onRenameLayout(layoutPath, prevName)
        if (reverted?.length) {
          await applyStructuralItems(reverted, layoutPath)
        } else {
          await replayMainHistory('undo', layoutPath)
        }
        return null
      },
      redo: async () => {
        const redone = await onRenameLayout(layoutPath, nextName)
        if (redone?.length) {
          await applyStructuralItems(redone, layoutPath)
        } else {
          await replayMainHistory('redo', layoutPath)
        }
        return null
      },
    })
  }

  const handleDeleteLayout = async () => {
    if (!onDeleteLayout || !currentItem || currentItem.kind !== 'layout') return
    const deletedPath = currentItem.partPath
    const prevIdx = selRef.current
    const updated = await onDeleteLayout(deletedPath)
    if (!updated?.length) return
    const nextSel = Math.min(prevIdx, updated.length - 1)
    const nextPath = updated[nextSel]?.partPath
    setItems(updated)
    setSel(nextSel)
    setSelectedIds([])
    setEditing(null)
    recordUndo({
      partPath: deletedPath,
      structural: true,
      undo: async () => {
        await replayMainHistory('undo', deletedPath, prevIdx)
        return null
      },
      redo: async () => {
        const deleted = await onDeleteLayout(deletedPath)
        if (deleted?.length) {
          await applyStructuralItems(deleted, nextPath, nextSel)
        } else {
          await replayMainHistory('redo', nextPath, nextSel)
        }
        return null
      },
    })
  }

  const handleInsertPlaceholder = async (kind: LayoutPlaceholderKind) => {
    setPhMenuOpen(false)
    if (!onInsertPlaceholder || !currentItem || currentItem.kind !== 'layout') return
    const layoutPath = currentItem.partPath
    const prevIds = new Set(currentItem.slide.nodes.map((n) => n.sourceId))
    const updatedSlide = await onInsertPlaceholder(layoutPath, kind)
    if (!updatedSlide) return
    applyCurrent(updatedSlide)
    const addedRef = {
      ids: updatedSlide.nodes.filter((n) => !prevIds.has(n.sourceId)).map((n) => n.sourceId),
    }
    recordUndo({
      partPath: layoutPath,
      undo: async () => {
        if (addedRef.ids.length > 0 && window.slidesApi?.masterDeleteElement) {
          let latest: RenderSlide | null = null
          for (const id of addedRef.ids) {
            const rs = await window.slidesApi.masterDeleteElement({ sourceId: id })
            if (rs) latest = rs
          }
          if (latest) return latest
        }
        await replayMainHistory('undo', layoutPath)
        return null
      },
      redo: async () => {
        const beforeSlide = itemsRef.current.find((it) => it.partPath === layoutPath)?.slide
        const beforeIds = new Set(beforeSlide?.nodes.map((n) => n.sourceId) ?? [])
        const redone = await onInsertPlaceholder(layoutPath, kind)
        if (redone) {
          addedRef.ids = redone.nodes
            .filter((n) => !beforeIds.has(n.sourceId))
            .map((n) => n.sourceId)
          return redone
        }
        await replayMainHistory('redo', layoutPath)
        return null
      },
    })
  }

  const handleApplyTextStyle = async () => {
    setTextStyleOpen(false)
    if (!onEditMasterTextStyle || !currentMasterPath) return
    const masterPath = currentMasterPath
    const curPartPath = itemsRef.current[selRef.current]?.partPath ?? masterPath
    const role = styleRole
    const level = styleLevel
    const patch: MasterTextStylePatch = {
      fontFamily: styleFont.trim() || undefined,
      fontSizePt: styleSizePt > 0 ? styleSizePt : undefined,
      bold: styleBold,
      italic: styleItalic,
      color: styleColor,
    }
    const updated = await onEditMasterTextStyle(masterPath, role, level, patch)
    if (!updated?.length) return
    setItems(updated)
    recordUndo({
      partPath: masterPath,
      structural: true,
      undo: async () => {
        await replayMainHistory('undo', curPartPath)
        return null
      },
      redo: async () => {
        const redone = await onEditMasterTextStyle(masterPath, role, level, patch)
        if (redone?.length) {
          await applyStructuralItems(redone, curPartPath)
        } else {
          await replayMainHistory('redo', curPartPath)
        }
        return null
      },
    })
  }

  return (
    <div className="master-view" data-master={view}>
      <div className="master-bar">
        {onSwitch ? (
          <div className="master-tool-anchor" ref={switchRef}>
            <button
              className="master-bar-title master-switch"
              aria-haspopup="menu"
              aria-expanded={switchOpen}
              onClick={() => setSwitchOpen((v) => !v)}
            >
              {t(TITLE[view])}
            </button>
            <PresenceWrap open={switchOpen}>
              <div className="master-tool-drop master-switch-menu" role="menu">
                {MASTER_VIEWS.map((kind) => (
                  <button
                    key={kind}
                    role="menuitemradio"
                    aria-checked={kind === view}
                    onClick={() => {
                      setSwitchOpen(false)
                      if (kind !== view) onSwitch(kind)
                    }}
                  >
                    {t(TITLE[kind])}
                  </button>
                ))}
              </div>
            </PresenceWrap>
          </div>
        ) : (
          <span className="master-bar-title">{t(TITLE[view])}</span>
        )}
        {view !== 'slide' && (
          <div className="master-placeholders">
            {MASTER_PLACEHOLDERS[view].map(([type, label]) => (
              <label key={type} className="master-placeholder" data-tip={t(label)}>
                <input
                  type="checkbox"
                  checked={shown.has(type)}
                  onChange={(e) => void setPlaceholder(type, e.target.checked)}
                />
                <span>{t(label)}</span>
              </label>
            ))}
          </div>
        )}
        {view === 'handout' && handout && (
          <div className="master-page-setup">
            <label data-tip={t('appMasterHandoutOrientation')}>
              <span>{t('appMasterHandoutOrientation')}</span>
              <select
                value={handout.orientation}
                onChange={(e) => void turnHandout(e.target.value as HandoutSetup['orientation'])}
              >
                <option value="portrait">{t('appPrintPortrait')}</option>
                <option value="landscape">{t('appPrintLandscape')}</option>
              </select>
            </label>
          </div>
        )}
        {view === 'handout' && (
          <SpringTrack
            className="master-handout-picks"
            role="radiogroup"
            aria-label={t('appMasterSlidesPerPage')}
            activeKey={String(slidesPerPage)}
            preset="segmented"
            hoverPreset="tabHover"
            itemSelector="button"
            skipSelector=".active"
            indicatorClassName="spring-active-pill spring-active-master"
            hoverClassName="spring-hover-pill spring-hover-master"
          >
            {HANDOUT_PICKS.map((pick) => {
              const name =
                pick === 'outline' ? t('appMasterSlideOutline') : t('appMasterNSlides', { n: pick })
              return (
                <button
                  key={pick}
                  data-spring-key={String(pick)}
                  role="radio"
                  aria-checked={slidesPerPage === pick}
                  className={slidesPerPage === pick ? 'active' : ''}
                  data-tip={name}
                  onClick={() => onSlidesPerPage(pick)}
                >
                  {name}
                </button>
              )
            })}
          </SpringTrack>
        )}
        <div className="master-tools" ref={toolsRef} hidden={view !== 'slide'}>
          <button
            type="button"
            className="master-tool"
            style={{ width: 'auto', padding: '0 8px', fontSize: 12 }}
            data-testid="master-insert-layout"
            disabled={!onInsertLayout || !currentMasterPath}
            data-tip="Insert Layout"
            aria-label="Insert Layout"
            onClick={() => void handleInsertLayout()}
          >
            + Layout
          </button>
          <button
            type="button"
            className="master-tool"
            style={{ width: 'auto', padding: '0 8px', fontSize: 12 }}
            data-testid="master-duplicate-layout"
            disabled={!onDuplicateLayout || partKind !== 'layout'}
            data-tip="Duplicate Layout"
            aria-label="Duplicate Layout"
            onClick={() => void handleDuplicateLayout()}
          >
            Duplicate
          </button>
          <div className="master-tool-anchor">
            <button
              type="button"
              className={`master-tool ${renameOpen ? 'active' : ''}`}
              style={{ width: 'auto', padding: '0 8px', fontSize: 12 }}
              data-testid="master-rename-layout"
              disabled={!onRenameLayout || partKind !== 'layout'}
              data-tip="Rename Layout"
              aria-label="Rename Layout"
              onClick={handleOpenRename}
            >
              Rename
            </button>
            <PresenceWrap open={renameOpen}>
              <div
                className="master-tool-drop"
                data-testid="master-rename-popover"
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  gap: 6,
                  minWidth: 220,
                  color: 'var(--text)',
                }}
              >
                <input
                  type="text"
                  value={renameDraft}
                  data-testid="master-rename-input"
                  aria-label="Layout Name"
                  style={{
                    flex: 1,
                    height: 26,
                    padding: '0 8px',
                    border: '1px solid var(--toolbar-field-border)',
                    borderRadius: 'var(--radius-6)',
                    background: 'var(--surface)',
                    color: 'var(--text)',
                    fontSize: 12,
                  }}
                  onChange={(e) => setRenameDraft(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') void handleCommitRename()
                  }}
                />
                <button
                  type="button"
                  data-testid="master-rename-apply"
                  style={{
                    height: 26,
                    padding: '0 10px',
                    border: 'none',
                    borderRadius: 'var(--radius-6)',
                    background: 'var(--color-btn-primary)',
                    color: 'var(--color-btn-primary-text)',
                    fontSize: 12,
                    cursor: 'pointer',
                  }}
                  onClick={() => void handleCommitRename()}
                >
                  Apply
                </button>
              </div>
            </PresenceWrap>
          </div>
          <button
            type="button"
            className="master-tool"
            style={{ width: 'auto', padding: '0 8px', fontSize: 12 }}
            data-testid="master-delete-layout"
            disabled={!onDeleteLayout || partKind !== 'layout'}
            data-tip="Delete Layout"
            aria-label="Delete Layout"
            onClick={() => void handleDeleteLayout()}
          >
            Delete
          </button>
          <div className="master-tool-anchor">
            <button
              type="button"
              className={`master-tool ${phMenuOpen ? 'active' : ''}`}
              style={{ width: 'auto', padding: '0 8px', fontSize: 12, gap: 4 }}
              data-testid="master-insert-placeholder"
              disabled={!onInsertPlaceholder || partKind !== 'layout'}
              data-tip="Insert Placeholder"
              aria-label="Insert Placeholder"
              aria-haspopup="menu"
              aria-expanded={phMenuOpen}
              onClick={() => {
                setPhMenuOpen((v) => !v)
                setRenameOpen(false)
                setTextStyleOpen(false)
              }}
            >
              <span>+ Placeholder</span>
              <CaretChevron size={10} className="master-tool-caret" />
            </button>
            <PresenceWrap open={phMenuOpen}>
              <div
                className="master-tool-drop"
                role="menu"
                data-testid="master-placeholder-menu"
                style={{
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 2,
                  minWidth: 140,
                }}
              >
                {MASTER_PLACEHOLDER_CHOICES.map((ch) => (
                  <button
                    key={ch.kind}
                    type="button"
                    role="menuitem"
                    data-testid={`master-ph-${ch.kind}`}
                    style={{
                      padding: '6px 10px',
                      border: 'none',
                      borderRadius: 'var(--radius-6)',
                      background: 'transparent',
                      color: 'var(--text)',
                      fontSize: 12,
                      textAlign: 'left',
                      cursor: 'pointer',
                    }}
                    onClick={() => void handleInsertPlaceholder(ch.kind)}
                  >
                    {ch.label}
                  </button>
                ))}
              </div>
            </PresenceWrap>
          </div>
          <div className="master-tool-anchor">
            <button
              type="button"
              className={`master-tool ${textStyleOpen ? 'active' : ''}`}
              style={{ width: 'auto', padding: '0 8px', fontSize: 12 }}
              data-testid="master-text-style"
              disabled={!onEditMasterTextStyle || !currentMasterPath}
              data-tip="Master Text Style"
              aria-label="Master Text Style"
              onClick={() => {
                setTextStyleOpen((v) => !v)
                setPhMenuOpen(false)
                setRenameOpen(false)
              }}
            >
              Text Style
            </button>
            <PresenceWrap open={textStyleOpen}>
              <div
                className="master-tool-drop"
                data-testid="master-text-style-popover"
                style={{
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 8,
                  minWidth: 236,
                  padding: 10,
                  color: 'var(--text)',
                  fontSize: 12,
                }}
              >
                <label style={{ display: 'flex', justifyContent: 'space-between', gap: 8 }}>
                  <span>Role</span>
                  <select
                    value={styleRole}
                    data-testid="master-style-role"
                    onChange={(e) => setStyleRole(e.target.value as MasterTextStyleRole)}
                  >
                    <option value="titleStyle">Title Style</option>
                    <option value="bodyStyle">Body Style</option>
                    <option value="otherStyle">Other Style</option>
                  </select>
                </label>
                <label style={{ display: 'flex', justifyContent: 'space-between', gap: 8 }}>
                  <span>Level</span>
                  <select
                    value={styleLevel}
                    data-testid="master-style-level"
                    onChange={(e) => setStyleLevel(Number(e.target.value))}
                  >
                    {[1, 2, 3, 4, 5].map((lv) => (
                      <option key={lv} value={lv}>
                        Level {lv}
                      </option>
                    ))}
                  </select>
                </label>
                <label style={{ display: 'flex', justifyContent: 'space-between', gap: 8 }}>
                  <span>Font</span>
                  <input
                    type="text"
                    value={styleFont}
                    data-testid="master-style-font"
                    style={{ width: 120 }}
                    onChange={(e) => setStyleFont(e.target.value)}
                  />
                </label>
                <label style={{ display: 'flex', justifyContent: 'space-between', gap: 8 }}>
                  <span>Size (pt)</span>
                  <input
                    type="number"
                    min={8}
                    max={144}
                    value={styleSizePt}
                    data-testid="master-style-size"
                    style={{ width: 72 }}
                    onChange={(e) => setStyleSizePt(Number(e.target.value))}
                  />
                </label>
                <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                    <input
                      type="checkbox"
                      checked={styleBold}
                      data-testid="master-style-bold"
                      onChange={(e) => setStyleBold(e.target.checked)}
                    />
                    <span>Bold</span>
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                    <input
                      type="checkbox"
                      checked={styleItalic}
                      data-testid="master-style-italic"
                      onChange={(e) => setStyleItalic(e.target.checked)}
                    />
                    <span>Italic</span>
                  </label>
                  <input
                    type="color"
                    value={styleColor}
                    data-testid="master-style-color"
                    aria-label="Text Color"
                    onChange={(e) => setStyleColor(e.target.value)}
                  />
                </div>
                <button
                  type="button"
                  data-testid="master-style-apply"
                  style={{
                    height: 26,
                    border: 'none',
                    borderRadius: 'var(--radius-6)',
                    background: 'var(--color-btn-primary)',
                    color: 'var(--color-btn-primary-text)',
                    fontSize: 12,
                    cursor: 'pointer',
                  }}
                  onClick={() => void handleApplyTextStyle()}
                >
                  Apply Style
                </button>
              </div>
            </PresenceWrap>
          </div>
          <button
            className={`master-tool ${drawKind === 'textbox' ? 'active' : ''}`}
            data-tip={t('appMasterInsertTextBox')}
            aria-label={t('appMasterInsertTextBox')}
            onClick={() => setDraw(drawKind === 'textbox' ? null : 'textbox')}
          >
            <IconTextBox size={16} />
          </button>
          <div className="master-tool-anchor">
            <button
              className={`master-tool ${drawKind && drawKind !== 'textbox' ? 'active' : ''}`}
              data-tip={t('appMasterInsertShape')}
              aria-label={t('appMasterInsertShape')}
              onClick={() => setShapesOpen((v) => !v)}
            >
              <IconShapes size={16} />
            </button>
            <PresenceWrap open={shapesOpen}>
              <div className="master-tool-drop">
                <ShapeGalleryContent
                  includeLines
                  onPick={(prst) => {
                    setShapesOpen(false)
                    setDraw(prst)
                  }}
                />
              </div>
            </PresenceWrap>
          </div>
        </div>
        <div className="master-tools">
          <button
            type="button"
            className="master-tool"
            data-testid="master-undo"
            disabled={history.undoStack.length === 0}
            data-tip={t('ribbonUndo')}
            aria-label={t('ribbonUndo')}
            onClick={() => void undoMaster()}
          >
            <IconUndo size={16} />
          </button>
          <button
            type="button"
            className="master-tool"
            data-testid="master-redo"
            disabled={history.redoStack.length === 0}
            data-tip={t('ribbonRedo')}
            aria-label={t('ribbonRedo')}
            onClick={() => void redoMaster()}
          >
            <IconRedo size={16} />
          </button>
        </div>
        <div className="master-tools">
          <button
            className="master-tool"
            data-tip={t('ribbonPicCompressMenu')}
            aria-label={t('ribbonPicCompressMenu')}
            onClick={() => setCompressOpen(true)}
          >
            <IconPageSize size={16} />
          </button>
        </div>
        <button className="master-close-btn" onClick={onClose}>
          {t('appMasterClose')}
        </button>
      </div>
      <div className="master-body">
        <div className="slide-list master-list" hidden={view !== 'slide'}>
          {items.map((it, i) => (
            <div
              key={it.partPath}
              className={`thumb master-thumb ${i === sel ? 'active' : ''} ${it.kind === 'layout' ? 'master-thumb-layout' : ''}`}
              onClick={() => void selectPart(i)}
              data-tip={it.kind === 'master' ? t('appMasterThumbMaster') : it.name}
            >
              <SlideThumb
                slide={it.slide}
                images={images}
                width={it.kind === 'layout' ? 108 : 126}
              />
              <span className="master-thumb-label">
                {it.kind === 'master'
                  ? t('appMasterThumbMaster')
                  : it.name || t('appMasterThumbLayout', { n: i })}
              </span>
            </div>
          ))}
        </div>
        <div className="master-stage">
          <div
            className="stage-rel"
            style={{ position: 'relative', width: slide.widthPx, height: slide.heightPx }}
          >
            <SlideCanvas
              slide={slide}
              selectedIds={selectedIds}
              onSelect={(id, additive) =>
                setSelectedIds((prev) => {
                  if (!id) return []
                  if (additive)
                    return prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]
                  return [id]
                })
              }
              onEditText={(sourceId, caret) => setEditing({ sourceId, caret })}
              onTransform={onTransform}
              onTransformCancel={(id, startBox) => void onTransformCancel(id, startBox)}
              onEditTableCell={() => {}}
              onTableColResize={() => {}}
              onContextMenu={(sourceId, x, y) => {
                if (editing) return
                if (sourceId)
                  setSelectedIds((prev) => (prev.includes(sourceId) ? prev : [sourceId]))
                setCtxMenu({ x, y, targetId: sourceId })
              }}
              onMarqueeSelect={setSelectedIds}
              images={images}
              editingText={editing ? { sourceId: editing.sourceId } : null}
              drawMode={drawKind ? { kind: drawKind } : null}
              onDrawCommit={(rect) => void commitDraw(rect)}
              onDrawCancel={() => setDraw(null)}
            />
            {view === 'slide' && showGuides && (
              <>
                <GuideLines guides={masterGuides} kind="master" />
                <GuideLines
                  guides={guides}
                  kind={partKind}
                  edit={{
                    tip: t('appGuideDragTip'),
                    preview: setGuides,
                    commit: commitGuides,
                    remove: (index) => commitGuides(guides.filter((_, i) => i !== index)),
                    menu: (guide, x, y) => setCtxMenu({ x, y, targetId: null, guide }),
                  }}
                />
              </>
            )}
            {view !== 'slide' && (
              <div className="master-page-marks">
                {view === 'handout' &&
                  handoutSlideBoxes(slidesPerPage, slide.widthPx, slide.heightPx, slideRatio).map(
                    (b, i) => (
                      <div
                        key={`slide_${i}`}
                        className="master-handout-slide"
                        style={{ left: b.x, top: b.y, width: b.w, height: b.h }}
                      />
                    ),
                  )}
                {slide.nodes
                  .filter((n) => 'placeholder' in n && n.placeholder)
                  .map((n) => {
                    const label = EMPTY_LABEL[(n as ShapeRenderNode).placeholder!]
                    const editingIt = editing?.sourceId === n.sourceId
                    return (
                      <div
                        key={n.sourceId}
                        className="master-ph-mark"
                        style={{ left: n.box.x, top: n.box.y, width: n.box.w, height: n.box.h }}
                      >
                        {label && !hasText(n) && !editingIt ? t(label) : null}
                      </div>
                    )
                  })}
              </div>
            )}
            {editing && editNode && (
              <TextEditOverlay
                node={editNode}
                scale={slide.scale}
                caretPoint={editing.caret}
                onCommit={commitEdit}
                onCancel={() => setEditing(null)}
              />
            )}
          </div>
        </div>
      </div>
      <input
        ref={colorInputRef}
        type="color"
        style={{ position: 'fixed', left: -9999, top: -9999 }}
        onChange={(e) => void onColorPicked(e.target.value.toUpperCase())}
      />
      {compressOpen && (
        <CompressPicturesDialog
          hasSelection={compressible}
          onApply={(choice) => void compressPictures(choice)}
          onClose={() => setCompressOpen(false)}
        />
      )}
      {ctxPresence.present && ctxPresence.value && (
        <ContextMenu
          x={ctxPresence.value.x}
          y={ctxPresence.value.y}
          dataState={ctxPresence.dataState}
          items={
            ctxPresence.value.guide === undefined
              ? ctxItems
              : guideMenuItems(ctxPresence.value.guide, runCommand)
          }
          onClose={() => setCtxMenu(null)}
        />
      )}
    </div>
  )
}
