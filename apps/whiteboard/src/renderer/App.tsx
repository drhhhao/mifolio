import { WHITEBOARD_NAME } from '../shared/name'
import {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from 'react'
import {
  ExternalReloadToast,
  IS_MAC_PLATFORM,
  createZoomWheelClassifier,
  officeZoomStep,
  publishViewState,
  useAutoSavePref,
  useDismissablePopover,
  usePresence,
  useSpringActiveGlide,
  useSpringHoverTrack,
} from '@mifolio/ui'
import {
  textOf,
  turnOf,
  withText,
  withoutEmptyText,
  type ArrowShape,
  type Board,
  type Point,
  type Shape,
  withColor,
  type JumpStyle,
  type LineJumps,
} from '../shared/board'
import { revisionCounter } from '../shared/revision'
import type { InsertTarget, Snapshot, WhiteboardApi } from '../shared/api'
import {
  MAX_ZOOM,
  MIN_ZOOM,
  bounds,
  boxBetween,
  extent,
  fitTo,
  overlaps,
  worldPoint,
  zoomAt,
  type Box,
  type Camera,
} from './geometry'
import { Icon, type IconName } from './icons'
import { ShapeView, arrowLabelLines, editorBox, fontFamily } from './ShapeView'
import { lineJumps, type Hops } from './line-jumps'
import { JUMP_GLYPHS, StylePanel, styleable } from './StylePanel'
import { ContextMenu, type MenuItem } from './ContextMenu'
import { pictureFrame, pictureScope } from './picture'
import { arrivalOffset, copiedText, pastesObjects } from './clipboard'
import { menuSelection, pasteOffset, pressHeld } from './context-menu'
import {
  DIAGRAM_ACCEPT,
  DIAGRAM_FILE_RE,
  MAX_DIAGRAM_BYTES,
  importDiagram,
  pastedDiagram,
} from './import/import-diagram'
import {
  dragTurn,
  pivot,
  rotatable,
  rotateShapes,
  settled,
  stretched,
  turnable,
  turners,
  turnStep,
  withTurn,
} from './rotate'
import { LinkPanel } from './LinkPanel'
import { withLink } from './link'
import { lookOf, restyle, withLook, type Look } from './style'
import { useI18n, type StringKey } from './i18n/locale'
import type { VisioNoteKind } from '../shared/visio'
import { isExpired, runExternalOps } from './external-ops'
import type { ExternalOpsRequest } from '../shared/external-ops'
import {
  arrowThrough,
  attachedArrow,
  connectTarget,
  followConnectors,
  midpoint,
  removeShapes,
  routePoints,
  withoutLoosePorts,
} from './connectors'
import { diagramShapes, relayout, type DiagramSpec, type Direction } from './ai/diagram-layout'
import {
  LIBRARY,
  SHAPE_SECTIONS,
  libraryEntry,
  libraryShape,
  shapeDef,
  type ShapeDef,
  type ShapeName,
} from './shape-library'
import {
  addLane,
  copyOffset,
  laneEditorBox,
  poolGroup,
  poolLanes,
  removeLane,
  removeWithPools,
  resizeLane,
  withPoolLinks,
  withPools,
} from './swimlanes'
import { snapCorner, snapMove, snapTargets, type Guide, type SnapTargets } from './guides'
import {
  align,
  copyShapes,
  distribute,
  group,
  reorder,
  setLocked,
  ungroup,
  withGroups,
  type Align,
  type Layer,
} from './arrange'

const tools = [
  ['select', 'V', 'toolSelect'],
  ['hand', 'H', 'toolPan'],
  ['note', 'N', 'toolNote'],
  ['text', 'T', 'toolText'],
  ['rectangle', 'R', 'toolRectangle'],
  ['ellipse', 'O', 'toolEllipse'],
  ['arrow', 'A', 'toolArrow'],
  ['pen', 'P', 'toolDraw'],
  ['eraser', 'E', 'toolEraser'],
  ['frame', 'F', 'toolFrame'],
  ['comment', 'C', 'toolComment'],
] as const
type Tool = (typeof tools)[number][0] | ShapeName
const RAIL_TOOL_KEYS: ReadonlySet<string> = new Set(tools.map(([key]) => key))
type Panel =
  | 'comments'
  | 'find'
  | 'map'
  | 'timer'
  | 'templates'
  | 'shapes'
  | 'preferences'
  | 'export'
  | 'arrange'
  | 'style'
  | 'link'
  | 'more'
  | 'help'
type FindScope = 'all' | 'frames' | 'comments'
const findScopes = [
  ['all', 'findAll'],
  ['frames', 'toolFrame'],
  ['comments', 'toolComment'],
] as const
// Panels that stay open while the board is worked on: the map is looked at while panning, and
// style, arrange and link follow the selection from one object to the next. They keep a close
// button. Every other panel is a menu: a press anywhere outside it closes it.
const STAYS: ReadonlySet<Panel> = new Set(['map', 'style', 'arrange', 'link'])
type Grid = 'dots' | 'lines' | 'none'

function popoverMotionProps(p: Panel): {
  'data-origin'?: 'top-left' | 'top-right' | 'bottom-left' | 'bottom-right'
  'data-placement'?: 'right'
} {
  if (p === 'templates' || p === 'shapes') return { 'data-placement': 'right' }
  if (p === 'preferences') return { 'data-origin': 'bottom-left' }
  if (p === 'find' || p === 'help') return { 'data-origin': 'bottom-right' }
  return { 'data-origin': 'top-right' }
}

/**
 * Where the selection bar goes, in workspace pixels: under the selection, on its left edge,
 * kept inside the window and clear of the palettes around it (the tool rail, the header row,
 * the bottom bar). A selection too low for the bar to fit under it gets the bar above, past
 * its rotate handle; one that fills the height keeps the bar at the bottom.
 */
function barPlace(
  selection: { left: number; top: number; bottom: number },
  bar: { width: number; height: number },
  board: { width: number; height: number },
): { left: number; top: number; placement: 'below' | 'above' } {
  const minLeft = 60
  const maxLeft = board.width - 8 - bar.width
  const minTop = 64
  const maxTop = board.height - 56 - bar.height
  const under = selection.bottom + 14
  const over = selection.top - 36 - bar.height
  const below = under <= maxTop
  return {
    left: Math.max(minLeft, Math.min(maxLeft, selection.left)),
    top: below ? Math.max(minTop, under) : over >= minTop ? Math.min(over, maxTop) : maxTop,
    placement: below || over < minTop ? 'below' : 'above',
  }
}

const palette = [
  '#fef08a',
  '#fecdd3',
  '#bfdbfe',
  '#bbf7d0',
  '#e9d5ff',
  '#ffffff',
  '#253247',
  '#0869d6',
  '#ef4444',
]
const resetCamera: Camera = { x: 0, y: 0, zoom: 1 }
const chord = (keys: string) =>
  IS_MAC_PLATFORM
    ? keys
        .replace('Alt+', '\u2325')
        .replace('Shift+', '\u21e7')
        .replace('Cmd+', '\u2318')
        .replace('Left', '\u2190')
        .replace('Right', '\u2192')
    : keys.replace('Cmd+', 'Ctrl+').replace('Left', '\u2190').replace('Right', '\u2192')

interface Gesture {
  pointer: number
  start: Point
  screen: Point
  camera: Camera
  before: Board
  selected: Set<string>
  // what a move carries: the selection, whole pools and what sits in their lanes
  moving: ReadonlySet<string>
  kind: 'pan' | 'move' | 'resize' | 'rotate' | 'marquee' | 'erase' | 'draw' | 'endpoint'
  tool: Tool
  // the arrow end being dragged, and the object an arrow being drawn starts on
  end?: 'start' | 'end'
  from?: string
  lane?: string
  id: string
  points: Point[]
  next?: Shape[]
  hit?: Shape
  targets?: SnapTargets
}

const NO_GUIDES: Guide[] = []

const VISIO_NOTE: Record<VisioNoteKind, StringKey> = {
  rotated: 'visioNoteRotated',
  pictures: 'visioNotePictures',
  boxes: 'visioNoteBoxes',
  truncated: 'visioNoteTruncated',
  pages: 'visioNotePages',
}
const OFF_BOARD = '.whiteboard-ai,.popup,.board-header,.error-banner,.context-menu'
const TEXT_FIELD = 'input,textarea,select,[contenteditable]'

interface Edit {
  target: string
  before: Board
  // set when this edit follows the object's creation: the state to go back to if it stays empty
  created?: { board: Board; undo: Board[]; redo: Board[] }
}

function newShape(tool: Tool, id: string, start: Point, end: Point, points: Point[]): Shape {
  if (tool === 'arrow' || tool === 'pen') {
    const path = tool === 'arrow' ? [start, end] : points
    const rectangle = bounds(path.map((p) => ({ ...p, width: 1, height: 1 })))
    return {
      ...rectangle,
      id,
      type: tool,
      color: '#253247',
      points: path.map((p) => ({ x: p.x - rectangle.x, y: p.y - rectangle.y })),
    }
  }
  const isClick = Math.hypot(start.x - end.x, start.y - end.y) < 5
  const def = libraryEntry(tool)
  if (def)
    return libraryShape(
      tool as ShapeName,
      id,
      isClick ? { ...start, width: def.width, height: def.height } : boxBetween(start, end),
    )
  const type =
    tool === 'note' || tool === 'text' || tool === 'frame' || tool === 'comment'
      ? tool
      : 'rectangle'
  const width = type === 'frame' ? 500 : type === 'note' ? 180 : type === 'text' ? 270 : 150
  const height = type === 'frame' ? 300 : type === 'note' ? 150 : type === 'text' ? 55 : 100
  return {
    ...(isClick ? { ...start, width, height } : boxBetween(start, end)),
    id,
    type,
    color: type === 'note' ? palette[0] : type === 'comment' ? palette[2] : '#ffffff',
    text: '',
  }
}

function ShapeIcon({ name }: { name: ShapeName }) {
  const def: ShapeDef = LIBRARY[name]
  const stroke = {
    'aria-hidden': true,
    fill: 'none',
    stroke: 'currentColor',
    strokeLinecap: 'round',
    strokeLinejoin: 'round',
  } as const
  if ('glyph' in def)
    return (
      <svg viewBox="0 0 48 48" strokeWidth={2.8} {...stroke}>
        <path d={def.glyph.fill} />
        {def.glyph.lines && <path d={def.glyph.lines} />}
      </svg>
    )
  const height = Math.min(22, (22 * def.height) / def.width)
  return (
    <svg viewBox="0 0 24 24" strokeWidth={1.4} {...stroke}>
      <g transform={`translate(1 ${(24 - height) / 2})`}>
        <path d={def.path(22, height)} />
        {def.detail && <path d={def.detail(22, height)} />}
      </g>
    </svg>
  )
}

const ROUTE_LABELS = {
  straight: 'routeStraight',
  elbow: 'routeElbow',
  curved: 'routeCurved',
} as const

function worldEnds(arrow: ArrowShape, shapes: readonly Shape[]): [Point, Point] {
  const points = routePoints(arrow, new Map(shapes.map((shape) => [shape.id, shape])))
  return [points[0], points[points.length - 1]]
}

function download(blob: Blob, name: string) {
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement('a')
  anchor.href = url
  anchor.download = name
  anchor.click()
  window.setTimeout(() => URL.revokeObjectURL(url), 30000)
}

function imageFromUrl(url: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const image = new Image()
    image.onload = () => resolve(image)
    image.onerror = reject
    image.src = url
  })
}

async function svgCanvas(markup: string): Promise<HTMLCanvasElement> {
  const url = URL.createObjectURL(new Blob([markup], { type: 'image/svg+xml' }))
  try {
    const image = await imageFromUrl(url)
    const canvas = document.createElement('canvas')
    canvas.width = image.width
    canvas.height = image.height
    const ctx = canvas.getContext('2d')
    if (!ctx) throw new Error('Canvas is unavailable.')
    ctx.drawImage(image, 0, 0)
    return canvas
  } finally {
    URL.revokeObjectURL(url)
  }
}

function readDataUrl(file: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => resolve(String(reader.result))
    reader.onerror = () => reject(reader.error)
    reader.readAsDataURL(file)
  })
}

function Button({
  icon,
  label,
  action,
  pressed,
  disabled,
  keys,
  tip,
  kbd,
  place,
  opens,
  toolKey,
  toolActive,
}: {
  icon: IconName
  label: string
  action(): void
  pressed?: boolean
  disabled?: boolean
  keys?: string
  /** the ScreenTip's name line when it is not the label (a label that already carries its key) */
  tip?: string
  /** the key shown after the name, when it is not a chord from `keys` */
  kbd?: string
  /** 'right' for a button in the vertical rail: the tip sits beside it */
  place?: 'right'
  /** the panel this button opens and closes */
  opens?: Panel
  /** key for spring sliding-indicator tracking */
  toolKey?: string
  /** marks the active drawing tool on the rail without affecting popover aria-pressed state */
  toolActive?: boolean
}) {
  return (
    <button
      className="icon-button"
      type="button"
      data-tip={tip ?? label}
      data-tip-kbd={kbd ?? (keys ? chord(keys) : undefined)}
      data-tip-place={place}
      data-opens={opens}
      data-tool-key={toolKey}
      data-tool-active={toolActive ? 'true' : undefined}
      aria-label={label}
      onClick={action}
      aria-pressed={pressed}
      disabled={disabled}
    >
      <Icon name={icon} />
    </button>
  )
}

const AUTO_SAVE_MS = 30_000

export function App({ initial, api }: { initial: Snapshot; api: WhiteboardApi }) {
  const { lang, t } = useI18n()
  const [board, setBoard] = useState(initial.board)
  const current = useRef(initial.board)
  const [revisionOf, setRevisionOf] = useState(() => revisionCounter(initial.board))
  const revisionOfRef = useRef(revisionOf)
  revisionOfRef.current = revisionOf
  const [savedRevision, setSavedRevision] = useState(initial.dirty ? -1 : 0)
  const [hasSaved, setHasSaved] = useState(Boolean(initial.path))
  const [externalReloadedAt, setExternalReloadedAt] = useState<number | null>(null)
  const toolRailRef = useRef<HTMLDivElement>(null)
  const toolHoverRef = useRef<HTMLSpanElement>(null)
  const toolIndicatorRef = useRef<HTMLSpanElement>(null)
  const findScopesRef = useRef<HTMLDivElement>(null)
  const findScopeIndicatorRef = useRef<HTMLSpanElement>(null)
  const routeTrackRef = useRef<HTMLDivElement>(null)
  const routeIndicatorRef = useRef<HTMLSpanElement>(null)
  // the board's file, when it has one: what an export is named after
  const [filePath, setFilePath] = useState(initial.path)
  const dirty = revisionOf(board) !== savedRevision
  const [autoSave, setAutoSave] = useAutoSavePref('whiteboard.autoSave', api)
  const [autoSaveFailed, setAutoSaveFailed] = useState(false)
  const [onlySelected, setOnlySelected] = useState(false)
  const [look, setLook] = useState<Look>()
  const undo = useRef<Board[]>([])
  const redo = useRef<Board[]>([])
  const [tool, setTool] = useState<Tool>('select')
  const [camera, setCamera] = useState(resetCamera)
  const [selection, setSelection] = useState(new Set<string>())
  const [preview, setPreview] = useState<Shape[] | null>(null)
  const [marquee, setMarquee] = useState<Box>()
  const [editing, setEditing] = useState<Edit>()
  const [panel, setPanel] = useState<Panel>()
  const popup = useRef<HTMLElement>(null)
  const [present, setPresent] = useState(false)
  const activePopover: Panel | undefined =
    panel && !STAYS.has(panel) && !present ? panel : undefined
  const activeInspector: Panel | undefined =
    panel && STAYS.has(panel) && !present ? panel : undefined
  const inspectorOpen = activeInspector !== undefined
  // a press outside a menu panel closes it (as does leaving the window); a press on the
  // button that opened it is left to that button, which closes it itself. Other lit buttons
  // (the tool in hand, an arrow's route) are outside it like the rest of the board
  useDismissablePopover(activePopover !== undefined, () => setPanel(undefined), {
    inside: () => [popup.current, ...document.querySelectorAll(`[data-opens="${activePopover}"]`)],
  })
  // the selection bar as laid out: where it may sit depends on how wide it turns out
  const [barSize, setBarSize] = useState({ width: 375, height: 39 })
  const barWatch = useRef<ResizeObserver | undefined>(undefined)
  const selectionBar = useCallback((bar: HTMLDivElement | null) => {
    barWatch.current?.disconnect()
    barWatch.current = undefined
    if (!bar) return
    const read = () =>
      setBarSize((last) =>
        last.width === bar.offsetWidth && last.height === bar.offsetHeight
          ? last
          : { width: bar.offsetWidth, height: bar.offsetHeight },
      )
    read()
    barWatch.current = new ResizeObserver(read)
    barWatch.current.observe(bar)
  }, [])
  const [linkSource, setLinkSource] = useState<string>()
  // the times the link panel was asked for from the menu: each starts it over, field focused,
  // also when it is already open
  const [linkAsked, setLinkAsked] = useState(0)
  const [menu, setMenu] = useState<{ at: Point; world: Point; hit?: string }>()
  const [query, setQuery] = useState('')
  // which objects the Find list shows; the Comments button opens it on comments
  const [scope, setScope] = useState<FindScope>('all')
  const [grid, setGrid] = useState<Grid>('dots')
  const [snap, setSnap] = useState(false)
  const [space, setSpace] = useState(false)
  const [timerEnd, setTimerEnd] = useState<number>()
  const [remaining, setRemaining] = useState(0)
  const [error, setError] = useState('')
  const [importNotes, setImportNotes] = useState(initial.importNotes ?? [])
  const [dragging, setDragging] = useState(false)
  const [connectHover, setConnectHover] = useState<string>()
  const [guides, setGuides] = useState(NO_GUIDES)
  const inserting = useRef(false)
  const [, refreshStatus] = useState(0)
  const surface = useRef<SVGSVGElement>(null)
  const scene = useRef<SVGGElement>(null)
  const importInput = useRef<HTMLInputElement>(null)
  const diagramInput = useRef<HTMLInputElement>(null)
  const gesture = useRef<Gesture | undefined>(undefined)
  const clipboard = useRef<Shape[]>([])
  const copied = useRef<ReadonlySet<string>>(new Set())
  // the objects to paste were copied on another board, and are with the app
  const [elsewhere, setElsewhere] = useState(Boolean(initial.copied))
  const activeLane = useRef<string | undefined>(undefined)
  const lastClick = useRef<{ id: string; time: number; point: Point } | undefined>(undefined)
  const keysOffBoard = useRef(false)
  const endedEdit = useRef<Edit | undefined>(undefined)
  const activeSave = useRef<Promise<void> | undefined>(undefined)
  const shapes = preview ?? board.shapes
  // the crossings each line hops; a line whose hops stay the same keeps the same list, so it
  // is not drawn again
  const jumpLists = useRef(new Map<string, Hops>())
  const jumps = useMemo(() => {
    const found = lineJumps(shapes, board.lineJumps)
    const kept = new Map<string, Hops>()
    for (const [id, hops] of found) {
      const before = jumpLists.current.get(id)
      const same =
        before &&
        before.style === hops.style &&
        before.at.length === hops.at.length &&
        before.at.every((d, i) => d === hops.at[i])
      kept.set(id, same ? before : hops)
    }
    jumpLists.current = kept
    return kept
  }, [shapes, board.lineJumps])
  const selected = shapes.filter((shape) => selection.has(shape.id))
  // the board's line jumps are on and showing
  const jumpsShown = Boolean(board.lineJumps && !board.lineJumps.hidden)
  const editor =
    editing && shapes.find((shape) => shape.id === editing.target && textOf(shape) !== undefined)
  const selectedBox = selected.length ? bounds(selected) : undefined
  const pool = selected.some((item) => item.locked) ? undefined : poolGroup(selected)
  const turned = (item: Shape) =>
    turnOf(item)
      ? `rotate(${turnOf(item)} ${item.x + item.width / 2} ${item.y + item.height / 2})`
      : undefined
  const angled = selected.find((item) => !item.locked && rotatable(item))
  // above the top edge of one object as it stands, or of the box around several
  const turnHandle =
    selectedBox && turnable(selected)
      ? selected.length === 1
        ? {
            transform: turned(selected[0]),
            x: selected[0].x + selected[0].width / 2,
            y: selected[0].y - 3 / camera.zoom,
          }
        : {
            transform: undefined,
            x: selectedBox.x + selectedBox.width / 2,
            y: selectedBox.y - 3 / camera.zoom,
          }
      : undefined
  const screenPoint = (x: number, y: number) => {
    const rect = surface.current?.getBoundingClientRect()
    return { x: x - (rect?.left ?? 0), y: y - (rect?.top ?? 0) }
  }
  const center = () => ({
    x: (surface.current?.clientWidth ?? 0) / 2,
    y: (surface.current?.clientHeight ?? 0) / 2,
  })

  function update(next: Board) {
    if (next === current.current) return
    current.current = next
    setBoard(next)
    api.update(next, revisionOfRef.current(next))
  }

  function history(before: Board) {
    undo.current = [...undo.current.slice(-79), before]
    redo.current = []
  }

  function commit(next: Board) {
    history(current.current)
    update(next)
  }

  // fit newly imported items into the visible board area
  function fitBeside(items: Shape[]) {
    const svg = surface.current
    if (!svg) return
    setCamera(fitTo(bounds(items), svg.clientWidth, svg.clientHeight))
  }

  function commitShapes(next: Shape[]) {
    if (next.length > 5000) {
      setError(t('errTooManyObjects'))
      return
    }
    commit({ ...current.current, shapes: followConnectors(next) })
  }

  function arrange(change: (shapes: Shape[], ids: ReadonlySet<string>) => Shape[]) {
    if (!selection.size) return
    const next = change(current.current.shapes, selection)
    if (next !== current.current.shapes) commitShapes(next)
  }

  function pasteLook() {
    // a drag under way ends on the board it started from, and would undo the paste
    if (look && !gesture.current) arrange((items, ids) => withLook(items, ids, look))
  }

  function turn(degrees: number) {
    arrange((items, ids) =>
      followConnectors(
        rotateShapes(items, ids, degrees, pivot(items.filter((item) => ids.has(item.id)))),
      ),
    )
  }

  function tidy(direction?: Direction) {
    const next = relayout(current.current.shapes, selection, direction)
    if (next !== current.current.shapes) commitShapes(next)
  }

  function setRoute(route: NonNullable<ArrowShape['route']>) {
    arrange((shapes, ids) => {
      const byId = new Map(shapes.map((shape) => [shape.id, shape]))
      return shapes.map((shape) => {
        if (!ids.has(shape.id) || shape.type !== 'arrow' || (shape.route ?? 'straight') === route)
          return shape
        const points = routePoints(shape, byId)
        const ends = [points[0], points[points.length - 1]]
        const next = { ...shape, route }
        return arrowThrough(
          next,
          route === 'straight' ? ends : routePoints(arrowThrough(next, ends), byId),
        )
      })
    })
  }

  function changeLanes(add: boolean) {
    if (!pool) return
    const shapes = current.current.shapes
    const lanes = poolLanes(shapes, pool)
    const active = lanes.find((lane) => lane.id === activeLane.current) ?? lanes[lanes.length - 1]
    const id = crypto.randomUUID()
    const next = add
      ? addLane(shapes, pool, active.id, id, t('objLane'))
      : removeLane(shapes, active.id)
    if (next === shapes) return
    commitShapes(next)
    // the next Add lane goes after the one just added, the next Remove lane takes it
    activeLane.current = add ? id : undefined
    const left = new Set(next.map((shape) => shape.id))
    setSelection(new Set([...selection, ...(add ? [id] : [])].filter((item) => left.has(item))))
  }

  function toggleLock() {
    const lock = selected.some((shape) => !shape.locked)
    arrange((shapes, ids) => setLocked(shapes, ids, lock))
  }

  // the Undo click that blurred a new empty text box already had its effect
  const droppedByBlur = useRef(false)
  useEffect(() => {
    const clear = () => (droppedByBlur.current = false)
    window.addEventListener('pointerdown', clear, true)
    window.addEventListener('keydown', clear, true)
    return () => {
      window.removeEventListener('pointerdown', clear, true)
      window.removeEventListener('keydown', clear, true)
    }
  }, [])

  function undoRedo(forward: boolean) {
    if (!forward && droppedByBlur.current) {
      droppedByBlur.current = false
      return
    }
    const source = forward ? redo.current : undo.current
    const target = forward ? undo.current : redo.current
    const next = source.pop()
    if (!next) return
    target.push(current.current)
    setSelection(new Set())
    update(next)
  }

  function startEdit(shape: Shape, created?: Edit['created']) {
    if (textOf(shape) !== undefined && !shape.locked)
      setEditing({ target: shape.id, before: current.current, created })
  }

  function stopEdit(cancel = false) {
    if (!editing || endedEdit.current === editing) return
    endedEdit.current = editing
    setEditing(undefined)
    const kept = cancel ? editing.before : current.current
    const emptied = withoutEmptyText(kept, editing.target)
    if (emptied) {
      if (editing.created) {
        undo.current = editing.created.undo
        redo.current = editing.created.redo
        droppedByBlur.current = !cancel
        update(editing.created.board)
      } else {
        history(editing.before)
        update({
          ...emptied,
          shapes: followConnectors(removeShapes(kept.shapes, new Set([editing.target]))),
        })
      }
      setSelection(new Set())
    } else if (cancel) update(editing.before)
    else if (editing.before !== current.current) history(editing.before)
    refreshStatus((v) => v + 1)
  }

  const save = useCallback(
    (copy = false) => {
      if (activeSave.current) return activeSave.current
      activeSave.current = api
        .save(copy)
        .then(() => undefined)
        .catch((reason: unknown) => setError(String(reason)))
        .finally(() => {
          activeSave.current = undefined
        })
      return activeSave.current
    },
    [api],
  )

  useEffect(() => {
    const unregisterSave = api.onSaveRequested((copy) => void save(copy))
    const unregisterSaved = api.onSaved((revision) => {
      setSavedRevision(revision)
      setHasSaved(true)
      setAutoSaveFailed(false)
    })
    const unregisterPath = api.onPath(setFilePath)
    const unregisterReloaded = api.onReloaded(({ board: nextBoard, path: nextPath }) => {
      const nextCounter = revisionCounter(nextBoard)
      revisionOfRef.current = nextCounter
      setRevisionOf(() => nextCounter)
      current.current = nextBoard
      setBoard(nextBoard)
      setSavedRevision(0)
      if (nextPath !== undefined) {
        setFilePath(nextPath)
        setHasSaved(true)
      }
      undo.current = []
      redo.current = []
      setSelection(new Set())
      setEditing(undefined)
      setPreview(null)
      setAutoSaveFailed(false)
      setExternalReloadedAt(Date.now())
    })
    return () => {
      unregisterSave()
      unregisterSaved()
      unregisterPath()
      unregisterReloaded()
    }
  }, [api, save])

  // auto save: every 30s and when the window loses focus, once the board has a file
  const unsaved = useRef(dirty)
  unsaved.current = dirty
  useEffect(() => {
    if (!autoSave || !hasSaved) {
      setAutoSaveFailed(false)
      return
    }
    const tick = () => {
      // a save dialog takes the focus too: nothing is queued behind a save the user started
      if (!unsaved.current || activeSave.current) return
      // an attempt that was skipped says nothing: only a save that lands clears a failure
      void api.autoSave().then(
        (written) => written || setAutoSaveFailed(true),
        () => setAutoSaveFailed(true),
      )
    }
    const timer = window.setInterval(tick, AUTO_SAVE_MS)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(timer)
      window.removeEventListener('blur', tick)
    }
  }, [api, autoSave, hasSaved])

  const externalOps = useRef((_request: ExternalOpsRequest) => {})
  externalOps.current = (request) => {
    if (isExpired(request, Date.now())) return
    const { id, ops, atomic } = request
    stopEdit()
    const {
      board: next,
      touched,
      ...result
    } = runExternalOps(current.current, ops, atomic, () => crypto.randomUUID())
    if (next) {
      commit(next)
      setSelection(new Set(touched))
    }
    api.opsApplied(id, result)
  }
  useEffect(() => api.onApplyOps((request) => externalOps.current(request)), [api])

  useEffect(() => {
    if (!timerEnd) return
    const tick = () => setRemaining(Math.max(0, Math.ceil((timerEnd - Date.now()) / 1000)))
    tick()
    const interval = window.setInterval(tick, 250)
    return () => window.clearInterval(interval)
  }, [timerEnd])

  // reading position kept across tab sleep (shell/src/main/tab-view-state.ts)
  useEffect(() => {
    publishViewState<typeof camera>({
      capture: () => camera,
      apply: (saved) => {
        setCamera(saved)
        return `${camera.x}:${camera.y}:${camera.zoom}`
      },
    })
  })

  function stepZoom(dir: 1 | -1) {
    const point = center()
    setCamera((last) => zoomAt(last, point, officeZoomStep(last.zoom, dir, MIN_ZOOM, MAX_ZOOM)))
  }

  function fit(items = current.current.shapes) {
    const svg = surface.current
    if (!svg) return
    setCamera(items.length ? fitTo(bounds(items), svg.clientWidth, svg.clientHeight) : resetCamera)
  }

  useEffect(() => {
    if (initial.board.shapes.length) fit(initial.board.shapes)
    const svg = surface.current
    if (!svg) return
    const classifier = createZoomWheelClassifier()
    const wheel = (event: WheelEvent) => {
      event.preventDefault()
      if (event.shiftKey && !event.ctrlKey && !event.metaKey) {
        setCamera((last) => ({ ...last, x: last.x - (event.deltaX || event.deltaY) }))
      } else {
        const point = screenPoint(event.clientX, event.clientY)
        const intent = classifier.feed(event, event.timeStamp || performance.now())
        if (intent === 'pinch') {
          setCamera((last) => zoomAt(last, point, last.zoom * Math.exp(-event.deltaY * 0.0015)))
        } else if (intent === 'zoom-in') {
          setCamera((last) => zoomAt(last, point, officeZoomStep(last.zoom, 1, MIN_ZOOM, MAX_ZOOM)))
        } else if (intent === 'zoom-out') {
          setCamera((last) =>
            zoomAt(last, point, officeZoomStep(last.zoom, -1, MIN_ZOOM, MAX_ZOOM)),
          )
        }
      }
    }
    const release = () => setSpace(false)
    svg.addEventListener('wheel', wheel, { passive: false })
    window.addEventListener('blur', release)
    return () => {
      svg.removeEventListener('wheel', wheel)
      window.removeEventListener('blur', release)
    }
  }, [initial.board.shapes])

  function chooseTool(next: Tool) {
    setPanel(undefined)
    setTool(next)
  }

  // the board's line jumps, set as one change that undo takes back
  function setLineJumps(next: LineJumps | undefined) {
    const { lineJumps: _was, ...rest } = current.current
    if (!next) return commit(rest)
    const { hidden, ...shown } = next
    commit({ ...rest, lineJumps: hidden ? { ...shown, hidden } : shown })
  }

  // Show line jumps: hides and shows the board's hops, keeping the style picked; a board with
  // none set starts hopping in arcs
  function toggleJumps() {
    const now = current.current.lineJumps
    if (!now) setLineJumps({ style: 'arc' })
    else setLineJumps({ ...now, hidden: !now.hidden })
  }

  function togglePanel(next: Panel) {
    setQuery('')
    if (next === 'find') setScope('all')
    else if (next === 'comments') setScope('comments')
    setPanel((last) => (last === next ? undefined : next))
  }

  function removeSelection() {
    if (!selection.size) return
    const gone = selected.filter((shape) => !shape.locked).map((shape) => shape.id)
    const kept = removeWithPools(current.current.shapes, new Set(gone))
    if (kept !== current.current.shapes) commitShapes(kept)
    setSelection(new Set(kept.filter((shape) => selection.has(shape.id)).map((s) => s.id)))
  }

  function copySelection(cut = false) {
    if (!selected.length) return
    clipboard.current = copyScope()
    copied.current = selection
    setElsewhere(false)
    api.copyObjects(clipboard.current, [...selection])
    void navigator.clipboard.writeText(copiedText(clipboard.current)).catch(() => {})
    if (cut) removeSelection()
  }

  function endGesture() {
    setPreview(null)
    setMarquee(undefined)
    setConnectHover(undefined)
    setGuides(NO_GUIDES)
  }

  function closeMenu() {
    setMenu(undefined)
    // focus left on the closed menu would keep the board's keys from working
    surface.current?.focus()
  }

  function openMenu(event: ReactMouseEvent<SVGSVGElement>) {
    event.preventDefault()
    const at = screenPoint(event.clientX, event.clientY)
    const held = gesture.current
    if (present || (held && !pressHeld(held.screen, at))) return
    // a touch or pen long-press: the press began a gesture that the menu now replaces
    if (held) {
      gesture.current = undefined
      if (surface.current?.hasPointerCapture(held.pointer))
        surface.current.releasePointerCapture(held.pointer)
      endGesture()
    }
    const target = event.target as Element
    // a link mark stands for the object it belongs to
    const hit =
      target.closest('[data-shape]')?.getAttribute('data-shape') ??
      target.closest('[data-link]')?.getAttribute('data-link') ??
      undefined
    const onHandle = ['data-resize', 'data-rotate', 'data-endpoint'].some((name) =>
      target.hasAttribute(name),
    )
    setSelection(new Set(menuSelection(current.current.shapes, selection, hit, onHandle)))
    setPanel(undefined)
    setMenu({ at, world: worldPoint(at, camera), ...(hit && !onHandle ? { hit } : {}) })
  }

  useEffect(() => {
    if (!menu) return
    const outside = (event: Event) =>
      !(event.target instanceof Element && event.target.closest('.context-menu'))
    // a press takes focus where it lands; the other ways out hand it back to the board
    const press = (event: Event) => {
      if (outside(event)) setMenu(undefined)
    }
    const scroll = (event: Event) => {
      if (outside(event)) closeMenu()
    }
    window.addEventListener('pointerdown', press, true)
    window.addEventListener('wheel', scroll, true)
    window.addEventListener('blur', closeMenu)
    window.addEventListener('resize', closeMenu)
    return () => {
      window.removeEventListener('pointerdown', press, true)
      window.removeEventListener('wheel', scroll, true)
      window.removeEventListener('blur', closeMenu)
      window.removeEventListener('resize', closeMenu)
    }
  }, [menu])

  // the selection as it is copied: a pool takes what sits in its lanes along
  function copyScope(): Shape[] {
    const ids = withPoolLinks(current.current.shapes, selection)
    return current.current.shapes.filter((shape) => ids.has(shape.id))
  }

  function duplicate(
    items: Shape[],
    picked: ReadonlySet<string> = selection,
    at?: Point,
    arriving = false,
  ) {
    if (!items.length) return
    const shapes = current.current.shapes
    const offset = at && (arriving ? arrivalOffset(shapes, items, at) : pasteOffset(items, at))
    const copies = copyShapes(items, offset ?? copyOffset(shapes, items), () => crypto.randomUUID())
    commitShapes([...current.current.shapes, ...copies])
    const chosen = copies.filter((_, index) => picked.has(items[index].id))
    setSelection(new Set((chosen.length ? chosen : copies).map((shape) => shape.id)))
    // a pool from another board lands where it lay there, which may be out of sight
    if (arriving && !offset) fit(copies)
  }

  function pasteText(text: string) {
    if (pastedDiagram(text)) {
      void insertDiagram(text)
      return
    }
    const at = worldPoint(center(), camera)
    const shape = {
      ...newShape('text', crypto.randomUUID(), at, at, []),
      text: text.slice(0, 20000),
    } as Shape
    commitShapes([...current.current.shapes, shape])
    setSelection(new Set([shape.id]))
  }

  // `text` is what the system clipboard holds: words copied since the objects were take their place
  function pasteCopied(at?: Point, text?: string) {
    if (!elsewhere) {
      if (pastesObjects(text, clipboard.current)) duplicate(clipboard.current, copied.current, at)
      else if (text) pasteText(text)
      return
    }
    void api
      .copiedObjects()
      .then((held) => {
        if (!held || !pastesObjects(text, held.shapes)) {
          if (text) pasteText(text)
          return
        }
        const picked = new Set(held.picked)
        // back on the board they came from, they land beside the originals
        if (held.own) duplicate(held.shapes, picked, at)
        else duplicate(held.shapes, picked, at ?? worldPoint(center(), camera), true)
      })
      .catch((reason: unknown) => setError(String(reason)))
  }

  useEffect(() => api.onCopied(() => setElsewhere(true)), [api])

  async function insertImage(file: File, location = worldPoint(center(), camera)) {
    try {
      if (!/^image\/(png|jpeg|gif|webp)$/.test(file.type) || file.size > 8 * 1024 * 1024) {
        throw new Error(t('errImageType'))
      }
      const src = await readDataUrl(file)
      const image = await imageFromUrl(src)
      const scale = Math.min(1, 400 / Math.max(image.naturalWidth, image.naturalHeight))
      const shape: Shape = {
        id: crypto.randomUUID(),
        type: 'image',
        color: '#ffffff',
        ...location,
        src,
        width: image.naturalWidth * scale,
        height: image.naturalHeight * scale,
      }
      commitShapes([...current.current.shapes, shape])
      setSelection(new Set([shape.id]))
      chooseTool('select')
    } catch (reason) {
      setError(String(reason))
    }
  }

  // a Mermaid, draw.io or Excalidraw diagram, added at `location` as objects to edit
  async function insertDiagram(source: string, location?: Point) {
    try {
      const shapes =
        source.length > MAX_DIAGRAM_BYTES
          ? undefined
          : await importDiagram(source, location ?? worldPoint(center(), camera), () =>
              crypto.randomUUID(),
            )
      if (!shapes) throw new Error(t('errDiagramFile'))
      const before = current.current
      commitShapes([...before.shapes, ...shapes])
      if (current.current === before) return
      setSelection(new Set(shapes.map((shape) => shape.id)))
      chooseTool('select')
      fitBeside(shapes)
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    } finally {
      // started from a menu, which is gone: the keys are the board's again
      keysOffBoard.current = false
    }
  }

  function insertFile(file: File, location?: Point) {
    if (!DIAGRAM_FILE_RE.test(file.name)) return insertImage(file, location)
    if (file.size > MAX_DIAGRAM_BYTES) {
      setError(t('errDiagramFile'))
      return
    }
    return file.text().then(
      (source) => insertDiagram(source, location),
      (reason: unknown) => setError(String(reason)),
    )
  }

  useEffect(() => {
    // focus in a field, the AI panel or a popup keeps its keys; so does a click
    // on their text, which leaves focus on the body
    const offBoard = (target: EventTarget | null) => {
      const element = target instanceof Element ? target : null
      if (element?.closest(`${TEXT_FIELD},${OFF_BOARD}`)) return true
      return keysOffBoard.current && !surface.current?.contains(element)
    }
    const track = (event: Event) => {
      keysOffBoard.current = event.target instanceof Element && !!event.target.closest(OFF_BOARD)
    }
    const paste = (event: ClipboardEvent) => {
      if (offBoard(event.target)) return
      const file = Array.from(event.clipboardData?.files ?? []).find((item) =>
        item.type.startsWith('image/'),
      )
      if (file) {
        event.preventDefault()
        void insertImage(file)
        return
      }
      const text = event.clipboardData?.getData('text/plain')
      if (!text && !elsewhere && !clipboard.current.length) return
      event.preventDefault()
      pasteCopied(undefined, text)
    }
    const keyDown = (event: KeyboardEvent) => {
      const key = event.key.toLowerCase()
      // AltGr reads as Ctrl+Alt on Windows and Linux, where it types a character
      const primary = (event.ctrlKey || event.metaKey) && !event.getModifierState('AltGraph')
      if (primary && key === 's') {
        event.preventDefault()
        void save(event.shiftKey)
        return
      }
      if (event.key === 'Escape') {
        if (event.defaultPrevented) return
        if (menu) {
          closeMenu()
          return
        }
        setPanel(undefined)
        setPresent(false)
        return
      }
      if (
        offBoard(event.target) ||
        present ||
        (event.target instanceof HTMLElement && event.target.closest('button') && key === ' ')
      )
        return
      if (key === ' ') {
        event.preventDefault()
        setSpace(true)
        return
      }
      // by position: with Alt held the Mac names another letter
      if (primary && event.altKey && (event.code === 'KeyC' || event.code === 'KeyV')) {
        event.preventDefault()
        if (event.code === 'KeyV') pasteLook()
        else if (selected.length) setLook(lookOf(selected[0]))
        return
      }
      if (primary) {
        if (key === 'z' || key === 'y') undoRedo(event.shiftKey || key === 'y')
        else if (key === 'f') togglePanel('find')
        else if (key === 'a') setSelection(new Set(current.current.shapes.map((item) => item.id)))
        else if (key === 'd') duplicate(copyScope())
        else if (key === 'g')
          arrange((items, ids) =>
            event.shiftKey ? ungroup(items, ids) : group(items, ids, crypto.randomUUID()),
          )
        else if (event.code === 'BracketRight' || event.code === 'BracketLeft') {
          const up = event.code === 'BracketRight'
          const layer: Layer = event.shiftKey
            ? up
              ? 'front'
              : 'back'
            : up
              ? 'forward'
              : 'backward'
          arrange((items, ids) => reorder(items, ids, layer))
        } else if (key === 'l' && event.shiftKey) toggleLock()
        else if (key === 'c' && event.shiftKey) void copyPicture()
        else if (key === 'c' || key === 'x') {
          if (!selected.length) return
          copySelection(key === 'x')
        } else return
        event.preventDefault()
        return
      }
      if (event.altKey) {
        // Alt with a side arrow turns the selection, as in PowerPoint
        if ((key !== 'arrowleft' && key !== 'arrowright') || event.getModifierState('AltGraph'))
          return
        event.preventDefault()
        // a drag under way ends on the board it started from, and would undo the turn
        if (gesture.current) return
        turn(turnStep(key === 'arrowright', event.shiftKey))
        return
      }
      if (key === 'delete' || key === 'backspace') {
        event.preventDefault()
        removeSelection()
        return
      }
      if (key === 'enter' && selected.length === 1) {
        startEdit(selected[0])
        return
      }
      if (key.startsWith('arrow') && selected.length) {
        event.preventDefault()
        const amount = event.shiftKey ? 10 : 1
        const x = key === 'arrowleft' ? -amount : key === 'arrowright' ? amount : 0
        const y = key === 'arrowup' ? -amount : key === 'arrowdown' ? amount : 0
        const moving = withPools(current.current.shapes, selection)
        commitShapes(
          current.current.shapes.map((item) =>
            moving.has(item.id) && !item.locked ? { ...item, x: item.x + x, y: item.y + y } : item,
          ),
        )
        return
      }
      if (key === 'm') {
        togglePanel('map')
        return
      }
      if (key === '+' || key === '=') {
        stepZoom(1)
        return
      }
      if (key === '-') {
        stepZoom(-1)
        return
      }
      if (key === '0') {
        fit()
        return
      }
      const shortcut = tools.find((entry) => entry[1].toLowerCase() === key)
      if (shortcut) chooseTool(shortcut[0])
    }
    const keyUp = (event: KeyboardEvent) => {
      if (event.key === ' ') setSpace(false)
    }
    window.addEventListener('pointerdown', track, true)
    window.addEventListener('focusin', track)
    window.addEventListener('paste', paste)
    window.addEventListener('keydown', keyDown)
    window.addEventListener('keyup', keyUp)
    return () => {
      window.removeEventListener('pointerdown', track, true)
      window.removeEventListener('focusin', track)
      window.removeEventListener('paste', paste)
      window.removeEventListener('keydown', keyDown)
      window.removeEventListener('keyup', keyUp)
    }
  })

  function pointerStart(event: ReactPointerEvent<SVGSVGElement>) {
    // Ctrl+click on a Mac is a right-click: it opens the menu and starts nothing
    if (event.button > 1 || gesture.current || (IS_MAC_PLATFORM && event.ctrlKey && !event.button))
      return
    const screen = screenPoint(event.clientX, event.clientY)
    const point = worldPoint(screen, camera)
    const target = event.target as Element
    // a link mark is clicked, and starts nothing on the board
    if (target.closest('[data-link]')) return
    const hit = current.current.shapes.find(
      (item) => item.id === target.closest('[data-shape]')?.getAttribute('data-shape'),
    )
    const pan = tool === 'hand' || space || event.button === 1 || present
    const end = target.getAttribute('data-endpoint') as 'start' | 'end' | null
    const kind = pan
      ? 'pan'
      : tool === 'eraser'
        ? 'erase'
        : tool !== 'select'
          ? 'draw'
          : end
            ? 'endpoint'
            : target.hasAttribute('data-resize')
              ? 'resize'
              : target.hasAttribute('data-rotate')
                ? 'rotate'
                : hit
                  ? 'move'
                  : 'marquee'
    const additive = event.shiftKey || event.metaKey || event.ctrlKey
    const items = new Set(
      additive ||
        kind === 'resize' ||
        kind === 'rotate' ||
        kind === 'endpoint' ||
        (hit && selection.has(hit.id))
        ? selection
        : [],
    )
    if (kind === 'move' && hit) {
      const members = withGroups(current.current.shapes, [hit.id])
      if (additive && selected.some((item) => item.id === hit.id))
        members.forEach((id) => items.delete(id))
      else members.forEach((id) => items.add(id))
      setSelection(items)
    }
    if (kind === 'marquee') setSelection(items)
    if (hit?.type === 'lane') activeLane.current = hit.id
    event.currentTarget.focus()
    window.getSelection()?.removeAllRanges()
    event.currentTarget.setPointerCapture(event.pointerId)
    gesture.current = {
      pointer: event.pointerId,
      start: point,
      screen,
      camera,
      before: current.current,
      selected: items,
      moving: kind === 'move' ? withPools(current.current.shapes, items) : items,
      kind,
      tool,
      id: crypto.randomUUID(),
      points: [point],
      hit,
      end: end ?? undefined,
      lane: target.getAttribute('data-lane') ?? undefined,
      from:
        kind === 'draw' && tool === 'arrow'
          ? connectTarget(current.current.shapes, point)?.id
          : undefined,
    }
    if (kind === 'erase' && hit && !hit.locked) {
      gesture.current.next = current.current.shapes.filter((item) => item.id !== hit.id)
      setPreview(gesture.current.next)
    }
  }

  function pointerMove(event: ReactPointerEvent<SVGSVGElement>) {
    const state = gesture.current
    if (!state || event.pointerId !== state.pointer) return
    const screen = screenPoint(event.clientX, event.clientY)
    const point = worldPoint(screen, state.camera)
    // Alt held frees this drag from all snapping: the grid here, the alignment guides below
    const snapToGrid = (value: number) =>
      snap && !event.altKey ? Math.round(value / 24) * 24 : value
    let dx = point.x - state.start.x
    let dy = point.y - state.start.y
    let lines = NO_GUIDES
    const reach = 6 / state.camera.zoom
    const targets = (skip: ReadonlySet<string>) => {
      if (snap || event.altKey) return
      const svg = surface.current
      return (state.targets ??= snapTargets(state.before.shapes, skip, {
        x: -state.camera.x / state.camera.zoom,
        y: -state.camera.y / state.camera.zoom,
        width: (svg?.clientWidth ?? 0) / state.camera.zoom,
        height: (svg?.clientHeight ?? 0) / state.camera.zoom,
      }))
    }
    const moved = Math.hypot(dx, dy) * state.camera.zoom > 2
    if (state.kind === 'pan') {
      setCamera({
        ...state.camera,
        x: state.camera.x + screen.x - state.screen.x,
        y: state.camera.y + screen.y - state.screen.y,
      })
    } else if (state.kind === 'marquee') {
      if (moved) setMarquee(boxBetween(state.start, point))
    } else if (state.kind === 'erase') {
      const id = document
        .elementFromPoint(event.clientX, event.clientY)
        ?.closest('[data-shape]')
        ?.getAttribute('data-shape')
      const locked = state.before.shapes.find((item) => item.id === id)?.locked
      if (id && !locked)
        state.next = (state.next ?? state.before.shapes).filter((item) => item.id !== id)
    } else if (state.kind === 'endpoint') {
      const arrow = state.before.shapes.find(
        (item): item is ArrowShape => item.type === 'arrow' && state.selected.has(item.id),
      )
      if (!arrow || !moved || arrow.locked) return
      const target = connectTarget(state.before.shapes, point, arrow.id)
      setConnectHover(target?.id)
      const [start, end] = worldEnds(arrow, state.before.shapes)
      const dragged = target ? undefined : { x: snapToGrid(point.x), y: snapToGrid(point.y) }
      const next =
        state.end === 'start'
          ? attachedArrow(arrow.id, dragged ?? start, end, target?.id, arrow.to, arrow)
          : attachedArrow(arrow.id, start, dragged ?? end, arrow.from, target?.id, arrow)
      state.next = followConnectors(
        state.before.shapes.map((item) => (item.id === arrow.id ? next : item)),
      )
    } else if (state.kind === 'draw') {
      if (!moved) return
      if (state.tool === 'pen' && state.points.length < 12000) state.points.push(point)
      const start = { x: snapToGrid(state.start.x), y: snapToGrid(state.start.y) }
      let end = { x: snapToGrid(point.x), y: snapToGrid(point.y) }
      const near = state.tool !== 'arrow' && state.tool !== 'pen' && targets(new Set())
      const far = (to: Point) => Math.hypot(start.x - to.x, start.y - to.y) >= 5
      // a click stays a click and a drag stays a drag, whatever lies within reach
      if (near && far(end)) {
        const corner = snapCorner(start, end, near, reach)
        if (far(corner.point)) ({ point: end, guides: lines } = corner)
      }
      if (state.tool === 'arrow') {
        const target = connectTarget(state.before.shapes, point, state.from)
        setConnectHover(target?.id ?? state.from)
        state.next = followConnectors([
          ...state.before.shapes,
          attachedArrow(state.id, start, end, state.from, target?.id),
        ])
      } else
        state.next = [
          ...state.before.shapes,
          newShape(state.tool, state.id, start, end, state.points),
        ]
    } else if (state.kind === 'resize' && state.lane) {
      if (moved || state.next)
        state.next = followConnectors(
          resizeLane(state.before.shapes, state.lane, snapToGrid(dx), snapToGrid(dy)),
        )
    } else if (state.kind === 'rotate') {
      if (!moved && !state.next) return
      const turning = turners(state.before.shapes.filter((item) => state.moving.has(item.id)))
      const about = pivot(turning)
      const dragged = dragTurn(about, state.start, point)
      const [one] = turning.length === 1 ? turning : []
      // one object settles on its own angle, several on how far they turn together
      const from = one ? turnOf(one) : 0
      state.next = followConnectors(
        rotateShapes(
          state.before.shapes,
          state.moving,
          settled(from + dragged, event.shiftKey) - from,
          about,
        ),
      )
    } else if (moved || state.next) {
      const movers = state.before.shapes.filter((item) => state.moving.has(item.id) && !item.locked)
      // the edges of an object at an angle are not the lines others line up with
      const level = state.kind === 'move' || !movers.some((item) => turnOf(item))
      const near = movers.length && level ? targets(state.moving) : undefined
      if (near && state.kind === 'move') {
        const solid = movers.filter((item) => item.type !== 'arrow')
        const box = bounds(solid.length ? solid : movers)
        const nudge = snapMove({ ...box, x: box.x + dx, y: box.y + dy }, near, reach)
        dx += nudge.x
        dy += nudge.y
        lines = nudge.guides
      } else if (near) {
        const { x, y, width, height } = movers[0]
        const corner = snapCorner({ x, y }, { x: x + width + dx, y: y + height + dy }, near, reach)
        // below the smallest size that side is not where the pointer is
        const wide = corner.point.x - x >= 16
        const tall = corner.point.y - y >= 16
        if (wide) dx = corner.point.x - x - width
        if (tall) dy = corner.point.y - y - height
        lines = corner.guides.filter((line) => (line.x1 === line.x2 ? wide : tall))
      }
      state.next = state.before.shapes.map((item) => {
        if (!state.moving.has(item.id) || item.locked) return item
        if (state.kind === 'move') {
          const moved = { ...item, x: snapToGrid(item.x + dx), y: snapToGrid(item.y + dy) }
          if (moved.type !== 'arrow') return moved
          // an arrow dragged away from its objects lets go of them
          if (moved.from && !state.moving.has(moved.from)) delete moved.from
          if (moved.to && !state.moving.has(moved.to)) delete moved.to
          return withoutLoosePorts(moved)
        }
        const size = (value: number) => Math.max(16, snapToGrid(value))
        if (!('points' in item)) return stretched(item, dx, dy, size)
        const width = size(item.width + dx)
        const height = size(item.height + dy)
        return {
          ...item,
          width,
          height,
          points: item.points.map((p) => ({
            x: (p.x * width) / item.width,
            y: (p.y * height) / item.height,
          })),
        }
      })
      state.next = followConnectors(state.next)
    }
    if (state.next) setPreview(state.next)
    setGuides(lines.length ? lines : NO_GUIDES)
  }

  function pointerEnd(event: ReactPointerEvent<SVGSVGElement>, cancel = false) {
    const state = gesture.current
    if (!state || event.pointerId !== state.pointer) return
    const point = worldPoint(screenPoint(event.clientX, event.clientY), state.camera)
    gesture.current = undefined
    endGesture()
    if (cancel) return
    if (state.kind === 'move' && state.hit && !state.next) {
      const now = performance.now()
      const click = lastClick.current
      if (
        click?.id === state.hit.id &&
        now - click.time < 450 &&
        Math.hypot(click.point.x - point.x, click.point.y - point.y) * state.camera.zoom < 6
      ) {
        startEdit(state.hit)
        lastClick.current = undefined
      } else {
        lastClick.current = { id: state.hit.id, time: now, point }
      }
    } else {
      lastClick.current = undefined
    }

    if (
      state.kind === 'marquee' &&
      Math.hypot(state.start.x - point.x, state.start.y - point.y) * state.camera.zoom > 3
    ) {
      const rectangle = boxBetween(state.start, point)
      setSelection(
        withGroups(state.before.shapes, [
          ...state.selected,
          ...state.before.shapes
            .filter(
              (item) =>
                item.type !== 'frame' &&
                item.type !== 'lane' &&
                item.type !== 'pool' &&
                overlaps(rectangle, extent(item)),
            )
            .map((item) => item.id),
        ]),
      )
    }
    if (state.kind === 'draw') {
      const offset =
        snap && !event.altKey && !state.next
          ? { x: Math.round(state.start.x / 24) * 24, y: Math.round(state.start.y / 24) * 24 }
          : state.start
      const created =
        state.next?.at(-1) ??
        newShape(state.tool, state.id, offset, offset, [
          offset,
          { x: offset.x + 1, y: offset.y + 1 },
        ])
      if (!state.next && state.tool === 'arrow') return
      if (current.current.shapes.length >= 5000) return
      const restore =
        created.type === 'text'
          ? { board: current.current, undo: [...undo.current], redo: [...redo.current] }
          : undefined
      commitShapes([...current.current.shapes, created])
      setSelection(new Set([created.id]))
      if (state.tool !== 'pen' && state.tool !== 'arrow') setTool('select')
      if (
        created.type === 'note' ||
        created.type === 'text' ||
        created.type === 'comment' ||
        created.type === 'frame'
      )
        startEdit(created, restore)
    } else if (state.kind === 'erase' && state.next) {
      // joined only on release: a connector healed mid-stroke would sit under the eraser
      const left = new Set(state.next.map((item) => item.id))
      const erased = state.before.shapes.filter((item) => !left.has(item.id))
      commitShapes(removeWithPools(state.before.shapes, new Set(erased.map((item) => item.id))))
      setSelection(new Set())
    } else if (state.next) commitShapes(state.next)
  }

  // `only` narrows the picture to those objects
  function boardSvg(only?: readonly Shape[]) {
    if (!scene.current) return
    const ids = only && new Set(only.map((shape) => shape.id))
    const frame = pictureFrame(only ?? current.current.shapes)
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg')
    svg.setAttribute('viewBox', `${frame.x} ${frame.y} ${frame.width} ${frame.height}`)
    svg.setAttribute('width', String(frame.pixelWidth))
    svg.setAttribute('height', String(frame.pixelHeight))
    const background = document.createElementNS(svg.namespaceURI!, 'rect')
    background.setAttribute('x', String(frame.x))
    background.setAttribute('y', String(frame.y))
    background.setAttribute('width', String(frame.width))
    background.setAttribute('height', String(frame.height))
    background.setAttribute('fill', 'white')
    const drawn = Array.from(scene.current.children).filter(
      (node) => !ids || ids.has(node.getAttribute('data-shape') ?? ''),
    )
    svg.append(background, ...drawn.map((node) => node.cloneNode(true)))
    return {
      markup: new XMLSerializer().serializeToString(svg),
      pixelWidth: frame.pixelWidth,
      pixelHeight: frame.pixelHeight,
    }
  }

  // what an export shows: the selection when asked for and there is one, else the whole board
  function exportScope(): Shape[] | undefined {
    if (!onlySelected || !selection.size) return
    return pictureScope(current.current.shapes, selection)
  }

  async function copyPicture() {
    const svg = selection.size && boardSvg(pictureScope(current.current.shapes, selection))
    if (!svg) return
    try {
      const canvas = await svgCanvas(svg.markup)
      await api.copyPicture(canvas.toDataURL('image/png'), canvas.width, canvas.height)
    } catch {
      setError(t('errCopyImage'))
    }
  }

  /** The name an export is offered under: the board's file name, else the name the board carries. */
  function exportName() {
    const file = filePath
      ?.split(/[\\/]/)
      .pop()
      ?.replace(/\.[^.]+$/, '')
    return (file || current.current.title || WHITEBOARD_NAME).replace(/[\\/:*?"<>|]/g, '_')
  }

  async function exportVisio() {
    const only = exportScope()
    setPanel(undefined)
    const title = exportName()
    try {
      const drawing = await api.exportVisio(only?.map((shape) => shape.id))
      download(new Blob([drawing], { type: 'application/vnd.ms-visio.drawing' }), `${title}.vsdx`)
    } catch {
      setError(t('errExportVisio'))
    }
  }

  async function exportBoard(format: 'svg' | 'png' | 'pdf') {
    const svg = boardSvg(exportScope())
    if (!svg) return
    setPanel(undefined)
    const { markup, pixelWidth, pixelHeight } = svg
    const title = exportName()
    if (format === 'svg') {
      download(new Blob([markup], { type: 'image/svg+xml' }), `${title}.svg`)
      return
    }
    if (format === 'pdf') {
      try {
        const pdf = await api.exportPdf(markup, pixelWidth, pixelHeight)
        download(new Blob([pdf], { type: 'application/pdf' }), `${title}.pdf`)
      } catch {
        setError(t('errExportPdf'))
      }
      return
    }
    try {
      const canvas = await svgCanvas(markup)
      canvas.toBlob((png) => {
        if (png) download(png, `${title}.png`)
        else setError(t('errExportPng'))
      }, 'image/png')
    } catch (reason) {
      setError(String(reason))
    }
  }

  async function insertBoard(target: InsertTarget) {
    const svg = boardSvg(exportScope())
    if (!svg || inserting.current) return
    setPanel(undefined)
    inserting.current = true
    try {
      const canvas = await svgCanvas(svg.markup)
      await api.insertPicture(target, canvas.toDataURL('image/png'), canvas.width, canvas.height)
    } catch {
      setError(t(target === 'docs' ? 'errInsertDocs' : 'errInsertSlides'))
    } finally {
      inserting.current = false
    }
  }

  function diagramTemplate(kind: 'swimlane' | 'orgchart') {
    const point = worldPoint(center(), camera)
    const step = (id: string, text: string, shape: string, lane?: string) => ({
      id,
      text,
      shape,
      lane,
    })
    const role = (id: string, title: string) => step(id, `${t('tplOrgName')}\n${title}`, 'rounded')
    const chain = (...ids: string[]) => ids.slice(1).map((to, index) => ({ from: ids[index], to }))
    const spec: DiagramSpec =
      kind === 'swimlane'
        ? {
            title: t('tplPoolTitle'),
            lanes: [
              { id: 'customer', label: t('tplLaneCustomer') },
              { id: 'sales', label: t('tplLaneSales') },
              { id: 'warehouse', label: t('tplLaneWarehouse') },
            ],
            nodes: [
              step('order', t('tplFlowOrder'), 'terminator', 'customer'),
              step('review', t('tplFlowReview'), 'process', 'sales'),
              step('stock', t('tplFlowInStock'), 'decision', 'warehouse'),
              step('ship', t('tplFlowShip'), 'process', 'warehouse'),
              step('receive', t('tplFlowReceive'), 'terminator', 'customer'),
            ],
            edges: chain('order', 'review', 'stock', 'ship', 'receive'),
          }
        : {
            layout: 'tree',
            nodes: [
              role('ceo', t('tplOrgCeo')),
              role('eng', t('tplOrgEngineering')),
              role('sales', t('tplOrgSales')),
              role('finance', t('tplOrgFinance')),
              role('dev', t('tplOrgDeveloper')),
              role('design', t('tplOrgDesigner')),
              role('account', t('tplOrgAccountManager')),
              role('books', t('tplOrgAccountant')),
            ],
            edges: [
              ...['eng', 'sales', 'finance'].map((to) => ({ from: 'ceo', to })),
              ...['dev', 'design'].map((to) => ({ from: 'eng', to })),
              { from: 'sales', to: 'account' },
              { from: 'finance', to: 'books' },
            ],
          }
    const items = diagramShapes(spec, { x: point.x - 400, y: point.y - 220 }, () =>
      crypto.randomUUID(),
    )
    commitShapes([...current.current.shapes, ...items])
    setPanel(undefined)
    fit(items)
  }

  function template(kind: 'brainstorm' | 'kanban' | 'retro') {
    const point = worldPoint(center(), camera)
    const names =
      kind === 'kanban'
        ? [t('tplTodo'), t('tplInProgress'), t('tplDone')]
        : kind === 'retro'
          ? [t('tplWentWell'), t('tplImprove'), t('tplNextActions')]
          : [t('tplIdeas'), t('tplQuestions'), t('tplNextSteps')]
    const items: Shape[] = []
    names.forEach((name, index) => {
      const x = point.x - 380 + index * 265
      const y = point.y - 170
      items.push({
        id: crypto.randomUUID(),
        type: 'frame',
        x,
        y,
        width: 245,
        height: 340,
        color: '#ffffff',
        text: name,
      })
      items.push({
        id: crypto.randomUUID(),
        type: 'note',
        x: x + 20,
        y: y + 24,
        width: 160,
        height: 125,
        color: [palette[0], palette[2], palette[3]][index],
        text: '',
      })
    })
    commitShapes([...current.current.shapes, ...items])
    setPanel(undefined)
    fit(items)
  }

  const toolName = (type: string) => {
    const key = tools.find((entry) => entry[0] === type)?.[2]
    return key ? t(key) : type
  }
  const objectName = (shape: Shape) => {
    if ('text' in shape && shape.text) return shape.text
    const def = shapeDef(shape)
    if (def) return t(def.label)
    return shape.type === 'image'
      ? t('objImage')
      : shape.type === 'diamond'
        ? t('shapeDiamond')
        : shape.type === 'lane'
          ? t('objLane')
          : shape.type === 'pool'
            ? t('objPool')
            : toolName(shape.type)
  }
  const list = board.shapes.filter(
    (shape) =>
      (scope !== 'frames' || shape.type === 'frame') &&
      (scope !== 'comments' || shape.type === 'comment') &&
      objectName(shape).toLowerCase().includes(query.trim().toLowerCase()),
  )
  const hasComments = board.shapes.some((shape) => shape.type === 'comment')
  const minimap = bounds(shapes)
  const fullFit = () => {
    setPresent(!present)
    setPanel(undefined)
    fit(
      board.shapes.filter((item) => item.type === 'frame').length
        ? board.shapes.filter((item) => item.type === 'frame')
        : board.shapes,
    )
  }

  const panelTitle: Record<Panel, string> = {
    comments: t('panelComments'),
    find: t('panelFind'),
    map: t('panelMap'),
    timer: t('panelTimer'),
    templates: t('panelTemplates'),
    shapes: t('panelShapes'),
    preferences: t('panelPreferences'),
    export: t('panelExport'),
    arrange: t('panelArrange'),
    style: t('panelStyle'),
    link: t('panelLink'),
    more: t('panelMore'),
    help: t('panelHelp'),
  }
  const allLocked = selected.every((item) => item.locked)
  const linkable = selected.filter((item) => !item.locked)
  // the address the panel opens on: the one of the object the menu was opened on, else the first
  const linked =
    linkable.find((item) => item.link && item.id === linkSource) ??
    linkable.find((item) => item.link)
  // the object the menu was opened on, when it opens an address
  const opens = (selected.find((item) => item.id === menu?.hit) ?? selected[0])?.link
  const layerRows: MenuItem[] = (
    [
      ['front', 'bringToFront', 'Shift+Cmd+]'],
      ['forward', 'bringForward', 'Cmd+]'],
      ['backward', 'sendBackward', 'Cmd+['],
      ['back', 'sendToBack', 'Shift+Cmd+['],
    ] as const
  ).map(([layer, key, shortcut]) => ({
    key,
    icon: layer === 'front' || layer === 'forward' ? 'bringFront' : 'sendBack',
    label: t(key),
    shortcut: chord(shortcut),
    action: () => arrange((items, ids) => reorder(items, ids, layer)),
  }))
  const pasteRow: MenuItem = {
    key: 'paste',
    icon: 'paste',
    label: t('menuPaste'),
    shortcut: chord('Cmd+V'),
    disabled: !elsewhere && !clipboard.current.length,
    action: () => pasteCopied(menu?.world),
  }
  const menuSections: MenuItem[][] = selected.length
    ? [
        [
          {
            key: 'cut',
            icon: 'cut',
            label: t('menuCut'),
            shortcut: chord('Cmd+X'),
            disabled: allLocked,
            action: () => copySelection(true),
          },
          {
            key: 'copy',
            icon: 'copy',
            label: t('menuCopy'),
            shortcut: chord('Cmd+C'),
            action: () => copySelection(),
          },
          {
            key: 'copyImage',
            icon: 'image',
            label: t('menuCopyImage'),
            shortcut: chord('Shift+Cmd+C'),
            action: () => void copyPicture(),
          },
          pasteRow,
          {
            key: 'copyStyle',
            icon: 'style',
            label: t('menuCopyStyle'),
            shortcut: chord('Alt+Cmd+C'),
            // the object under the pointer, which a selection of several need not begin with
            action: () =>
              setLook(lookOf(selected.find((item) => item.id === menu?.hit) ?? selected[0])),
          },
          {
            key: 'pasteStyle',
            icon: 'style',
            label: t('menuPasteStyle'),
            shortcut: chord('Alt+Cmd+V'),
            disabled: !look || allLocked,
            action: pasteLook,
          },
          {
            key: 'duplicate',
            icon: 'copy',
            label: t('menuDuplicate'),
            shortcut: chord('Cmd+D'),
            action: () => duplicate(copyScope()),
          },
        ],
        selected.length === 1 && textOf(selected[0]) !== undefined && !selected[0].locked
          ? [
              {
                key: 'edit',
                icon: 'text',
                label: t('menuEditText'),
                shortcut: 'Enter',
                action: () => startEdit(selected[0]),
              },
            ]
          : [],
        layerRows,
        [
          {
            key: 'group',
            icon: 'group',
            label: t('group'),
            shortcut: chord('Cmd+G'),
            disabled: selection.size < 2,
            action: () => arrange((items, ids) => group(items, ids, crypto.randomUUID())),
          },
          {
            key: 'ungroup',
            icon: 'group',
            label: t('ungroup'),
            shortcut: chord('Shift+Cmd+G'),
            disabled: !selected.some((item) => item.group),
            action: () => arrange(ungroup),
          },
          {
            key: 'link',
            icon: 'link',
            label: panelTitle.link,
            disabled: allLocked,
            action: () => {
              setLinkSource(menu?.hit)
              setLinkAsked((asked) => asked + 1)
              setPanel('link')
            },
          },
          ...(opens
            ? [
                {
                  key: 'openLink',
                  icon: 'link' as const,
                  label: t('linkOpen'),
                  action: () => api.openLink(opens),
                },
              ]
            : []),
          {
            key: 'lock',
            icon: allLocked ? 'unlock' : 'lock',
            label: allLocked ? t('unlock') : t('lock'),
            shortcut: chord('Shift+Cmd+L'),
            action: toggleLock,
          },
        ],
        [
          {
            key: 'delete',
            icon: 'trash',
            label: t('menuDelete'),
            shortcut: IS_MAC_PLATFORM ? '\u232b' : 'Del',
            disabled: allLocked,
            action: removeSelection,
          },
        ],
      ]
    : [
        [pasteRow],
        [
          {
            key: 'selectAll',
            icon: 'selectAll',
            label: t('menuSelectAll'),
            shortcut: chord('Cmd+A'),
            disabled: !board.shapes.length,
            action: () => setSelection(new Set(current.current.shapes.map((item) => item.id))),
          },
          {
            key: 'fit',
            icon: 'frame',
            label: t('fitScreen'),
            shortcut: '0',
            disabled: !board.shapes.length,
            action: () => fit(),
          },
        ],
      ]
  const findToolButton = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.icon-button[data-tool-key]')
    for (const el of items) {
      if (el.dataset.toolKey === key) return el
    }
    return null
  }, [])

  const findScopeButton = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.find-scope[data-scope-key]')
    for (const el of items) {
      if (el.dataset.scopeKey === key) return el
    }
    return null
  }, [])

  const railActiveKey = RAIL_TOOL_KEYS.has(tool) ? tool : 'shapes'
  useSpringActiveGlide({
    containerRef: toolRailRef,
    indicatorRef: toolIndicatorRef,
    activeKey: !present ? railActiveKey : null,
    findElement: findToolButton,
    axis: 'y',
    preset: 'ribbon',
    glidingClass: 'is-tool-gliding',
  })

  useSpringHoverTrack({
    containerRef: toolRailRef,
    indicatorRef: toolHoverRef,
    itemSelector: '.icon-button[data-tool-key]',
    skipSelector: '[aria-pressed="true"], [data-tool-active="true"]',
    axis: 'y',
    preset: 'treeHover',
  })

  useSpringActiveGlide({
    containerRef: findScopesRef,
    indicatorRef: findScopeIndicatorRef,
    activeKey: activePopover === 'find' ? scope : null,
    findElement: findScopeButton,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })

  const showSelectionBar = Boolean(selectedBox && !editing && !preview && !present)
  const hasArrowSelected = showSelectionBar && selected.some((item) => item.type === 'arrow')
  const activeRouteKey = hasArrowSelected
    ? ((['straight', 'elbow', 'curved'] as const).find((route) =>
        selected.every((item) => item.type !== 'arrow' || (item.route ?? 'straight') === route),
      ) ?? null)
    : null

  useSpringActiveGlide({
    containerRef: routeTrackRef,
    indicatorRef: routeIndicatorRef,
    activeKey: activeRouteKey,
    findElement: findToolButton,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })

  // Bidirectional presence lifecycles for popovers, docked inspector drawer, floating bar,
  // context menu, timer badge, presentation exit button, drop hint, and status banners.
  const popoverPresence = usePresence(activePopover !== undefined)
  const lastPopoverRef = useRef<Panel | undefined>(undefined)
  if (activePopover) lastPopoverRef.current = activePopover
  const renderedPopover =
    activePopover ?? (popoverPresence.present ? lastPopoverRef.current : undefined)
  const popoverListing = renderedPopover === 'find' || renderedPopover === 'comments'
  const popoverHeading = !renderedPopover
    ? ''
    : popoverListing
      ? t(renderedPopover === 'comments' ? 'panelComments' : 'panelFind')
      : panelTitle[renderedPopover]

  const inspectorPresence = usePresence(inspectorOpen, 200)
  const lastInspectorRef = useRef<Panel | undefined>(undefined)
  if (activeInspector) lastInspectorRef.current = activeInspector
  const renderedInspector =
    activeInspector ?? (inspectorPresence.present ? lastInspectorRef.current : undefined)

  const lastLineJumpOnRef = useRef<'top' | 'horizontal' | 'vertical'>('top')
  if (board.lineJumps) lastLineJumpOnRef.current = board.lineJumps.on ?? 'top'
  const lastAngleRef = useRef(0)
  if (angled) lastAngleRef.current = Math.round(turnOf(angled) * 10) / 10

  const timerBadgePresence = usePresence(timerEnd !== undefined)
  const lastTimerTextRef = useRef('0:00')
  if (timerEnd !== undefined) {
    lastTimerTextRef.current = `${Math.floor(remaining / 60)}:${String(remaining % 60).padStart(2, '0')}`
  }

  const exitPresentPresence = usePresence(present)

  const menuOpen = Boolean(menu && !present)
  const menuPresence = usePresence(menuOpen)
  const lastMenuRef = useRef<{ at: Point; sections: MenuItem[][] } | undefined>(undefined)
  if (menuOpen && menu) {
    lastMenuRef.current = { at: menu.at, sections: menuSections }
  }
  const renderedMenu =
    menuOpen && menu
      ? { at: menu.at, sections: menuSections }
      : menuPresence.present
        ? lastMenuRef.current
        : undefined

  const selectionBarPresence = usePresence(showSelectionBar)
  const currentBarPos =
    showSelectionBar && selectedBox
      ? barPlace(
          {
            left: selectedBox.x * camera.zoom + camera.x,
            top: selectedBox.y * camera.zoom + camera.y,
            bottom: (selectedBox.y + selectedBox.height) * camera.zoom + camera.y,
          },
          barSize,
          {
            width: surface.current?.clientWidth ?? 900,
            height: surface.current?.clientHeight ?? 700,
          },
        )
      : undefined
  const prevBarRef = useRef<{
    open: boolean
    camera: Camera
    pos: { left: number; top: number; placement: 'below' | 'above' }
    hasArrow: boolean
    arrowRoute: 'straight' | 'elbow' | 'curved' | undefined
    hasPool: boolean
    canRemoveLane: boolean
    canStyle: boolean
    allLocked: boolean
  }>({
    open: false,
    camera,
    pos: { left: 60, top: 64, placement: 'below' },
    hasArrow: false,
    arrowRoute: undefined,
    hasPool: false,
    canRemoveLane: false,
    canStyle: false,
    allLocked: false,
  })
  const sameCamera =
    prevBarRef.current.camera.x === camera.x &&
    prevBarRef.current.camera.y === camera.y &&
    prevBarRef.current.camera.zoom === camera.zoom
  const barGliding = showSelectionBar && prevBarRef.current.open && sameCamera
  const barPos = currentBarPos ?? prevBarRef.current.pos
  const currentArrowRoute = (['straight', 'elbow', 'curved'] as const).find(
    (route) =>
      hasArrowSelected &&
      selected.every((item) => item.type !== 'arrow' || (item.route ?? 'straight') === route),
  )
  const barMeta = showSelectionBar
    ? {
        hasArrow: hasArrowSelected,
        arrowRoute: currentArrowRoute,
        hasPool: Boolean(pool),
        canRemoveLane: Boolean(pool && poolLanes(shapes, pool).length >= 2),
        canStyle: styleable(selected),
        allLocked,
      }
    : prevBarRef.current
  useEffect(() => {
    prevBarRef.current = {
      open: showSelectionBar,
      camera,
      pos: barPos,
      hasArrow: barMeta.hasArrow,
      arrowRoute: barMeta.arrowRoute,
      hasPool: barMeta.hasPool,
      canRemoveLane: barMeta.canRemoveLane,
      canStyle: barMeta.canStyle,
      allLocked: barMeta.allLocked,
    }
  })

  const dropPresence = usePresence(dragging)

  const activeBanner = error
    ? { kind: 'error' as const, text: error }
    : importNotes.length > 0
      ? {
          kind: 'notice' as const,
          text: t('visioSimplified', {
            details: importNotes
              .map((note) => t(VISIO_NOTE[note.kind], { n: note.count }))
              .join(t('visioNoteSeparator')),
          }),
        }
      : undefined
  const bannerPresence = usePresence(Boolean(activeBanner))
  const lastBannerRef = useRef<{ kind: 'error' | 'notice'; text: string } | undefined>(undefined)
  if (activeBanner) lastBannerRef.current = activeBanner
  const renderedBanner =
    activeBanner ?? (bannerPresence.present ? lastBannerRef.current : undefined)

  return (
    <main
      className={`whiteboard${present ? ' presenting' : ''}${inspectorOpen ? ' inspector-open' : ''}`}
    >
      <ExternalReloadToast reloadedAt={externalReloadedAt} lang={lang} />
      <div className="whiteboard-body">
        <div className="whiteboard-main">
          <header className="board-header" aria-hidden={present || undefined} inert={present}>
            <div className="header-actions">
              <label
                className={`autosave-toggle${autoSave ? ' on' : ''}`}
                data-tip={t('autoSaveTip')}
              >
                <input
                  type="checkbox"
                  role="switch"
                  checked={autoSave}
                  onChange={(event) => setAutoSave(event.target.checked)}
                />
                <span className="autosave-knob" />
                <span className="autosave-text">{t('autoSave')}</span>
              </label>

              <Button
                icon="download"
                label={panelTitle.export}
                opens="export"
                action={() => togglePanel('export')}
                pressed={panel === 'export'}
              />
              <Button
                icon="more"
                label={panelTitle.more}
                opens="more"
                action={() => togglePanel('more')}
                pressed={panel === 'more'}
              />
              {/* the bar spells the save state out only when it needs acting on (a failed autosave),
              beside the button that fixes it; the everyday wordings are announced, not drawn,
              as in Docs, Sheets and Slides */}
              <span
                className={`save-state${dirty && autoSaveFailed ? ' failed' : ''}`}
                role="status"
              >
                {dirty
                  ? t(autoSaveFailed ? 'statusAutoSaveFailed' : 'statusUnsaved')
                  : hasSaved
                    ? t('statusSaved')
                    : t('statusNotSaved')}
              </span>
              <button className="primary" onClick={() => void save()}>
                <Icon name="save" />
                {t('save')}
              </button>
            </div>
          </header>
          <div
            className={`workspace grid-${grid}${dragging ? ' dragging' : ''}`}
            style={{
              backgroundSize: `${24 * camera.zoom}px ${24 * camera.zoom}px`,
              backgroundPosition: `${camera.x}px ${camera.y}px`,
            }}
            onDragOver={(event) => {
              if (event.dataTransfer.types.includes('Files')) {
                event.preventDefault()
                setDragging(true)
              }
            }}
            onDragLeave={(event) => {
              if (
                !(event.relatedTarget instanceof Node) ||
                !event.currentTarget.contains(event.relatedTarget)
              )
                setDragging(false)
            }}
            onDrop={(event) => {
              event.preventDefault()
              setDragging(false)
              const point = worldPoint(screenPoint(event.clientX, event.clientY), camera)
              // one after another, so they land in the order they were dropped
              void Array.from(event.dataTransfer.files).reduce(
                (done, file, index) =>
                  done.then(() =>
                    insertFile(file, { x: point.x + 24 * index, y: point.y + 24 * index }),
                  ),
                Promise.resolve(),
              )
            }}
          >
            <svg
              className={`canvas cursor-${space ? 'hand' : tool}`}
              ref={surface}
              tabIndex={0}
              aria-label={t('canvasLabel')}
              onPointerDown={pointerStart}
              onPointerMove={pointerMove}
              onPointerUp={(event) => pointerEnd(event)}
              onPointerCancel={(event) => pointerEnd(event, true)}
              onLostPointerCapture={(event) => pointerEnd(event, true)}
              onContextMenu={openMenu}
            >
              <g transform={`translate(${camera.x} ${camera.y}) scale(${camera.zoom})`}>
                <g ref={scene}>
                  {shapes.map((shape) => (
                    <ShapeView
                      key={shape.id}
                      shape={shape}
                      editing={editing?.target === shape.id}
                      jumps={jumps.get(shape.id)}
                    />
                  ))}
                </g>
                {!present &&
                  selected.map((item) =>
                    item.type === 'arrow' ? (
                      <polyline
                        className="selection-line"
                        key={item.id}
                        points={item.points.map((p) => `${item.x + p.x},${item.y + p.y}`).join(' ')}
                      />
                    ) : (
                      <rect
                        className="selection-box"
                        key={item.id}
                        transform={turned(item)}
                        x={item.x - 3 / camera.zoom}
                        y={item.y - 3 / camera.zoom}
                        width={item.width + 6 / camera.zoom}
                        height={item.height + 6 / camera.zoom}
                      />
                    ),
                  )}
                {connectHover &&
                  (() => {
                    const target = shapes.find((item) => item.id === connectHover)
                    return (
                      target && (
                        <rect
                          className="connect-target"
                          transform={turned(target)}
                          x={target.x - 6 / camera.zoom}
                          y={target.y - 6 / camera.zoom}
                          width={target.width + 12 / camera.zoom}
                          height={target.height + 12 / camera.zoom}
                          rx={6 / camera.zoom}
                        />
                      )
                    )
                  })()}
                {!present &&
                  shapes
                    .filter((item) => item.locked && selection.has(item.id))
                    .map((item) => (
                      <path
                        className="lock-mark"
                        key={`lock-${item.id}`}
                        transform={`${turned(item) ?? ''} translate(${item.x + item.width + 4 / camera.zoom} ${item.y - 18 / camera.zoom}) scale(${0.6 / camera.zoom})`}
                        d="M6 11h12v9H6zm2 0V8a4 4 0 0 1 8 0v3"
                      />
                    ))}
                {shapes
                  .filter((item) => item.link)
                  .map((item) => (
                    <g
                      className="link-mark"
                      key={`link-${item.id}`}
                      data-link={item.id}
                      role="link"
                      aria-label={t('linkOpen')}
                      transform={`${turned(item) ?? ''} translate(${item.x + item.width + 4 / camera.zoom} ${item.y + 2 / camera.zoom}) scale(${0.75 / camera.zoom})`}
                      onClick={() => api.openLink(item.link!)}
                    >
                      <title>{item.link}</title>
                      <circle cx={12} cy={12} r={13} />
                      <path d="M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1m2 3.7a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1" />
                    </g>
                  ))}
                {selected.length === 1 &&
                  selected[0].type === 'arrow' &&
                  !selected[0].locked &&
                  !editing &&
                  !present &&
                  worldEnds(selected[0], shapes).map((point, index) => (
                    <circle
                      key={index}
                      className={`endpoint-handle${
                        (
                          index
                            ? selected[0].type === 'arrow' && selected[0].to
                            : selected[0].type === 'arrow' && selected[0].from
                        )
                          ? ' attached'
                          : ''
                      }`}
                      data-endpoint={index ? 'end' : 'start'}
                      cx={point.x}
                      cy={point.y}
                      r={6 / camera.zoom}
                    />
                  ))}
                {selected.length === 1 &&
                  selected[0].type !== 'arrow' &&
                  !selected[0].locked &&
                  !editing &&
                  !present && (
                    <rect
                      className="resize-handle"
                      data-resize=""
                      transform={turned(selected[0])}
                      x={selected[0].x + selected[0].width - 3 / camera.zoom}
                      y={selected[0].y + selected[0].height - 3 / camera.zoom}
                      width={9 / camera.zoom}
                      height={9 / camera.zoom}
                    />
                  )}
                {turnHandle && !editing && !present && (
                  <g transform={turnHandle.transform}>
                    <line
                      className="rotate-stem"
                      x1={turnHandle.x}
                      y1={turnHandle.y}
                      x2={turnHandle.x}
                      y2={turnHandle.y - 22 / camera.zoom}
                    />
                    <circle
                      className="rotate-handle"
                      data-rotate=""
                      aria-label={t('rotate')}
                      cx={turnHandle.x}
                      cy={turnHandle.y - 22 / camera.zoom}
                      r={5.5 / camera.zoom}
                    />
                  </g>
                )}
                {pool &&
                  !editing &&
                  !present &&
                  poolLanes(shapes, pool).map((lane) => (
                    <rect
                      className="resize-handle"
                      key={`size-${lane.id}`}
                      data-resize=""
                      data-lane={lane.id}
                      x={lane.x + lane.width - 3 / camera.zoom}
                      y={lane.y + lane.height - 3 / camera.zoom}
                      width={9 / camera.zoom}
                      height={9 / camera.zoom}
                    />
                  ))}
                {marquee && <rect className="marquee" {...marquee} />}
                {guides.map((guide, index) => (
                  <line className="guide" key={index} {...guide} />
                ))}
              </g>
            </svg>
            <div className="canvas-top chrome" aria-hidden={present || undefined} inert={present}>
              <div className="panel navigation" role="toolbar" aria-label={t('boardNav')}>
                <Button
                  icon="comments"
                  label={panelTitle.comments}
                  opens="comments"
                  action={() => togglePanel('comments')}
                  pressed={panel === 'comments'}
                />
                <Button
                  icon="timer"
                  label={panelTitle.timer}
                  opens="timer"
                  action={() => togglePanel('timer')}
                  pressed={panel === 'timer'}
                />
                {timerBadgePresence.present && (
                  <button
                    className="timer-badge"
                    data-opens="timer"
                    data-state={timerBadgePresence.dataState}
                    aria-hidden={timerBadgePresence.closing || undefined}
                    onClick={() => togglePanel('timer')}
                  >
                    {lastTimerTextRef.current}
                  </button>
                )}
                <Button icon="present" label={t('presentation')} action={fullFit} />
              </div>
            </div>
            <div className="left-rail chrome" aria-hidden={present || undefined} inert={present}>
              <div
                className="panel tools"
                role="toolbar"
                aria-label={t('drawingTools')}
                ref={toolRailRef}
              >
                <span className="tool-hover-indicator" ref={toolHoverRef} aria-hidden="true" />
                <span className="tool-active-indicator" ref={toolIndicatorRef} aria-hidden="true" />
                {tools.map(([key, shortcut, name]) => (
                  <Button
                    key={key}
                    toolKey={key}
                    toolActive={tool === key}
                    icon={key}
                    label={`${t(name)} (${shortcut})`}
                    tip={t(name)}
                    kbd={shortcut}
                    place="right"
                    action={() => chooseTool(key)}
                    pressed={tool === key}
                  />
                ))}
                <span className="divider" />
                <Button
                  icon="templates"
                  label={panelTitle.templates}
                  place="right"
                  opens="templates"
                  action={() => togglePanel('templates')}
                  pressed={panel === 'templates'}
                />
                <Button
                  toolKey="shapes"
                  toolActive={!RAIL_TOOL_KEYS.has(tool)}
                  icon="shapes"
                  label={panelTitle.shapes}
                  place="right"
                  opens="shapes"
                  action={() => togglePanel('shapes')}
                  pressed={panel === 'shapes'}
                />
                <Button
                  icon="image"
                  label={t('addImage')}
                  place="right"
                  action={() => importInput.current?.click()}
                />
              </div>
              <div className="panel history-tools" role="toolbar" aria-label={t('historyTools')}>
                <Button
                  icon="undo"
                  label={t('undo')}
                  place="right"
                  action={() => undoRedo(false)}
                  disabled={!undo.current.length}
                />
                <Button
                  icon="redo"
                  label={t('redo')}
                  place="right"
                  action={() => undoRedo(true)}
                  disabled={!redo.current.length}
                />
              </div>
            </div>
            <div
              className="canvas-bottom chrome"
              aria-hidden={present || undefined}
              inert={present}
            >
              <span className="tool-hint">
                {tool === 'select'
                  ? t('hintSelect')
                  : tool === 'hand'
                    ? t('hintHand')
                    : t('hintDraw')}
              </span>
              <div className="panel bottom-tools">
                <div className="view-tools" role="toolbar" aria-label={t('boardNav')}>
                  {/* the grid is part of how the board is viewed (where Miro and Freeform keep it):
                  one button at the bar's outer end, and everything about the grid, its look and
                  snapping to it, in the panel it opens */}
                  <Button
                    icon="grid"
                    label={panelTitle.preferences}
                    opens="preferences"
                    action={() => togglePanel('preferences')}
                    pressed={panel === 'preferences'}
                  />
                  <Button
                    icon="jumps"
                    label={t('showLineJumps')}
                    pressed={jumpsShown}
                    action={toggleJumps}
                  />
                  <span className="divider" />
                  <Button
                    icon="search"
                    label={panelTitle.find}
                    opens="find"
                    action={() => togglePanel('find')}
                    pressed={panel === 'find'}
                  />
                  <Button
                    icon="map"
                    label={panelTitle.map}
                    opens="map"
                    action={() => togglePanel('map')}
                    pressed={panel === 'map'}
                  />
                </div>
                <span className="divider" />
                <div className="zoom-tools" role="toolbar" aria-label={t('zoom')}>
                  <Button icon="fit" label={t('fitScreen')} action={() => fit()} />
                  <span className="divider" />
                  <Button icon="minus" label={t('zoomOut')} action={() => stepZoom(-1)} />
                  <button
                    type="button"
                    className="zoom-label"
                    data-tip={t('resetZoom')}
                    onClick={() => setCamera((last) => zoomAt(last, center(), 1))}
                  >
                    {Math.round(camera.zoom * 100)}%
                  </button>
                  <Button icon="plus" label={t('zoomIn')} action={() => stepZoom(1)} />
                  <span className="divider" />
                  <Button
                    icon="help"
                    label={panelTitle.help}
                    opens="help"
                    action={() => togglePanel('help')}
                    pressed={panel === 'help'}
                  />
                </div>
              </div>
            </div>
            {exitPresentPresence.present && (
              <button
                className="primary exit-presentation ui-motion-pop ui-motion-pop--up"
                data-state={exitPresentPresence.dataState}
                aria-hidden={exitPresentPresence.closing || undefined}
                onClick={() => setPresent(false)}
              >
                {t('exitPresentation')}
              </button>
            )}
            {editor && (
              <textarea
                className={`text-editor ${editor.type === 'arrow' || editor.type === 'lane' ? 'label-editor' : 'in-place'}`}
                autoFocus
                maxLength={editor.type === 'arrow' ? 200 : 20000}
                aria-label={t('editObjectText')}
                style={
                  editor.type === 'arrow'
                    ? (() => {
                        const at = midpoint(editor.points, editor.labelAt)
                        const width = Math.max(120, 170 * camera.zoom)
                        // a size the label carries is kept as is, so the words do not move
                        const size = editor.fontSize
                          ? editor.fontSize * camera.zoom
                          : Math.max(12, 14 * camera.zoom)
                        const lines = arrowLabelLines(
                          editor.label ?? '',
                          editor.fontSize ?? 14,
                          editor.bold,
                          editor.nowrap,
                        )
                        const height = Math.max(34, 34 * camera.zoom, lines * size * 1.35 + 18)
                        return {
                          left: (editor.x + at.x) * camera.zoom + camera.x - width / 2,
                          top: (editor.y + at.y) * camera.zoom + camera.y - height / 2,
                          width,
                          height,
                          fontSize: size,
                        }
                      })()
                    : editor.type === 'lane'
                      ? laneEditorBox(editor, camera)
                      : (() => {
                          const at = editorBox(editor, textOf(editor) ?? '')
                          const zoom = camera.zoom
                          return {
                            left: (editor.x + at.x) * zoom + camera.x,
                            top: (editor.y + at.y) * zoom + camera.y,
                            width: at.width * zoom,
                            height: at.height * zoom,
                            padding: `${at.top * zoom}px ${at.right * zoom}px 0 ${at.left * zoom}px`,
                            fontSize: at.size * zoom,
                            fontFamily,
                            fontWeight: at.bold ? 600 : undefined,
                            fontStyle: at.italic ? 'italic' : undefined,
                            textAlign: at.align,
                            color: at.color,
                            ...(turnOf(editor)
                              ? {
                                  transform: `rotate(${turnOf(editor)}deg)`,
                                  transformOrigin: `${(editor.width / 2 - at.x) * zoom}px ${(editor.height / 2 - at.y) * zoom}px`,
                                }
                              : {}),
                          }
                        })()
                }
                value={textOf(editor) ?? ''}
                onChange={(event) =>
                  update({
                    ...current.current,
                    shapes: current.current.shapes.map((item) =>
                      item.id === editor.id ? withText(item, event.target.value) : item,
                    ),
                  })
                }
                onBlur={() => stopEdit()}
                onKeyDown={(event) => {
                  if (event.key === 'Escape') {
                    event.stopPropagation()
                    stopEdit(true)
                  }
                  if ((event.metaKey || event.ctrlKey) && event.key === 'Enter') stopEdit()
                }}
              />
            )}
            {selectionBarPresence.present && (
              <div
                className={`selection-tools-anchor${barGliding ? ' is-gliding' : ''}`}
                style={{ transform: `translate3d(${barPos.left}px, ${barPos.top}px, 0)` }}
              >
                <div
                  className="panel selection-tools chrome ui-motion-pop"
                  data-state={selectionBarPresence.dataState}
                  data-placement={barPos.placement}
                  aria-hidden={selectionBarPresence.closing || undefined}
                  role="toolbar"
                  aria-label={t('selectionTools')}
                  ref={selectionBar}
                >
                  {palette.map((color) => (
                    <button
                      className="color-chip"
                      key={color}
                      style={{ backgroundColor: color }}
                      title={color}
                      aria-label={color}
                      onClick={() =>
                        commitShapes(
                          current.current.shapes.map((item) =>
                            selection.has(item.id) && !item.locked ? withColor(item, color) : item,
                          ),
                        )
                      }
                    />
                  ))}
                  {barMeta.hasArrow && (
                    <div className="route-seg" ref={routeTrackRef}>
                      <span
                        className="route-seg-indicator"
                        ref={routeIndicatorRef}
                        aria-hidden="true"
                      />
                      {(['straight', 'elbow', 'curved'] as const).map((route) => (
                        <Button
                          key={route}
                          toolKey={route}
                          icon={route}
                          label={t(ROUTE_LABELS[route])}
                          pressed={barMeta.arrowRoute === route}
                          action={() => setRoute(route)}
                        />
                      ))}
                    </div>
                  )}
                  {barMeta.hasPool && (
                    <>
                      <Button
                        icon="laneAdd"
                        label={t('laneAdd')}
                        action={() => changeLanes(true)}
                      />
                      <Button
                        icon="laneRemove"
                        label={t('laneRemove')}
                        action={() => changeLanes(false)}
                        disabled={!barMeta.canRemoveLane}
                      />
                    </>
                  )}
                  <Button
                    icon="style"
                    label={panelTitle.style}
                    opens="style"
                    action={() => togglePanel('style')}
                    pressed={panel === 'style'}
                    disabled={!barMeta.canStyle}
                  />
                  <Button
                    icon="link"
                    label={panelTitle.link}
                    opens="link"
                    action={() => {
                      setLinkSource(undefined)
                      togglePanel('link')
                    }}
                    pressed={panel === 'link'}
                    disabled={barMeta.allLocked}
                  />
                  <Button
                    icon="arrange"
                    label={panelTitle.arrange}
                    opens="arrange"
                    action={() => togglePanel('arrange')}
                    pressed={panel === 'arrange'}
                  />
                  <Button
                    icon={barMeta.allLocked ? 'unlock' : 'lock'}
                    label={barMeta.allLocked ? t('unlock') : t('lock')}
                    action={toggleLock}
                  />
                  <Button
                    icon="copy"
                    label={t('duplicateSelection')}
                    action={() => duplicate(copyScope())}
                  />
                  <Button icon="trash" label={t('deleteSelection')} action={removeSelection} />
                </div>
              </div>
            )}
            {menuPresence.present && renderedMenu && (
              <ContextMenu
                key={`${renderedMenu.at.x},${renderedMenu.at.y}`}
                at={renderedMenu.at}
                sections={renderedMenu.sections}
                label={t('menuLabel')}
                close={closeMenu}
                dataState={menuPresence.dataState}
              />
            )}
            {popoverPresence.present && renderedPopover && (
              <section
                key={renderedPopover}
                className={`panel popup popup-${renderedPopover} ui-motion-pop`}
                data-state={popoverPresence.dataState}
                aria-hidden={popoverPresence.closing || undefined}
                aria-label={popoverHeading}
                ref={popup}
                {...popoverMotionProps(renderedPopover)}
              >
                <div className="panel-heading">
                  <strong>{popoverHeading}</strong>
                </div>
                {/* Find opens on its search box, with the filters under it. Comments is a list first:
                its box searches the comments only and takes no focus. It is there on an empty
                board too, so the panel looks the same before and after the first comment */}
                {popoverListing && (
                  <>
                    <input
                      type="search"
                      autoFocus={renderedPopover === 'find' && !popoverPresence.closing}
                      aria-label={t('search')}
                      value={query}
                      placeholder={t('searchPlaceholder')}
                      onChange={(event) => setQuery(event.target.value)}
                    />
                    {renderedPopover === 'find' && (
                      <div
                        className="find-scopes"
                        role="group"
                        aria-label={t('panelFind')}
                        ref={findScopesRef}
                      >
                        <span
                          className="find-scope-indicator"
                          ref={findScopeIndicatorRef}
                          aria-hidden="true"
                        />
                        {findScopes.map(([key, label]) => (
                          <button
                            className="find-scope"
                            type="button"
                            key={key}
                            data-scope-key={key}
                            aria-pressed={scope === key}
                            onClick={() => setScope(key)}
                          >
                            {t(label)}
                          </button>
                        ))}
                      </div>
                    )}
                  </>
                )}
                {renderedPopover === 'help' &&
                  tools.map(([key, shortcut, name]) => (
                    <button className="panel-row" key={key} onClick={() => chooseTool(key)}>
                      <Icon name={key} />
                      {t(name)}
                      <kbd>{shortcut}</kbd>
                    </button>
                  ))}
                {popoverListing &&
                  (list.length ? (
                    list.slice(0, 150).map((item) => (
                      <button
                        className="panel-row"
                        key={item.id}
                        onClick={() => {
                          fit([item])
                          setSelection(withGroups(current.current.shapes, [item.id]))
                          if (item.type === 'lane') activeLane.current = item.id
                          setPanel(undefined)
                        }}
                      >
                        {objectName(item)}
                      </button>
                    ))
                  ) : (
                    <p>
                      {t(
                        renderedPopover !== 'comments'
                          ? 'noMatches'
                          : hasComments
                            ? 'noCommentMatches'
                            : 'noComments',
                      )}
                    </p>
                  ))}
                {renderedPopover === 'templates' && (
                  <>
                    <button className="panel-row" onClick={() => template('brainstorm')}>
                      {t('tplBrainstorm')}
                    </button>
                    <button className="panel-row" onClick={() => template('kanban')}>
                      {t('tplKanban')}
                    </button>
                    <button className="panel-row" onClick={() => template('retro')}>
                      {t('tplRetro')}
                    </button>
                    <button className="panel-row" onClick={() => diagramTemplate('swimlane')}>
                      {t('tplSwimlane')}
                    </button>
                    <button className="panel-row" onClick={() => diagramTemplate('orgchart')}>
                      {t('tplOrgChart')}
                    </button>
                  </>
                )}
                {renderedPopover === 'shapes' &&
                  SHAPE_SECTIONS.map((section) => (
                    <div key={section.label} role="group" aria-label={t(section.label)}>
                      <h3 className="shape-section">{t(section.label)}</h3>
                      <div className="shape-grid">
                        {section.shapes.map((name) => (
                          <button
                            className="icon-button"
                            type="button"
                            key={name}
                            data-tip={t(LIBRARY[name].label)}
                            aria-label={t(LIBRARY[name].label)}
                            aria-pressed={tool === name}
                            onClick={() => chooseTool(name)}
                          >
                            <ShapeIcon name={name} />
                          </button>
                        ))}
                      </div>
                    </div>
                  ))}
                {renderedPopover === 'timer' && (
                  <>
                    <div className="timer-value">
                      {Math.floor(remaining / 60)}:{String(remaining % 60).padStart(2, '0')}
                    </div>
                    {[1, 5, 10].map((minutes) => (
                      <button
                        className="panel-row"
                        key={minutes}
                        onClick={() => setTimerEnd(Date.now() + minutes * 60000)}
                      >
                        {t('timerMinutes', { n: minutes })}
                      </button>
                    ))}
                    <button
                      className="panel-row"
                      onClick={() => {
                        setTimerEnd(undefined)
                        setRemaining(0)
                      }}
                    >
                      {t('reset')}
                    </button>
                  </>
                )}
                {renderedPopover === 'preferences' && (
                  <>
                    <label className="setting-row">
                      {t('grid')}
                      <select
                        value={grid}
                        onChange={(event) => setGrid(event.target.value as Grid)}
                      >
                        <option value="dots">{t('gridDots')}</option>
                        <option value="lines">{t('gridLines')}</option>
                        <option value="none">{t('gridNone')}</option>
                      </select>
                    </label>
                    <label className="setting-row">
                      {t('snapToGrid')}
                      <input
                        type="checkbox"
                        checked={snap}
                        onChange={(event) => setSnap(event.target.checked)}
                      />
                    </label>
                    {/* the board's own line jumps, kept with the board: every line follows them */}
                    <label className="setting-row">
                      {t('lineJumps')}
                      <select
                        value={board.lineJumps?.style ?? 'none'}
                        onChange={(event) => {
                          const style = event.target.value
                          setLineJumps(
                            style === 'none'
                              ? undefined
                              : {
                                  ...board.lineJumps,
                                  style: style as JumpStyle,
                                  hidden: undefined,
                                },
                          )
                        }}
                      >
                        <option value="none">{t('jumpNone')}</option>
                        {(Object.keys(JUMP_GLYPHS) as JumpStyle[]).map((style) => (
                          <option key={style} value={style}>
                            {JUMP_GLYPHS[style]}
                          </option>
                        ))}
                      </select>
                    </label>
                    <div
                      className={`ui-motion-collapse${board.lineJumps ? ' is-open' : ''}`}
                      data-open={board.lineJumps ? 'true' : 'false'}
                      aria-hidden={!board.lineJumps || undefined}
                      inert={!board.lineJumps}
                    >
                      <div className="ui-motion-collapse-inner">
                        <label className="setting-row">
                          {t('lineJumpsOn')}
                          <select
                            value={board.lineJumps?.on ?? lastLineJumpOnRef.current}
                            onChange={(event) => {
                              if (!board.lineJumps) return
                              const on = event.target.value
                              const { on: _on, ...rest } = board.lineJumps
                              setLineJumps(
                                on === 'top'
                                  ? rest
                                  : { ...rest, on: on as 'horizontal' | 'vertical' },
                              )
                            }}
                          >
                            <option value="top">{t('jumpOnTop')}</option>
                            <option value="horizontal">{t('jumpOnHorizontal')}</option>
                            <option value="vertical">{t('jumpOnVertical')}</option>
                          </select>
                        </label>
                      </div>
                    </div>
                  </>
                )}
                {renderedPopover === 'export' && (
                  <>
                    <label className="setting-row">
                      {t('exportSelected')}
                      <input
                        type="checkbox"
                        checked={onlySelected && selection.size > 0}
                        disabled={!selection.size}
                        onChange={(event) => setOnlySelected(event.target.checked)}
                      />
                    </label>
                    <button className="panel-row" onClick={() => void exportBoard('png')}>
                      {t('exportPng')}
                    </button>
                    <button className="panel-row" onClick={() => void exportBoard('svg')}>
                      {t('exportSvg')}
                    </button>
                    <button className="panel-row" onClick={() => void exportBoard('pdf')}>
                      {t('exportPdf')}
                    </button>
                    <button className="panel-row" onClick={() => void exportVisio()}>
                      {t('exportVisio')}
                    </button>
                    {initial.insertTargets && (
                      <>
                        <button className="panel-row" onClick={() => void insertBoard('docs')}>
                          {t('insertDocs')}
                        </button>
                        <button className="panel-row" onClick={() => void insertBoard('slides')}>
                          {t('insertSlides')}
                        </button>
                      </>
                    )}
                  </>
                )}
                {renderedPopover === 'more' && (
                  <>
                    <button
                      className="panel-row"
                      onClick={() => {
                        setPanel(undefined)
                        void save(true)
                      }}
                    >
                      {t('saveAs')}
                    </button>
                    <button
                      className="panel-row"
                      onClick={() => {
                        setPanel(undefined)
                        diagramInput.current?.click()
                      }}
                    >
                      {t('importDiagram')}
                    </button>
                  </>
                )}
              </section>
            )}
            {dropPresence.present && (
              <div
                className="drop-hint"
                data-state={dropPresence.dataState}
                aria-hidden={dropPresence.closing || undefined}
              >
                <span className="drop-hint-card">{t('dropImages')}</span>
              </div>
            )}
            {bannerPresence.present && renderedBanner && (
              <div
                className={`panel error-banner ui-motion-toast ui-motion-toast--center${renderedBanner.kind === 'notice' ? ' notice' : ''}`}
                data-state={bannerPresence.dataState}
                aria-hidden={bannerPresence.closing || undefined}
                role={renderedBanner.kind === 'error' ? 'alert' : 'status'}
              >
                {renderedBanner.text}
                <Button
                  icon="close"
                  label={t('dismiss')}
                  action={() =>
                    renderedBanner.kind === 'error' ? setError('') : setImportNotes([])
                  }
                />
              </div>
            )}
          </div>
        </div>
        <aside
          className={`inspector-drawer ui-motion-drawer${inspectorOpen ? ' is-open' : ''}`}
          data-open={inspectorOpen ? 'true' : 'false'}
          aria-hidden={!inspectorOpen || undefined}
          inert={!inspectorOpen}
        >
          <div className="ui-motion-drawer-inner inspector-drawer-inner">
            {renderedInspector && (
              <section
                className={`inspector-pane popup popup-${renderedInspector}`}
                aria-label={panelTitle[renderedInspector]}
              >
                <div className="panel-heading inspector-heading">
                  <strong>{panelTitle[renderedInspector]}</strong>
                  <Button icon="close" label={t('closePanel')} action={() => setPanel(undefined)} />
                </div>
                <div className="inspector-content" key={renderedInspector}>
                  {renderedInspector === 'map' && (
                    <svg
                      className="mini-map"
                      viewBox={`${minimap.x - 32} ${minimap.y - 32} ${minimap.width + 64} ${minimap.height + 64}`}
                      onClick={(event) => {
                        const matrix = event.currentTarget.getScreenCTM()
                        if (!matrix) return
                        const point = new DOMPoint(event.clientX, event.clientY).matrixTransform(
                          matrix.inverse(),
                        )
                        const middle = center()
                        setCamera({
                          ...camera,
                          x: middle.x - point.x * camera.zoom,
                          y: middle.y - point.y * camera.zoom,
                        })
                      }}
                    >
                      {shapes.map((item) => (
                        <rect
                          key={item.id}
                          transform={turned(item)}
                          x={item.x}
                          y={item.y}
                          width={item.width}
                          height={item.height}
                          fill={item.color}
                          stroke="var(--board-select)"
                          vectorEffect="non-scaling-stroke"
                        />
                      ))}
                      <rect
                        x={-camera.x / camera.zoom}
                        y={-camera.y / camera.zoom}
                        width={(surface.current?.clientWidth ?? 1) / camera.zoom}
                        height={(surface.current?.clientHeight ?? 1) / camera.zoom}
                        className="selection-box"
                      />
                    </svg>
                  )}
                  {renderedInspector === 'style' && (
                    <StylePanel
                      shapes={selected}
                      colors={palette}
                      apply={(patch) => arrange((items, ids) => restyle(items, ids, patch))}
                    />
                  )}
                  {renderedInspector === 'link' && (
                    <LinkPanel
                      key={linkAsked}
                      subject={`${linkable.map((item) => item.id).join(' ')}|${linked?.id ?? ''}`}
                      link={linked?.link}
                      mixed={linkable.some((item) => item.link !== linked?.link)}
                      apply={(link) => arrange((items, ids) => withLink(items, ids, link))}
                      open={api.openLink}
                    />
                  )}
                  {renderedInspector === 'arrange' && (
                    <>
                      <div className="arrange-grid" role="group" aria-label={t('alignHeading')}>
                        {(
                          [
                            ['left', 'alignLeft'],
                            ['center', 'alignCenter'],
                            ['right', 'alignRight'],
                            ['top', 'alignTop'],
                            ['middle', 'alignMiddle'],
                            ['bottom', 'alignBottom'],
                          ] as const
                        ).map(([edge, icon]) => (
                          <Button
                            key={edge}
                            icon={icon}
                            label={t(icon)}
                            disabled={selection.size < 2}
                            action={() => arrange((items, ids) => align(items, ids, edge as Align))}
                          />
                        ))}
                        <Button
                          icon="distributeH"
                          label={t('distributeH')}
                          disabled={selection.size < 3}
                          action={() =>
                            arrange((items, ids) => distribute(items, ids, 'horizontal'))
                          }
                        />
                        <Button
                          icon="distributeV"
                          label={t('distributeV')}
                          disabled={selection.size < 3}
                          action={() => arrange((items, ids) => distribute(items, ids, 'vertical'))}
                        />
                        <Button
                          icon="rotateLeft"
                          label={t('rotateLeft')}
                          disabled={!turnable(selected)}
                          action={() => turn(-90)}
                          keys="Shift+Alt+Left"
                        />
                        <Button
                          icon="rotateRight"
                          label={t('rotateRight')}
                          disabled={!turnable(selected)}
                          action={() => turn(90)}
                          keys="Shift+Alt+Right"
                        />
                      </div>
                      <div
                        className={`ui-motion-collapse${angled ? ' is-open' : ''}`}
                        data-open={angled ? 'true' : 'false'}
                        aria-hidden={!angled || undefined}
                        inert={!angled}
                      >
                        <div className="ui-motion-collapse-inner">
                          <label className="setting-row">
                            {t('rotation')}
                            <input
                              className="angle-field"
                              type="number"
                              min={-360}
                              max={360}
                              value={
                                angled ? Math.round(turnOf(angled) * 10) / 10 : lastAngleRef.current
                              }
                              onChange={(event) => {
                                const angle = Number(event.target.value)
                                if (event.target.value.trim() === '' || !(Math.abs(angle) <= 360))
                                  return
                                arrange((items, ids) =>
                                  items.map((item) =>
                                    ids.has(item.id) && !item.locked ? withTurn(item, angle) : item,
                                  ),
                                )
                              }}
                            />
                          </label>
                        </div>
                      </div>
                      {(
                        [
                          ['front', 'bringToFront', 'Shift+Cmd+]'],
                          ['forward', 'bringForward', 'Cmd+]'],
                          ['backward', 'sendBackward', 'Cmd+['],
                          ['back', 'sendToBack', 'Shift+Cmd+['],
                        ] as const
                      ).map(([layer, key, shortcut]) => (
                        <button
                          className="panel-row"
                          key={layer}
                          disabled={!selection.size}
                          onClick={() => arrange((items, ids) => reorder(items, ids, layer))}
                        >
                          <Icon
                            name={
                              layer === 'front' || layer === 'forward' ? 'bringFront' : 'sendBack'
                            }
                          />
                          {t(key)}
                          <kbd>{chord(shortcut)}</kbd>
                        </button>
                      ))}
                      <button
                        className="panel-row"
                        disabled={selection.size < 2}
                        onClick={() =>
                          arrange((items, ids) => group(items, ids, crypto.randomUUID()))
                        }
                      >
                        <Icon name="group" />
                        {t('group')}
                        <kbd>{chord('Cmd+G')}</kbd>
                      </button>
                      <button
                        className="panel-row"
                        disabled={!selected.some((item) => item.group)}
                        onClick={() => arrange(ungroup)}
                      >
                        <Icon name="group" />
                        {t('ungroup')}
                        <kbd>{chord('Shift+Cmd+G')}</kbd>
                      </button>
                      <button className="panel-row" disabled={!selection.size} onClick={toggleLock}>
                        <Icon name={selected.every((item) => item.locked) ? 'unlock' : 'lock'} />
                        {selected.every((item) => item.locked) ? t('unlock') : t('lock')}
                        <kbd>{chord('Shift+Cmd+L')}</kbd>
                      </button>
                      {(
                        [
                          [undefined, 'relayout', 'relayout'],
                          ['down', 'relayoutDown', 'relayout'],
                          ['right', 'relayoutRight', 'relayoutRight'],
                        ] as const
                      ).map(([direction, key, icon]) => (
                        <button
                          className="panel-row"
                          key={key}
                          disabled={!board.shapes.some((s) => s.type === 'arrow' && s.from && s.to)}
                          onClick={() => tidy(direction)}
                        >
                          <Icon name={icon} />
                          {t(key)}
                        </button>
                      ))}
                    </>
                  )}
                </div>
              </section>
            )}
          </div>
        </aside>
      </div>
      <input
        type="file"
        hidden
        ref={diagramInput}
        accept={DIAGRAM_ACCEPT}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0]
          if (file) void insertFile(file)
          event.currentTarget.value = ''
        }}
      />
      <input
        type="file"
        hidden
        ref={importInput}
        accept="image/png,image/jpeg,image/gif,image/webp"
        onChange={(event) => {
          const file = event.currentTarget.files?.[0]
          if (file) void insertImage(file)
          event.currentTarget.value = ''
        }}
      />
    </main>
  )
}
