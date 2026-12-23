/**
 * Real-time Canvas 2D physics and rendering engine for the wiki link graph (v4).
 *
 * Design highlights:
 * - Zero permanent document labels in the unselected global overview (clean
 *   topic islands + enlarged 36px bold outer-edge cluster pills); manual deep
 *   zoom (>= 185%) progressively reveals nearby core node labels.
 * - Hover spotlighting in unselected mode: dims unrelated nodes/pills, draws
 *   curved/straight incident links to neighbors, highlights the hovered node,
 *   and emits live screen coordinates for the high-contrast DOM hover card.
 * - Scope spotlighting when a topic group or folder is expanded in the sidebar,
 *   and clickable outer-edge cluster pills on the canvas.
 * - Style E selection view: thick purple mutual links, thin red/blue one-way
 *   links with mid-line open chevrons, flowing direction dots (6 s auto-stop),
 *   camera fly-in, and anti-occlusion local spring yield.
 * - Zero idle CPU and typed-array pre-allocation throughout.
 */
import { computeRelatedness, type AnalyzedGraph } from './graph-analysis'
import {
  compileGraphTheme,
  fillFromTheme,
  rgbaFromHex,
  type CompiledGraphTheme,
} from './graph-colors'

export interface RelatedNodeEntry {
  readonly index: number
  readonly score: number
  /** 0 = indirect, 1 = outbound, 2 = inbound, 3 = mutual */
  readonly dir: number
}

export interface GraphSelectionSnapshot {
  readonly focus: number
  readonly direct: readonly RelatedNodeEntry[]
  readonly indirect: readonly RelatedNodeEntry[]
  readonly touchedCommunities: number
}

export interface GraphHoverPosition {
  readonly index: number
  readonly x: number
  readonly y: number
  readonly radius: number
}

export type GraphScope =
  | { readonly kind: 'none' }
  | { readonly kind: 'group'; readonly group: number }
  | { readonly kind: 'folder'; readonly folderKey: string }

export interface GraphEngineCallbacks {
  readonly onSelectionChange: (snapshot: GraphSelectionSnapshot | null) => void
  readonly onHoverChange: (nodeIndex: number) => void
  readonly onHoverPosition: (pos: GraphHoverPosition | null) => void
  readonly onZoomChange: (pct: number) => void
  readonly onOpenNode: (path: string) => void
  readonly onClusterPillClick: (commIndex: number) => void
  readonly onClearScope: () => void
}

const FONT_STACK =
  '"Plus Jakarta Sans","Inter","Noto Sans SC",-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif'
const MONO_STACK = '"Cascadia Mono","Cascadia Code",ui-monospace,SFMono-Regular,monospace'
const F_LAB = `500 12.5px ${FONT_STACK}`
const F_LAB_ZOOM = `500 11.5px ${FONT_STACK}`
const F_FOCUS = `650 13.5px ${FONT_STACK}`
const F_GRP = `700 15.5px ${FONT_STACK}`
const F_GRPN = `600 12.5px ${MONO_STACK}`

const ALPHA_MIN = 0.005
const ALPHA_DECAY = 1 - Math.pow(ALPHA_MIN, 1 / 240)
const CAM_DUR_MS = 420
const FLOW_DUR_MS = 6000
const DOUBLE_CLICK_MS = 320
const DEEP_ZOOM_LABEL_RATIO = 1.85
const PILL_HEIGHT = 36
const PILL_GAP = 24
const LMAX = 64
const LPMAX = 64 * 120
const DASH: readonly number[] = [3, 2.5]
const NODASH: readonly number[] = []
const LABEL_DIRS: readonly (readonly [number, number])[] = [
  [0, 1],
  [0, -1],
  [1, 0],
  [-1, 0],
  [1, 1],
  [-1, 1],
  [1, -1],
  [-1, -1],
]

interface PillBox {
  x: number
  y: number
  w: number
  h: number
}

function easeInOutCubic(t: number): number {
  return t < 0.5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2
}

function truncateText(s: string, maxLen: number): string {
  return s.length > maxLen ? `${s.slice(0, maxLen - 1)}\u2026` : s
}

function quadPoint(
  x0: number,
  y0: number,
  qx: number,
  qy: number,
  x1: number,
  y1: number,
  t: number,
  out: Float32Array,
): void {
  const u = 1 - t
  out[0] = u * u * x0 + 2 * u * t * qx + t * t * x1
  out[1] = u * u * y0 + 2 * u * t * qy + t * t * y1
}

function ctrlOf(
  x0: number,
  y0: number,
  x1: number,
  y1: number,
  bend: number,
  out: Float32Array,
): void {
  const dx = x1 - x0
  const dy = y1 - y0
  out[0] = (x0 + x1) / 2 - dy * bend * 0.5
  out[1] = (y0 + y1) / 2 + dx * bend * 0.5
}

export class GraphEngine {
  private readonly canvas: HTMLCanvasElement
  private readonly ctx: CanvasRenderingContext2D | null
  private readonly model: AnalyzedGraph
  private readonly callbacks: GraphEngineCallbacks
  private readonly startFocus: number
  private theme: CompiledGraphTheme

  private width = 960
  private height = 720
  private dpr = 1
  private baseK = 1
  private pctShown = -1
  private legendW = 228
  private legendH = 210
  private legendVisible = false

  // Physics & animation typed arrays
  private readonly x: Float32Array
  private readonly y: Float32Array
  private readonly vx: Float32Array
  private readonly vy: Float32Array
  private readonly fx: Float32Array
  private readonly fy: Float32Array
  private readonly ox: Float32Array
  private readonly oy: Float32Array
  private readonly ovx: Float32Array
  private readonly ovy: Float32Array
  private readonly oxt: Float32Array
  private readonly oyt: Float32Array
  private readonly tc: Float32Array
  private readonly tt: Float32Array
  private readonly s: Float32Array
  private readonly dir: Uint8Array
  private readonly bend: Float32Array
  private readonly emp: Float32Array
  private readonly empt: Float32Array
  private readonly sx: Float32Array
  private readonly sy: Float32Array
  private readonly match: Uint8Array
  private readonly mark: Uint8Array
  private readonly pxBuf: Float32Array
  private readonly pyBuf: Float32Array
  private readonly tsx: Float32Array
  private readonly tsy: Float32Array

  // Per-edge & per-community constants
  private readonly linkDist: Float32Array
  private readonly linkStr: Float32Array
  private readonly linkBias: Float32Array
  private readonly str: Float32Array
  private readonly gcx: Float32Array
  private readonly gcy: Float32Array
  private readonly pillBoxes: PillBox[]
  private readonly commLit: Uint8Array

  // Barnes-Hut quadtree pre-allocated storage
  private readonly qcap: number
  private readonly qx0: Float32Array
  private readonly qy0: Float32Array
  private readonly qs: Float32Array
  private readonly qw: Float32Array
  private readonly qv: Float32Array
  private readonly qcx: Float32Array
  private readonly qcy: Float32Array
  private readonly qchild: Int32Array
  private readonly qbody: Int32Array
  private readonly qpar: Int32Array
  private readonly bnext: Int32Array
  private readonly qstack: Int32Array
  private qn = 0

  // Hull pre-allocated storage
  private readonly hx: Float32Array
  private readonly hi: Int32Array
  private readonly hull: Int32Array
  private readonly hiv: Int32Array[]
  private hn = 0

  // Label placement pre-allocated storage
  private readonly ln = new Int32Array(LMAX)
  private readonly ldx = new Float32Array(LMAX)
  private readonly ldy = new Float32Array(LMAX)
  private readonly lw = new Float32Array(LMAX)
  private readonly lh = new Float32Array(LMAX)
  private readonly lkind = new Uint8Array(LMAX)
  private readonly llead = new Uint8Array(LMAX)
  private readonly lax = new Float32Array(LMAX)
  private readonly lay = new Float32Array(LMAX)
  private readonly ltxt: string[] = new Array<string>(LMAX).fill('')
  private lcount = 0
  private readonly box = new Float32Array(256 * 4)
  private bc = 0
  private readonly linePts = new Float32Array(LPMAX * 2)
  private lpc = 0
  private readonly widthCache = new Map<string, number>()

  // Scratch vectors (zero per-frame allocation)
  private readonly tmp2 = new Float32Array(2)
  private readonly ctrl = new Float32Array(2)
  private readonly p0 = new Float32Array(2)
  private readonly p1 = new Float32Array(2)
  private readonly fitBuf = { cx: 0, cy: 0, k: 1 }

  // Camera state
  private readonly cam = { cx: 0, cy: 0, k: 1 }
  private readonly camFrom = { cx: 0, cy: 0, k: 1 }
  private readonly camTo = { cx: 0, cy: 0, k: 1 }
  private camT0 = -1

  // Interaction & loop state
  private dlist: Int32Array = new Int32Array(0)
  private focus = -1
  private hover = -1
  private hoverFrom: '' | 'canvas' | 'row' = ''
  private hoverPill = -1
  private scope: GraphScope = { kind: 'none' }
  private filterQ = ''
  private selP = 0
  private selPT = 0
  private hovDim = 0
  private hovDimT = 0
  private alpha = 1
  private alphaTarget = 0
  private ticksPerFrame = 1
  private openFrames = 0
  private opening = true
  private flyPending = false
  private flowOn = true
  private flowUntil = 0
  private selTime = 0
  private labelsDirty = true
  private userCamera = false
  private dragging = -1
  private raf = 0
  private lastNow = -1
  private disposed = false
  private seed = 7

  private down: { pill: number; i: number; x: number; y: number; moved: boolean } | null = null
  private lastClick = { i: -1, t: 0 }

  private readonly onPointerDownBound: (e: PointerEvent) => void
  private readonly onPointerMoveBound: (e: PointerEvent) => void
  private readonly onPointerUpBound: (e: PointerEvent) => void
  private readonly onPointerLeaveBound: () => void
  private readonly onWheelBound: (e: WheelEvent) => void
  private readonly onVisibilityBound: () => void
  private readonly frameBound: (now: number) => void

  constructor(
    canvas: HTMLCanvasElement,
    model: AnalyzedGraph,
    options: {
      width: number
      height: number
      dark: boolean
      initialFocusPath: string | null
      flowOn?: boolean
    },
    callbacks: GraphEngineCallbacks,
  ) {
    this.canvas = canvas
    this.ctx = canvas.getContext('2d')
    this.model = model
    this.callbacks = callbacks
    this.theme = compileGraphTheme(options.dark)
    this.flowOn = options.flowOn ?? true

    const n = model.n
    const m = model.m
    const numComms = Math.max(1, model.communities.length)

    this.x = new Float32Array(n)
    this.y = new Float32Array(n)
    this.vx = new Float32Array(n)
    this.vy = new Float32Array(n)
    this.fx = new Float32Array(n).fill(NaN)
    this.fy = new Float32Array(n).fill(NaN)
    this.ox = new Float32Array(n)
    this.oy = new Float32Array(n)
    this.ovx = new Float32Array(n)
    this.ovy = new Float32Array(n)
    this.oxt = new Float32Array(n)
    this.oyt = new Float32Array(n)
    this.tc = new Float32Array(n)
    this.tt = new Float32Array(n)
    this.s = new Float32Array(n)
    this.dir = new Uint8Array(n)
    this.bend = new Float32Array(n)
    this.emp = new Float32Array(n)
    this.empt = new Float32Array(n)
    this.sx = new Float32Array(n)
    this.sy = new Float32Array(n)
    this.match = new Uint8Array(n).fill(1)
    this.mark = new Uint8Array(n)
    this.pxBuf = new Float32Array(n)
    this.pyBuf = new Float32Array(n)
    this.tsx = new Float32Array(n)
    this.tsy = new Float32Array(n)

    this.linkDist = new Float32Array(m)
    this.linkStr = new Float32Array(m)
    this.linkBias = new Float32Array(m)
    for (let k = 0; k < m; k++) {
      const sIdx = model.ls[k]!
      const tIdx = model.lt[k]!
      const same = model.comm[sIdx] === model.comm[tIdx]
      this.linkDist[k] = same ? 28 : 96
      this.linkStr[k] = same ? 0.52 : 0.026
      const denom = model.deg[sIdx]! + model.deg[tIdx]! || 1
      this.linkBias[k] = model.deg[sIdx]! / denom
    }

    this.str = new Float32Array(n)
    for (let i = 0; i < n; i++) this.str[i] = -40 - model.hdeg[i]! * 3.8

    // Spacious constellation so enlarged 36px outer-edge cluster pills breathe cleanly
    this.gcx = new Float32Array(numComms)
    this.gcy = new Float32Array(numComms)
    if (numComms === 1) {
      this.gcx[0] = 0
      this.gcy[0] = 0
    } else {
      const rx = numComms <= 2 ? 220 : 332
      const ry = numComms <= 2 ? 0 : 248
      for (let c = 0; c < numComms; c++) {
        const a = (c / numComms) * Math.PI * 2 - Math.PI / 2
        this.gcx[c] = Math.cos(a) * rx
        this.gcy[c] = Math.sin(a) * ry
      }
    }

    this.pillBoxes = Array.from({ length: numComms }, () => ({
      x: 0,
      y: 0,
      w: 0,
      h: PILL_HEIGHT,
    }))
    this.commLit = new Uint8Array(numComms)

    for (let i = 0; i < n; i++) {
      const a = this.rnd() * Math.PI * 2
      const d = 4 + this.rnd() * 16
      const c = model.comm[i]!
      this.x[i] = this.gcx[c]! + Math.cos(a) * d
      this.y[i] = this.gcy[c]! + Math.sin(a) * d
    }

    // Barnes-Hut quadtree
    this.qcap = Math.max(64, n * 8 + 64)
    this.qx0 = new Float32Array(this.qcap)
    this.qy0 = new Float32Array(this.qcap)
    this.qs = new Float32Array(this.qcap)
    this.qw = new Float32Array(this.qcap)
    this.qv = new Float32Array(this.qcap)
    this.qcx = new Float32Array(this.qcap)
    this.qcy = new Float32Array(this.qcap)
    this.qchild = new Int32Array(this.qcap * 4)
    this.qbody = new Int32Array(this.qcap)
    this.qpar = new Int32Array(this.qcap)
    this.bnext = new Int32Array(n)
    this.qstack = new Int32Array(this.qcap)

    // Hull buffers
    const maxHullPts = Math.max(8, n * 8)
    this.hx = new Float32Array(maxHullPts * 2)
    this.hi = new Int32Array(maxHullPts)
    this.hull = new Int32Array(maxHullPts + 2)
    this.hiv = model.communities.map((c) => this.hi.subarray(0, c.size * 8))

    this.onPointerDownBound = (e) => this.handlePointerDown(e)
    this.onPointerMoveBound = (e) => this.handlePointerMove(e)
    this.onPointerUpBound = (e) => this.handlePointerUp(e)
    this.onPointerLeaveBound = () => {
      if (!this.down) {
        if (this.hoverPill >= 0) {
          this.hoverPill = -1
          this.request()
        }
        this.setHover(-1, '')
      }
    }
    this.onWheelBound = (e) => this.handleWheel(e)
    this.onVisibilityBound = () => {
      if (document.hidden) this.stopRaf()
      else this.request()
    }
    this.frameBound = (now) => this.frame(now)

    canvas.addEventListener('pointerdown', this.onPointerDownBound)
    canvas.addEventListener('pointermove', this.onPointerMoveBound)
    canvas.addEventListener('pointerup', this.onPointerUpBound)
    canvas.addEventListener('pointerleave', this.onPointerLeaveBound)
    canvas.addEventListener('wheel', this.onWheelBound, { passive: false })
    document.addEventListener('visibilitychange', this.onVisibilityBound)

    const foundFocus =
      options.initialFocusPath !== null
        ? (model.indexByPath.get(options.initialFocusPath) ?? -1)
        : -1
    this.startFocus = foundFocus
    this.flyPending = foundFocus >= 0

    this.resize(options.width, options.height)

    const initSpanX = numComms === 1 ? 260 : 620
    const initSpanY = numComms === 1 ? 220 : 490
    const padX = this.outerPadX()
    const padY = this.outerPadY()
    const startCam = this.fitBox(
      -initSpanX,
      -initSpanY,
      initSpanX,
      initSpanY,
      padX,
      padY,
      Math.max(padX + 80, this.width - padX),
      Math.max(padY + 80, this.height - padY),
      2.4,
    )
    this.cam.cx = startCam.cx
    this.cam.cy = startCam.cy
    this.cam.k = startCam.k
    this.baseK = startCam.k

    if (this.startFocus >= 0) {
      computeRelatedness(this.model, this.startFocus, this.s, this.dir, this.mark)
      const snapshot = this.buildSelectionSnapshot(this.startFocus)
      this.focus = this.startFocus
      this.setTargets()
      this.callbacks.onSelectionChange(snapshot)
      this.focus = -1
      this.dlist = new Int32Array(0)
    } else {
      this.setTargets()
      this.callbacks.onSelectionChange(null)
    }

    this.updatePct()
    this.request()
  }

  public getFocus(): number {
    return this.focus
  }

  public resize(width: number, height: number): void {
    if (width <= 0 || height <= 0) return
    const prevW = this.width
    const prevH = this.height
    this.width = width
    this.height = height
    this.dpr = Math.min(2, window.devicePixelRatio || 1)
    this.canvas.width = Math.round(width * this.dpr)
    this.canvas.height = Math.round(height * this.dpr)
    this.canvas.style.width = `${width}px`
    this.canvas.style.height = `${height}px`

    // Re-fit or proportionally rescale the camera when the window maximizes,
    // restores, or resizes so the graph never stays stuck at a huge zoom level.
    if (!this.opening && this.model.n > 0 && (prevW !== width || prevH !== height)) {
      const oldBaseK = this.baseK || 1
      const all = this.fitAll()
      const newBaseK = all.k || 1
      this.baseK = newBaseK
      if (!this.userCamera) {
        const target = this.focus >= 0 ? this.selectionCamera() : all
        this.cam.cx = target.cx
        this.cam.cy = target.cy
        this.cam.k = target.k
        this.camT0 = -1
      } else {
        const ratio = newBaseK / oldBaseK
        if (Number.isFinite(ratio) && ratio > 0) {
          this.cam.k = Math.min(6, Math.max(0.25, this.cam.k * ratio))
        }
      }
      this.updatePct()
    }

    this.labelsDirty = true
    this.request()
  }

  public setDark(dark: boolean): void {
    if (this.theme.dark === dark) return
    this.theme = compileGraphTheme(dark)
    this.request()
  }

  public setLegendRect(width: number, height: number, visible: boolean): void {
    this.legendW = width
    this.legendH = height
    this.legendVisible = visible
    this.labelsDirty = true
    this.request()
  }

  public setFilter(query: string): void {
    const q = query.trim().toLowerCase()
    if (q === this.filterQ) return
    this.filterQ = q
    const { n, names, folders } = this.model
    for (let i = 0; i < n; i++) {
      this.match[i] =
        !q || names[i]!.toLowerCase().includes(q) || folders[i]!.toLowerCase().includes(q) ? 1 : 0
    }
    this.setTargets()
  }

  public setActiveScope(scope: GraphScope): void {
    this.scope = scope
    this.setTargets()
    if (this.focus < 0 && !this.opening) {
      this.userCamera = false
      const c = this.fitAll()
      this.baseK = c.k
      this.camFly(c.cx, c.cy, c.k, performance.now())
    }
  }

  public setFlowEnabled(on: boolean): void {
    if (this.flowOn === on) return
    this.flowOn = on
    if (on && this.focus >= 0) {
      this.selTime = performance.now()
      this.flowUntil = this.selTime + FLOW_DUR_MS
    }
    this.request()
  }

  public setHoverFromSidebar(nodeIndex: number): void {
    this.setHover(nodeIndex, nodeIndex >= 0 ? 'row' : '')
  }

  public zoomBy(factor: number): void {
    this.userCamera = true
    const k = Math.min(6, Math.max(0.25, this.cam.k * factor))
    this.camFly(this.cam.cx, this.cam.cy, k, performance.now())
  }

  public fitView(): void {
    this.userCamera = false
    const target = this.focus >= 0 ? this.selectionCamera() : this.fitAll()
    if (this.focus < 0) this.baseK = target.k
    this.camFly(target.cx, target.cy, target.k, performance.now())
  }

  public select(i: number, now = performance.now()): void {
    if (i === this.focus) return
    this.flyPending = false
    this.userCamera = false
    this.focus = i
    this.hoverPill = -1
    this.setHover(-1, '')
    if (i < 0) {
      this.dlist = new Int32Array(0)
      this.s.fill(0)
      this.dir.fill(0)
      this.oxt.fill(0)
      this.oyt.fill(0)
      this.selPT = 0
      const c = this.fitAll()
      this.camFly(c.cx, c.cy, c.k, now)
      this.callbacks.onSelectionChange(null)
    } else {
      computeRelatedness(this.model, i, this.s, this.dir, this.mark)
      const directList: number[] = []
      for (let t = 0; t < this.model.n; t++) {
        if (this.dir[t]) directList.push(t)
      }
      this.dlist = Int32Array.from(directList)
      this.oxt.fill(0)
      this.oyt.fill(0)
      this.computeBends()
      let c = this.selectionCamera()
      for (let p = 0; p < 2; p++) {
        this.computeYield(c.k, 30)
        this.computeBends()
        c = this.selectionCamera()
      }
      this.computeYield(c.k, 20)
      this.selPT = 1
      this.selTime = now
      this.flowUntil = now + FLOW_DUR_MS
      this.camFly(c.cx, c.cy, c.k, now)
      this.callbacks.onSelectionChange(this.buildSelectionSnapshot(i))
    }
    this.setTargets()
    this.labelsDirty = true
  }

  public dispose(): void {
    this.disposed = true
    this.stopRaf()
    this.canvas.removeEventListener('pointerdown', this.onPointerDownBound)
    this.canvas.removeEventListener('pointermove', this.onPointerMoveBound)
    this.canvas.removeEventListener('pointerup', this.onPointerUpBound)
    this.canvas.removeEventListener('pointerleave', this.onPointerLeaveBound)
    this.canvas.removeEventListener('wheel', this.onWheelBound)
    document.removeEventListener('visibilitychange', this.onVisibilityBound)
    this.widthCache.clear()
  }

  private rnd(): number {
    this.seed = (this.seed + 0x6d2b79f5) | 0
    let t = Math.imul(this.seed ^ (this.seed >>> 15), 1 | this.seed)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }

  private outerPadX(): number {
    return Math.max(96, Math.min(204, Math.round(this.width * 0.18)))
  }

  private outerPadY(): number {
    return Math.max(82, Math.min(116, Math.round(this.height * 0.14)))
  }

  private inActiveScope(i: number): boolean {
    if (this.scope.kind === 'group') return this.model.comm[i] === this.scope.group
    if (this.scope.kind === 'folder') return this.model.folderKeys[i] === this.scope.folderKey
    return true
  }

  private buildSelectionSnapshot(f: number): GraphSelectionSnapshot {
    const direct: RelatedNodeEntry[] = []
    const indirect: RelatedNodeEntry[] = []
    const touched = new Set<number>()
    for (let t = 0; t < this.model.n; t++) {
      if (t === f) continue
      const score = this.s[t]!
      if (score <= 0) continue
      const d = this.dir[t]!
      if (d) {
        direct.push({ index: t, score, dir: d })
        touched.add(this.model.comm[t]!)
      } else {
        indirect.push({ index: t, score, dir: 0 })
      }
    }
    direct.sort((a, b) => b.score - a.score || a.index - b.index)
    indirect.sort((a, b) => b.score - a.score || a.index - b.index)
    return {
      focus: f,
      direct,
      indirect,
      touchedCommunities: touched.size,
    }
  }

  // ---------- Barnes-Hut quadtree & physics ----------

  private qnew(x0: number, y0: number, s: number, par: number): number {
    const c = this.qn++
    this.qx0[c] = x0
    this.qy0[c] = y0
    this.qs[c] = s
    this.qbody[c] = -1
    this.qpar[c] = par
    const base = c * 4
    this.qchild[base] = -1
    this.qchild[base + 1] = -1
    this.qchild[base + 2] = -1
    this.qchild[base + 3] = -1
    this.qw[c] = 0
    this.qv[c] = 0
    this.qcx[c] = 0
    this.qcy[c] = 0
    return c
  }

  private qinsert(i: number, cStart: number): void {
    let c = cStart
    const xi = this.x[i]!
    const yi = this.y[i]!
    for (;;) {
      const b = this.qbody[c]!
      if (b === -2) {
        const h = this.qs[c]! / 2
        const qx = xi >= this.qx0[c]! + h ? 1 : 0
        const qy = yi >= this.qy0[c]! + h ? 2 : 0
        const q = qx + qy
        const ch = this.qchild[c * 4 + q]!
        if (ch < 0) {
          const n = this.qnew(this.qx0[c]! + (qx ? h : 0), this.qy0[c]! + (qy ? h : 0), h, c)
          this.qchild[c * 4 + q] = n
          this.qbody[n] = i
          this.bnext[i] = -1
          return
        }
        c = ch
        continue
      }
      if (b === -1) {
        this.qbody[c] = i
        this.bnext[i] = -1
        return
      }
      if (this.qs[c]! < 0.01 || this.qn > this.qcap - 8) {
        this.bnext[i] = b
        this.qbody[c] = i
        return
      }
      this.qbody[c] = -2
      let k = b
      while (k >= 0) {
        const nx = this.bnext[k]!
        this.qinsert(k, c)
        k = nx
      }
    }
  }

  private qbuild(): void {
    const n = this.model.n
    let x0 = Infinity
    let y0 = Infinity
    let x1 = -Infinity
    let y1 = -Infinity
    for (let i = 0; i < n; i++) {
      const xi = this.x[i]!
      const yi = this.y[i]!
      if (xi < x0) x0 = xi
      if (xi > x1) x1 = xi
      if (yi < y0) y0 = yi
      if (yi > y1) y1 = yi
    }
    this.qn = 0
    this.qnew(x0 - 1, y0 - 1, Math.max(x1 - x0, y1 - y0) + 2, -1)
    for (let i = 0; i < n; i++) this.qinsert(i, 0)
    for (let c = this.qn - 1; c >= 0; c--) {
      let b = this.qbody[c]!
      if (b >= 0) {
        for (; b >= 0; b = this.bnext[b]!) {
          const w = -this.str[b]!
          this.qw[c]! += w
          this.qv[c]! += this.str[b]!
          this.qcx[c]! += this.x[b]! * w
          this.qcy[c]! += this.y[b]! * w
        }
      }
      if (this.qw[c]! > 0) {
        const p = this.qpar[c]!
        if (p >= 0) {
          this.qw[p]! += this.qw[c]!
          this.qv[p]! += this.qv[c]!
          this.qcx[p]! += this.qcx[c]!
          this.qcy[p]! += this.qcy[c]!
        }
      }
    }
    for (let c = 0; c < this.qn; c++) {
      if (this.qw[c]! > 0) {
        this.qcx[c] = this.qcx[c]! / this.qw[c]!
        this.qcy[c] = this.qcy[c]! / this.qw[c]!
      }
    }
  }

  private charge(a: number): void {
    this.qbuild()
    const n = this.model.n
    const th2 = 0.81
    for (let i = 0; i < n; i++) {
      let sp = 0
      this.qstack[sp++] = 0
      while (sp > 0) {
        const c = this.qstack[--sp]!
        if (this.qw[c] === 0) continue
        const dx = this.qcx[c]! - this.x[i]!
        const dy = this.qcy[c]! - this.y[i]!
        let l = dx * dx + dy * dy
        const b = this.qbody[c]!
        if (b === -2 && (this.qs[c]! * this.qs[c]!) / th2 < l) {
          if (l < 1) l = Math.sqrt(l)
          const v = (this.qv[c]! * a) / (l || 1)
          this.vx[i]! += dx * v
          this.vy[i]! += dy * v
          continue
        }
        if (b === -2) {
          const base = c * 4
          for (let q = 0; q < 4; q++) {
            const ch = this.qchild[base + q]!
            if (ch >= 0) this.qstack[sp++] = ch
          }
          continue
        }
        for (let k = b; k >= 0; k = this.bnext[k]!) {
          if (k === i) continue
          let ex = this.x[k]! - this.x[i]!
          let ey = this.y[k]! - this.y[i]!
          if (ex === 0 && ey === 0) {
            ex = (this.rnd() - 0.5) * 1e-3
            ey = (this.rnd() - 0.5) * 1e-3
          }
          let m2 = ex * ex + ey * ey
          if (m2 < 1) m2 = Math.sqrt(m2)
          const v = (this.str[k]! * a) / (m2 || 1)
          this.vx[i]! += ex * v
          this.vy[i]! += ey * v
        }
      }
    }
  }

  private tick(): void {
    const { n, m, ls, lt, comm, radius } = this.model
    this.alpha += (this.alphaTarget - this.alpha) * ALPHA_DECAY
    const a = this.alpha

    for (let k = 0; k < m; k++) {
      const s = ls[k]!
      const t = lt[k]!
      let dx = this.x[t]! + this.vx[t]! - this.x[s]! - this.vx[s]!
      let dy = this.y[t]! + this.vy[t]! - this.y[s]! - this.vy[s]!
      let l = Math.sqrt(dx * dx + dy * dy) || 1e-3
      l = ((l - this.linkDist[k]!) / l) * a * this.linkStr[k]!
      dx *= l
      dy *= l
      const b = this.linkBias[k]!
      this.vx[t]! -= dx * b
      this.vy[t]! -= dy * b
      this.vx[s]! += dx * (1 - b)
      this.vy[s]! += dy * (1 - b)
    }

    if (n > 1) this.charge(a)

    for (let i = 0; i < n; i++) {
      const c = comm[i]!
      this.vx[i]! += (this.gcx[c]! - this.x[i]!) * 0.25 * a
      this.vy[i]! += (this.gcy[c]! - this.y[i]!) * 0.25 * a
    }

    for (let i = 0; i < n; i++) {
      const xi = this.x[i]! + this.vx[i]!
      const yi = this.y[i]! + this.vy[i]!
      const ri = radius[i]! + 3.6
      for (let j = i + 1; j < n; j++) {
        const rr = ri + radius[j]! + 3.6
        let dx = xi - this.x[j]! - this.vx[j]!
        if (dx > rr || dx < -rr) continue
        let dy = yi - this.y[j]! - this.vy[j]!
        if (dy > rr || dy < -rr) continue
        let l = dx * dx + dy * dy
        if (l >= rr * rr) continue
        l = Math.sqrt(l) || 1e-3
        const push = ((rr - l) / l) * 0.7
        const ri2 = radius[i]! * radius[i]!
        const rj2 = radius[j]! * radius[j]!
        const wi = rj2 / (ri2 + rj2 || 1)
        dx *= push
        dy *= push
        this.vx[i]! += dx * wi
        this.vy[i]! += dy * wi
        this.vx[j]! -= dx * (1 - wi)
        this.vy[j]! -= dy * (1 - wi)
      }
    }

    for (let i = 0; i < n; i++) {
      const fxi = this.fx[i]!
      if (fxi === fxi) {
        this.x[i] = fxi
        this.y[i] = this.fy[i]!
        this.vx[i] = 0
        this.vy[i] = 0
        continue
      }
      this.vx[i] = this.vx[i]! * 0.6
      this.vy[i] = this.vy[i]! * 0.6
      this.x[i]! += this.vx[i]!
      this.y[i]! += this.vy[i]!
    }
  }

  // ---------- Camera ----------

  private camFly(cx: number, cy: number, k: number, now: number): void {
    this.camFrom.cx = this.cam.cx
    this.camFrom.cy = this.cam.cy
    this.camFrom.k = this.cam.k
    this.camTo.cx = cx
    this.camTo.cy = cy
    this.camTo.k = k
    this.camT0 = now
    this.request()
  }

  private fitBox(
    x0: number,
    y0: number,
    x1: number,
    y1: number,
    rx0: number,
    ry0: number,
    rx1: number,
    ry1: number,
    kmax: number,
    out = { cx: 0, cy: 0, k: 1 },
  ): { cx: number; cy: number; k: number } {
    const rw = Math.max(40, rx1 - rx0)
    const rh = Math.max(40, ry1 - ry0)
    const k = Math.min(kmax, rw / Math.max(1, x1 - x0), rh / Math.max(1, y1 - y0))
    out.k = Math.max(0.25, k)
    out.cx = (x0 + x1) / 2 - ((rx0 + rx1) / 2 - this.width / 2) / out.k
    out.cy = (y0 + y1) / 2 - ((ry0 + ry1) / 2 - this.height / 2) / out.k
    return out
  }

  private fitAll(): { cx: number; cy: number; k: number } {
    const { n, radius } = this.model
    if (n === 0) return { cx: 0, cy: 0, k: 1 }
    let x0 = Infinity
    let y0 = Infinity
    let x1 = -Infinity
    let y1 = -Infinity
    for (let i = 0; i < n; i++) {
      const r = radius[i]! + 18
      x0 = Math.min(x0, this.x[i]! - r)
      x1 = Math.max(x1, this.x[i]! + r)
      y0 = Math.min(y0, this.y[i]! - r)
      y1 = Math.max(y1, this.y[i]! + r)
    }
    const padX = this.outerPadX()
    const padY = this.outerPadY()
    return this.fitBox(
      x0,
      y0,
      x1,
      y1,
      padX,
      padY,
      Math.max(padX + 80, this.width - padX),
      Math.max(padY + 80, this.height - padY),
      2.4,
      this.fitBuf,
    )
  }

  private selectionCamera(): { cx: number; cy: number; k: number } {
    const f = this.focus
    const { radius } = this.model
    let x0 = this.x[f]! + this.oxt[f]!
    let x1 = x0
    let y0 = this.y[f]! + this.oyt[f]!
    let y1 = y0
    for (let a = 0; a < this.dlist.length; a++) {
      const j = this.dlist[a]!
      const px = this.x[j]! + this.oxt[j]!
      const py = this.y[j]! + this.oyt[j]!
      const r = radius[j]!
      x0 = Math.min(x0, px - r)
      x1 = Math.max(x1, px + r)
      y0 = Math.min(y0, py - r)
      y1 = Math.max(y1, py + r)
    }
    const pad = 72
    const allK = this.fitAll().k
    const leftMargin =
      this.legendVisible && this.width > 560 ? Math.min(250, this.legendW + 30) : 60
    const c = this.fitBox(
      x0 - pad,
      y0 - pad * 0.7,
      x1 + pad,
      y1 + pad * 0.7,
      leftMargin,
      68,
      Math.max(leftMargin + 80, this.width - 54),
      Math.max(140, this.height - 54),
      2.3,
    )
    if (c.k <= allK) {
      c.k = allK * 1.1
      const fx = this.x[f]! + this.oxt[f]!
      const fy = this.y[f]! + this.oyt[f]!
      c.cx = c.cx + (fx - c.cx) * 0.32
      c.cy = c.cy + (fy - c.cy) * 0.32
    }
    return c
  }

  // ---------- Anti-occlusion yield & fanning ----------

  private computeYield(k: number, iters: number): void {
    if (this.focus < 0) {
      this.oxt.fill(0)
      this.oyt.fill(0)
      return
    }
    const f = this.focus
    const { n, radius } = this.model
    const minFD = 112 / k
    const minDD = 42 / k
    const lane = 13 / k
    const gap = 8 / k
    const px = this.pxBuf
    const py = this.pyBuf

    for (let i = 0; i < n; i++) {
      px[i] = this.x[i]! + this.oxt[i]!
      py[i] = this.y[i]! + this.oyt[i]!
    }

    for (let it = 0; it < iters; it++) {
      for (let a = 0; a < this.dlist.length; a++) {
        const j = this.dlist[a]!
        let dx = px[j]! - px[f]!
        let dy = py[j]! - py[f]!
        let l = Math.hypot(dx, dy)
        const need = minFD + radius[f]! + radius[j]!
        if (l < 1e-3) {
          dx = Math.cos(a)
          dy = Math.sin(a)
          l = 1
        }
        if (l < need) {
          px[j] = px[f]! + (dx / l) * need
          py[j] = py[f]! + (dy / l) * need
        }
        for (let b = a + 1; b < this.dlist.length; b++) {
          const q = this.dlist[b]!
          const ex = px[q]! - px[j]!
          const ey = py[q]! - py[j]!
          const m = Math.hypot(ex, ey) || 1e-3
          const nd = minDD + radius[j]! + radius[q]!
          if (m < nd) {
            const push = (nd - m) / 2 / m
            px[q]! += ex * push
            py[q]! += ey * push
            px[j]! -= ex * push
            py[j]! -= ey * push
          }
        }
      }

      for (let i = 0; i < n; i++) {
        if (i === f || this.dir[i]) continue
        for (let a = -1; a < this.dlist.length; a++) {
          const j = a < 0 ? f : this.dlist[a]!
          const dx = px[i]! - px[j]!
          const dy = py[i]! - py[j]!
          const l = Math.hypot(dx, dy) || 1e-3
          const need = radius[i]! + radius[j]! + gap + (j === f ? 6 / k : 0)
          if (l < need) {
            px[i]! += (dx / l) * (need - l)
            py[i]! += (dy / l) * (need - l)
          }
        }
        for (let a = 0; a < this.dlist.length; a++) {
          const j = this.dlist[a]!
          ctrlOf(px[f]!, py[f]!, px[j]!, py[j]!, this.bend[j]!, this.ctrl)
          let segX = px[f]!
          let segY = py[f]!
          for (let step = 1; step <= 8; step++) {
            quadPoint(
              px[f]!,
              py[f]!,
              this.ctrl[0]!,
              this.ctrl[1]!,
              px[j]!,
              py[j]!,
              step / 8,
              this.tmp2,
            )
            const qx = this.tmp2[0]!
            const qy = this.tmp2[1]!
            const sx = qx - segX
            const sy = qy - segY
            const l2 = sx * sx + sy * sy || 1e-6
            let u = ((px[i]! - segX) * sx + (py[i]! - segY) * sy) / l2
            if (u < 0) u = 0
            else if (u > 1) u = 1
            const cx = segX + sx * u
            const cy = segY + sy * u
            let dx = px[i]! - cx
            let dy = py[i]! - cy
            let l = Math.hypot(dx, dy)
            const need = lane + radius[i]!
            if (l < need) {
              if (l < 1e-3) {
                dx = -sy
                dy = sx
                l = Math.sqrt(l2)
              }
              px[i]! += (dx / l) * (need - l)
              py[i]! += (dy / l) * (need - l)
            }
            segX = qx
            segY = qy
          }
        }
      }
    }

    for (let i = 0; i < n; i++) {
      this.oxt[i] = px[i]! - this.x[i]!
      this.oyt[i] = py[i]! - this.y[i]!
    }
  }

  private computeBends(): void {
    if (this.focus < 0) return
    const f = this.focus
    const ang = (i: number): number =>
      Math.atan2(
        this.y[i]! + this.oyt[i]! - this.y[f]! - this.oyt[f]!,
        this.x[i]! + this.oxt[i]! - this.x[f]! - this.oxt[f]!,
      )
    const ord = Array.from(this.dlist).sort((a, b) => ang(a) - ang(b))
    this.bend.fill(0)
    let cluster: number[] = []
    const flush = (): void => {
      const len = cluster.length
      for (let idx = 0; idx < len; idx++) {
        this.bend[cluster[idx]!] = len > 1 ? ((idx - (len - 1) / 2) / (len - 1)) * 0.34 : 0
      }
      cluster = []
    }
    for (const nodeIdx of ord) {
      if (cluster.length > 0 && ang(nodeIdx) - ang(cluster[cluster.length - 1]!) > 0.16) {
        flush()
      }
      cluster.push(nodeIdx)
    }
    flush()
  }

  // ---------- Color targets & hover ----------

  private adjacent(a: number, b: number): boolean {
    const { ost, ol, ist, il } = this.model
    for (let k = ost[a]!; k < ost[a + 1]!; k++) if (ol[k] === b) return true
    for (let k = ist[a]!; k < ist[a + 1]!; k++) if (il[k] === b) return true
    return false
  }

  private setTargets(): void {
    const { n, core } = this.model
    const f = this.focus
    const hov = this.hover
    const hoverSpot = f < 0 && hov >= 0
    const scoped = f < 0 && !hoverSpot && this.scope.kind !== 'none'
    const hasFilter = this.filterQ.length > 0

    for (let i = 0; i < n; i++) {
      let t: number
      if (f >= 0) {
        t = i === f ? 1 : this.s[i]! > 0 ? 0.08 + 0.92 * Math.pow(this.s[i]!, 0.6) : 0.08
      } else if (hoverSpot) {
        t = i === hov ? 1 : this.adjacent(hov, i) ? Math.max(0.78, core[i]!) : 0.14
      } else if (scoped) {
        t = this.inActiveScope(i) ? Math.max(0.55, core[i]!) : 0.18
      } else {
        t = core[i]!
      }
      if (hasFilter && !this.match[i]) t *= 0.16
      this.tt[i] = t
      this.empt[i] = i === hov && this.dir[i] ? 1 : 0
    }
    this.hovDimT = f >= 0 && hov >= 0 && this.dir[hov] ? 1 : 0
    this.request()
  }

  private setHover(i: number, from: '' | 'canvas' | 'row'): void {
    if (i === this.hover && from === this.hoverFrom) return
    this.hover = i
    this.hoverFrom = from
    this.setTargets()
    this.callbacks.onHoverChange(i)
    this.emitHoverPosition()
  }

  private emitHoverPosition(): void {
    if (this.hover < 0 || (this.focus >= 0 && this.hover === this.focus)) {
      this.callbacks.onHoverPosition(null)
      return
    }
    const i = this.hover
    this.callbacks.onHoverPosition({
      index: i,
      x: this.sx[i]!,
      y: this.sy[i]!,
      radius: Math.max(4, this.model.radius[i]! * this.cam.k),
    })
  }

  // ---------- Enlarged bold outer-edge cluster pills ----------

  private textWidth(font: string, s: string): number {
    const key = `${font}|${s}`
    let w = this.widthCache.get(key)
    if (w === undefined) {
      if (this.ctx) {
        this.ctx.font = font
        w = this.ctx.measureText(s).width
      } else {
        w = s.length * 8
      }
      this.widthCache.set(key, w)
    }
    return w
  }

  private computeClusterPills(sxArr: Float32Array, syArr: Float32Array, k: number): void {
    const { n, comm, radius, communities } = this.model
    const numComms = communities.length
    if (n === 0 || numComms === 0) return

    let gx = 0
    let gy = 0
    for (let i = 0; i < n; i++) {
      gx += sxArr[i]!
      gy += syArr[i]!
    }
    gx /= n
    gy /= n

    // First pass: compute every bubble's hull bounding box and full-width pill size
    const hulls: Array<{
      cx: number
      cy: number
      minX: number
      maxX: number
      minY: number
      maxY: number
      pw: number
      ph: number
      cnt: number
    }> = []

    for (let c = 0; c < numComms; c++) {
      let cx = 0
      let cy = 0
      let cnt = 0
      let minX = Infinity
      let maxX = -Infinity
      let minY = Infinity
      let maxY = -Infinity
      for (let i = 0; i < n; i++) {
        if (comm[i] !== c) continue
        const r = (radius[i]! + 15) * k
        const xi = sxArr[i]!
        const yi = syArr[i]!
        cx += xi
        cy += yi
        cnt++
        if (xi - r < minX) minX = xi - r
        if (xi + r > maxX) maxX = xi + r
        if (yi - r < minY) minY = yi - r
        if (yi + r > maxY) maxY = yi + r
      }
      if (cnt === 0) {
        hulls.push({
          cx: 0,
          cy: 0,
          minX: 0,
          maxX: 0,
          minY: 0,
          maxY: 0,
          pw: 0,
          ph: PILL_HEIGHT,
          cnt: 0,
        })
        this.pillBoxes[c]!.w = 0
        continue
      }
      cx /= cnt
      cy /= cnt
      const title = communities[c]!.name
      const cntStr = String(communities[c]!.size)
      const wName = this.textWidth(F_GRP, title)
      const wCnt = this.textWidth(F_GRPN, cntStr)
      const pw = Math.ceil(14 + 10 + 9 + wName + 9 + wCnt + 14)
      hulls.push({ cx, cy, minX, maxX, minY, maxY, pw, ph: PILL_HEIGHT, cnt })
    }

    const overlaps = (
      ax0: number,
      ay0: number,
      ax1: number,
      ay1: number,
      bx0: number,
      by0: number,
      bx1: number,
      by1: number,
    ): boolean => !(ax1 <= bx0 || ax0 >= bx1 || ay1 <= by0 || ay0 >= by1)

    const placed: PillBox[] = []
    const gap = PILL_GAP
    const edgePad = 12
    const topSafe = 54
    const botSafe = this.height - 54

    // Second pass: place each pill cleanly outside its bubble with generous standoff,
    // never overlapping any bubble hull or another cluster pill.
    for (let c = 0; c < numComms; c++) {
      const h = hulls[c]!
      const box = this.pillBoxes[c]!
      if (h.cnt === 0) continue
      const { cx, cy, minX, maxX, minY, maxY, pw, ph } = h
      const dx = cx - gx
      const dy = cy - gy
      const ang = Math.atan2(dy, dx)

      const preferTop = numComms === 1 || (ang > -2.25 && ang < -0.9)
      const preferBot = numComms > 1 && ang > 0.9 && ang < 2.25
      const preferRight = numComms > 1 && !preferTop && !preferBot && dx >= 0
      const preferLeft = numComms > 1 && !preferTop && !preferBot && dx < 0

      const sideY = dy < 0 ? minY + (cy - minY) * 0.3 - ph / 2 : maxY - (maxY - cy) * 0.3 - ph / 2

      const cands: Array<{ x: number; y: number; bias: number }> = [
        // Outward sides (left/right)
        { x: maxX + gap, y: sideY, bias: preferRight ? 0 : 18 },
        { x: minX - pw - gap, y: sideY, bias: preferLeft ? 0 : 18 },
        { x: maxX + gap, y: cy - ph / 2, bias: preferRight ? 2 : 20 },
        { x: minX - pw - gap, y: cy - ph / 2, bias: preferLeft ? 2 : 20 },
        // Above bubble (centered, left-aligned, right-aligned)
        { x: cx - pw / 2, y: minY - ph - gap, bias: preferTop ? 0 : dy < 0 ? 5 : 22 },
        {
          x: Math.max(edgePad, Math.min(this.width - pw - edgePad, minX)),
          y: minY - ph - gap,
          bias: preferTop ? 3 : dy < 0 ? 7 : 25,
        },
        {
          x: Math.max(edgePad, Math.min(this.width - pw - edgePad, maxX - pw)),
          y: minY - ph - gap,
          bias: preferTop ? 3 : dy < 0 ? 7 : 25,
        },
        // Below bubble (centered, left-aligned, right-aligned)
        { x: cx - pw / 2, y: maxY + gap, bias: preferBot ? 0 : dy >= 0 ? 5 : 22 },
        {
          x: Math.max(edgePad, Math.min(this.width - pw - edgePad, minX)),
          y: maxY + gap,
          bias: preferBot ? 3 : dy >= 0 ? 7 : 25,
        },
        {
          x: Math.max(edgePad, Math.min(this.width - pw - edgePad, maxX - pw)),
          y: maxY + gap,
          bias: preferBot ? 3 : dy >= 0 ? 7 : 25,
        },
      ]

      let bestScore = Infinity
      let bestX = cx - pw / 2
      let bestY = minY - ph - gap

      for (const cand of cands) {
        const x0 = cand.x
        const y0 = cand.y
        const x1 = x0 + pw
        const y1 = y0 + ph
        let score = cand.bias

        // Hard penalty for touching or overlapping ANY cluster bubble
        for (let o = 0; o < numComms; o++) {
          const oh = hulls[o]!
          if (oh.cnt === 0) continue
          const margin = o === c ? 10 : 6
          if (
            overlaps(
              x0,
              y0,
              x1,
              y1,
              oh.minX - margin,
              oh.minY - margin,
              oh.maxX + margin,
              oh.maxY + margin,
            )
          ) {
            score += 50_000
          }
        }

        // Hard penalty for overlapping already-placed cluster pills
        for (const p of placed) {
          if (overlaps(x0, y0, x1, y1, p.x - 8, p.y - 8, p.x + p.w + 8, p.y + p.h + 8)) {
            score += 50_000
          }
        }

        if (this.focus < 0) {
          // Keep full title visible inside the viewport without pushing it onto a bubble
          if (x0 < edgePad) score += 40_000 + (edgePad - x0) * 50
          if (x1 > this.width - edgePad) score += 40_000 + (x1 - (this.width - edgePad)) * 50
          if (y0 < 12) score += 40_000 + (12 - y0) * 50
          if (y1 > this.height - 12) score += 40_000 + (y1 - (this.height - 12)) * 50

          // Keep clear of floating HUD pills (search, legend, zoom) with high priority
          if (overlaps(x0, y0, x1, y1, 0, 0, 236, topSafe)) score += 60_000
          if (
            overlaps(
              x0,
              y0,
              x1,
              y1,
              0,
              botSafe - 4,
              this.legendVisible ? this.legendW + 28 : 112,
              this.height,
            )
          ) {
            score += 60_000
          }
          if (overlaps(x0, y0, x1, y1, this.width - 236, botSafe - 4, this.width, this.height)) {
            score += 60_000
          }
        }

        if (score < bestScore) {
          bestScore = score
          bestX = x0
          bestY = y0
        }
      }

      box.x = bestX
      box.y = bestY
      box.w = pw
      box.h = ph
      placed.push({ x: bestX, y: bestY, w: pw, h: ph })
    }
  }

  private drawClusterPills(ctx: CanvasRenderingContext2D, k: number): void {
    const { n, comm, communities, folderKeys } = this.model
    const th = this.theme.palette
    const dark = this.theme.dark
    this.computeClusterPills(this.sx, this.sy, k)

    const isScopedGrp = this.focus < 0 && this.scope.kind === 'group'
    const isScopedFld = this.focus < 0 && this.scope.kind === 'folder'
    const isHoverSpot = this.focus < 0 && this.hover >= 0

    this.commLit.fill(0)
    if (isHoverSpot) {
      this.commLit[comm[this.hover]!] = 1
      for (let i = 0; i < n; i++) if (this.adjacent(this.hover, i)) this.commLit[comm[i]!] = 1
    } else if (isScopedFld && this.scope.kind === 'folder') {
      const fk = this.scope.folderKey
      for (let i = 0; i < n; i++) if (folderKeys[i] === fk) this.commLit[comm[i]!] = 1
    }

    for (let c = 0; c < communities.length; c++) {
      const b = this.pillBoxes[c]!
      if (b.w <= 0) continue
      // In zoomed selection view, let off-screen outer pills hide rather than drifting onto nodes
      if (
        this.focus >= 0 &&
        (b.x + b.w < 10 || b.x > this.width - 10 || b.y + b.h < 10 || b.y > this.height - 10)
      ) {
        continue
      }

      const isActive =
        (isScopedGrp && this.scope.kind === 'group' && this.scope.group === c) ||
        (this.hoverPill === c && this.focus < 0)
      let alpha = 1
      if (this.focus >= 0) alpha = 0.68
      else if (isScopedGrp && this.scope.kind === 'group' && this.scope.group !== c) alpha = 0.52
      else if (isScopedFld && !this.commLit[c]) alpha = 0.46
      else if (isHoverSpot && !this.commLit[c]) alpha = 0.42
      else if (isHoverSpot && this.commLit[c] && comm[this.hover] !== c) alpha = 0.88

      const hue = th.pal[c % th.pal.length]!
      ctx.save()
      ctx.globalAlpha = alpha

      ctx.shadowColor = th.pillShadow
      ctx.shadowBlur = isActive ? 18 : 13
      ctx.shadowOffsetY = isActive ? 4 : 3
      this.drawRoundedRect(ctx, b.x, b.y, b.w, b.h, b.h / 2)
      ctx.fillStyle = isActive ? th.pillActive : th.pill
      ctx.fill()

      ctx.shadowColor = 'transparent'
      ctx.shadowBlur = 0
      ctx.shadowOffsetY = 0

      if (isActive) {
        ctx.fillStyle = rgbaFromHex(hue, dark ? 0.14 : 0.08)
        ctx.fill()
      }

      ctx.strokeStyle = isActive ? rgbaFromHex(hue, 0.84) : th.pillLine
      ctx.lineWidth = isActive ? 1.8 : 1.2
      ctx.stroke()

      if (dark) {
        ctx.beginPath()
        ctx.moveTo(b.x + 15, b.y + 0.8)
        ctx.lineTo(b.x + b.w - 15, b.y + 0.8)
        ctx.strokeStyle = th.pillHighlight
        ctx.lineWidth = 1
        ctx.stroke()
      }

      // 10px vivid dot
      ctx.beginPath()
      ctx.arc(b.x + 19, b.y + b.h / 2, 5, 0, Math.PI * 2)
      ctx.fillStyle = hue
      ctx.fill()

      // Bold 15.5px cluster title
      const title = communities[c]!.name
      ctx.font = F_GRP
      ctx.fillStyle = th.text
      ctx.textBaseline = 'middle'
      const tx = b.x + 33
      ctx.fillText(title, tx, b.y + b.h / 2 + 0.5)

      // Mono count
      const wName = this.textWidth(F_GRP, title)
      ctx.font = F_GRPN
      ctx.fillStyle = isActive ? th.text2 : th.text3
      ctx.fillText(String(communities[c]!.size), tx + wName + 9, b.y + b.h / 2 + 0.5)

      ctx.restore()
    }
    ctx.textBaseline = 'alphabetic'
  }

  // ---------- Obstacle-aware label placement ----------

  private addBox(x0: number, y0: number, x1: number, y1: number): void {
    if (this.bc >= 255) return
    const off = this.bc * 4
    this.box[off] = x0
    this.box[off + 1] = y0
    this.box[off + 2] = x1
    this.box[off + 3] = y1
    this.bc++
  }

  private hitsBox(x0: number, y0: number, x1: number, y1: number): number {
    let hits = 0
    for (let b = 0; b < this.bc; b++) {
      const off = b * 4
      if (!(
        x1 < this.box[off]! ||
        x0 > this.box[off + 2]! ||
        y1 < this.box[off + 1]! ||
        y0 > this.box[off + 3]!
      )) {
        hits++
      }
    }
    return hits
  }

  private placeLabels(): void {
    const { n, names, inDeg, deg, communities } = this.model
    const k = this.camT0 >= 0 ? this.camTo.k : this.cam.k
    const ccx = this.camT0 >= 0 ? this.camTo.cx : this.cam.cx
    const ccy = this.camT0 >= 0 ? this.camTo.cy : this.cam.cy

    for (let i = 0; i < n; i++) {
      this.tsx[i] = (this.x[i]! + this.oxt[i]! - ccx) * k + this.width / 2
      this.tsy[i] = (this.y[i]! + this.oyt[i]! - ccy) * k + this.height / 2
    }

    this.bc = 0
    this.lcount = 0
    this.lpc = 0

    // Reserve HUD overlays
    this.addBox(0, 0, 236, 54)
    this.addBox(this.width - 220, this.height - 54, this.width, this.height)
    if (this.legendVisible) {
      this.addBox(0, this.height - this.legendH - 24, this.legendW + 24, this.height)
    } else {
      this.addBox(0, this.height - 54, 100, this.height)
    }

    // Reserve visible outer-edge cluster pills
    this.computeClusterPills(this.tsx, this.tsy, k)
    for (let c = 0; c < communities.length; c++) {
      const b = this.pillBoxes[c]!
      if (
        b.w <= 0 ||
        b.x + b.w < 10 ||
        b.x > this.width - 10 ||
        b.y + b.h < 10 ||
        b.y > this.height - 10
      ) {
        continue
      }
      this.addBox(b.x - 4, b.y - 4, b.x + b.w + 4, b.y + b.h + 4)
    }

    if (this.focus >= 0) {
      const f = this.focus
      for (let a = 0; a < this.dlist.length; a++) {
        const j = this.dlist[a]!
        ctrlOf(this.tsx[f]!, this.tsy[f]!, this.tsx[j]!, this.tsy[j]!, this.bend[j]!, this.ctrl)
        const steps = Math.min(
          120,
          Math.ceil(Math.hypot(this.tsx[j]! - this.tsx[f]!, this.tsy[j]! - this.tsy[f]!) / 7),
        )
        for (let step = 1; step < steps && this.lpc < LPMAX; step++) {
          quadPoint(
            this.tsx[f]!,
            this.tsy[f]!,
            this.ctrl[0]!,
            this.ctrl[1]!,
            this.tsx[j]!,
            this.tsy[j]!,
            step / steps,
            this.tmp2,
          )
          this.linePts[this.lpc * 2] = this.tmp2[0]!
          this.linePts[this.lpc * 2 + 1] = this.tmp2[1]!
          this.lpc++
        }
      }
      this.placeOneLabel(f, truncateText(names[f]!, 15), 2, k)
      const ord = Array.from(this.dlist).sort((a, b) => this.s[b]! - this.s[a]!)
      for (const j of ord) this.placeOneLabel(j, truncateText(names[j]!, 16), 1, k)
    } else if (k / (this.baseK || 1) >= DEEP_ZOOM_LABEL_RATIO) {
      // Progressive disclosure: only when zoomed in deeply (>= 185%) reveal up to 12 in-view hubs
      const visible: number[] = []
      for (let i = 0; i < n; i++) {
        if (
          this.tsx[i]! >= 40 &&
          this.tsx[i]! <= this.width - 40 &&
          this.tsy[i]! >= 56 &&
          this.tsy[i]! <= this.height - 56
        ) {
          visible.push(i)
        }
      }
      visible.sort((a, b) => inDeg[b]! - inDeg[a]! || deg[b]! - deg[a]!)
      for (const idx of visible.slice(0, 12)) {
        this.placeOneLabel(idx, truncateText(names[idx]!, 14), 0, k)
      }
    }

    this.labelsDirty = false
  }

  private placeOneLabel(i: number, text: string, kind: number, k: number): void {
    if (this.lcount >= LMAX || this.bc >= 255) return
    const { n, radius } = this.model
    const font = kind === 2 ? F_FOCUS : kind === 1 ? F_LAB : F_LAB_ZOOM
    const size = kind === 2 ? 13.5 : kind === 1 ? 12.5 : 11.5
    const w = this.textWidth(font, text) + (kind === 2 ? 20 : 6)
    const h = kind === 2 ? 26 : size * 1.25
    const r = radius[i]! * k + (i === this.focus ? 8 : 3)
    const nx = this.tsx[i]!
    const ny = this.tsy[i]!
    const ox = this.focus >= 0 && i !== this.focus ? nx - this.tsx[this.focus]! : 0
    const oy = this.focus >= 0 && i !== this.focus ? ny - this.tsy[this.focus]! : 0
    const ol = Math.hypot(ox, oy) || 1

    let best = 1e9
    let bx = 0
    let by = 0
    let bd = 0
    let bax = 0
    let bay = 0
    const dists = kind === 0 ? 1 : kind === 2 ? 11 : 6

    for (let di = 0; di < dists; di++) {
      const d = di * 16
      for (let q = 0; q < 8; q++) {
        const cx = LABEL_DIRS[q]![0]!
        const cy = LABEL_DIRS[q]![1]!
        const kk = Math.hypot(cx, cy)
        const ax = nx + (cx / kk) * (r + d)
        const ay = ny + (cy / kk) * (r + d)
        const x0 = cx > 0 ? ax : cx < 0 ? ax - w : ax - w / 2
        const y0 = cy > 0 ? ay : cy < 0 ? ay - h : ay - h / 2
        if (x0 < 8 || x0 + w > this.width - 8 || y0 < 8 || y0 + h > this.height - 8) continue

        let sc = this.hitsBox(x0, y0, x0 + w, y0 + h) * 1000
        for (let j = 0; j < n; j++) {
          if (j === i) continue
          const rj = radius[j]! * k + (j === this.focus ? 9 : 1)
          if (
            this.tsx[j]! + rj < x0 ||
            this.tsx[j]! - rj > x0 + w ||
            this.tsy[j]! + rj < y0 ||
            this.tsy[j]! - rj > y0 + h
          ) {
            continue
          }
          sc +=
            j === this.focus
              ? 5000
              : this.focus >= 0 && this.dir[j]
                ? 5000
                : this.focus >= 0
                  ? 1
                  : 4
        }
        for (let p = 0; p < this.lpc; p++) {
          const px = this.linePts[p * 2]!
          const py = this.linePts[p * 2 + 1]!
          if (px > x0 - 3 && px < x0 + w + 3 && py > y0 - 3 && py < y0 + h + 3) sc += 300
        }
        sc +=
          d * 0.6 +
          (cx && cy ? 3 : 0) -
          (this.focus >= 0 && i !== this.focus ? ((cx * ox + cy * oy) / ol / kk) * 6 : 0)
        if (sc < best) {
          best = sc
          bx = x0
          by = y0
          bd = d
          bax = ax
          bay = ay
        }
      }
    }

    if (best >= 1e9 || (kind === 0 && best >= 1000)) return
    this.addBox(bx, by, bx + w, by + h)
    const idx = this.lcount++
    this.ln[idx] = i
    this.ldx[idx] = bx - nx
    this.ldy[idx] = by - ny
    this.lw[idx] = w
    this.lh[idx] = h
    this.lkind[idx] = kind
    this.ltxt[idx] = text
    this.llead[idx] = bd > 0 ? 1 : 0
    this.lax[idx] = bax - nx
    this.lay[idx] = bay - ny
  }

  // ---------- Rendering ----------

  private hullMidX(a: number, b: number): number {
    return (this.hx[this.hull[a]! * 2]! + this.hx[this.hull[b]! * 2]!) / 2
  }

  private hullMidY(a: number, b: number): number {
    return (this.hx[this.hull[a]! * 2 + 1]! + this.hx[this.hull[b]! * 2 + 1]!) / 2
  }

  private cross3(o: number, a: number, b: number): number {
    return (
      (this.hx[a * 2]! - this.hx[o * 2]!) * (this.hx[b * 2 + 1]! - this.hx[o * 2 + 1]!) -
      (this.hx[a * 2 + 1]! - this.hx[o * 2 + 1]!) * (this.hx[b * 2]! - this.hx[o * 2]!)
    )
  }

  private drawHull(ctx: CanvasRenderingContext2D, c: number, k: number): void {
    const { n, comm, radius } = this.model
    const th = this.theme.palette
    this.hn = 0
    for (let i = 0; i < n; i++) {
      if (comm[i] !== c) continue
      const r = (radius[i]! + 15) * k
      for (let a = 0; a < 8; a++) {
        this.hx[this.hn * 2] = this.sx[i]! + Math.cos(a * 0.785398) * r
        this.hx[this.hn * 2 + 1] = this.sy[i]! + Math.sin(a * 0.785398) * r
        this.hi[this.hn] = this.hn
        this.hn++
      }
    }
    if (this.hn < 3) return
    const idx = this.hiv[c]!
    idx.sort(
      (a, b) => this.hx[a * 2]! - this.hx[b * 2]! || this.hx[a * 2 + 1]! - this.hx[b * 2 + 1]!,
    )
    let h = 0
    for (let p = 0; p < this.hn; p++) {
      while (h >= 2 && this.cross3(this.hull[h - 2]!, this.hull[h - 1]!, idx[p]!) <= 0) h--
      this.hull[h++] = idx[p]!
    }
    for (let p = this.hn - 2, lo = h + 1; p >= 0; p--) {
      while (h >= lo && this.cross3(this.hull[h - 2]!, this.hull[h - 1]!, idx[p]!) <= 0) h--
      this.hull[h++] = idx[p]!
    }
    h--
    if (h < 3) return

    ctx.beginPath()
    ctx.moveTo(this.hullMidX(h - 1, 0), this.hullMidY(h - 1, 0))
    for (let p = 0; p < h; p++) {
      const next = (p + 1) % h
      const hp = this.hull[p]!
      ctx.quadraticCurveTo(
        this.hx[hp * 2]!,
        this.hx[hp * 2 + 1]!,
        this.hullMidX(p, next),
        this.hullMidY(p, next),
      )
    }
    ctx.closePath()

    const isScopedGrp = this.focus < 0 && this.scope.kind === 'group'
    const isThisGrp = isScopedGrp && this.scope.kind === 'group' && this.scope.group === c
    const isHoverDim = this.focus < 0 && this.hover >= 0 && comm[this.hover] !== c
    const dark = this.theme.dark

    let fillA = (dark ? 0.07 : 0.058) * (1 - this.selP) + (dark ? 0.032 : 0.028) * this.selP
    let strokeA = 0.3 * (1 - this.selP) + 0.14 * this.selP
    let lw = 1
    if (isThisGrp) {
      fillA = dark ? 0.13 : 0.105
      strokeA = 0.76
      lw = 1.8
    } else if (isScopedGrp) {
      fillA *= 0.48
      strokeA *= 0.48
    } else if (isHoverDim) {
      fillA *= 0.48
      strokeA *= 0.5
    }

    const hue = th.pal[c % th.pal.length]!
    ctx.fillStyle = hue
    ctx.globalAlpha = fillA
    ctx.fill()
    ctx.strokeStyle = hue
    ctx.globalAlpha = strokeA
    ctx.lineWidth = lw
    ctx.stroke()
    ctx.globalAlpha = 1
  }

  private drawVee(
    ctx: CanvasRenderingContext2D,
    x: number,
    y: number,
    tx: number,
    ty: number,
    color: string,
  ): void {
    const l = Math.hypot(tx, ty) || 1
    const ux = tx / l
    const uy = ty / l
    const s = 5
    ctx.beginPath()
    ctx.moveTo(x - ux * s * 0.7 - uy * s, y - uy * s * 0.7 + ux * s)
    ctx.lineTo(x + ux * s * 0.55, y + uy * s * 0.55)
    ctx.lineTo(x - ux * s * 0.7 + uy * s, y - uy * s * 0.7 - ux * s)
    ctx.lineCap = 'round'
    ctx.lineJoin = 'round'
    ctx.lineWidth = 5
    ctx.strokeStyle = this.theme.palette.bg
    ctx.stroke()
    ctx.lineWidth = 2
    ctx.strokeStyle = color
    ctx.stroke()
  }

  private drawMarkAt(ctx: CanvasRenderingContext2D, t: number, sgn: number, color: string): void {
    const u = 1 - t
    const x = u * u * this.p0[0]! + 2 * u * t * this.ctrl[0]! + t * t * this.p1[0]!
    const y = u * u * this.p0[1]! + 2 * u * t * this.ctrl[1]! + t * t * this.p1[1]!
    const tx = (2 * u * (this.ctrl[0]! - this.p0[0]!) + 2 * t * (this.p1[0]! - this.ctrl[0]!)) * sgn
    const ty = (2 * u * (this.ctrl[1]! - this.p0[1]!) + 2 * t * (this.p1[1]! - this.ctrl[1]!)) * sgn
    this.drawVee(ctx, x, y, tx, ty, color)
  }

  private computeArrowGeom(j: number): void {
    const f = this.focus
    const fx = this.sx[f]!
    const fy = this.sy[f]!
    const jx = this.sx[j]!
    const jy = this.sy[j]!
    ctrlOf(fx, fy, jx, jy, this.bend[j]!, this.ctrl)
    const r0 = this.model.radius[f]! * this.cam.k + 9
    const r1 = this.model.radius[j]! * this.cam.k + 3
    let dx = this.ctrl[0]! - fx
    let dy = this.ctrl[1]! - fy
    let l = Math.hypot(dx, dy) || 1
    this.p0[0] = fx + (dx / l) * r0
    this.p0[1] = fy + (dy / l) * r0
    dx = jx - this.ctrl[0]!
    dy = jy - this.ctrl[1]!
    l = Math.hypot(dx, dy) || 1
    this.p1[0] = jx - (dx / l) * r1
    this.p1[1] = jy - (dy / l) * r1
  }

  private draw(now: number): void {
    const ctx = this.ctx
    if (!ctx) return
    const { n, m, ls, lt, comm, radius, communities, folderKeys } = this.model
    const th = this.theme.palette
    const dark = this.theme.dark
    const k = this.cam.k

    ctx.setTransform(this.dpr, 0, 0, this.dpr, 0, 0)
    ctx.fillStyle = th.bg
    ctx.fillRect(0, 0, this.width, this.height)
    ctx.textAlign = 'left'
    ctx.textBaseline = 'alphabetic'

    for (let i = 0; i < n; i++) {
      this.sx[i] = (this.x[i]! + this.ox[i]! - this.cam.cx) * k + this.width / 2
      this.sy[i] = (this.y[i]! + this.oy[i]! - this.cam.cy) * k + this.height / 2
    }

    // 0) Topic island hulls
    for (let c = 0; c < communities.length; c++) this.drawHull(ctx, c, k)

    const hasF = this.focus >= 0
    const hoverSpot = !hasF && this.hover >= 0
    const scoped = !hasF && !hoverSpot && this.scope.kind !== 'none'

    // 1) Background links
    ctx.lineWidth = 1
    ctx.strokeStyle = th.edge
    ctx.globalAlpha =
      (this.filterQ || hoverSpot || scoped ? 0.028 : dark ? 0.08 : 0.068) * (1 - this.selP) +
      0.026 * this.selP
    ctx.beginPath()
    for (let e = 0; e < m; e++) {
      const s = ls[e]!
      const t = lt[e]!
      if (comm[s] === comm[t]) continue
      if (hasF && (s === this.focus || t === this.focus)) continue
      if (hoverSpot && (s === this.hover || t === this.hover)) continue
      const mx = (this.sx[s]! + this.sx[t]!) / 2
      const my = (this.sy[s]! + this.sy[t]!) / 2
      ctx.moveTo(this.sx[s]!, this.sy[s]!)
      ctx.quadraticCurveTo(
        mx + (this.width / 2 - mx) * 0.28,
        my + (this.height / 2 - my) * 0.28,
        this.sx[t]!,
        this.sy[t]!,
      )
    }
    ctx.stroke()

    for (let c = 0; c < communities.length; c++) {
      const dimC =
        (scoped && this.scope.kind === 'group' && this.scope.group !== c) ||
        hoverSpot ||
        (scoped && this.scope.kind === 'folder')
      const boostC = scoped && this.scope.kind === 'group' && this.scope.group === c
      ctx.strokeStyle = this.selP > 0.5 ? th.edge : th.pal[c % th.pal.length]!
      ctx.globalAlpha =
        (this.filterQ ? 0.05 : dimC ? 0.045 : boostC ? 0.34 : dark ? 0.24 : 0.2) * (1 - this.selP) +
        0.038 * this.selP
      ctx.beginPath()
      for (let e = 0; e < m; e++) {
        const s = ls[e]!
        const t = lt[e]!
        if (comm[s] !== c || comm[t] !== c) continue
        if (hasF && (s === this.focus || t === this.focus)) continue
        if (hoverSpot && (s === this.hover || t === this.hover)) continue
        ctx.moveTo(this.sx[s]!, this.sy[s]!)
        ctx.lineTo(this.sx[t]!, this.sy[t]!)
      }
      ctx.stroke()
    }

    // Highlight intra-folder edges when browsing by folder
    if (scoped && this.scope.kind === 'folder') {
      const fk = this.scope.folderKey
      ctx.lineWidth = 1.25
      for (let e = 0; e < m; e++) {
        const s = ls[e]!
        const t = lt[e]!
        if (folderKeys[s] !== fk || folderKeys[t] !== fk) continue
        ctx.beginPath()
        ctx.moveTo(this.sx[s]!, this.sy[s]!)
        ctx.lineTo(this.sx[t]!, this.sy[t]!)
        ctx.strokeStyle = th.pal[comm[s]! % th.pal.length]!
        ctx.globalAlpha = 0.45
        ctx.stroke()
      }
    }
    ctx.globalAlpha = 1

    // Unselected hover spotlight edges
    if (hoverSpot) {
      ctx.lineCap = 'round'
      for (let e = 0; e < m; e++) {
        const s = ls[e]!
        const t = lt[e]!
        if (s !== this.hover && t !== this.hover) continue
        const other = s === this.hover ? t : s
        ctx.beginPath()
        if (comm[s] === comm[t]) {
          ctx.moveTo(this.sx[s]!, this.sy[s]!)
          ctx.lineTo(this.sx[t]!, this.sy[t]!)
        } else {
          const mx = (this.sx[s]! + this.sx[t]!) / 2
          const my = (this.sy[s]! + this.sy[t]!) / 2
          ctx.moveTo(this.sx[s]!, this.sy[s]!)
          ctx.quadraticCurveTo(
            mx + (this.width / 2 - mx) * 0.22,
            my + (this.height / 2 - my) * 0.22,
            this.sx[t]!,
            this.sy[t]!,
          )
        }
        ctx.strokeStyle = th.pal[comm[other]! % th.pal.length]!
        ctx.globalAlpha = dark ? 0.72 : 0.64
        ctx.lineWidth = 1.65
        ctx.stroke()
      }
      ctx.globalAlpha = 1
      ctx.lineCap = 'butt'
    }

    // 2) Dimmed / non-spotlight nodes
    ctx.lineWidth = 1.1
    ctx.strokeStyle = th.stroke
    for (let i = 0; i < n; i++) {
      if (hasF && (i === this.focus || this.dir[i])) continue
      if (hoverSpot && (i === this.hover || this.adjacent(this.hover, i))) continue
      const r = Math.max(1.6, radius[i]! * k)
      ctx.beginPath()
      ctx.arc(this.sx[i]!, this.sy[i]!, r, 0, Math.PI * 2)
      ctx.fillStyle = fillFromTheme(this.theme, comm[i]!, this.tc[i]!)
      ctx.fill()
      ctx.globalAlpha = this.tc[i]! < 0.2 ? 0.28 : 0.88
      ctx.stroke()
      ctx.globalAlpha = 1
    }

    // Hover spotlight nodes & halo
    if (hoverSpot) {
      ctx.lineWidth = 1.5
      ctx.strokeStyle = th.stroke
      for (let i = 0; i < n; i++) {
        if (i === this.hover || !this.adjacent(this.hover, i)) continue
        const r = Math.max(2.4, radius[i]! * k)
        ctx.beginPath()
        ctx.arc(this.sx[i]!, this.sy[i]!, r, 0, Math.PI * 2)
        ctx.fillStyle = fillFromTheme(this.theme, comm[i]!, 0.92)
        ctx.fill()
        ctx.stroke()
      }
      const hr = Math.max(3.2, radius[this.hover]! * k)
      const hHue = th.pal[comm[this.hover]! % th.pal.length]!
      ctx.beginPath()
      ctx.arc(this.sx[this.hover]!, this.sy[this.hover]!, hr + 8, 0, Math.PI * 2)
      ctx.fillStyle = rgbaFromHex(hHue, dark ? 0.24 : 0.16)
      ctx.fill()
      ctx.beginPath()
      ctx.arc(this.sx[this.hover]!, this.sy[this.hover]!, hr, 0, Math.PI * 2)
      ctx.fillStyle = hHue
      ctx.fill()
      ctx.lineWidth = 1.8
      ctx.strokeStyle = th.stroke
      ctx.stroke()
      ctx.beginPath()
      ctx.arc(this.sx[this.hover]!, this.sy[this.hover]!, hr + 4, 0, Math.PI * 2)
      ctx.strokeStyle = th.ring
      ctx.lineWidth = 2.2
      ctx.stroke()
    }

    // In selected state, cluster pills stay beneath Style E arrows
    if (hasF) this.drawClusterPills(ctx, k)

    // 3) Highlighted links (Style E)
    if (hasF && this.selP > 0.01) {
      for (let a = 0; a < this.dlist.length; a++) {
        const j = this.dlist[a]!
        const d = this.dir[j]!
        this.computeArrowGeom(j)
        const em = this.emp[j]!
        const color = th.arw[d as 1 | 2 | 3]
        ctx.globalAlpha = this.selP * (1 - this.hovDim * 0.55 * (1 - em))
        ctx.strokeStyle = color
        ctx.lineCap = 'round'
        ctx.lineWidth = d === 3 ? 3.4 + em * 1.2 : 1.7 + em * 1.6

        ctx.beginPath()
        ctx.moveTo(this.p0[0]!, this.p0[1]!)
        ctx.quadraticCurveTo(this.ctrl[0]!, this.ctrl[1]!, this.p1[0]!, this.p1[1]!)
        ctx.stroke()

        const len = Math.hypot(this.p1[0]! - this.p0[0]!, this.p1[1]! - this.p0[1]!)
        if (len > 26) {
          if (d === 1) this.drawMarkAt(ctx, 0.6, 1, color)
          else if (d === 2) this.drawMarkAt(ctx, 0.4, -1, color)
        }

        if (this.flowOn && now < this.flowUntil) {
          const fade = Math.min(1, (this.flowUntil - now) / 800)
          ctx.fillStyle = color
          for (let q = 0; q < 2; q++) {
            let t = ((((now - this.selTime) / 1800 + q * 0.5 + a * 0.13) % 1) + 1) % 1
            const fwd = d === 1 || (d === 3 && q === 0)
            if (!fwd) t = 1 - t
            const u = 1 - t
            const dx = u * u * this.p0[0]! + 2 * u * t * this.ctrl[0]! + t * t * this.p1[0]!
            const dy = u * u * this.p0[1]! + 2 * u * t * this.ctrl[1]! + t * t * this.p1[1]!
            ctx.globalAlpha = this.selP * fade * 0.92
            ctx.beginPath()
            ctx.arc(dx, dy, 2.3, 0, Math.PI * 2)
            ctx.fill()
          }
        }
      }
      ctx.globalAlpha = 1
      ctx.lineCap = 'butt'
    }

    // 4) Highlighted nodes + focus ring
    if (hasF) {
      ctx.lineWidth = 1.4
      ctx.strokeStyle = th.stroke
      for (let a = -1; a < this.dlist.length; a++) {
        const i = a < 0 ? this.focus : this.dlist[a]!
        const r = Math.max(2, radius[i]! * k)
        ctx.beginPath()
        ctx.arc(this.sx[i]!, this.sy[i]!, r, 0, Math.PI * 2)
        ctx.fillStyle = fillFromTheme(this.theme, comm[i]!, this.tc[i]!)
        ctx.fill()
        ctx.stroke()
      }
      ctx.beginPath()
      ctx.arc(
        this.sx[this.focus]!,
        this.sy[this.focus]!,
        radius[this.focus]! * k + 5,
        0,
        Math.PI * 2,
      )
      ctx.strokeStyle = th.ring
      ctx.lineWidth = 2.6
      ctx.globalAlpha = this.selP
      ctx.stroke()
      ctx.globalAlpha = 1

      if (this.hover >= 0 && this.hover !== this.focus) {
        ctx.setLineDash(DASH as number[])
        ctx.beginPath()
        ctx.arc(
          this.sx[this.hover]!,
          this.sy[this.hover]!,
          radius[this.hover]! * k + 5,
          0,
          Math.PI * 2,
        )
        ctx.strokeStyle = th.text2
        ctx.lineWidth = 1.6
        ctx.stroke()
        ctx.setLineDash(NODASH as number[])
      }
    }

    // In unselected state, outer-edge cluster pills sit crisp on top
    if (!hasF) this.drawClusterPills(ctx, k)

    // 5) Labels (selected view OR deep manual zoom >= 185%)
    if (this.lcount > 0) {
      ctx.lineJoin = 'round'
      const labAlpha = hasF ? this.selP * this.selP : 1 - this.selP
      for (let l = 0; l < this.lcount; l++) {
        const i = this.ln[l]!
        const kind = this.lkind[l]!
        if ((kind === 0) === hasF) continue
        const lx = this.sx[i]! + this.ldx[l]!
        const ly = this.sy[i]! + this.ldy[l]!
        const lw = this.lw[l]!
        const lh = this.lh[l]!
        ctx.globalAlpha =
          labAlpha * (hasF && this.hovDim && i !== this.hover && i !== this.focus ? 0.52 : 1)

        if (this.llead[l]) {
          const ux = this.lax[l]!
          const uy = this.lay[l]!
          const dist = Math.hypot(ux, uy) || 1
          const r = radius[i]! * k + 1.5
          ctx.beginPath()
          ctx.moveTo(this.sx[i]! + (ux / dist) * r, this.sy[i]! + (uy / dist) * r)
          ctx.lineTo(this.sx[i]! + ux - (ux / dist) * 2, this.sy[i]! + uy - (uy / dist) * 2)
          ctx.strokeStyle = th.text3
          ctx.lineWidth = 1
          ctx.stroke()
        }

        if (kind === 2) {
          ctx.save()
          ctx.shadowColor = th.pillShadow
          ctx.shadowBlur = 10
          ctx.shadowOffsetY = 2
          this.drawRoundedRect(ctx, lx, ly, lw, lh, lh / 2)
          ctx.fillStyle = th.pillSolid
          ctx.fill()
          ctx.shadowColor = 'transparent'
          ctx.strokeStyle = th.pillLine
          ctx.lineWidth = 1
          ctx.stroke()
          ctx.font = F_FOCUS
          ctx.fillStyle = th.text
          ctx.fillText(this.ltxt[l]!, lx + 10, ly + lh / 2 + 4.8)
          ctx.restore()
        } else {
          ctx.font = kind === 1 ? F_LAB : F_LAB_ZOOM
          ctx.lineWidth = 4
          ctx.strokeStyle = th.bg
          const by = ly + lh * 0.78
          ctx.strokeText(this.ltxt[l]!, lx + 3, by)
          ctx.fillStyle = kind === 1 ? th.text : th.text2
          ctx.fillText(this.ltxt[l]!, lx + 3, by)
        }
      }
      ctx.globalAlpha = 1
    }

    // Keep DOM hover card anchored to live screen coords during pan/zoom/spring moves
    if (this.hover >= 0) this.emitHoverPosition()
  }

  private drawRoundedRect(
    ctx: CanvasRenderingContext2D,
    x: number,
    y: number,
    w: number,
    h: number,
    r: number,
  ): void {
    ctx.beginPath()
    if (typeof ctx.roundRect === 'function') {
      ctx.roundRect(x, y, w, h, r)
      return
    }
    const rr = Math.min(r, w / 2, h / 2)
    ctx.moveTo(x + rr, y)
    ctx.lineTo(x + w - rr, y)
    ctx.quadraticCurveTo(x + w, y, x + w, y + rr)
    ctx.lineTo(x + w, y + h - rr)
    ctx.quadraticCurveTo(x + w, y + h, x + w - rr, y + h)
    ctx.lineTo(x + rr, y + h)
    ctx.quadraticCurveTo(x, y + h, x, y + h - rr)
    ctx.lineTo(x, y + rr)
    ctx.quadraticCurveTo(x, y, x + rr, y)
    ctx.closePath()
  }

  // ---------- Frame loop (zero idle CPU) ----------

  private request(): void {
    if (this.disposed || this.raf || document.hidden) return
    if (typeof requestAnimationFrame !== 'function') return
    this.raf = requestAnimationFrame(this.frameBound)
  }

  private stopRaf(): void {
    if (this.raf) {
      cancelAnimationFrame(this.raf)
      this.raf = 0
    }
    this.lastNow = -1
  }

  private updatePct(): void {
    const v = Math.round((this.cam.k / (this.baseK || 1)) * 100)
    if (v !== this.pctShown) {
      this.pctShown = v
      this.callbacks.onZoomChange(v)
    }
  }

  private frame(now: number): void {
    this.raf = 0
    if (this.disposed) return
    const dt = this.lastNow < 0 ? 16.7 : Math.min(50, now - this.lastNow)
    this.lastNow = now
    let busy = false

    if (this.alpha > ALPHA_MIN || this.dragging >= 0 || this.alphaTarget > 0) {
      if (this.opening) {
        this.openFrames++
        this.ticksPerFrame = this.openFrames <= 24 ? 1 : 6
      }
      for (let step = 0; step < this.ticksPerFrame; step++) this.tick()
      busy = true
      if (this.focus >= 0) {
        this.computeYield(this.camT0 >= 0 ? this.camTo.k : this.cam.k, 3)
      }
      if (this.opening && this.alpha < ALPHA_MIN) {
        this.opening = false
        this.ticksPerFrame = 2
        const settled = this.fitAll()
        this.baseK = settled.k
        this.updatePct()
      }
      if (this.alpha <= ALPHA_MIN && this.dragging < 0) {
        this.labelsDirty = true
      }
    }

    if (!this.opening && this.flyPending) {
      this.flyPending = false
      const target = this.startFocus
      this.focus = -1
      this.select(target, now)
    }

    if (this.opening && this.camT0 < 0) {
      const c = this.fitAll()
      this.cam.cx += (c.cx - this.cam.cx) * 0.25
      this.cam.cy += (c.cy - this.cam.cy) * 0.25
      this.cam.k += (c.k - this.cam.k) * 0.25
      this.updatePct()
    }

    if (this.camT0 >= 0) {
      const p = Math.min(1, (now - this.camT0) / CAM_DUR_MS)
      const e = easeInOutCubic(p)
      this.cam.cx = this.camFrom.cx + (this.camTo.cx - this.camFrom.cx) * e
      this.cam.cy = this.camFrom.cy + (this.camTo.cy - this.camFrom.cy) * e
      this.cam.k = this.camFrom.k * Math.pow(this.camTo.k / this.camFrom.k, e)
      if (p >= 1) {
        this.camT0 = -1
        this.labelsDirty = true
      }
      busy = true
      this.updatePct()
    }

    const h = dt / 1000
    const kS = 170
    const cS = 2 * 0.78 * Math.sqrt(kS)
    let moving = false
    const n = this.model.n
    for (let i = 0; i < n; i++) {
      const ex = this.oxt[i]! - this.ox[i]!
      const ey = this.oyt[i]! - this.oy[i]!
      if (
        ex * ex + ey * ey < 1e-4 &&
        this.ovx[i]! * this.ovx[i]! + this.ovy[i]! * this.ovy[i]! < 1e-3
      ) {
        this.ox[i] = this.oxt[i]!
        this.oy[i] = this.oyt[i]!
        this.ovx[i] = 0
        this.ovy[i] = 0
        continue
      }
      this.ovx[i]! += (ex * kS - this.ovx[i]! * cS) * h
      this.ovy[i]! += (ey * kS - this.ovy[i]! * cS) * h
      this.ox[i]! += this.ovx[i]! * h
      this.oy[i]! += this.ovy[i]! * h
      moving = true
    }
    if (moving) busy = true

    const aC = 1 - Math.exp(-dt / 55)
    const aS = 1 - Math.exp(-dt / 110)
    let fading = false
    for (let i = 0; i < n; i++) {
      const d = this.tt[i]! - this.tc[i]!
      if (d > 1e-3 || d < -1e-3) {
        this.tc[i]! += d * (this.opening ? aS * 0.5 : aC)
        fading = true
      } else {
        this.tc[i] = this.tt[i]!
      }
      const e = this.empt[i]! - this.emp[i]!
      if (e > 1e-3 || e < -1e-3) {
        this.emp[i]! += e * aC
        fading = true
      } else {
        this.emp[i] = this.empt[i]!
      }
    }
    const ds = this.selPT - this.selP
    if (Math.abs(ds) > 1e-3) {
      this.selP += ds * aS
      fading = true
    } else {
      this.selP = this.selPT
    }
    const dh = this.hovDimT - this.hovDim
    if (Math.abs(dh) > 1e-3) {
      this.hovDim += dh * aC
      fading = true
    } else {
      this.hovDim = this.hovDimT
    }
    if (fading) busy = true

    if (this.flowOn && this.focus >= 0 && now < this.flowUntil) busy = true
    if (this.labelsDirty && this.alpha <= ALPHA_MIN && this.dragging < 0 && !this.flyPending) {
      this.placeLabels()
    }

    this.draw(now)

    if (busy) {
      this.request()
    } else {
      this.lastNow = -1
    }
  }

  // ---------- Pointer & wheel interaction ----------

  private localCoords(e: { clientX: number; clientY: number }): [number, number] {
    const rect = this.canvas.getBoundingClientRect()
    return [e.clientX - rect.left, e.clientY - rect.top]
  }

  private pillAt(px: number, py: number): number {
    if (this.focus >= 0) return -1
    for (let c = 0; c < this.pillBoxes.length; c++) {
      const b = this.pillBoxes[c]!
      if (b.w > 0 && px >= b.x && px <= b.x + b.w && py >= b.y && py <= b.y + b.h) return c
    }
    return -1
  }

  private nodeAt(px: number, py: number): number {
    const { n, radius } = this.model
    let best = -1
    let bestD = 1e9
    for (let i = 0; i < n; i++) {
      const r = Math.max(6, radius[i]! * this.cam.k + 3)
      const dx = this.sx[i]! - px
      const dy = this.sy[i]! - py
      const d = dx * dx + dy * dy
      if (d < r * r && d < bestD) {
        bestD = d
        best = i
      }
    }
    return best
  }

  private handlePointerDown(e: PointerEvent): void {
    this.canvas.setPointerCapture?.(e.pointerId)
    const [x, y] = this.localCoords(e)
    const pill = this.pillAt(x, y)
    if (pill >= 0) {
      this.down = { pill, i: -1, x, y, moved: false }
      return
    }
    const i = this.nodeAt(x, y)
    this.down = { pill: -1, i, x, y, moved: false }
  }

  private handlePointerMove(e: PointerEvent): void {
    const [x, y] = this.localCoords(e)
    if (!this.down) {
      const pill = this.pillAt(x, y)
      if (pill !== this.hoverPill) {
        this.hoverPill = pill
        this.request()
      }
      if (pill >= 0) {
        this.canvas.classList.add('is-on-node')
        this.setHover(-1, '')
        return
      }
      const i = this.nodeAt(x, y)
      this.canvas.classList.toggle('is-on-node', i >= 0)
      this.setHover(i, i >= 0 ? 'canvas' : '')
      return
    }
    if (!this.down.moved && Math.hypot(x - this.down.x, y - this.down.y) > 3) {
      this.down.moved = true
      if (this.down.i >= 0) this.dragStart(this.down.i)
      this.canvas.classList.add('is-dragging')
    }
    if (!this.down.moved) return
    if (this.down.i >= 0) {
      this.dragTo(x, y)
    } else {
      this.userCamera = true
      this.cam.cx -= (x - this.down.x) / this.cam.k
      this.cam.cy -= (y - this.down.y) / this.cam.k
      this.down.x = x
      this.down.y = y
      this.camT0 = -1
      this.request()
    }
  }

  private handlePointerUp(e: PointerEvent): void {
    const d = this.down
    this.down = null
    this.canvas.classList.remove('is-dragging')
    if (this.canvas.hasPointerCapture?.(e.pointerId)) {
      this.canvas.releasePointerCapture(e.pointerId)
    }
    if (!d) return
    if (d.moved) {
      if (d.i >= 0) {
        this.dragEnd()
      } else {
        this.labelsDirty = true
        this.request()
      }
      return
    }
    if (d.pill >= 0) {
      this.callbacks.onClusterPillClick(d.pill)
      return
    }
    const now = performance.now()
    if (d.i >= 0) {
      if (this.lastClick.i === d.i && now - this.lastClick.t < DOUBLE_CLICK_MS) {
        this.lastClick.i = -1
        this.callbacks.onOpenNode(this.model.paths[d.i]!)
        return
      }
      this.lastClick = { i: d.i, t: now }
      this.select(d.i, now)
    } else if (this.focus >= 0) {
      this.select(-1, now)
    } else if (this.scope.kind !== 'none') {
      this.callbacks.onClearScope()
    }
  }

  private handleWheel(e: WheelEvent): void {
    e.preventDefault()
    this.userCamera = true
    const [x, y] = this.localCoords(e)
    const factor = e.deltaY < 0 ? 1.1 : 1 / 1.1
    const k = Math.min(6, Math.max(0.25, this.cam.k * factor))
    const wx = (x - this.width / 2) / this.cam.k + this.cam.cx
    const wy = (y - this.height / 2) / this.cam.k + this.cam.cy
    this.cam.k = k
    this.cam.cx = wx - (x - this.width / 2) / k
    this.cam.cy = wy - (y - this.height / 2) / k
    this.camT0 = -1
    this.updatePct()
    this.labelsDirty = true
    this.request()
  }

  private dragStart(i: number): void {
    this.dragging = i
    this.alphaTarget = 0.3
    if (this.alpha < 0.3) this.alpha = 0.3
    this.ticksPerFrame = 1
    this.request()
  }

  private dragTo(x: number, y: number): void {
    const i = this.dragging
    if (i < 0) return
    this.fx[i] = (x - this.width / 2) / this.cam.k + this.cam.cx - this.ox[i]!
    this.fy[i] = (y - this.height / 2) / this.cam.k + this.cam.cy - this.oy[i]!
    this.request()
  }

  private dragEnd(): void {
    const i = this.dragging
    if (i < 0) return
    this.fx[i] = NaN
    this.fy[i] = NaN
    this.dragging = -1
    this.alphaTarget = 0
    this.ticksPerFrame = 2
    this.labelsDirty = true
    this.request()
  }
}
