/**
 * The drawing grid of Format > Document > Document Grid > Drawing Grid:
 * what View > Gridlines draws and what a dragged picture, shape or text box
 * snaps to. The grid starts over on every page, at the page's margin corner
 * or at its own origin from the page's corner. Where the canvas shows no
 * sheets (Web and Draft views) it runs down the canvas from the first page.
 */
import type { DrawingGrid } from '@genoffice/docx-engine'
import { latestPageBoxes, onPageBoxes, pageBoxAt, type PageBox } from './page-boxes'

const TWIPS_PER_PX = 15
/** an eighth of an inch: the spacing a file without one is drawn with */
export const DEFAULT_GRID_SPACING_TWIPS = 180
export const DEFAULT_GRID_DISPLAY_EVERY = 2
export const DEFAULT_GRID_ORIGIN_TWIPS = { horizontal: 1800, vertical: 1440 }
const MIN_SPACING_TWIPS = 15
const SNAP_KEY = 'aidocs.snapToDrawingGrid'
const SNAP_OBJECTS_KEY = 'aidocs.snapToObjects'
const SNAP_GUIDES_KEY = 'aidocs.snapToAlignmentGuides'
/** how near a side or center has to come to a guide or sibling to snap, in px of the page */
const OBJECT_SNAP_PX = 6
const OBJECTS =
  '.doc-protected .doc-textbox, .doc-img-wrap, img.doc-inline-img, .doc-chart-canvas svg'
const GUIDE_LAYER_CLASS = 'doc-align-guide-layer'

export type AlignmentGuideKind = 'page-center' | 'page-margin' | 'sibling-edge' | 'sibling-center'

export interface SnapTarget {
  /** coordinate in client px along this axis */
  pos: number
  /** perpendicular span start in client px */
  start: number
  /** perpendicular span end in client px */
  end: number
  kind: AlignmentGuideKind
}

export interface AlignmentGuide {
  axis: 'x' | 'y'
  /** line position in client px */
  pos: number
  /** line start along the perpendicular axis in client px */
  start: number
  /** line end along the perpendicular axis in client px */
  end: number
  kind: AlignmentGuideKind
}

export interface AlignmentSnapResult {
  left: number
  top: number
  guides: AlignmentGuide[]
}

export interface BoxBounds {
  left: number
  top: number
  width: number
  height: number
}

export interface GridGeometry {
  /** px between grid points */
  stepX: number
  stepY: number
  /** a vertical gridline every n horizontal steps; 0 draws none */
  everyX: number
  /** a horizontal gridline every n vertical steps */
  everyY: number
  /** px from the page edge, when the grid does not start at the margins */
  origin: { x: number; y: number } | null
}

const spacingOf = (twips: number | undefined): number =>
  (twips !== undefined && twips >= MIN_SPACING_TWIPS ? twips : DEFAULT_GRID_SPACING_TWIPS) /
  TWIPS_PER_PX

export function gridGeometry(grid: DrawingGrid | null | undefined): GridGeometry {
  return {
    stepX: spacingOf(grid?.horizontalSpacing),
    stepY: spacingOf(grid?.verticalSpacing),
    everyX: Math.max(0, grid?.displayHorizontalEvery ?? DEFAULT_GRID_DISPLAY_EVERY),
    // horizontal lines have no off state of their own
    everyY: Math.max(1, grid?.displayVerticalEvery ?? DEFAULT_GRID_DISPLAY_EVERY),
    origin: grid?.ownOrigin
      ? {
          x: (grid.horizontalOrigin ?? 0) / TWIPS_PER_PX,
          y: (grid.verticalOrigin ?? 0) / TWIPS_PER_PX,
        }
      : null,
  }
}

const px = (n: number) => `${Math.round(n * 1000) / 1000}px`

/** the declarations View > Gridlines reads for a document that states a grid */
export function gridlinesCss(grid: DrawingGrid | null | undefined): string {
  if (!grid) return ''
  const g = gridGeometry(grid)
  return [
    `--docs-grid-x:${px(g.stepX * Math.max(1, g.everyX))}`,
    `--docs-grid-y:${px(g.stepY * g.everyY)}`,
    ...(g.everyX === 0 ? ['--docs-grid-columns:none'] : []),
    ...(g.origin
      ? ['--docs-grid-box:padding-box', `--docs-grid-at:${px(g.origin.x)} ${px(g.origin.y)}`]
      : []),
  ].join('; ')
}

const hasTextArea = (b: PageBox) =>
  b.width - b.margin.left - b.margin.right > 0 && b.height - b.margin.top - b.margin.bottom > 0

/** where a page's gridlines go on the page wrap: its text area, the lines counted from the grid's origin */
function pageGridCss(b: PageBox, g: GridGeometry): string {
  return [
    `left:${px(b.left + b.margin.left)}`,
    `top:${px(b.top + b.margin.top)}`,
    `width:${px(b.width - b.margin.left - b.margin.right)}`,
    `height:${px(b.height - b.margin.top - b.margin.bottom)}`,
    ...(g.origin
      ? [`background-position:${px(g.origin.x - b.margin.left)} ${px(g.origin.y - b.margin.top)}`]
      : []),
  ].join(';')
}

/**
 * The gridlines as one layer per page on the page wrap, beside the document.
 * A page keeps its layer from pass to pass, and only a layer whose page moved
 * or changed size is written again. Hands back how many were written.
 */
export function syncPageGrids(
  wrap: HTMLElement,
  boxes: readonly PageBox[],
  g: GridGeometry,
): number {
  let layer = wrap.querySelector<HTMLElement>(':scope > .page-grids')
  const pages = boxes.filter(hasTextArea)
  if (pages.length === 0) {
    layer?.remove()
    return 0
  }
  if (!layer) {
    layer = document.createElement('div')
    layer.className = 'page-grids'
    wrap.appendChild(layer)
  }
  let written = 0
  pages.forEach((box, i) => {
    let el = layer.children[i] as HTMLElement | undefined
    if (!el) {
      el = document.createElement('div')
      el.className = 'page-grid'
      layer.appendChild(el)
    }
    const css = pageGridCss(box, g)
    if (el.dataset.at === css) return
    el.dataset.at = css
    el.dataset.page = String(box.page)
    el.style.cssText = css
    written++
  })
  while (layer.children.length > pages.length) layer.lastElementChild?.remove()
  return written
}

/** Draws the gridlines page by page after every pagination pass, until the returned function is called. */
export function showPageGrids(grid: DrawingGrid | null | undefined): () => void {
  const g = gridGeometry(grid)
  let shown: HTMLElement | null = null
  const stop = onPageBoxes((pass) => {
    if (shown && shown !== pass?.wrap) syncPageGrids(shown, [], g)
    shown = pass?.wrap ?? null
    if (pass) syncPageGrids(pass.wrap, pass.boxes, g)
  })
  return () => {
    stop()
    if (shown) syncPageGrids(shown, [], g)
  }
}

/** the grid point nearest to `value` on an axis that starts at `origin` */
export const snapToStep = (value: number, origin: number, step: number): number =>
  step > 0 ? origin + Math.round((value - origin) / step) * step : value

let active = gridGeometry(null)

export function setActiveDrawingGrid(grid: DrawingGrid | null | undefined): void {
  active = gridGeometry(grid)
}

const stored = (key: string): boolean => {
  try {
    return localStorage.getItem(key) === '1'
  } catch {
    return false
  }
}

const store = (key: string, on: boolean): void => {
  try {
    localStorage.setItem(key, on ? '1' : '0')
  } catch {
    // private mode: the setting lasts for the session's reads only
  }
}

/** "Snap objects to grid": kept on this computer, like Word keeps it out of the file */
export const snapsToGrid = (): boolean => stored(SNAP_KEY)
export const setSnapsToGrid = (on: boolean): void => store(SNAP_KEY, on)

/** "Snap objects to other objects": the sides of the other objects on the page are lines too */
export const snapsToObjects = (): boolean => stored(SNAP_OBJECTS_KEY)
export const setSnapsToObjects = (on: boolean): void => store(SNAP_OBJECTS_KEY, on)

/** "Alignment Guides": green Word-style snap lines for page center, margins, and sibling objects (on by default) */
export const snapsToGuides = (): boolean => {
  try {
    return localStorage.getItem(SNAP_GUIDES_KEY) !== '0'
  } catch {
    return true
  }
}
export const setSnapsToGuides = (on: boolean): void => store(SNAP_GUIDES_KEY, on)

interface ClientGrid {
  x: number
  y: number
  stepX: number
  stepY: number
  zoom: number
  /** full page bounds in client px when the page has measurable layout geometry */
  pageRect: { left: number; top: number; right: number; bottom: number } | null
  /** text-area margin bounds in client px when the page has measurable layout geometry */
  marginRect: { left: number; top: number; right: number; bottom: number } | null
}

/** the grid in client px of the page that shows at `clientY` on the canvas holding `el` */
function clientGrid(el: Element, clientY: number): ClientGrid | null {
  const page = el.closest('.doc-page')
  if (!(page instanceof HTMLElement)) return null
  const zoomEl = page.closest('.doc-zoom')
  const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
  const pass = latestPageBoxes()
  if (pass && pass.boxes.length > 1 && pass.wrap.contains(page)) {
    const wrap = pass.wrap.getBoundingClientRect()
    const box = pageBoxAt(pass.boxes, (clientY - wrap.top) / zoom)
    // the first page keeps the reading below, unless it is centred on a wider paper
    if (box && (box !== pass.boxes[0] || pass.wrap.classList.contains('paper-mixed'))) {
      const pLeft = wrap.left + box.left * zoom
      const pTop = wrap.top + box.top * zoom
      const pRight = pLeft + box.width * zoom
      const pBottom = pTop + box.height * zoom
      const hasGeom = box.width > 0 && box.height > 0
      return {
        x: wrap.left + (box.left + (active.origin?.x ?? box.margin.left)) * zoom,
        y: wrap.top + (box.top + (active.origin?.y ?? box.margin.top)) * zoom,
        stepX: active.stepX * zoom,
        stepY: active.stepY * zoom,
        zoom,
        pageRect: hasGeom ? { left: pLeft, top: pTop, right: pRight, bottom: pBottom } : null,
        marginRect: hasGeom
          ? {
              left: pLeft + box.margin.left * zoom,
              top: pTop + box.margin.top * zoom,
              right: pRight - box.margin.right * zoom,
              bottom: pBottom - box.margin.bottom * zoom,
            }
          : null,
      }
    }
  }
  const rect = page.getBoundingClientRect()
  const style = getComputedStyle(page)
  const padL = parseFloat(style.paddingLeft) || 0
  const padR = parseFloat(style.paddingRight) || 0
  const padT = parseFloat(style.paddingTop) || 0
  const padB = parseFloat(style.paddingBottom) || 0
  const inset = (edge: 'Left' | 'Top') =>
    active.origin
      ? (edge === 'Left' ? page.clientLeft : page.clientTop) +
        (edge === 'Left' ? active.origin.x : active.origin.y)
      : (edge === 'Left' ? page.clientLeft : page.clientTop) + (edge === 'Left' ? padL : padT)
  const hasGeom = rect.width > 0 && rect.height > 0
  return {
    x: rect.left + inset('Left') * zoom,
    y: rect.top + inset('Top') * zoom,
    stepX: active.stepX * zoom,
    stepY: active.stepY * zoom,
    zoom,
    pageRect: hasGeom
      ? { left: rect.left, top: rect.top, right: rect.right, bottom: rect.bottom }
      : null,
    marginRect: hasGeom
      ? {
          left: rect.left + (page.clientLeft + padL) * zoom,
          top: rect.top + (page.clientTop + padT) * zoom,
          right: rect.right - padR * zoom,
          bottom: rect.bottom - padB * zoom,
        }
      : null,
  }
}

type DragEvent = Pick<MouseEvent, 'clientX' | 'clientY'> &
  Partial<Pick<MouseEvent, 'metaKey' | 'altKey'>>

const MAC = typeof navigator !== 'undefined' && /mac/i.test(navigator.platform)

/** the key held to let go of the grid for this drag: Command on a Mac, Alt elsewhere */
export const overridesSnap = (e: DragEvent): boolean => (MAC ? e.metaKey : e.altKey) === true

/** collect page center, page margins, sibling edges, and sibling centers in client px */
export function pageAlignmentTargets(
  el: Element,
  clientY: number,
  options?: { includePage?: boolean; includeSiblings?: boolean },
): { x: SnapTarget[]; y: SnapTarget[]; zoom: number } {
  const x: SnapTarget[] = []
  const y: SnapTarget[] = []
  const grid = clientGrid(el, clientY)
  const zoom = grid?.zoom ?? 1
  const includePage = options?.includePage ?? true
  const includeSiblings = options?.includeSiblings ?? true

  if (includePage && grid?.pageRect && grid.marginRect) {
    const p = grid.pageRect
    const m = grid.marginRect
    // Page margins (L/R/T/B)
    x.push(
      { pos: m.left, start: p.top, end: p.bottom, kind: 'page-margin' },
      { pos: m.right, start: p.top, end: p.bottom, kind: 'page-margin' },
    )
    y.push(
      { pos: m.top, start: p.left, end: p.right, kind: 'page-margin' },
      { pos: m.bottom, start: p.left, end: p.right, kind: 'page-margin' },
    )
    // Page center (H & V)
    const pageCenterX = (p.left + p.right) / 2
    const pageCenterY = (p.top + p.bottom) / 2
    x.push({ pos: pageCenterX, start: p.top, end: p.bottom, kind: 'page-center' })
    y.push({ pos: pageCenterY, start: p.left, end: p.right, kind: 'page-center' })
    // Margin-box center when margins are asymmetric
    const marginCenterX = (m.left + m.right) / 2
    const marginCenterY = (m.top + m.bottom) / 2
    if (Math.abs(marginCenterX - pageCenterX) > 1) {
      x.push({ pos: marginCenterX, start: p.top, end: p.bottom, kind: 'page-center' })
    }
    if (Math.abs(marginCenterY - pageCenterY) > 1) {
      y.push({ pos: marginCenterY, start: p.left, end: p.right, kind: 'page-center' })
    }
  }

  if (includeSiblings) {
    const page = el.closest('.doc-page')
    if (page) {
      for (const other of page.querySelectorAll(OBJECTS)) {
        if (other === el || other.contains(el) || el.contains(other)) continue
        const box = other.getBoundingClientRect()
        if (box.width <= 0 || box.height <= 0) continue
        if (box.bottom < 0 || box.top > window.innerHeight) continue
        x.push(
          { pos: box.left, start: box.top, end: box.bottom, kind: 'sibling-edge' },
          { pos: box.right, start: box.top, end: box.bottom, kind: 'sibling-edge' },
          {
            pos: box.left + box.width / 2,
            start: box.top,
            end: box.bottom,
            kind: 'sibling-center',
          },
        )
        y.push(
          { pos: box.top, start: box.left, end: box.right, kind: 'sibling-edge' },
          { pos: box.bottom, start: box.left, end: box.right, kind: 'sibling-edge' },
          {
            pos: box.top + box.height / 2,
            start: box.left,
            end: box.right,
            kind: 'sibling-center',
          },
        )
      }
    }
  }

  return { x, y, zoom }
}

/**
 * Pure alignment snap calculation: snaps moving object edges AND centers to
 * page center, page margins, sibling edges, and sibling centers within thresholdPx.
 */
export function computeAlignmentSnap(
  moving: BoxBounds,
  targets: { x: readonly SnapTarget[]; y: readonly SnapTarget[] },
  thresholdPx = OBJECT_SNAP_PX,
): AlignmentSnapResult {
  const snapAxis = (
    axis: 'x' | 'y',
    start: number,
    size: number,
    perpStart: number,
    perpSize: number,
    list: readonly SnapTarget[],
  ): { nextStart: number; guide: AlignmentGuide | null } => {
    let bestShift: number | null = null
    let bestTarget: SnapTarget | null = null
    const anchors = size > 0 ? [start, start + size / 2, start + size] : [start]

    for (const target of list) {
      for (const anchor of anchors) {
        const shift = target.pos - anchor
        if (
          Math.abs(shift) <= thresholdPx &&
          (bestShift === null || Math.abs(shift) < Math.abs(bestShift))
        ) {
          bestShift = shift
          bestTarget = target
        }
      }
    }

    if (bestShift === null || !bestTarget) {
      return { nextStart: start, guide: null }
    }

    const nextStart = start + bestShift
    const isPageGuide = bestTarget.kind === 'page-center' || bestTarget.kind === 'page-margin'
    const lineStart = isPageGuide ? bestTarget.start : Math.min(bestTarget.start, perpStart)
    const lineEnd = isPageGuide ? bestTarget.end : Math.max(bestTarget.end, perpStart + perpSize)
    return {
      nextStart,
      guide: {
        axis,
        pos: bestTarget.pos,
        start: lineStart,
        end: lineEnd,
        kind: bestTarget.kind,
      },
    }
  }

  const rx = snapAxis('x', moving.left, moving.width, moving.top, moving.height, targets.x)
  const ry = snapAxis('y', moving.top, moving.height, rx.nextStart, moving.width, targets.y)
  const guides: AlignmentGuide[] = []
  if (rx.guide) guides.push(rx.guide)
  if (ry.guide) guides.push(ry.guide)
  return { left: rx.nextStart, top: ry.nextStart, guides }
}

/** Paint crisp Word-style green alignment guide lines in a fixed overlay layer. */
export function renderAlignmentGuides(guides: readonly AlignmentGuide[]): void {
  if (typeof document === 'undefined') return
  if (guides.length === 0) {
    clearAlignmentGuides()
    return
  }
  let layer = document.querySelector<HTMLElement>(`body > .${GUIDE_LAYER_CLASS}`)
  if (!layer) {
    layer = document.createElement('div')
    layer.className = GUIDE_LAYER_CLASS
    layer.setAttribute('aria-hidden', 'true')
    layer.style.position = 'fixed'
    layer.style.inset = '0'
    layer.style.pointerEvents = 'none'
    layer.style.zIndex = '9999'
    document.body.appendChild(layer)
  }
  layer.replaceChildren()
  for (const g of guides) {
    const line = document.createElement('div')
    line.className = `doc-align-guide-line doc-align-guide-line--${g.axis}`
    line.dataset.guideKind = g.kind
    line.style.position = 'fixed'
    line.style.pointerEvents = 'none'
    line.style.background = 'var(--success)'
    if (g.axis === 'x') {
      line.style.left = `${Math.round(g.pos)}px`
      line.style.top = `${Math.round(g.start)}px`
      line.style.width = '1px'
      line.style.height = `${Math.max(1, Math.round(g.end - g.start))}px`
    } else {
      line.style.left = `${Math.round(g.start)}px`
      line.style.top = `${Math.round(g.pos)}px`
      line.style.width = `${Math.max(1, Math.round(g.end - g.start))}px`
      line.style.height = '1px'
    }
    layer.appendChild(line)
  }
}

/** Remove any active alignment guide lines (call on pointerup / drag end). */
export function clearAlignmentGuides(): void {
  if (typeof document === 'undefined') return
  document.querySelector(`body > .${GUIDE_LAYER_CLASS}`)?.remove()
}

interface Snapper {
  /** where a span starting at `start` goes: alignment guides / sibling sides first, else grid */
  place(
    axis: 'x' | 'y',
    start: number,
    size: number,
    perpStart?: number,
    perpSize?: number,
  ): {
    pos: number
    guide: AlignmentGuide | null
  }
}

/** what this drag snaps to, on the page showing at `clientY`; null when it snaps to nothing */
function snapperFor(el: Element, e: DragEvent, clientY: number): Snapper | null {
  if (overridesSnap(e)) return null
  const toGrid = snapsToGrid()
  const toObjects = snapsToObjects()
  const grid = clientGrid(el, clientY)
  if (!grid) return null
  const hasPageGeom = !!grid.pageRect
  const toGuides = snapsToGuides() && hasPageGeom
  if (!toGrid && !toObjects && !toGuides) return null

  const targets =
    toObjects || toGuides
      ? pageAlignmentTargets(el, clientY, {
          includePage: toGuides,
          includeSiblings: toObjects || toGuides,
        })
      : { x: [], y: [], zoom: grid.zoom }
  const reach = OBJECT_SNAP_PX * grid.zoom

  return {
    place(axis, start, size, perpStart = 0, perpSize = 0) {
      const list = axis === 'x' ? targets.x : targets.y
      if (list.length > 0) {
        const res = computeAlignmentSnap(
          axis === 'x'
            ? { left: start, top: perpStart, width: size, height: perpSize }
            : { left: perpStart, top: start, width: perpSize, height: size },
          axis === 'x' ? { x: list, y: [] } : { x: [], y: list },
          reach,
        )
        const guide = res.guides[0] ?? null
        if (guide) {
          return { pos: axis === 'x' ? res.left : res.top, guide }
        }
      }
      if (!toGrid) return { pos: start, guide: null }
      return {
        pos: snapToStep(start, grid[axis], axis === 'x' ? grid.stepX : grid.stepY),
        guide: null,
      }
    },
  }
}

/** the pointer of `e`, moved onto the nearest grid point */
export function snappedPoint(el: Element, e: DragEvent): { x: number; y: number } {
  const snap = snapperFor(el, e, e.clientY)
  if (!snap) return { x: e.clientX, y: e.clientY }
  return { x: snap.place('x', e.clientX, 0).pos, y: snap.place('y', e.clientY, 0).pos }
}

/**
 * The pointer of a move drag that began at `start` with the object's box at
 * `box`: where the pointer has to be for the box to sit on a page/sibling
 * alignment guide or on the drawing grid. Paints green alignment guides when
 * snapped (caller must call clearAlignmentGuides() on drag end).
 */
export function snappedDragPointer(
  el: Element,
  start: { x: number; y: number },
  box: { left: number; top: number; width?: number; height?: number },
  e: DragEvent,
): { x: number; y: number } {
  const left = box.left + (e.clientX - start.x)
  const top = box.top + (e.clientY - start.y)
  const width = box.width ?? 0
  const height = box.height ?? 0
  const snap = snapperFor(el, e, top)
  if (!snap) {
    clearAlignmentGuides()
    return { x: e.clientX, y: e.clientY }
  }
  const rx = snap.place('x', left, width, top, height)
  const ry = snap.place('y', top, height, rx.pos, width)
  const guides: AlignmentGuide[] = []
  if (rx.guide) guides.push(rx.guide)
  if (ry.guide) guides.push(ry.guide)
  renderAlignmentGuides(guides)
  return {
    x: e.clientX + rx.pos - left,
    y: e.clientY + ry.pos - top,
  }
}

export interface ResizeDrag {
  /** the object's box in client px when the drag began */
  box: { left: number; top: number; right: number; bottom: number }
  zoom: number
  /** the size the drag began at, in page px */
  start: { w: number; h: number }
  /** the side each axis moves; null for an axis the handle leaves alone */
  x: 'left' | 'right' | null
  y: 'top' | 'bottom' | null
  /** a corner that keeps the proportions: one side snaps and the other follows */
  locked?: boolean
  min: { w: number; h: number }
}

/** the size of a handle drag, in page px, with its moving sides taken to the grid/guides */
export function snappedResize(
  el: Element,
  drag: ResizeDrag,
  size: { w: number; h: number },
  e: DragEvent,
): { w: number; h: number } {
  const snap = snapperFor(el, e, drag.box.top)
  if (!snap) {
    clearAlignmentGuides()
    return size
  }
  const { box, zoom, start } = drag
  let { w, h } = size
  const guides: AlignmentGuide[] = []
  if (drag.x) {
    const out = drag.x === 'right' ? 1 : -1
    const from = box[drag.x]
    const res = snap.place('x', from + out * (w - start.w) * zoom, 0, box.top, box.bottom - box.top)
    const next = start.w + (out * (res.pos - from)) / zoom
    if (next >= drag.min.w) {
      if (drag.locked) h = (h * next) / w
      w = next
      if (res.guide) guides.push(res.guide)
    }
  }
  if (drag.y && !(drag.locked && drag.x)) {
    const out = drag.y === 'bottom' ? 1 : -1
    const from = box[drag.y]
    const res = snap.place(
      'y',
      from + out * (h - start.h) * zoom,
      0,
      box.left,
      box.right - box.left,
    )
    const next = start.h + (out * (res.pos - from)) / zoom
    if (next >= drag.min.h) {
      if (drag.locked) w = (w * next) / h
      h = next
      if (res.guide) guides.push(res.guide)
    }
  }
  renderAlignmentGuides(guides)
  return { w, h }
}

/**
 * The drag of a handle on the box `el` shows as: null for a rotated box,
 * whose sides are not the ones the grid would hold. A side that moves with
 * the text flow (`floats` false) is left alone.
 */
export function resizeDragOf(
  el: Element,
  zoom: number,
  start: { w: number; h: number },
  handle: { west?: boolean; east?: boolean; north?: boolean; south?: boolean },
  options: { floats: boolean; locked?: boolean; min: { w: number; h: number } },
): ResizeDrag | null {
  const box = el.getBoundingClientRect()
  if (el instanceof HTMLElement) {
    const turned = (shown: number, laidOut: number) => Math.abs(shown - laidOut * zoom) > 1.5
    if (turned(box.width, el.offsetWidth) || turned(box.height, el.offsetHeight)) return null
  }
  const x = handle.east ? 'right' : handle.west && options.floats ? 'left' : null
  const y = handle.south ? 'bottom' : handle.north && options.floats ? 'top' : null
  if (!x && !y) return null
  return { box, zoom, start, x, y, locked: options.locked, min: options.min }
}

export type ResizeHandleDirection = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'

export interface ModifiedResizeInput {
  handle: ResizeHandleDirection
  startW: number
  startH: number
  dx: number
  dy: number
  /** true for image corners (default locked); false for shapes/edges (default unlocked) */
  defaultLockAspect: boolean
  /** Shift toggles aspect-ratio lock */
  shiftKey: boolean
  /** Ctrl scales symmetrically around the box center */
  ctrlKey: boolean
  minW?: number
  minH?: number
  maxW?: number
  maxH?: number
  lockH?: boolean
}

export interface ModifiedResizeOutput {
  w: number
  h: number
  /** top-left offset shift in px (for floating objects) */
  shiftX: number
  shiftY: number
  aspectLocked: boolean
  symmetric: boolean
}

/**
 * Pure 8-handle resize geometry supporting Shift (aspect-ratio lock toggle)
 * and Ctrl (center-symmetric scaling) for both images and shapes/textboxes/charts.
 */
export function computeModifiedResize(input: ModifiedResizeInput): ModifiedResizeOutput {
  const {
    handle,
    startW,
    startH,
    dx,
    dy,
    defaultLockAspect,
    shiftKey,
    ctrlKey,
    minW = 12,
    minH = 8,
    maxW = Infinity,
    maxH = Infinity,
    lockH = false,
  } = input
  const west = handle.includes('w')
  const east = handle.includes('e')
  const north = handle.includes('n')
  const south = handle.includes('s')
  const corner = (west || east) && (north || south)
  const aspectLocked = !lockH && defaultLockAspect !== shiftKey
  const sym = ctrlKey ? 2 : 1
  const aspect = startW / Math.max(1, startH)

  let w = startW
  let h = startH

  if (corner) {
    const sx = west ? -1 : 1
    const sy = north ? -1 : 1
    if (aspectLocked) {
      const delta =
        (dx * sym * sx * startW + dy * sym * sy * startH) /
        Math.max(1, startW * startW + startH * startH)
      const minScale = Math.max(minW / startW, minH / startH)
      const maxScale = Math.min(maxW / startW, maxH / startH)
      const scale = Math.min(maxScale, Math.max(minScale, 1 + delta))
      w = startW * scale
      h = startH * scale
    } else {
      w = Math.min(maxW, Math.max(minW, startW + dx * sx * sym))
      h = lockH ? startH : Math.min(maxH, Math.max(minH, startH + dy * sy * sym))
    }
  } else if (west || east) {
    const sx = west ? -1 : 1
    w = Math.min(maxW, Math.max(minW, startW + dx * sx * sym))
    if (aspectLocked) {
      h = Math.min(maxH, Math.max(minH, w / aspect))
      w = Math.min(maxW, Math.max(minW, h * aspect))
    }
  } else if (north || south) {
    const sy = north ? -1 : 1
    h = lockH ? startH : Math.min(maxH, Math.max(minH, startH + dy * sy * sym))
    if (aspectLocked) {
      w = Math.min(maxW, Math.max(minW, h * aspect))
      h = Math.min(maxH, Math.max(minH, w / aspect))
    }
  }

  let shiftX = 0
  let shiftY = 0
  if (ctrlKey) {
    shiftX = -(w - startW) / 2
    shiftY = -(h - startH) / 2
  } else {
    if (west) shiftX = startW - w
    else if (!east && aspectLocked) shiftX = -(w - startW) / 2
    if (north) shiftY = startH - h
    else if (!south && aspectLocked) shiftY = -(h - startH) / 2
  }

  return {
    w,
    h,
    shiftX: shiftX || 0,
    shiftY: shiftY || 0,
    aspectLocked,
    symmetric: ctrlKey,
  }
}
