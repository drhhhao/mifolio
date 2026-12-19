import type { EditorView } from '@tiptap/pm/view'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { columnResizingPluginKey } from '@tiptap/pm/tables'
import { formatLength, measurementUnit, type MeasurementUnit } from '../units'
import { t, type StringKey } from '../i18n/locale'
import {
  MIN_TABLE_COLUMN_PX,
  fitColumnWidths,
  setTableGridAtCell,
  tableGridAtCell,
} from './table-sizing'

export const tableColumnDragKey = new PluginKey('docTableColumnDrag')

export type ColumnDragMode = 'normal' | 'shift' | 'ctrl'

export interface ColumnDragMeasurement {
  widthsPx: number[]
  col: number
  tableRect: { left: number; top: number; width: number }
  active: boolean
}

let activeMeasurement: ColumnDragMeasurement | null = null
const measurementListeners = new Set<(m: ColumnDragMeasurement | null) => void>()

export function subscribeColumnDragMeasurement(
  listener: (m: ColumnDragMeasurement | null) => void,
): () => void {
  measurementListeners.add(listener)
  return () => {
    measurementListeners.delete(listener)
  }
}

export function currentColumnDragMeasurement(): ColumnDragMeasurement | null {
  return activeMeasurement
}

export function emitColumnDragMeasurement(m: ColumnDragMeasurement | null): void {
  activeMeasurement = m
  for (const listener of measurementListeners) listener(m)
}

const UNIT_ABBR: Record<MeasurementUnit, StringKey> = {
  in: 'appUnitInAbbr',
  cm: 'appUnitCmAbbr',
  mm: 'appUnitMmAbbr',
  pt: 'appUnitPtAbbr',
  pi: 'appUnitPiAbbr',
}

function formatPxWidth(px: number): string {
  const unit = measurementUnit()
  return formatLength(Math.round(px * 15), unit, t(UNIT_ABBR[unit]))
}

/**
 * Word's border drag: an inner border trades width between the two columns it
 * separates, so the table keeps its width; the last column's right border moves
 * the table edge, up to the section content width. `delta` is in model px.
 */
export function dragColumnBorder(
  start: readonly number[],
  col: number,
  delta: number,
  maxTotal: number,
  minimum = MIN_TABLE_COLUMN_PX,
): number[] {
  const widths = start.slice()
  if (col < 0 || col >= widths.length || !Number.isFinite(delta)) return widths
  if (col < widths.length - 1) {
    const pair = widths[col] + widths[col + 1]
    const floor = Math.min(minimum, pair / 2)
    const left = Math.min(pair - floor, Math.max(floor, widths[col] + delta))
    widths[col] = left
    widths[col + 1] = pair - left
    return widths
  }
  const total = widths.reduce((sum, width) => sum + width, 0)
  // a grid already wider than the page may shrink but never grow further
  const room = Math.max(0, maxTotal - total)
  const floor = Math.min(minimum, widths[col])
  widths[col] = Math.min(widths[col] + room, Math.max(floor, widths[col] + delta))
  return widths
}

/**
 * Word's Shift+drag column border: resizes ONLY the left column (`col`) and
 * shifts all columns to its right intact, changing total table width within
 * `maxTotal` (an already over-wide table may shrink, never grow further).
 */
export function dragColumnBorderShift(
  start: readonly number[],
  col: number,
  delta: number,
  maxTotal: number,
  minimum = MIN_TABLE_COLUMN_PX,
): number[] {
  const widths = start.slice()
  if (col < 0 || col >= widths.length || !Number.isFinite(delta)) return widths
  const total = widths.reduce((sum, width) => sum + width, 0)
  const room = Math.max(0, maxTotal - total)
  const floor = Math.min(minimum, widths[col])
  widths[col] = Math.min(widths[col] + room, Math.max(floor, widths[col] + delta))
  return widths
}

/**
 * Word's Ctrl+drag column border: resizes the left column (`col`) and
 * distributes the opposite delta proportionally across ALL columns to its right,
 * keeping total table width constant. On the last border (no right columns),
 * falls back to normal right-edge resize.
 */
export function dragColumnBorderCtrl(
  start: readonly number[],
  col: number,
  delta: number,
  maxTotal: number,
  minimum = MIN_TABLE_COLUMN_PX,
): number[] {
  const widths = start.slice()
  if (col < 0 || col >= widths.length || !Number.isFinite(delta)) return widths
  if (col >= widths.length - 1) {
    return dragColumnBorder(start, col, delta, maxTotal, minimum)
  }
  const floors = widths.map((w) => Math.min(minimum, w))
  const rightIndexes: number[] = []
  for (let i = col + 1; i < widths.length; i++) rightIndexes.push(i)

  const rightCapacity = rightIndexes.reduce((sum, i) => sum + Math.max(0, widths[i] - floors[i]), 0)
  const actualDelta = Math.min(rightCapacity, Math.max(floors[col] - widths[col], delta))
  if (Math.abs(actualDelta) < 1e-9) return widths

  widths[col] = start[col] + actualDelta
  if (actualDelta < 0) {
    // growing right columns proportionally to their starting widths
    const gain = -actualDelta
    const rightTotal = rightIndexes.reduce((sum, i) => sum + start[i], 0)
    for (const i of rightIndexes) {
      const share = rightTotal > 0 ? start[i] / rightTotal : 1 / rightIndexes.length
      widths[i] = start[i] + gain * share
    }
    return widths
  }

  // shrinking right columns proportionally, clamping any column that hits its floor
  let remaining = actualDelta
  let active = rightIndexes.slice()
  while (remaining > 1e-6 && active.length > 0) {
    const activeTotal = active.reduce((sum, i) => sum + widths[i], 0)
    const nextActive: number[] = []
    let took = 0
    for (const i of active) {
      const share = activeTotal > 0 ? widths[i] / activeTotal : 1 / active.length
      const want = remaining * share
      const avail = Math.max(0, widths[i] - floors[i])
      if (want >= avail - 1e-6) {
        widths[i] = floors[i]
        took += avail
      } else {
        widths[i] -= want
        took += want
        nextActive.push(i)
      }
    }
    if (took <= 1e-9) break
    remaining -= took
    active = nextActive
  }
  return widths
}

/** Dispatch border drag calculation by active modifier mode. */
export function computeDraggedColumnWidths(
  start: readonly number[],
  col: number,
  delta: number,
  maxTotal: number,
  mode: ColumnDragMode = 'normal',
  minimum = MIN_TABLE_COLUMN_PX,
): number[] {
  if (mode === 'shift') return dragColumnBorderShift(start, col, delta, maxTotal, minimum)
  if (mode === 'ctrl') return dragColumnBorderCtrl(start, col, delta, maxTotal, minimum)
  return dragColumnBorder(start, col, delta, maxTotal, minimum)
}

/**
 * Word's double-click on a column border: AutoFit column `col` to its natural
 * content width. Trades with the adjacent column when the target fits within
 * the pair, or proportionally fits the rest of the grid within `maxTotal`.
 */
export function autoFitColumnWidths(
  start: readonly number[],
  col: number,
  contentWidthPx: number,
  maxTotal: number,
  minimum = MIN_TABLE_COLUMN_PX,
): number[] {
  if (col < 0 || col >= start.length || !Number.isFinite(contentWidthPx)) return start.slice()
  const total = start.reduce((sum, width) => sum + width, 0)
  const limit = Math.max(maxTotal, total)
  const floor = Math.min(minimum, start[col])
  const desired = Math.max(floor, Math.min(limit, contentWidthPx))
  if (col < start.length - 1) {
    const pair = start[col] + start[col + 1]
    const nextFloor = Math.min(minimum, start[col + 1])
    if (desired <= pair - nextFloor) {
      return dragColumnBorder(start, col, desired - start[col], limit, minimum)
    }
  }
  const requested = new Map<number, number>([[col, desired]])
  return fitColumnWidths(start.slice(), requested, limit, minimum)
}

/**
 * Measure the natural content width (in CSS px) of column `col` across all
 * single-column cells of `table`. Falls back cleanly in headless/jsdom tests
 * where layout geometry is zero.
 */
export function measureColumnContentWidth(
  table: HTMLTableElement,
  col: number,
  minimum = MIN_TABLE_COLUMN_PX,
): number {
  let maxContent = 0
  const rows = Array.from(table.rows)
  for (const row of rows) {
    if (row.classList.contains('page-gap')) continue
    let gridCol = 0
    for (const cell of Array.from(row.cells)) {
      const span = cell.colSpan || 1
      if (gridCol === col && span === 1) {
        const cs = getComputedStyle(cell)
        const chrome =
          (parseFloat(cs.paddingLeft) || 0) +
          (parseFloat(cs.paddingRight) || 0) +
          (parseFloat(cs.borderLeftWidth) || 0) +
          (parseFloat(cs.borderRightWidth) || 0) +
          8
        let inner = 0
        try {
          const range = table.ownerDocument.createRange()
          range.selectNodeContents(cell)
          const rect = range.getBoundingClientRect()
          if (rect.width > 0) inner = rect.width
        } catch {
          /* jsdom Range.getBoundingClientRect may be absent */
        }
        if (!(inner > 0)) {
          // measure widest child block or fallback to text length heuristic
          for (const child of Array.from(cell.children)) {
            const w = (child as HTMLElement).scrollWidth || (child as HTMLElement).offsetWidth
            if (w > inner) inner = w
          }
          if (!(inner > 0)) {
            const text = (cell.textContent ?? '').trim()
            if (text) inner = text.length * 7.5
          }
        }
        maxContent = Math.max(maxContent, inner + chrome)
      }
      gridCol += span
    }
  }
  return Math.max(minimum, Math.ceil(maxContent))
}

/**
 * Word's corner drag: the whole grid scales with the pointer so columns keep
 * their proportions; the table never grows past the section content width.
 */
export function scaleTableGrid(
  start: readonly number[],
  delta: number,
  maxTotal: number,
  minimum = MIN_TABLE_COLUMN_PX,
): number[] {
  const total = start.reduce((sum, width) => sum + width, 0)
  if (!(total > 0) || !Number.isFinite(delta)) return start.slice()
  // uniform scaling stops once the narrowest column reaches the minimum
  const minFactor = Math.max(...start.map((width) => Math.min(minimum, width) / width))
  const target = Math.min(Math.max(maxTotal, total), Math.max(total * minFactor, total + delta))
  return start.map((width) => (width / total) * target)
}

function tableDomAt(view: EditorView, tableStart: number): HTMLTableElement | null {
  let dom: Node | null = view.domAtPos(tableStart).node
  while (dom && dom.nodeName !== 'TABLE') dom = dom.parentNode
  return dom as HTMLTableElement | null
}

function sectionContentWidth(view: EditorView, fallback: number): number {
  const raw = getComputedStyle(view.dom).getPropertyValue('--section-content-w')
  const width = Number.parseFloat(raw)
  return Number.isFinite(width) && width > 0 ? width : fallback
}

export interface Preview {
  table: HTMLTableElement
  colgroup: HTMLElement
  /** inline styles to put back when the drag ends without a commit */
  tableStyle: string | null
  colStyles: (string | null)[]
  createdCols: HTMLElement[]
}

export function startPreview(table: HTMLTableElement, columns: number): Preview | null {
  const colgroup = table.firstElementChild as HTMLElement | null
  if (!colgroup || colgroup.tagName !== 'COLGROUP') return null
  const createdCols: HTMLElement[] = []
  while (colgroup.children.length < columns) {
    const col = document.createElement('col')
    colgroup.appendChild(col)
    createdCols.push(col)
  }
  const cols = Array.from(colgroup.children) as HTMLElement[]
  return {
    table,
    colgroup,
    tableStyle: table.getAttribute('style'),
    colStyles: cols.map((col) => col.getAttribute('style')),
    createdCols,
  }
}

/**
 * Paint a grid onto the table the way renderHTML will after the commit
 * (colgroup percentages of a fixed table width), so the preview is the result.
 */
export function paintPreview(preview: Preview, widths: number[], tableCssWidth: number): void {
  const total = widths.reduce((sum, width) => sum + width, 0)
  const { table, colgroup } = preview
  table.style.width = `${tableCssWidth}px`
  table.style.maxWidth = 'none'
  table.style.tableLayout = 'fixed'
  const cols = Array.from(colgroup.children) as HTMLElement[]
  widths.forEach((width, index) => {
    if (cols[index]) cols[index].style.width = `${((width / total) * 100).toFixed(4)}%`
  })
}

export function restorePreview(preview: Preview): void {
  const { table, colgroup, tableStyle, colStyles, createdCols } = preview
  if (tableStyle === null) table.removeAttribute('style')
  else table.setAttribute('style', tableStyle)
  const cols = Array.from(colgroup.children) as HTMLElement[]
  cols.forEach((col, index) => {
    const style = colStyles[index]
    if (style === null || style === undefined) col.removeAttribute('style')
    else col.setAttribute('style', style)
  })
  for (const col of createdCols) col.remove()
}

function dragModeOf(event: {
  shiftKey: boolean
  ctrlKey: boolean
  metaKey: boolean
}): ColumnDragMode {
  if (event.shiftKey) return 'shift'
  if (event.ctrlKey || event.metaKey) return 'ctrl'
  return 'normal'
}

/** Floating live column-width readout rendered above the table during Alt+drag. */
function createAltReadout(doc: Document) {
  const el = doc.createElement('div')
  el.className = 'doc-table-alt-readout'
  el.setAttribute('data-testid', 'table-alt-readout')
  el.style.display = 'none'
  doc.body.appendChild(el)
  return {
    update(table: HTMLTableElement, widths: readonly number[], visible: boolean) {
      if (!visible) {
        el.style.display = 'none'
        return
      }
      const rect = table.getBoundingClientRect()
      el.style.display = 'flex'
      el.style.left = `${rect.left}px`
      el.style.top = `${Math.max(4, rect.top - 22)}px`
      el.style.width = `${Math.max(1, rect.width)}px`
      const total = widths.reduce((sum, w) => sum + w, 0) || 1
      el.innerHTML = ''
      widths.forEach((w) => {
        const seg = doc.createElement('span')
        seg.className = 'doc-table-alt-readout-seg'
        seg.style.width = `${((w / total) * 100).toFixed(4)}%`
        seg.textContent = formatPxWidth(w)
        el.appendChild(seg)
      })
    },
    remove() {
      el.remove()
    },
  }
}

/**
 * Starts a Word-style border drag when prosemirror-tables has a live resize
 * handle. Runs before the library's own mousedown so its single-column preview
 * (which let the whole table shrink or spill past the margin, genoffice#1156)
 * never starts; the library still owns hover detection and the handle widget.
 *
 * Modifiers (Word parity):
 *  - default:     trade width between the two neighbouring columns
 *  - Shift+drag:  resize only the left column, shifting columns to the right
 *  - Ctrl+drag:   resize the left column, distributing delta across all right columns
 *  - Alt+drag:    smooth unsnapped drag + live column width measurements
 */
function startDrag(view: EditorView, event: MouseEvent): boolean {
  if (!view.editable || event.button !== 0) return false
  const resize = columnResizingPluginKey.getState(view.state) as
    { activeHandle: number; dragging: unknown } | undefined
  if (!resize || resize.activeHandle < 0 || resize.dragging) return false
  const cellPos = resize.activeHandle
  const $cell = view.state.doc.resolve(cellPos)
  const tableStart = $cell.start(-1)
  const table = tableDomAt(view, tableStart)
  if (!table) return false
  const maxWidth = sectionContentWidth(view, table.parentElement?.clientWidth || 624)
  const grid = tableGridAtCell(view.state, cellPos, maxWidth)
  if (!grid) return false
  const started = startPreview(table, grid.widths.length)
  if (!started) return false
  const preview: Preview = started

  const start = grid.widths
  const startTotal = start.reduce((sum, width) => sum + width, 0)
  const rect = table.getBoundingClientRect()
  // screen px per model px: folds in the canvas zoom and any clamp of the
  // rendered width, so the border stays under the pointer at every zoom
  const screenPerModel = rect.width > 0 ? rect.width / startTotal : 1
  // CSS px per model px (CSS zoom leaves offsetWidth unscaled)
  const cssPerModel = table.offsetWidth > 0 ? table.offsetWidth / startTotal : 1
  const rtl = getComputedStyle(table).direction === 'rtl'
  const startX = event.clientX
  const win = view.dom.ownerDocument.defaultView ?? window
  const readout = createAltReadout(view.dom.ownerDocument)
  let lastClientX = startX
  let current = start

  const widthsAt = (
    clientX: number,
    mods: { shiftKey: boolean; ctrlKey: boolean; metaKey: boolean; altKey: boolean },
  ): number[] => {
    const rawDelta = ((clientX - startX) / screenPerModel) * (rtl ? -1 : 1)
    const delta = mods.altKey ? rawDelta : rawDelta
    return computeDraggedColumnWidths(
      start,
      grid.col,
      delta,
      Math.max(maxWidth, startTotal),
      dragModeOf(mods),
    )
  }
  const paint = (widths: number[], showAlt: boolean) => {
    const total = widths.reduce((sum, width) => sum + width, 0)
    paintPreview(preview, widths, total * cssPerModel)
    readout.update(table, widths, showAlt)
    if (showAlt) {
      const liveRect = table.getBoundingClientRect()
      emitColumnDragMeasurement({
        widthsPx: widths.slice(),
        col: grid.col,
        tableRect: { left: liveRect.left, top: liveRect.top, width: liveRect.width },
        active: true,
      })
    } else if (activeMeasurement) {
      emitColumnDragMeasurement(null)
    }
  }

  const cleanup = () => {
    win.removeEventListener('mousemove', move)
    win.removeEventListener('mouseup', finish)
    win.removeEventListener('keydown', onKey, true)
    win.removeEventListener('keyup', onKeyUp, true)
    readout.remove()
    emitColumnDragMeasurement(null)
    view.dispatch(view.state.tr.setMeta(columnResizingPluginKey, { setDragging: null }))
  }
  function move(moveEvent: MouseEvent) {
    // the button came up outside the window
    if (moveEvent.buttons === 0) return finish(moveEvent)
    lastClientX = moveEvent.clientX
    current = widthsAt(moveEvent.clientX, moveEvent)
    paint(current, moveEvent.altKey)
  }
  function finish(upEvent: MouseEvent) {
    current = widthsAt(upEvent.clientX, upEvent)
    cleanup()
    const changed = current.some((width, index) => Math.abs(width - start[index]) > 0.01)
    // the commit re-renders the table from the model (same grid as the preview)
    if (!changed || !setTableGridAtCell(cellPos, current)(view.state, view.dispatch)) {
      restorePreview(preview)
    }
  }
  function onKey(keyEvent: KeyboardEvent) {
    if (keyEvent.key === 'Escape') {
      keyEvent.preventDefault()
      keyEvent.stopPropagation()
      cleanup()
      restorePreview(preview)
      return
    }
    if (keyEvent.key === 'Alt' || keyEvent.key === 'Shift' || keyEvent.key === 'Control') {
      current = widthsAt(lastClientX, keyEvent)
      paint(current, keyEvent.altKey)
    }
  }
  function onKeyUp(keyEvent: KeyboardEvent) {
    if (keyEvent.key === 'Alt' || keyEvent.key === 'Shift' || keyEvent.key === 'Control') {
      current = widthsAt(lastClientX, keyEvent)
      paint(current, keyEvent.altKey)
    }
  }

  // freeze the handle on this border while dragging (prosemirror-tables stops
  // re-targeting hover and keeps the handle widget) — and the table in place
  view.dispatch(
    view.state.tr.setMeta(columnResizingPluginKey, {
      setDragging: { startX, startWidth: start[grid.col] },
    }),
  )
  paint(start, event.altKey)
  win.addEventListener('mousemove', move)
  win.addEventListener('mouseup', finish)
  win.addEventListener('keydown', onKey, true)
  win.addEventListener('keyup', onKeyUp, true)
  event.preventDefault()
  return true
}

/** Word's double-click on a column border: AutoFit that column to its content width. */
function handleBorderDblClick(view: EditorView, event: MouseEvent): boolean {
  if (!view.editable || event.button !== 0) return false
  const resize = columnResizingPluginKey.getState(view.state) as
    { activeHandle: number; dragging: unknown } | undefined
  if (!resize || resize.activeHandle < 0 || resize.dragging) return false
  const cellPos = resize.activeHandle
  const $cell = view.state.doc.resolve(cellPos)
  const tableStart = $cell.start(-1)
  const table = tableDomAt(view, tableStart)
  if (!table) return false
  const maxWidth = sectionContentWidth(view, table.parentElement?.clientWidth || 624)
  const grid = tableGridAtCell(view.state, cellPos, maxWidth)
  if (!grid) return false
  const contentWidth = measureColumnContentWidth(table, grid.col)
  const next = autoFitColumnWidths(grid.widths, grid.col, contentWidth, maxWidth)
  const changed = next.some((w, i) => Math.abs(w - grid.widths[i]) > 0.01)
  if (!changed) return true
  event.preventDefault()
  event.stopPropagation()
  return setTableGridAtCell(cellPos, next)(view.state, view.dispatch)
}

export function tableColumnDrag(): Plugin {
  return new Plugin({
    key: tableColumnDragKey,
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => startDrag(view, event),
        dblclick: (view, event) => handleBorderDblClick(view, event),
      },
    },
  })
}
