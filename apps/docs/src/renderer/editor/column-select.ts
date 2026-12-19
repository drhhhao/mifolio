import { Extension } from '@tiptap/core'
import { Fragment, Slice, type Mark, type MarkType, type Node } from '@tiptap/pm/model'
import {
  Plugin,
  PluginKey,
  TextSelection,
  type EditorState,
  type Transaction,
} from '@tiptap/pm/state'
import { AddMarkStep, RemoveMarkStep, type Mapping } from '@tiptap/pm/transform'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { EditorView } from '@tiptap/pm/view'

/**
 * Word-parity Alt+Drag rectangular / columnar text selection:
 *
 * Dragging with Alt held sweeps a screen rectangle and collects the horizontal
 * character slice of every visual line intersecting that rectangle into
 * multi-range inline decorations. While active, the slices support Delete /
 * Backspace, Copy, Cut, and character formatting (bold, italic, underline,
 * strike, docTextStyle) replayed cleanly across every slice.
 */

export interface ColumnSelectRange {
  readonly from: number
  readonly to: number
}

export interface ScreenRect {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}

interface ColumnSelectState {
  readonly ranges: readonly ColumnSelectRange[]
}

export const columnSelectKey = new PluginKey<ColumnSelectState>('docsColumnSelect')

const EMPTY: ColumnSelectState = { ranges: [] }

type ColumnSelectMeta = { set: readonly ColumnSelectRange[] } | { clear: true } | { replay: true }

export interface ColumnSelectOptions {
  /** CSS class applied to each rectangular slice decoration. */
  readonly className: string
}

/** Alt+left-button drag (without Ctrl, Meta, or Shift) starts rectangular selection. */
export function isColumnSelectModifier(e: MouseEvent): boolean {
  return e.button === 0 && e.altKey && !e.ctrlKey && !e.metaKey && !e.shiftKey
}

/** Normalize two pointer coordinates into a positive-dimension screen rect. */
export function normalizeRect(x1: number, y1: number, x2: number, y2: number): ScreenRect {
  return {
    left: Math.min(x1, x2),
    top: Math.min(y1, y2),
    right: Math.max(x1, x2),
    bottom: Math.max(y1, y2),
  }
}

/** Active rectangular selection ranges on an EditorState or EditorView. */
export function columnSelectRanges(
  stateOrView: EditorState | EditorView,
): readonly ColumnSelectRange[] {
  const state = 'doc' in stateOrView ? stateOrView : stateOrView.state
  return columnSelectKey.getState(state)?.ranges ?? []
}

/** Set rectangular selection ranges explicitly (merges overlapping ranges in doc order). */
export function setColumnSelectRanges(
  view: EditorView,
  ranges: readonly ColumnSelectRange[],
): void {
  const merged = mergeRanges(ranges)
  const tr = view.state.tr.setMeta(columnSelectKey, { set: merged })
  if (merged.length > 0) {
    tr.setSelection(TextSelection.create(view.state.doc, merged[0]!.from, merged[0]!.to))
  }
  view.dispatch(tr)
}

/** Clear any active rectangular selection ranges. */
export function clearColumnSelect(view: EditorView): void {
  if (columnSelectRanges(view).length === 0) return
  view.dispatch(view.state.tr.setMeta(columnSelectKey, { clear: true }))
}

function mergeRanges(ranges: readonly ColumnSelectRange[]): ColumnSelectRange[] {
  const valid = ranges.filter((r) => r.from < r.to).sort((a, b) => a.from - b.from || a.to - b.to)
  const merged: ColumnSelectRange[] = []
  for (const r of valid) {
    const last = merged[merged.length - 1]
    if (last && r.from <= last.to) {
      if (r.to > last.to) merged[merged.length - 1] = { from: last.from, to: r.to }
    } else {
      merged.push(r)
    }
  }
  return merged
}

function mapRanges(ranges: readonly ColumnSelectRange[], mapping: Mapping): ColumnSelectRange[] {
  return ranges
    .map((r) => ({ from: mapping.map(r.from, 1), to: mapping.map(r.to, -1) }))
    .filter((r) => r.from < r.to)
}

/**
 * Collect per-visual-line horizontal document slices intersecting `rect`.
 * Samples visual lines vertically between `rect.top` and `rect.bottom` and
 * resolves the horizontal span `[rect.left, rect.right]` on each line via
 * ProseMirror's `posAtCoords` / `coordsAtPos`.
 */
export function collectRectSlices(
  view: EditorView,
  rect: ScreenRect,
  sampleStepPx = 10,
): ColumnSelectRange[] {
  if (rect.right - rect.left < 1) return []
  const { doc } = view.state
  const step = Math.max(4, sampleStepPx)
  const ys: number[] = []
  for (let y = rect.top; y <= rect.bottom; y += step) ys.push(y)
  if (ys.length === 0 || ys[ys.length - 1]! < rect.bottom) ys.push(rect.bottom)

  const seen = new Set<string>()
  const collected: ColumnSelectRange[] = []

  for (const y of ys) {
    const leftHit = view.posAtCoords({ left: rect.left, top: y })
    const rightHit = view.posAtCoords({ left: rect.right, top: y })
    if (!leftHit || !rightHit) continue
    if (leftHit.pos < 0 || leftHit.pos > doc.content.size) continue
    if (rightHit.pos < 0 || rightHit.pos > doc.content.size) continue

    const $left = doc.resolve(leftHit.pos)
    if (!$left.parent.isTextblock) continue
    const blockStart = $left.start()
    const blockEnd = $left.end()

    let from = leftHit.pos
    let to = Math.max(blockStart, Math.min(blockEnd, rightHit.pos))
    if (from > to) [from, to] = [to, from]
    if (from >= to) continue

    // Verify that the sampled line actually lies within the vertical band and
    // horizontally overlaps [rect.left, rect.right] when layout coords exist.
    try {
      const cFrom = view.coordsAtPos(from)
      const cTo = view.coordsAtPos(to)
      const lineHasLayout =
        cFrom.bottom > cFrom.top || cTo.bottom > cTo.top || cFrom.left !== cTo.left
      if (lineHasLayout) {
        const lineTop = Math.min(cFrom.top, cTo.top)
        const lineBottom = Math.max(cFrom.bottom, cTo.bottom)
        if (lineBottom < rect.top || lineTop > rect.bottom) continue
        const lineMinX = Math.min(cFrom.left, cTo.left)
        const lineMaxX = Math.max(cFrom.right, cTo.right)
        if (lineMaxX < rect.left - 1 || lineMinX > rect.right + 1) continue
      }
    } catch {
      /* jsdom or unlaid-out positions: accept posAtCoords result */
    }

    const key = `${from}:${to}`
    if (seen.has(key)) continue
    seen.add(key)
    collected.push({ from, to })
  }

  return mergeRanges(collected)
}

// ── mark replay across rectangular slices ──────────────────────────────────

const REPLAYED_MARKS = new Set(['bold', 'italic', 'underline', 'strike', 'docTextStyle'])

function markPatch(oldDoc: Node, steps: readonly AddMarkStep[]): Record<string, unknown> {
  const patch: Record<string, unknown> = {}
  const first = steps[0]!.mark
  for (const [k, v] of Object.entries(first.attrs)) {
    if (!steps.every((st) => st.mark.attrs[k] === v)) continue
    const changed = steps.some((st) => {
      const prev =
        oldDoc.nodeAt(st.from)?.marks.find((m) => m.type === first.type) ?? first.type.create()
      return prev.attrs[k] !== v
    })
    if (changed) patch[k] = v
  }
  return patch
}

function addMarkPatched(
  tr: Transaction,
  range: ColumnSelectRange,
  type: MarkType,
  patch: Record<string, unknown>,
): void {
  if (Object.keys(type.spec.attrs ?? {}).length === 0) {
    tr.addMark(range.from, range.to, type.create())
    return
  }
  const runs: { from: number; to: number; mark: Mark }[] = []
  tr.doc.nodesBetween(range.from, range.to, (node, pos) => {
    if (!node.isInline) return
    const prev = node.marks.find((m) => m.type === type)
    runs.push({
      from: Math.max(pos, range.from),
      to: Math.min(pos + node.nodeSize, range.to),
      mark: type.create({ ...prev?.attrs, ...patch }),
    })
  })
  for (const r of runs) tr.addMark(r.from, r.to, r.mark)
}

function markStepsOnSelection(
  trs: readonly Transaction[],
  oldState: EditorState,
): (AddMarkStep | RemoveMarkStep)[] | null {
  const { selection } = oldState
  if (selection.empty) return null
  const steps: (AddMarkStep | RemoveMarkStep)[] = []
  for (const tr of trs) {
    for (const step of tr.steps) {
      if (!(step instanceof AddMarkStep || step instanceof RemoveMarkStep)) return null
      if (step.from < selection.from || step.to > selection.to) return null
      steps.push(step)
    }
  }
  return steps.length > 0 ? steps : null
}

function replayMarks(
  transactions: readonly Transaction[],
  oldState: EditorState,
  newState: EditorState,
): Transaction | null {
  const ranges = columnSelectKey.getState(newState)?.ranges ?? []
  if (ranges.length === 0) return null
  if (transactions.some((tr) => tr.getMeta(columnSelectKey))) return null
  const steps = markStepsOnSelection(transactions, oldState)
  if (!steps) return null
  const live = oldState.selection
  const targets = ranges.filter((r) => r.to <= live.from || r.from >= live.to)
  if (targets.length === 0) return null

  const tr = newState.tr.setMeta(columnSelectKey, { replay: true })
  const adds = new Map<MarkType, AddMarkStep[]>()
  const removes = new Set<MarkType>()
  for (const step of steps) {
    if (!REPLAYED_MARKS.has(step.mark.type.name)) continue
    if (step instanceof AddMarkStep)
      adds.set(step.mark.type, [...(adds.get(step.mark.type) ?? []), step])
    else removes.add(step.mark.type)
  }
  for (const type of removes) {
    if (adds.has(type)) continue
    for (const r of targets) tr.removeMark(r.from, r.to, type)
  }
  for (const [type, typeSteps] of adds) {
    const patch = markPatch(oldState.doc, typeSteps)
    for (const r of targets) addMarkPatched(tr, r, type, patch)
  }
  return tr.steps.length > 0 ? tr : null
}

// ── clipboard & delete operations ──────────────────────────────────────────

function clipboardSlice(state: EditorState, ranges: readonly ColumnSelectRange[]): Slice {
  const blocks: Node[] = []
  for (const r of ranges) {
    const $from = state.doc.resolve(r.from)
    const slice = state.doc.slice(r.from, r.to)
    if ($from.parent.isTextblock && $from.sameParent(state.doc.resolve(r.to))) {
      blocks.push($from.parent.copy(slice.content))
    } else {
      slice.content.forEach((n) => blocks.push(n))
    }
  }
  return new Slice(Fragment.from(blocks), 0, 0)
}

function deleteColumnRanges(view: EditorView, ranges: readonly ColumnSelectRange[]): void {
  const tr = view.state.tr
  for (let i = ranges.length - 1; i >= 0; i--) {
    tr.delete(ranges[i]!.from, ranges[i]!.to)
  }
  view.dispatch(tr.setMeta(columnSelectKey, { clear: true }).scrollIntoView())
}

function copyColumnRanges(view: EditorView, event: ClipboardEvent, cut: boolean): boolean {
  const ranges = columnSelectRanges(view)
  if (ranges.length === 0 || !event.clipboardData) return false
  const slice = clipboardSlice(view.state, ranges)
  const { dom } = view.serializeForClipboard(slice)
  event.preventDefault()
  event.clipboardData.clearData()
  event.clipboardData.setData('text/html', dom.innerHTML)
  event.clipboardData.setData(
    'text/plain',
    ranges.map((r) => view.state.doc.textBetween(r.from, r.to)).join('\n'),
  )
  if (cut && view.editable) deleteColumnRanges(view, ranges)
  return true
}

function createMarquee(doc: Document) {
  const el = doc.createElement('div')
  el.className = 'doc-column-select-marquee'
  el.style.display = 'none'
  doc.body.appendChild(el)
  return {
    update(rect: ScreenRect) {
      el.style.display = 'block'
      el.style.left = `${rect.left}px`
      el.style.top = `${rect.top}px`
      el.style.width = `${Math.max(1, rect.right - rect.left)}px`
      el.style.height = `${Math.max(1, rect.bottom - rect.top)}px`
    },
    remove() {
      el.remove()
    },
  }
}

export function columnSelectPlugin(
  className = 'doc-column-select-range',
): Plugin<ColumnSelectState> {
  return new Plugin<ColumnSelectState>({
    key: columnSelectKey,
    state: {
      init: () => EMPTY,
      apply(tr, value) {
        const meta = tr.getMeta(columnSelectKey) as ColumnSelectMeta | undefined
        if (meta && 'clear' in meta) return EMPTY
        if (meta && 'set' in meta) return { ranges: meta.set }
        const mapped = mapRanges(value.ranges, tr.mapping)
        return mapped.length === value.ranges.length &&
          mapped.every((r, i) => r.from === value.ranges[i]!.from && r.to === value.ranges[i]!.to)
          ? value
          : { ranges: mapped }
      },
    },
    appendTransaction: replayMarks,
    props: {
      decorations(state) {
        const ranges = columnSelectKey.getState(state)?.ranges ?? []
        if (ranges.length === 0) return DecorationSet.empty
        return DecorationSet.create(
          state.doc,
          ranges.map((r) => Decoration.inline(r.from, r.to, { class: className })),
        )
      },
      handleKeyDown: (view, e) => {
        const ranges = columnSelectRanges(view)
        if (ranges.length === 0) return false
        if (e.key === 'Escape') {
          e.preventDefault()
          clearColumnSelect(view)
          return true
        }
        if (
          (e.key === 'Backspace' || e.key === 'Delete') &&
          !e.metaKey &&
          !e.ctrlKey &&
          !e.altKey
        ) {
          if (!view.editable) return false
          e.preventDefault()
          deleteColumnRanges(view, ranges)
          return true
        }
        return false
      },
      handleDOMEvents: {
        copy: (view, event) => copyColumnRanges(view, event as ClipboardEvent, false),
        cut: (view, event) => copyColumnRanges(view, event as ClipboardEvent, true),
        mousedown: (view, event) => {
          const e = event as MouseEvent
          if (e.button !== 0) return false
          if (!isColumnSelectModifier(e)) {
            clearColumnSelect(view)
            return false
          }
          // Skip Alt+drag inside tables so table border Alt+drag remains untouched
          if (e.target instanceof Element && e.target.closest('table.doc-table')) {
            return false
          }
          e.preventDefault()
          const startX = e.clientX
          const startY = e.clientY
          const win = view.dom.ownerDocument.defaultView ?? window
          const marquee = createMarquee(view.dom.ownerDocument)
          let latestRanges: ColumnSelectRange[] = []

          const updateFrom = (clientX: number, clientY: number) => {
            const rect = normalizeRect(startX, startY, clientX, clientY)
            if (rect.right - rect.left < 2 && rect.bottom - rect.top < 2) {
              latestRanges = []
              view.dispatch(view.state.tr.setMeta(columnSelectKey, { set: [] }))
              return
            }
            marquee.update(rect)
            latestRanges = collectRectSlices(view, rect)
            view.dispatch(view.state.tr.setMeta(columnSelectKey, { set: latestRanges }))
          }

          const cleanup = () => {
            win.removeEventListener('mousemove', onMove)
            win.removeEventListener('mouseup', onUp)
            win.removeEventListener('keydown', onKey, true)
            marquee.remove()
          }
          const onMove = (ev: MouseEvent) => {
            if (ev.buttons === 0) return onUp(ev)
            updateFrom(ev.clientX, ev.clientY)
          }
          const onUp = (ev: MouseEvent) => {
            updateFrom(ev.clientX, ev.clientY)
            cleanup()
            if (latestRanges.length > 0) {
              const first = latestRanges[0]!
              view.dispatch(
                view.state.tr
                  .setSelection(TextSelection.create(view.state.doc, first.from, first.to))
                  .setMeta(columnSelectKey, { set: latestRanges }),
              )
              view.focus()
            } else {
              clearColumnSelect(view)
            }
          }
          const onKey = (ev: KeyboardEvent) => {
            if (ev.key !== 'Escape') return
            ev.preventDefault()
            cleanup()
            clearColumnSelect(view)
          }
          win.addEventListener('mousemove', onMove)
          win.addEventListener('mouseup', onUp)
          win.addEventListener('keydown', onKey, true)
          return true
        },
      },
    },
  })
}

export const ColumnSelect = Extension.create<ColumnSelectOptions>({
  name: 'columnSelect',

  addOptions() {
    return { className: 'doc-column-select-range' }
  },

  addProseMirrorPlugins() {
    return [columnSelectPlugin(this.options.className)]
  },
})
