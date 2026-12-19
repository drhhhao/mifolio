/**
 * Table mouse-drag selection and cross-cell text editing helpers.
 *
 * Dragging across two or more cells in the same table creates a ProseMirror
 * `CellSelection` (so Merge Cells, Shading, Borders, Delete Rows/Cols, Copy,
 * Cut, and Delete all operate on the selected cells, matching Word). Drags that
 * stay inside the anchor cell keep normal `TextSelection`. Drags that start in
 * a cell and leave the table extend a continuous `TextSelection` across the
 * table boundary instead of collapsing into a one-cell selection, with
 * structure-preserving delete/type/cut/paste/IME helpers when a `TextSelection`
 * spans a cell boundary.
 */
import { Extension } from '@tiptap/core'
import type { Node as PmNode, ResolvedPos } from '@tiptap/pm/model'
import {
  Plugin,
  PluginKey,
  TextSelection,
  type EditorState,
  type Transaction,
} from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { CellSelection, columnResizingPluginKey, tableEditingKey } from '@tiptap/pm/tables'

/** the nearest table cell (or header cell) a resolved position sits in */
function cellAncestor($pos: ResolvedPos): PmNode | null {
  for (let depth = $pos.depth; depth > 0; depth--) {
    const node = $pos.node(depth)
    const role = node.type.spec.tableRole
    if (role === 'cell' || role === 'header_cell') return node
  }
  return null
}

/** Position of the nearest cell node containing `pos` and its owning table's content start. */
function cellPosAt(doc: PmNode, pos: number): { cellPos: number; tableStart: number } | null {
  if (pos < 0 || pos > doc.content.size) return null
  const $pos = doc.resolve(pos)
  for (let depth = $pos.depth; depth > 0; depth--) {
    const role = $pos.node(depth).type.spec.tableRole
    if (role === 'cell' || role === 'header_cell') {
      if (depth < 2) return null
      return { cellPos: $pos.before(depth), tableStart: $pos.start(depth - 2) }
    }
  }
  return null
}

/**
 * Whether the `from..to` range behaves like one Word selection crossing cell
 * boundaries: its ends sit in different cells, or one end sits in a cell and
 * the other outside any table. Both get the structure-preserving deletion.
 */
export function selectionCrossesCellBoundary(doc: PmNode, from: number, to: number): boolean {
  if (from === to) return false
  const a = cellAncestor(doc.resolve(from))
  const b = cellAncestor(doc.resolve(to))
  // null === null: both ends outside any table, nothing to preserve
  return (a === null) !== (b === null) || (a !== null && b !== null && a !== b)
}

/**
 * The text spans `from..to` covers, one per textblock, in document order.
 * Deletion walks these instead of replacing the whole range, so the cells
 * between the ends keep their paragraphs (emptied where fully covered) and
 * the table structure survives — Word's own behaviour.
 */
export function cellDeletionSpans(
  doc: PmNode,
  from: number,
  to: number,
): { from: number; to: number }[] {
  const spans: { from: number; to: number }[] = []
  doc.nodesBetween(from, to, (node, pos) => {
    if (node.isTextblock) {
      const lo = Math.max(from, pos + 1)
      const hi = Math.min(to, pos + node.nodeSize - 1)
      if (hi > lo) spans.push({ from: lo, to: hi })
      return false
    }
    return true
  })
  return spans
}

/// One transaction that removes every text span `from..to` covers and inserts
/// `text` where the selection began (empty text = plain deletion). Deleting in
/// reverse keeps the earlier spans' positions valid; the first span starts at
/// the smallest position and survives them all. The caret parks at the end of
/// the inserted text.
function clearSpansTr(state: EditorState, from: number, to: number, text: string): Transaction {
  const tr = state.tr
  const spans = cellDeletionSpans(state.doc, from, to)
  for (const span of [...spans].reverse()) tr.delete(span.from, span.to)
  const caret = spans.length ? spans[0].from : from
  if (text) tr.insertText(text, caret)
  tr.setSelection(TextSelection.create(tr.doc, caret + text.length))
  tr.scrollIntoView()
  return tr
}

/**
 * Delete the covered text of a cross-cell selection cell by cell, keep the
 * structure, and park the caret where the selection began. Returns false for
 * selections that are not cross-cell, leaving them to the default handling.
 */
export function deleteCrossCellSelection(view: EditorView): boolean {
  const { state } = view
  if (!(state.selection instanceof TextSelection) || state.selection.empty) return false
  const { from, to } = state.selection
  if (!selectionCrossesCellBoundary(state.doc, from, to)) return false
  view.dispatch(clearSpansTr(state, from, to, ''))
  return true
}

/**
 * A right-press inside selected cells keeps them, so the context menu acts on
 * the whole selection, as Word's does (genspark-ai/genoffice#3152). A cell
 * selection has no native selection behind it, so Chromium sees every press as
 * outside it and moves the caret to the press. On Windows the `contextmenu`
 * event comes after mouseup, once the editor has already followed that caret,
 * too late for the menu to put the cells back. Cancelling the press's default
 * (and the editor's own mousedown handling) leaves the cells selected; the
 * `contextmenu` event still fires.
 */
export function holdCellSelectionOnRightPress(view: EditorView, event: MouseEvent): boolean {
  if (event.button !== 2) return false
  const { selection } = view.state
  if (!(selection instanceof CellSelection)) return false
  const hit = view.posAtCoords({ left: event.clientX, top: event.clientY })
  if (!hit) return false
  const inside = selection.ranges.some(
    ({ $from, $to }) => hit.pos >= $from.pos && hit.pos <= $to.pos,
  )
  if (!inside) return false
  event.preventDefault()
  return true
}

const escapeHtml = (text: string): string =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

const dragKey = new PluginKey('crossCellDrag')

export const CrossCellDrag = Extension.create({
  name: 'crossCellDrag',

  addProseMirrorPlugins() {
    /// the drag this extension owns, armed by a plain mousedown inside a
    /// cell; null whenever no drag is in flight
    let drag: {
      view: EditorView
      anchorCell: Element
      anchorPos: number
      onMove: (event: MouseEvent) => void
      onUp: () => void
      root: Document
    } | null = null

    const cleanup = (): void => {
      if (!drag) return
      const { view, root, onMove, onUp } = drag
      root.removeEventListener('mousemove', onMove, true)
      root.removeEventListener('mouseup', onUp, true)
      drag = null
      if (!view.isDestroyed && tableEditingKey.getState(view.state) != null) {
        view.dispatch(view.state.tr.setMeta(tableEditingKey, -1))
      }
    }

    const cellFromTarget = (view: EditorView, target: EventTarget | null): Element | null => {
      if (!(target instanceof Element)) return null
      if (!view.dom.contains(target)) return null
      return target.closest('td,th')
    }

    return [
      new Plugin({
        key: dragKey,
        props: {
          handleDOMEvents: {
            mousedown: (view, event) => {
              const mouse = event as MouseEvent
              if (holdCellSelectionOnRightPress(view, mouse)) return true
              // ctrl/Cmd is multi-select, shift-click is prosemirror-tables'
              // extend-to-cell — both keep their existing flows
              if (mouse.button !== 0 || mouse.ctrlKey || mouse.metaKey || mouse.shiftKey) {
                return false
              }
              const anchorCell = cellFromTarget(view, mouse.target)
              if (!anchorCell) return false
              // the column-resize handle owns drags starting on the cell edge
              const resize = columnResizingPluginKey.getState(view.state) as
                { activeHandle?: number } | undefined
              if (resize && (resize.activeHandle ?? -1) !== -1) return false
              const coords = view.posAtCoords({ left: mouse.clientX, top: mouse.clientY })
              if (!coords) return false
              cleanup()
              const anchorPos = coords.pos
              const root = view.dom.ownerDocument ?? document
              const onMove = (move: MouseEvent): void => {
                if (!(move.buttons & 1)) return cleanup()
                const targetCell = cellFromTarget(view, move.target)
                // Stay out of the way while the drag remains inside the anchor
                // cell as a normal TextSelection; if the pointer returned after
                // entering another cell, collapse back to a TextSelection in it.
                if (targetCell === anchorCell) {
                  if (!(view.state.selection instanceof CellSelection)) return
                  move.stopImmediatePropagation()
                  const hit = view.posAtCoords({ left: move.clientX, top: move.clientY })
                  if (!hit || anchorPos > view.state.doc.content.size) return
                  const tr = view.state.tr
                    .setSelection(TextSelection.create(view.state.doc, anchorPos, hit.pos))
                    .setMeta(tableEditingKey, -1)
                  view.dispatch(tr)
                  return
                }
                move.stopImmediatePropagation()
                const doc = view.state.doc
                if (anchorPos > doc.content.size) return
                const hit = view.posAtCoords({ left: move.clientX, top: move.clientY })
                const anchorCellInfo = cellPosAt(doc, anchorPos)
                let headCellInfo = hit ? cellPosAt(doc, hit.pos) : null
                if (!headCellInfo && targetCell) {
                  try {
                    const domPos = view.posAtDOM(targetCell, 0)
                    headCellInfo = cellPosAt(doc, domPos)
                  } catch {
                    // targetCell is not mapped to a ProseMirror node
                  }
                }
                // Dragging across two or more cells in the same table produces a
                // CellSelection so table commands (Merge, Shading, Borders, Delete)
                // act on all selected cells.
                if (
                  anchorCellInfo &&
                  headCellInfo &&
                  anchorCellInfo.tableStart === headCellInfo.tableStart &&
                  anchorCellInfo.cellPos !== headCellInfo.cellPos
                ) {
                  move.preventDefault()
                  root.getSelection?.()?.removeAllRanges()
                  const sel = CellSelection.create(
                    doc,
                    anchorCellInfo.cellPos,
                    headCellInfo.cellPos,
                  )
                  if (
                    !view.state.selection.eq(sel) ||
                    tableEditingKey.getState(view.state) !== anchorCellInfo.cellPos
                  ) {
                    view.dispatch(
                      view.state.tr
                        .setSelection(sel)
                        .setMeta(tableEditingKey, anchorCellInfo.cellPos),
                    )
                  }
                  return
                }
                // Dragging from a cell out of the table (or into a different table)
                // keeps a continuous TextSelection across the boundary.
                if (!hit || hit.pos === anchorPos) return
                const { anchor, head } =
                  hit.pos >= anchorPos
                    ? { anchor: anchorPos, head: hit.pos }
                    : { anchor: hit.pos, head: anchorPos }
                const tr = view.state.tr.setSelection(TextSelection.create(doc, anchor, head))
                if (tableEditingKey.getState(view.state) != null) {
                  tr.setMeta(tableEditingKey, -1)
                }
                view.dispatch(tr)
              }
              const onUp = (): void => cleanup()
              drag = { view, anchorCell, anchorPos, onMove, onUp, root }
              root.addEventListener('mousemove', onMove, true)
              root.addEventListener('mouseup', onUp, true)
              return false
            },
            compositionstart: (view) => {
              // an IME replacing a cross-cell selection reaches PM as one
              // structural DOM replace; clear the covered text per cell first
              // so the composition starts on a collapsed caret like any other
              deleteCrossCellSelection(view)
              return false
            },
            // the default paste replaces the whole range as one slice, which
            // takes the cells between the ends with it; collapse per cell
            // first and let the paste land at the caret. Only when there is
            // something to paste: an empty clipboard must not clear the cells.
            paste: (view, event) => {
              if (!view.editable) return false
              const data = event.clipboardData
              if (!data) return false
              const hasContent =
                data.files.length > 0 || !!(data.getData('text/html') || data.getData('text/plain'))
              if (!hasContent) return false
              deleteCrossCellSelection(view)
              return false
            },
            // DOM handlers run before every plugin's handleKeyDown, so the
            // keymap's Enter splits a collapsed caret, not a range across cells
            keydown: (view, event) => {
              if (event.key === 'Enter' && !event.isComposing) deleteCrossCellSelection(view)
              return false
            },
            // Word puts the covered text on the clipboard, one paragraph per
            // cell span, not the rows and cells the slice would carry; a paste
            // of it then restores text, not a nested table
            cut: (view, event) => {
              const { state } = view
              if (!view.editable) return false
              if (!(state.selection instanceof TextSelection) || state.selection.empty) return false
              const { from, to } = state.selection
              if (!selectionCrossesCellBoundary(state.doc, from, to)) return false
              const data = event.clipboardData
              if (!data) return false
              // a hard break counts as a line break, so Shift+Enter inside a
              // spanned cell survives the trip through the clipboard
              const lines = cellDeletionSpans(state.doc, from, to).map((span) =>
                state.doc.textBetween(span.from, span.to, '\n', (leaf) =>
                  leaf.type.name === 'hardBreak' ? '\n' : '',
                ),
              )
              event.preventDefault()
              data.clearData()
              data.setData('text/plain', lines.join('\n'))
              data.setData(
                'text/html',
                lines.map((line) => `<p>${escapeHtml(line).split('\n').join('<br>')}</p>`).join(''),
              )
              view.dispatch(clearSpansTr(state, from, to, '').setMeta('uiEvent', 'cut'))
              return true
            },
          },
          handleKeyDown: (view, event) => {
            if (event.key !== 'Backspace' && event.key !== 'Delete') return false
            return deleteCrossCellSelection(view)
          },
          handleTextInput: (view, from, to, text) => {
            const { state } = view
            if (from === to || !selectionCrossesCellBoundary(state.doc, from, to)) return false
            view.dispatch(clearSpansTr(state, from, to, text))
            return true
          },
        },
      }),
    ]
  },
})
