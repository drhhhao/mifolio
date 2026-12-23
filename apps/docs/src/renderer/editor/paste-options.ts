/**
 * Paste options for rich HTML payloads (both foreign HTML from web pages, Word,
 * mail clients, and same-app / internal rich pastes). Plain Ctrl+V keeps source
 * formatting (Word's factory default); this module adds the two other Word paste
 * modes, contextual table paste modes, and the plumbing shared by the floating
 * post-paste chip, right-click menu, and ribbon Paste button:
 *
 *  - 'source'  keep source formatting (today's behavior, the default)
 *  - 'merge'   merge formatting: keep emphasis (bold/italic/underline/links)
 *              and block structure, but text formats like typing at the
 *              insertion point (caret docTextStyle + paragraph format)
 *  - 'text'    keep text only: route through the plain-text lane
 *
 * When pasting a table into an existing table cell, Word also offers contextual
 * table paste modes:
 *
 *  - 'overwrite'   overwrite cells starting at the focused cell
 *  - 'nest'        nest the pasted table inside the focused cell
 *  - 'merge'       merge the pasted table's rows into the target table
 *  - 'insertRows'  insert the pasted table's rows as new rows above the target row
 *
 * The mode of a paste is decided when the paste EVENT arrives — ProseMirror
 * parses the clipboard before handlePaste runs, so transformPasted cannot ask
 * the event (same lesson as the r181 foreign-paste flag, which this replaces).
 */
import type {
  Fragment as PmFragment,
  Mark,
  Node as PmNode,
  ResolvedPos,
  Schema,
} from '@tiptap/pm/model'
import { DOMParser as PmDOMParser, Fragment } from '@tiptap/pm/model'
import {
  TextSelection,
  type EditorState,
  type SelectionBookmark,
  type Transaction,
} from '@tiptap/pm/state'
import { closeHistory } from '@tiptap/pm/history'
import { TableMap, isInTable, selectedRect } from '@tiptap/pm/tables'
import type { Step } from '@tiptap/pm/transform'
import { PARA_FORMAT_ATTRS } from './caret-marks'
import { pmTableToModel, type PmNode as JsonPmNode } from './convert'
import { isForeignPasteHtml } from './paste-web-html'
import { TRACK_IGNORE } from './revisions'

export type PasteMode = 'source' | 'merge' | 'text'

export type TablePasteMode = 'overwrite' | 'nest' | 'merge' | 'insertRows'

export const TABLE_PASTE_MODES: readonly TablePasteMode[] = [
  'overwrite',
  'nest',
  'merge',
  'insertRows',
]

const MODE_KEY = 'aidocs.pasteFromOtherApps'

/** The user's default mode for pasting from other programs (Word's
 *  "Pasting from other programs" option; factory default = keep source). */
export function defaultPasteMode(): PasteMode {
  const stored = localStorage.getItem(MODE_KEY)
  return stored === 'merge' || stored === 'text' ? stored : 'source'
}

export function setDefaultPasteMode(mode: PasteMode): void {
  localStorage.setItem(MODE_KEY, mode)
}

// ── per-paste handshake ────────────────────────────────────────────────────
// beginForeignPaste (DOM paste handler / ribbon button / chip re-apply) ->
// transformPasted consumes the mode -> the handlePaste lanes read the consumed
// mode (they run after transformPasted and re-parse or re-route themselves).

let pendingMode: PasteMode | null = null
let pendingForeign = false
let overrideMode: PasteMode | null = null
let consumedMode: PasteMode | null = null
let rerouteToText = false

/** Chip re-applies force their mode for exactly the next paste. */
export function forceNextPasteMode(mode: PasteMode): void {
  overrideMode = mode
}

/** True when the clipboard HTML represents a rich paste (foreign OR internal)
 *  that should arm the post-paste options chip and mode handshake. */
export function isRichPasteHtml(html: string): boolean {
  return Boolean(html && html.trim())
}

/** Called with the clipboard HTML when a paste event arrives. Returns true
 *  (and arms the per-paste mode) for any non-empty HTML — both foreign
 *  fragments and same-app / internal rich pastes so the Paste Options chip
 *  appears on internal pastes too. Internal pastes default to 'source'
 *  (preserving exact runs) unless an explicit override mode was forced. */
export function beginForeignPaste(html: string): boolean {
  consumedMode = null
  rerouteToText = false
  if (!isRichPasteHtml(html)) {
    pendingMode = null
    pendingForeign = false
    overrideMode = null
    return false
  }
  const foreign = isForeignPasteHtml(html)
  pendingForeign = foreign
  pendingMode = overrideMode ?? (foreign ? defaultPasteMode() : 'source')
  overrideMode = null
  return true
}

/** transformPasted: take the armed mode (once per paste). For internal HTML
 *  pasted in default 'source' mode, returns null so transformPasted leaves our
 *  own ProseMirror runs untouched (without foreign font-slot filling), while
 *  explicit 'merge' / 'text' modes still apply to internal pastes. */
export function consumeForeignPaste(): PasteMode | null {
  const mode = pendingMode
  const foreign = pendingForeign
  pendingMode = null
  pendingForeign = false
  consumedMode = mode
  if (mode === 'text') rerouteToText = true
  if (!foreign && mode === 'source') return null
  return mode
}

/** The mode transformPasted consumed for the paste handlePaste is handling —
 *  the wholesale empty-paragraph lane re-parses the HTML itself and must
 *  apply the same mode. */
export function lastForeignPasteMode(): PasteMode | null {
  return consumedMode
}

/** handlePaste: a text-mode foreign paste diverts to the plain-text lane. */
export function takeTextReroute(): boolean {
  const flag = rerouteToText
  rerouteToText = false
  return flag
}

// ── paste and match style ──────────────────────────────────────────────────
// ⌥⇧⌘V (Ctrl+Shift+V elsewhere) must paste the clipboard's text literally,
// like Word's Keep Text Only — never through the Markdown paste lane, which
// would turn "# heading" into a heading (mifolio#2856). The main process arms this
// flag right before it runs webContents.pasteAndMatchStyle(), whose paste
// event carries the plain-text flavor only, and the editor consumes it once.
// The short TTL keeps a paste that never arrives from turning a later Cmd+V
// of genuine Markdown text into a literal paste.

const PLAIN_PASTE_TTL_MS = 500
let plainPasteArmedAt = 0

/** armed by the main process just before the paste-and-match-style paste runs */
export function armPlainPaste(): void {
  plainPasteArmedAt = Date.now()
}

/** handlePaste: is this paste event the match-style paste, consuming the flag */
export function takePlainPaste(): boolean {
  const armed = plainPasteArmedAt > 0 && Date.now() - plainPasteArmedAt <= PLAIN_PASTE_TTL_MS
  plainPasteArmedAt = 0
  return armed
}

// ── caret context ──────────────────────────────────────────────────────────

/** The insertion point's docTextStyle mark — the exact style typing there
 *  would produce (storedMarks precedence handled by the caller). */
export function caretStyleMark(marks: readonly Mark[], schema: Schema): Mark | null {
  const type = schema.marks.docTextStyle
  return type ? (marks.find((mark) => mark.type === type) ?? null) : null
}

/** The insertion paragraph's formatting attrs (r178 allowlist — identity and
 *  annotation attrs never clone), or null outside any paragraph. */
export function caretParaFormat($pos: ResolvedPos, schema: Schema): Record<string, unknown> | null {
  const paragraph = schema.nodes.docParagraph
  if (!paragraph) return null
  for (let depth = $pos.depth; depth >= 1; depth--) {
    const node = $pos.node(depth)
    if (node.type === paragraph) {
      const picked: Record<string, unknown> = {}
      for (const key of PARA_FORMAT_ATTRS) if (key in node.attrs) picked[key] = node.attrs[key]
      return picked
    }
  }
  return null
}

// ── merge formatting ───────────────────────────────────────────────────────

/**
 * Word's Merge Formatting: pasted text formats like typing at the insertion
 * point — every run's docTextStyle is replaced by the caret's (or removed,
 * so the text follows the document default exactly like the surrounding
 * text), every paragraph takes the insertion paragraph's format attrs.
 * Emphasis marks (bold/italic/underline/links…) and block structure stay;
 * list/numbering attrs are outside the allowlist and survive. Table subtrees
 * are left alone, matching the source-mode pushdown/fill.
 */
export function mergeFormattingFragment(
  fragment: PmFragment,
  schema: Schema,
  style: Mark | null,
  paraAttrs: Record<string, unknown> | null,
): PmFragment {
  const styleType = schema.marks.docTextStyle
  const paragraph = schema.nodes.docParagraph
  const mapped: PmNode[] = []
  fragment.forEach((node) => {
    if (node.type.spec.tableRole === 'table') {
      mapped.push(node)
      return
    }
    if (node.isText) {
      let marks = styleType ? node.marks.filter((mark) => mark.type !== styleType) : node.marks
      if (style) marks = style.addToSet(marks)
      mapped.push(node.mark(marks))
      return
    }
    const content = mergeFormattingFragment(node.content, schema, style, paraAttrs)
    if (node.type === paragraph && paraAttrs) {
      mapped.push(node.type.create({ ...node.attrs, ...paraAttrs }, content, node.marks))
    } else {
      mapped.push(node.copy(content))
    }
  })
  return Fragment.from(mapped)
}

// ── post-paste chip payload ────────────────────────────────────────────────

export type PastePayload = { html: string; text: string; mode: PasteMode }

let chipPayload: PastePayload | null = null

/** Stashed by the paste entry points; the App transaction listener takes it
 *  when the paste transaction lands and shows the chip. Payloads without
 *  prose (image-only fragments) never stash — there is nothing to re-format. */
export function stashPastePayload(payload: PastePayload | null): void {
  if (payload) {
    try {
      const body = new window.DOMParser().parseFromString(payload.html, 'text/html').body
      if (!(body.textContent ?? '').trim() && !body.querySelector('table')) payload = null
    } catch {
      payload = null
    }
    if (payload && pendingMode !== null && !pendingForeign) {
      payload = { ...payload, mode: pendingMode }
    }
  }
  chipPayload = payload
}

export function takePastePayload(): PastePayload | null {
  const payload = chipPayload
  chipPayload = null
  return payload
}

// ── contextual table paste modes ───────────────────────────────────────────

/** True when the HTML fragment contains a table with at least one row. */
export function htmlContainsTable(html: string): boolean {
  if (!html || !/<table\b/i.test(html)) return false
  try {
    const body = new window.DOMParser().parseFromString(html, 'text/html').body
    return body.querySelector('table tr') !== null
  } catch {
    return false
  }
}

/** True when the editor caret/selection is inside a table and the clipboard
 *  HTML carries table markup, making Word's contextual table paste modes apply. */
export function isTablePasteContext(state: EditorState, html: string): boolean {
  return isInTable(state) && htmlContainsTable(html)
}

/** Parse the first table node out of a clipboard HTML fragment. */
export function parseTableFromHtml(html: string, schema: Schema): PmNode | null {
  if (!htmlContainsTable(html)) return null
  try {
    const doc = new window.DOMParser().parseFromString(html, 'text/html')
    const tableEl = doc.body.querySelector('table')
    if (!tableEl) return null
    const wrapper = doc.createElement('div')
    wrapper.appendChild(tableEl.cloneNode(true))
    const parsed = PmDOMParser.fromSchema(schema).parse(wrapper)
    let found: PmNode | null = null
    parsed.descendants((node) => {
      if (found) return false
      if (node.type.spec.tableRole === 'table') {
        found = node
        return false
      }
      return true
    })
    return found
  } catch {
    return null
  }
}

function makeBlankTableCell(schema: Schema, template?: PmNode): PmNode {
  const cellType = schema.nodes.docTableCell
  const paraType = schema.nodes.docParagraph
  const attrs = template
    ? {
        ...template.attrs,
        colspan: 1,
        rowspan: 1,
        colwidth: null,
        gridGap: false,
        cellRevision: null,
      }
    : {}
  return cellType.create(attrs, paraType.create())
}

function rowGridWidth(row: PmNode): number {
  let cols = 0
  row.forEach((cell) => {
    cols += Number(cell.attrs.colspan) || 1
  })
  return cols
}

function padTableRow(row: PmNode, targetCols: number, schema: Schema): PmNode {
  const current = rowGridWidth(row)
  if (current >= targetCols) return row
  const cells: PmNode[] = []
  row.forEach((cell) => cells.push(cell))
  const template = cells[cells.length - 1]
  for (let i = current; i < targetCols; i++) {
    cells.push(makeBlankTableCell(schema, template))
  }
  return row.type.create(row.attrs, cells)
}

function cloneTableRows(table: PmNode): PmNode[] {
  const rows: PmNode[] = []
  table.forEach((row) => rows.push(row))
  return rows
}

function normalizeColWidthsPct(
  table: PmNode,
  oldCols: number,
  newCols: number,
): Record<string, unknown> {
  if (newCols === oldCols) return table.attrs
  const existing = table.attrs.colWidthsPct as number[] | null
  if (existing && existing.length === oldCols && newCols > oldCols) {
    const avg = 100 / newCols
    const expanded = [...existing, ...Array.from({ length: newCols - oldCols }, () => avg)]
    const sum = expanded.reduce((acc, v) => acc + v, 0) || 1
    return { ...table.attrs, colWidthsPct: expanded.map((v) => (v / sum) * 100) }
  }
  return {
    ...table.attrs,
    colWidthsPct: Array.from({ length: newCols }, () => 100 / newCols),
  }
}

function blankRowLike(row: PmNode, cols: number, schema: Schema): PmNode {
  const cells: PmNode[] = []
  const template = row.firstChild ?? undefined
  for (let c = 0; c < cols; c++) cells.push(makeBlankTableCell(schema, template))
  return row.type.create(
    { ...row.attrs, heightTwips: null, heightRule: null, rowRevision: null },
    cells,
  )
}

/**
 * Apply one of Word's four contextual table paste modes when pasting a table
 * into an existing table cell:
 *
 *  - 'overwrite'   writes pasted cell contents starting at (rect.top, rect.left),
 *                  expanding the target table's rows/columns if needed.
 *  - 'nest'        inserts the pasted table as a docNestedTable inside the
 *                  focused cell.
 *  - 'merge'       merges the pasted table's rows into the target table
 *                  immediately after the selected row(s), normalizing column count.
 *  - 'insertRows'  inserts the pasted table's rows as new rows above the
 *                  selected row, normalizing column count.
 *
 * Returns a single undoable Transaction, or null when the state is not in a
 * table or the pasted node is not a table.
 */
export function applyTablePasteMode(
  state: EditorState,
  pastedTable: PmNode,
  mode: TablePasteMode,
): Transaction | null {
  if (!isInTable(state) || pastedTable.type.spec.tableRole !== 'table') return null
  const schema = state.schema
  const rect = selectedRect(state)
  const targetTable = rect.table
  const tablePos = rect.tableStart - 1
  const targetMap = rect.map
  const pastedMap = TableMap.get(pastedTable)
  if (pastedMap.height === 0 || pastedMap.width === 0) return null

  if (mode === 'nest') {
    const nestedType = schema.nodes.docNestedTable
    if (!nestedType) return null
    const model = pmTableToModel(pastedTable.toJSON() as JsonPmNode)
    const nestedNode = nestedType.create({ model })
    const cellOffset = targetMap.map[rect.top * targetMap.width + rect.left]!
    const cellPos = rect.tableStart + cellOffset
    const cellNode = state.doc.nodeAt(cellPos)
    if (!cellNode) return null
    const insertPos = cellPos + cellNode.nodeSize - 1
    const tr = state.tr.insert(insertPos, nestedNode)
    return tr.scrollIntoView()
  }

  const targetRows = cloneTableRows(targetTable)
  const pastedRows = cloneTableRows(pastedTable)

  if (mode === 'merge' || mode === 'insertRows') {
    const totalCols = Math.max(targetMap.width, pastedMap.width)
    const normTarget = targetRows.map((row) => padTableRow(row, totalCols, schema))
    const normPasted = pastedRows.map((row) => padTableRow(row, totalCols, schema))
    const insertIndex = mode === 'insertRows' ? rect.top : rect.bottom
    const mergedRows = [
      ...normTarget.slice(0, insertIndex),
      ...normPasted,
      ...normTarget.slice(insertIndex),
    ]
    const attrs = normalizeColWidthsPct(targetTable, targetMap.width, totalCols)
    const nextTable = targetTable.type.create(attrs, mergedRows)
    const tr = state.tr.replaceWith(tablePos, tablePos + targetTable.nodeSize, nextTable)
    const nextMap = TableMap.get(nextTable)
    const focusCellPos =
      tablePos + 1 + nextMap.map[Math.min(insertIndex, nextMap.height - 1) * nextMap.width]!
    tr.setSelection(TextSelection.near(tr.doc.resolve(focusCellPos + 1)))
    return tr.scrollIntoView()
  }

  // 'overwrite': write pasted cell contents starting at (rect.top, rect.left)
  const neededRows = Math.max(targetRows.length, rect.top + pastedRows.length)
  const neededCols = Math.max(targetMap.width, rect.left + pastedMap.width)
  const expandedRows = targetRows.map((row) => padTableRow(row, neededCols, schema))
  const templateRow = expandedRows[expandedRows.length - 1]!
  while (expandedRows.length < neededRows) {
    expandedRows.push(blankRowLike(templateRow, neededCols, schema))
  }

  const nextRows = expandedRows.map((row, rowIdx) => {
    const pRowIdx = rowIdx - rect.top
    if (pRowIdx < 0 || pRowIdx >= pastedRows.length) return row
    const pastedRow = pastedRows[pRowIdx]!
    const pastedCells: PmNode[] = []
    pastedRow.forEach((cell) => pastedCells.push(cell))

    const cells: PmNode[] = []
    let colCursor = 0
    row.forEach((cell) => {
      const pColIdx = colCursor - rect.left
      if (pColIdx >= 0 && pColIdx < pastedCells.length) {
        const srcCell = pastedCells[pColIdx]!
        cells.push(cell.type.create(cell.attrs, srcCell.content))
      } else {
        cells.push(cell)
      }
      colCursor += Number(cell.attrs.colspan) || 1
    })
    return row.type.create(row.attrs, cells)
  })

  const attrs = normalizeColWidthsPct(targetTable, targetMap.width, neededCols)
  const nextTable = targetTable.type.create(attrs, nextRows)
  const tr = state.tr.replaceWith(tablePos, tablePos + targetTable.nodeSize, nextTable)
  const nextMap = TableMap.get(nextTable)
  const focusCellPos =
    tablePos +
    1 +
    nextMap.map[
      Math.min(rect.top, nextMap.height - 1) * nextMap.width +
        Math.min(rect.left, nextMap.width - 1)
    ]!
  tr.setSelection(TextSelection.near(tr.doc.resolve(focusCellPos + 1)))
  return tr.scrollIntoView()
}

// ── chip re-apply ──────────────────────────────────────────────────────────
// A mode change must see the insertion point the ORIGINAL paste saw — caret
// marks, paragraph format, the empty-paragraph wholesale lane — not the
// pasted content. Re-pasting over the pasted range reads the source
// formatting back (merge/text no-op) and never qualifies for the wholesale
// lane (a heading re-applied onto its own text gets demoted). So a re-apply
// undoes the paste, puts the caret back exactly as it was, and pastes again.

export type PasteRestore = {
  /** inverse of the paste's steps, in application order */
  steps: Step[]
  selection: SelectionBookmark
  storedMarks: readonly Mark[] | null
}

/** Snapshot taken when the paste transaction lands: `before` is the state
 *  the paste started from, `transactions` the paste plus its appended
 *  transactions. Null when the two disagree (the paste did not start from
 *  the state we saw). */
export function capturePasteRestore(
  before: EditorState,
  transactions: readonly Transaction[],
): PasteRestore | null {
  if (transactions[0]?.before !== before.doc) return null
  const steps: Step[] = []
  for (const tr of transactions) {
    tr.steps.forEach((step, index) => steps.push(step.invert(tr.docs[index]!)))
  }
  steps.reverse()
  return { steps, selection: before.selection.getBookmark(), storedMarks: before.storedMarks }
}

/** Undo the paste and restore the insertion point (selection and pending
 *  marks), or null when the document no longer accepts the inverse steps. */
export function revertPaste(state: EditorState, restore: PasteRestore): Transaction | null {
  const tr = state.tr
  try {
    for (const step of restore.steps) if (tr.maybeStep(step).failed) return null
    // Taking back our own paste is not an authored deletion; the re-paste that
    // follows in the same tick joins this step in one undo event.
    return closeHistory(tr)
      .setSelection(restore.selection.resolve(tr.doc))
      .setStoredMarks(restore.storedMarks)
      .setMeta(TRACK_IGNORE, true)
  } catch {
    return null
  }
}
