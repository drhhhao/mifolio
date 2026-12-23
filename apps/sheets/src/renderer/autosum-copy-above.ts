/**
 * Pure detection + editor-entry helpers for:
 * - Single-cell AutoSum (Alt+= / AutoSum ribbon): detect contiguous numeric
 *   block immediately above (else immediately to the left), open the cell
 *   editor with `=SUM(A1:A10)`, and highlight the range argument for review.
 * - Copy from cell above (Ctrl+' / Ctrl+Shift+"): resolve shared-formula `si`
 *   references and open the cell editor with the copied formula or value.
 */
import {
  CellValueType,
  DOCS_NORMAL_EDITOR_UNIT_ID_KEY,
  extractPureTextFromCell,
  type ICellData,
  type IRange,
  type Nullable,
} from '@univerjs/core'
import { IEditorService } from '@univerjs/docs-ui'
import { IEditorBridgeService } from '@univerjs/sheets-ui'
import { columnLabel } from '@mifolio/xlsx-gateway/domain/cell-address'
import { getSystemShortDate } from '@mifolio/xlsx-gateway/shared/short-date'

import type { UniverRuntime } from './univer-state'

export type CellProbe = Nullable<Pick<ICellData, 'v' | 't' | 'f' | 'si' | 'p'>>

/** True when a cell holds a finite numeric value (number or numeric formula result). */
export function isAutoSumNumericCell(cell: CellProbe): boolean {
  if (!cell) return false
  if (
    cell.t === CellValueType.BOOLEAN ||
    cell.t === CellValueType.STRING ||
    cell.t === CellValueType.FORCE_STRING
  ) {
    return false
  }
  return typeof cell.v === 'number' && Number.isFinite(cell.v)
}

/** True when a cell has no value, formula, shared formula, or rich text. */
export function isCellEmptyForAutoSum(cell: CellProbe): boolean {
  if (!cell) return true
  const hasValue = cell.v !== undefined && cell.v !== null && cell.v !== ''
  return !hasValue && !cell.f && !cell.si && !cell.p
}

/**
 * Excel single-cell AutoSum range detection:
 * 1. Contiguous numeric cells immediately above `(row, col)`.
 * 2. Otherwise contiguous numeric cells immediately to the left of `(row, col)`.
 * 3. Otherwise null (caller opens `=FN()` with caret inside parentheses).
 */
export function detectAutoSumRange(
  row: number,
  col: number,
  cellAt: (r: number, c: number) => CellProbe,
): IRange | null {
  if (row > 0 && isAutoSumNumericCell(cellAt(row - 1, col))) {
    let top = row - 1
    while (top > 0 && isAutoSumNumericCell(cellAt(top - 1, col))) {
      top -= 1
    }
    return { startRow: top, endRow: row - 1, startColumn: col, endColumn: col }
  }
  if (col > 0 && isAutoSumNumericCell(cellAt(row, col - 1))) {
    let left = col - 1
    while (left > 0 && isAutoSumNumericCell(cellAt(row, left - 1))) {
      left -= 1
    }
    return { startRow: row, endRow: row, startColumn: left, endColumn: col - 1 }
  }
  return null
}

export interface FormulaEditorDraft {
  readonly text: string
  readonly selectStart: number
  readonly selectEnd: number
}

/** Formats `=FN(ref)` and returns the `[selectStart, selectEnd]` range of `ref`. */
export function buildAutoSumFormulaDraft(
  fn: string,
  detectedRange: IRange | null,
): FormulaEditorDraft {
  const prefix = `=${fn}(`
  if (!detectedRange) {
    return {
      text: `${prefix})`,
      selectStart: prefix.length,
      selectEnd: prefix.length,
    }
  }
  const startRef = `${columnLabel(detectedRange.startColumn)}${detectedRange.startRow + 1}`
  const endRef = `${columnLabel(detectedRange.endColumn)}${detectedRange.endRow + 1}`
  const ref =
    detectedRange.startRow === detectedRange.endRow &&
    detectedRange.startColumn === detectedRange.endColumn
      ? startRef
      : `${startRef}:${endRef}`
  return {
    text: `${prefix}${ref})`,
    selectStart: prefix.length,
    selectEnd: prefix.length + ref.length,
  }
}

/**
 * Resolves the text to insert into the cell editor for Ctrl+' (`'formula'`)
 * or Ctrl+Shift+" (`'value'`), materializing shared-formula `si` followers.
 */
export function resolveCopyAboveText(
  aboveRaw: Nullable<ICellData>,
  aboveShown: Nullable<ICellData>,
  mode: 'formula' | 'value',
  resolveShared: (si: string) => string | null,
): string | null {
  if (mode === 'formula') {
    if (typeof aboveRaw?.f === 'string' && aboveRaw.f.length > 0) return aboveRaw.f
    if (typeof aboveRaw?.si === 'string' && aboveRaw.si.length > 0) {
      const resolved = resolveShared(aboveRaw.si)
      if (resolved && resolved.length > 0) return resolved
    }
    if (aboveRaw?.p) {
      const plain = extractPureTextFromCell(aboveRaw)
      if (plain.length > 0) return plain
    }
    const fallback = aboveShown?.v ?? aboveRaw?.v
    return fallback !== undefined && fallback !== null ? String(fallback) : null
  }
  if (aboveShown?.p || aboveRaw?.p) {
    const plain = extractPureTextFromCell(aboveShown ?? aboveRaw)
    if (plain.length > 0) return plain
  }
  const value = aboveShown?.v ?? aboveRaw?.v
  return value !== undefined && value !== null ? String(value) : null
}

/**
 * Opens Univer's in-cell editor on the active cell with `text` and sets the
 * text selection to `[selectStart, selectEnd]`.
 */
export function openCellEditorWithDraft(
  runtime: UniverRuntime,
  text: string,
  selectStart: number,
  selectEnd: number,
): boolean {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return false
  try {
    if (!workbook.startEditing()) return false
    const editor = runtime.univer
      .__getInjector()
      .get(IEditorService)
      .getEditor(DOCS_NORMAL_EDITOR_UNIT_ID_KEY) as
      | {
          replaceText?: (
            value: string,
            resetCursor?:
              boolean | Array<{ startOffset: number; endOffset: number; collapsed: boolean }>,
          ) => void
        }
      | undefined
    if (!editor?.replaceText) return false
    editor.replaceText(text, [
      { startOffset: selectStart, endOffset: selectEnd, collapsed: selectStart === selectEnd },
    ])
    return true
  } catch {
    return false
  }
}

/**
 * Formats the current local date using the system short-date order (e.g.
 * `2026/12/22`, `12/22/2026`, or `22/12/2026`) for Ctrl+; (I-M10).
 */
export function formatCurrentDateForEditor(
  now: Date = new Date(),
  shortDatePattern: string = getSystemShortDate(),
): string {
  const year = now.getFullYear()
  const month = now.getMonth() + 1
  const day = now.getDate()
  const sep = shortDatePattern.includes('-')
    ? '-'
    : shortDatePattern.includes('.')
      ? '.'
      : '/'
  if (shortDatePattern.startsWith('d')) return `${day}${sep}${month}${sep}${year}`
  if (shortDatePattern.startsWith('m')) return `${month}${sep}${day}${sep}${year}`
  return `${year}${sep}${month}${sep}${day}`
}

/**
 * Formats the current local time as `H:mm` (without seconds, matching Excel's
 * Ctrl+Shift+; behavior, I-M10).
 */
export function formatCurrentTimeForEditor(now: Date = new Date()): string {
  const hours = now.getHours()
  const minutes = String(now.getMinutes()).padStart(2, '0')
  return `${hours}:${minutes}`
}

interface EditableDocLike {
  getDocumentData?: () => { body?: { dataStream?: string } } | null
  getSelectionRanges?: () => Array<{ startOffset: number; endOffset: number; collapsed: boolean }>
  replaceText?: (
    value: string,
    resetCursor?: boolean | Array<{ startOffset: number; endOffset: number; collapsed: boolean }>,
  ) => void
}

/**
 * Inserts `text` into the cell editor for Ctrl+; / Ctrl+Shift+; (I-M10):
 * - When already editing (in-cell or formula bar), splices `text` at the active
 *   selection/caret and keeps the editor open.
 * - When in Ready state, opens the cell editor in Enter mode with `text`
 *   inserted and caret at the end so the user can keep typing (e.g. Ctrl+;,
 *   Space, Ctrl+Shift+;).
 */
export function insertTextIntoActiveCellEditor(runtime: UniverRuntime, text: string): boolean {
  try {
    const injector = runtime.univer.__getInjector()
    const bridge = injector.get(IEditorBridgeService)
    const editorService = injector.get(IEditorService)
    if (bridge?.isVisible().visible) {
      const editor = (editorService.getFocusEditor?.() ??
        editorService.getEditor(DOCS_NORMAL_EDITOR_UNIT_ID_KEY)) as EditableDocLike | undefined
      if (!editor?.replaceText) return false
      const rawStream = editor.getDocumentData?.()?.body?.dataStream ?? ''
      const existing = rawStream.replace(/\r?\n$/, '').replace(/\r$/, '')
      const range = editor.getSelectionRanges?.()?.[0]
      const start = range ? Math.max(0, Math.min(existing.length, range.startOffset)) : existing.length
      const end = range ? Math.max(start, Math.min(existing.length, range.endOffset)) : existing.length
      const next = `${existing.slice(0, start)}${text}${existing.slice(end)}`
      const caret = start + text.length
      editor.replaceText(next, [{ startOffset: caret, endOffset: caret, collapsed: true }])
      return true
    }
    return openCellEditorWithDraft(runtime, text, text.length, text.length)
  } catch {
    return false
  }
}
