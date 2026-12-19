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
import { columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'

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
