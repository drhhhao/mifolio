import type { FWorkbook, FWorksheet } from '@univerjs/sheets/facade'
import { getScrollAnchor } from './univer-sync'

/** where the reader is: the sheet, the selected cell and the top-left cell in view */
export interface ViewAnchor {
  sheetId: string
  sheetName?: string
  row: number
  column: number
  viewRow: number
  viewColumn: number
}

export function readViewAnchor(workbook: FWorkbook): ViewAnchor | null {
  const sheet = workbook.getActiveSheet()
  if (!sheet) return null
  // A whole-column selection survives a row deletion with its old endRow, and
  // building its FRange then throws "Range is out of bounds".
  const range = (() => {
    try {
      return workbook.getActiveRange()
    } catch {
      return null
    }
  })()
  const row = range?.getRow() ?? 0
  const column = range?.getColumn() ?? 0
  const anchor = getScrollAnchor(workbook, sheet)
  return {
    sheetId: sheet.getSheetId(),
    sheetName: sheet.getSheetName(),
    row,
    column,
    viewRow: anchor?.row ?? row,
    viewColumn: anchor?.column ?? column,
  }
}

/** the anchor's sheet (by id, else by name) with its cells clamped to it */
export function resolveViewAnchor(
  workbook: FWorkbook,
  anchor: ViewAnchor,
): { sheet: FWorksheet; anchor: ViewAnchor } | null {
  const sheet =
    workbook.getSheetBySheetId(anchor.sheetId) ??
    (anchor.sheetName
      ? (workbook.getSheets().find((s) => s.getSheetName() === anchor.sheetName) ?? null)
      : null)
  if (!sheet) return null
  const inRows = (row: number) => Math.max(0, Math.min(row, Math.max(0, sheet.getMaxRows() - 1)))
  const inColumns = (column: number) =>
    Math.max(0, Math.min(column, Math.max(0, sheet.getMaxColumns() - 1)))
  return {
    sheet,
    anchor: {
      ...anchor,
      row: inRows(anchor.row),
      column: inColumns(anchor.column),
      viewRow: inRows(anchor.viewRow),
      viewColumn: inColumns(anchor.viewColumn),
    },
  }
}

export function showViewAnchor(
  workbook: FWorkbook,
  { sheet, anchor }: { sheet: FWorksheet; anchor: ViewAnchor },
): void {
  workbook.setActiveSheet(sheet)
  sheet.getRange(anchor.row, anchor.column, 1, 1).activate()
  // scrollToCell puts its target at the viewport's top-left, so scroll to the
  // captured viewport origin, not the selection, to reproduce the exact view.
  sheet.scrollToCell(anchor.viewRow, anchor.viewColumn)
}
