/**
 * Copy also lands the selection as an EMF on the Windows clipboard. CAD paste
 * dialogs (AutoCAD, ZWCAD PASTESPEC) list the formats the clipboard actually
 * carries, so without this a GenOffice copy only offers text; with it a
 * "Picture (Enhanced Metafile)" entry appears and the table lands in the
 * drawing as vector artwork (genoffice#1985 stage 1 — no OLE server, no
 * embedded-object activation).
 *
 * Failure is silent by contract: the text and HTML formats the grid wrote
 * stay untouched, and off Windows (or without the helper) nothing is sent.
 */
import {
  BorderStyleTypes,
  CellValueType,
  extractPureTextFromCell,
  type IBorderStyleData,
  type ICellData,
  type IStyleData,
  type Nullable,
} from '@univerjs/core'

import { FULL_LOAD_MAX_CELLS } from './app-constants'
import { formatNumberForDisplay } from './numfmt-fix'
import { numberTextToLocal } from './number-separators'
import type { CopyEmfRequest } from '../shared/desktop-api'
import type { UniverRuntime } from './univer-state'

export type CopyEmfBorderStyle = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double'

export interface CopyEmfBorder {
  readonly s: CopyEmfBorderStyle
  readonly c?: string
}

export interface StyledCopyEmfCell {
  readonly v: string
  readonly a: 'l' | 'r' | 'c'
  readonly bg?: string
  readonly fg?: string
  readonly font?: string
  readonly size?: number
  readonly bold?: boolean
  readonly italic?: boolean
  readonly underline?: boolean
  readonly bt?: CopyEmfBorder
  readonly br?: CopyEmfBorder
  readonly bb?: CopyEmfBorder
  readonly bl?: CopyEmfBorder
}

export interface StyledCopyEmfRequest extends Omit<CopyEmfRequest, 'cells'> {
  readonly cells: StyledCopyEmfCell[][]
}

/// The same resident-selection budget the grid copy uses (COPY_MATERIALIZE_MAX_CELLS);
/// imported from its source to keep the two rules one constant without a cycle.
/** The helper's canvas limit (win-clipboard-helper MAX_EDGE_PIXELS): a selection
 * wider or taller than this is refused, so the renderer skips it. */
const COPY_EMF_MAX_EDGE_PIXELS = 100_000

/** Whether the helper would refuse this canvas: it caps the total width and
 * the total height at its own MAX_EDGE_PIXELS. */
export function copyEmfCanvasTooLarge(colWidths: number[], rowHeights: number[]): boolean {
  const totalWidth = colWidths.reduce((sum, width) => sum + width, 0)
  const totalHeight = rowHeights.reduce((sum, height) => sum + height, 0)
  return totalWidth > COPY_EMF_MAX_EDGE_PIXELS || totalHeight > COPY_EMF_MAX_EDGE_PIXELS
}

const COPY_EMF_MAX_CELLS = FULL_LOAD_MAX_CELLS

/// The worksheet surface copy-emf reads; structural methods mirror the facade
/// the print pipeline already uses (print-html.ts).
interface CopyEmfWorksheet {
  getCell(row: number, column: number): ICellData | null
  getColumnWidth(column: number): number
  getRowHeight(row: number): number
  getRowVisible(row: number): boolean
  getColVisible(column: number): boolean
  getMergeData(): Array<{
    getRow(): number
    getColumn(): number
    getHeight(): number
    getWidth(): number
  }>
  getSheet?(): {
    getComposedCellStyleByCellData?(
      row: number,
      column: number,
      cell?: ICellData | null,
    ): IStyleData | null
    getComposedCellStyle?(row: number, column: number): IStyleData | null
  }
  getRange?(
    row: number,
    column: number,
  ): {
    getCellStyleData?(): IStyleData | null
  }
}

/// The active range, as far as copy-emf reads it: the four coordinates.
type CopyEmfSelection = {
  getRow(): number
  getColumn(): number
  getHeight(): number
  getWidth(): number
} | null

/// Normalizes a CSS/Univer color string (`#RGB`, `#RRGGBB`, `RRGGBB`, `rgb(r,g,b)`)
/// into `#RRGGBB` uppercase for the native GDI helper; returns undefined when invalid.
export function normalizeEmfHexColor(raw: Nullable<string>): string | undefined {
  if (!raw) return undefined
  const trimmed = raw.trim()
  const hex6 = /^#?([0-9a-fA-F]{6})$/.exec(trimmed)
  if (hex6) return `#${hex6[1]!.toUpperCase()}`
  const hex3 = /^#([0-9a-fA-F])([0-9a-fA-F])([0-9a-fA-F])$/.exec(trimmed)
  if (hex3) {
    return `#${hex3[1]}${hex3[1]}${hex3[2]}${hex3[2]}${hex3[3]}${hex3[3]}`.toUpperCase()
  }
  const rgb = /^rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})(?:\s*,\s*[\d.]+)?\s*\)$/i.exec(
    trimmed,
  )
  if (rgb) {
    const channels = [Number(rgb[1]), Number(rgb[2]), Number(rgb[3])]
    if (channels.every((c) => c >= 0 && c <= 255)) {
      return `#${channels.map((c) => c.toString(16).padStart(2, '0')).join('')}`.toUpperCase()
    }
  }
  return undefined
}

function mapEmfBorderStyle(style: number | undefined): CopyEmfBorderStyle | undefined {
  switch (style) {
    case undefined:
    case BorderStyleTypes.NONE:
      return undefined
    case BorderStyleTypes.MEDIUM:
      return 'medium'
    case BorderStyleTypes.THICK:
      return 'thick'
    case BorderStyleTypes.DOTTED:
      return 'dotted'
    case BorderStyleTypes.DASHED:
    case BorderStyleTypes.DASH_DOT:
    case BorderStyleTypes.DASH_DOT_DOT:
    case BorderStyleTypes.MEDIUM_DASHED:
    case BorderStyleTypes.MEDIUM_DASH_DOT:
    case BorderStyleTypes.MEDIUM_DASH_DOT_DOT:
    case BorderStyleTypes.SLANT_DASH_DOT:
      return 'dashed'
    case BorderStyleTypes.DOUBLE:
      return 'double'
    default:
      return 'thin'
  }
}

function extractEmfBorder(edge: Nullable<IBorderStyleData>): CopyEmfBorder | undefined {
  if (!edge) return undefined
  const s = mapEmfBorderStyle(edge.s)
  if (!s) return undefined
  const c = normalizeEmfHexColor(edge.cl?.rgb)
  return c ? { s, c } : { s }
}

/// Extracts optional visual styling from a composed Univer style object.
function extractEmfVisualStyle(
  style: IStyleData | null | undefined,
): Omit<StyledCopyEmfCell, 'v' | 'a'> {
  if (!style) return {}
  const bg = normalizeEmfHexColor(style.bg?.rgb)
  const fg = normalizeEmfHexColor(style.cl?.rgb)
  const font =
    typeof style.ff === 'string' && style.ff.trim() !== ''
      ? style.ff.trim().slice(0, 64)
      : undefined
  const size =
    typeof style.fs === 'number' && Number.isFinite(style.fs) && style.fs > 0
      ? Math.min(Math.max(style.fs, 4), 144)
      : undefined
  const bold = style.bl === 1 ? true : undefined
  const italic = style.it === 1 ? true : undefined
  const underline = style.ul?.s === 1 ? true : undefined
  const bt = extractEmfBorder(style.bd?.t)
  const br = extractEmfBorder(style.bd?.r)
  const bb = extractEmfBorder(style.bd?.b)
  const bl = extractEmfBorder(style.bd?.l)
  return {
    ...(bg ? { bg } : {}),
    ...(fg ? { fg } : {}),
    ...(font ? { font } : {}),
    ...(size !== undefined ? { size } : {}),
    ...(bold ? { bold } : {}),
    ...(italic ? { italic } : {}),
    ...(underline ? { underline } : {}),
    ...(bt ? { bt } : {}),
    ...(br ? { br } : {}),
    ...(bb ? { bb } : {}),
    ...(bl ? { bl } : {}),
  }
}

function explicitAlignment(style: IStyleData | null | undefined): 'l' | 'r' | 'c' | null {
  if (style?.ht === 1) return 'l'
  if (style?.ht === 2) return 'c'
  if (style?.ht === 3) return 'r'
  return null
}

/// Displayed text, alignment and visual styles for one cell, matching what the
/// TSV slice carries (TRUE/FALSE centered, numbers formatted & right-aligned,
/// strings left-aligned) plus fill, font, and border attributes for GDI rendering.
export function copyEmfCellDisplay(
  cell: ICellData | null,
  composedStyle?: IStyleData | null,
): StyledCopyEmfCell {
  const style: IStyleData | null =
    composedStyle ?? (cell?.s && typeof cell.s === 'object' ? (cell.s as IStyleData) : null)
  const visuals = extractEmfVisualStyle(style)
  const explicitAlign = explicitAlignment(style)

  if (!cell || cell.v === null || cell.v === undefined || cell.v === '') {
    return { v: '', a: explicitAlign ?? 'l', ...visuals }
  }
  if (cell.t === CellValueType.BOOLEAN) {
    return { v: Number(cell.v) === 0 ? 'FALSE' : 'TRUE', a: explicitAlign ?? 'c', ...visuals }
  }
  if (typeof cell.v === 'number') {
    const pattern = style?.n?.pattern
    if (pattern && pattern !== 'General') {
      return { v: formatNumberForDisplay(pattern, cell.v), a: explicitAlign ?? 'r', ...visuals }
    }
    return { v: numberTextToLocal(String(cell.v)), a: explicitAlign ?? 'r', ...visuals }
  }
  const text = typeof cell.v === 'string' ? cell.v : extractPureTextFromCell(cell as ICellData)
  return { v: text, a: explicitAlign ?? 'l', ...visuals }
}

/// A merge clipped to the selection, as the helper consumes it: a relative
/// origin that stays inside the range and the visible span only. Returns
/// null for merges outside the range or degenerate single cells.
export function clippedCopyEmfMerge(
  merge: { getRow(): number; getColumn(): number; getHeight(): number; getWidth(): number },
  startRow: number,
  startColumn: number,
  rows: number,
  columns: number,
): CopyEmfRequest['merges'][number] | null {
  const offsetRow = merge.getRow() - startRow
  const offsetColumn = merge.getColumn() - startColumn
  const r = Math.max(offsetRow, 0)
  const c = Math.max(offsetColumn, 0)
  const rs = Math.min(offsetRow + merge.getHeight(), rows) - r
  const cs = Math.min(offsetColumn + merge.getWidth(), columns) - c
  // A merge wholly past the range clips to nothing; a 1×1 remainder is no
  // merge at all.
  if (rs <= 0 || cs <= 0) return null
  if (rs === 1 && cs === 1) return null
  return { r, c, rs, cs }
}

function resolveCellStyle(
  worksheet: CopyEmfWorksheet,
  row: number,
  column: number,
  cell: ICellData | null,
): IStyleData | null {
  const sheet = worksheet.getSheet?.()
  if (sheet?.getComposedCellStyleByCellData) {
    return sheet.getComposedCellStyleByCellData(row, column, cell)
  }
  if (sheet?.getComposedCellStyle) {
    return sheet.getComposedCellStyle(row, column)
  }
  if (worksheet.getRange) {
    return worksheet.getRange(row, column).getCellStyleData?.() ?? null
  }
  return cell?.s && typeof cell.s === 'object' ? (cell.s as IStyleData) : null
}

export function buildCopyEmfPayload(runtime: UniverRuntime): StyledCopyEmfRequest | null {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet() as CopyEmfWorksheet | null | undefined
  const selection = workbook?.getActiveRange() as CopyEmfSelection | undefined
  if (!worksheet || !selection) return null
  const startRow = selection.getRow()
  const startColumn = selection.getColumn()
  const rows = selection.getHeight()
  const columns = selection.getWidth()
  if (rows <= 0 || columns <= 0) return null
  if (rows * columns > COPY_EMF_MAX_CELLS) return null

  const colWidths: number[] = []
  for (let c = 0; c < columns; c += 1) {
    const column = startColumn + c
    // Hidden columns carry no artwork: a zero width draws nothing in the
    // metafile and the grid lines collapse onto one edge.
    const width = worksheet.getColVisible(column) ? worksheet.getColumnWidth(column) : 0
    colWidths.push(Math.max(width, 0))
  }
  const rowHeights: number[] = []
  for (let r = 0; r < rows; r += 1) {
    const row = startRow + r
    const height = worksheet.getRowVisible(row) ? worksheet.getRowHeight(row) : 0
    rowHeights.push(Math.max(height, 0))
  }
  // The helper refuses a canvas wider or taller than this, so a selection that
  // is out of range must not cost a matrix walk and a multi-MB payload.
  if (copyEmfCanvasTooLarge(colWidths, rowHeights)) return null

  const cells: StyledCopyEmfCell[][] = []
  for (let r = 0; r < rows; r += 1) {
    const row: StyledCopyEmfCell[] = []
    for (let c = 0; c < columns; c += 1) {
      const targetRow = startRow + r
      const targetCol = startColumn + c
      const cell = worksheet.getCell(targetRow, targetCol)
      const style = resolveCellStyle(worksheet, targetRow, targetCol, cell)
      row.push(copyEmfCellDisplay(cell, style))
    }
    cells.push(row)
  }

  const merges: CopyEmfRequest['merges'] = []
  for (const merge of worksheet.getMergeData()) {
    const clipped = clippedCopyEmfMerge(merge, startRow, startColumn, rows, columns)
    if (clipped) merges.push(clipped)
  }

  return { colWidths, rowHeights, cells, merges }
}

/// Fire-and-forget: the helper appends the EMF beside the formats Univer's
/// copy already wrote, and every failure stays silent by design.
/** asked once, then cached: building the payload walks the whole selection */
let copyEmfAvailableCache: boolean | null = null

export function emitCopyEmf(runtime: UniverRuntime): void {
  void (async () => {
    try {
      if (copyEmfAvailableCache === null) {
        copyEmfAvailableCache = await window.desktopApi.isCopyEmfAvailable()
      }
      if (!copyEmfAvailableCache) return
      const payload = buildCopyEmfPayload(runtime)
      if (!payload) return
      await window.desktopApi.appendCopyEmf(payload)
    } catch {
      // The EMF is an enhancement; the copy's text formats already landed.
    }
  })()
}
