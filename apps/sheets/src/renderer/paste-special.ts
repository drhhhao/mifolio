/**
 * Excel's Paste Special dialog. Univer already ships the plain paste
 * variants (values / formulas / formats / column widths / all except
 * borders) as commands that read the system clipboard; the dialog delegates
 * to them whenever no extra switch is on. Operation, Skip blanks, Transpose,
 * Paste Link and the "+ number formats" variants are ours: the copy source is
 * resolved from Univer's copy cache (or the clipboard's plain text when the
 * copy came from another app), cells are transformed here, and one
 * SetRangeValuesCommand writes the block, so it undoes in one step and
 * reaches the edit journal like any paste.
 *
 * Operations preserve live formulas by wrapping target/source expressions
 * (e.g., `=(old)+(new)`), and Transpose relocates relative A1 references by
 * the coordinate delta from each source cell to its transposed target cell.
 * Merged cells in the source are pasted as their anchor cell. A block past
 * the sheet edge inserts the missing rows/columns first, so that paste undoes
 * in two steps.
 */
import {
  CellValueType,
  Direction,
  ICommandService,
  IUniverInstanceService,
  type ICellData,
  type IStyleData,
  type Nullable,
  type Workbook,
  type Worksheet,
} from '@univerjs/core'
import { LexerTreeBuilder } from '@univerjs/engine-formula'
import {
  InsertColCommand,
  InsertRowCommand,
  SelectionMoveType,
  SetRangeValuesCommand,
  SetSelectionsOperation,
} from '@univerjs/sheets'
import { COPY_TYPE, ISheetClipboardService } from '@univerjs/sheets-ui'

import {
  columnIndex,
  columnLabel,
  formatAddress,
} from '@genoffice/xlsx-gateway/domain/cell-address'
import { sharedFormulaResolverFor } from './shared-formula-journal'
import type { UniverRuntime } from './univer-state'

export const PASTE_SPECIAL_OPEN_SHELL_COMMAND = 'paste-special-open'

export const PASTE_SPECIAL_TYPES = [
  'all',
  'formulas',
  'values',
  'formats',
  'comments',
  'validation',
  'all-source-theme',
  'all-except-borders',
  'col-widths',
  'formulas-numfmt',
  'values-numfmt',
  'all-merge-cf',
] as const
export type PasteSpecialType = (typeof PASTE_SPECIAL_TYPES)[number]

export const PASTE_SPECIAL_OPERATIONS = ['none', 'add', 'subtract', 'multiply', 'divide'] as const
export type PasteSpecialOperation = (typeof PASTE_SPECIAL_OPERATIONS)[number]

export interface PasteSpecialOptions {
  readonly type: PasteSpecialType
  readonly operation: PasteSpecialOperation
  readonly skipBlanks: boolean
  readonly transpose: boolean
  readonly link: boolean
}

/// Source cell as the transform sees it: `v`/`t` are the displayed (computed)
/// value, `f` the materialized formula text, `s` the composed style object.
export type SourceCell = Pick<ICellData, 'v' | 't' | 'f' | 'p' | 's'> | null

export type CellGrid<T> = readonly (readonly T[])[]

export type PasteSpecialSource =
  | {
      readonly kind: 'internal'
      readonly unitId: string
      readonly subUnitId: string
      readonly rows: readonly number[]
      readonly cols: readonly number[]
      readonly cut: boolean
    }
  | { readonly kind: 'text'; readonly rows: CellGrid<string> }
  | { readonly kind: 'none' }

/// Paste types the dialog disables (Univer has no note/validation-only paste).
export const UNSUPPORTED_TYPES: ReadonlySet<PasteSpecialType> = new Set(['comments', 'validation'])

const UNIVER_DELEGATE: Readonly<Record<PasteSpecialType, string | null>> = {
  all: 'univer.command.paste',
  'all-source-theme': 'univer.command.paste',
  'all-merge-cf': 'univer.command.paste',
  formulas: 'sheet.command.paste-formula',
  values: 'sheet.command.paste-value',
  formats: 'sheet.command.paste-format',
  'all-except-borders': 'sheet.command.paste-besides-border',
  'col-widths': 'sheet.command.paste-col-width',
  comments: null,
  validation: null,
  'formulas-numfmt': null,
  'values-numfmt': null,
}

const VALUE_TYPES: ReadonlySet<PasteSpecialType> = new Set([
  'all',
  'all-source-theme',
  'all-merge-cf',
  'all-except-borders',
  'formulas',
  'values',
  'formulas-numfmt',
  'values-numfmt',
])

export function pasteTypeCarriesValues(type: PasteSpecialType): boolean {
  return VALUE_TYPES.has(type)
}

/// True when the paste needs the cell transform instead of Univer's command.
export function needsOwnLayer(options: PasteSpecialOptions): boolean {
  if (options.link) return true
  // Column widths are not cell data: the switches have nothing to act on.
  if (options.type === 'col-widths') return false
  return (
    options.transpose ||
    options.skipBlanks ||
    options.operation !== 'none' ||
    UNIVER_DELEGATE[options.type] === null
  )
}

export interface PasteSpecialAvailability {
  readonly types: ReadonlySet<PasteSpecialType>
  readonly operation: boolean
  readonly skipBlanks: boolean
  readonly transpose: boolean
  readonly link: boolean
}

/// What the dialog may offer for a given copy source: a cut only pastes
/// whole, outside text has no formulas/styles/source cells to link to.
export function pasteSpecialAvailability(source: PasteSpecialSource): PasteSpecialAvailability {
  if (source.kind === 'none') {
    return { types: new Set(), operation: false, skipBlanks: false, transpose: false, link: false }
  }
  if (source.kind === 'internal' && source.cut) {
    return {
      types: new Set(['all']),
      operation: false,
      skipBlanks: false,
      transpose: false,
      link: false,
    }
  }
  if (source.kind === 'text') {
    return {
      types: new Set(['all', 'values']),
      operation: false,
      skipBlanks: false,
      transpose: true,
      link: false,
    }
  }
  return {
    types: new Set(PASTE_SPECIAL_TYPES.filter((type) => !UNSUPPORTED_TYPES.has(type))),
    operation: true,
    skipBlanks: true,
    transpose: true,
    link: true,
  }
}

export function transposeGrid<T>(grid: CellGrid<T>): T[][] {
  const rows = grid.length
  const cols = rows === 0 ? 0 : Math.max(...grid.map((row) => row.length))
  const out: T[][] = []
  for (let c = 0; c < cols; c++) {
    const line: T[] = []
    for (let r = 0; r < rows; r++) line.push(grid[r]![c] as T)
    out.push(line)
  }
  return out
}

export function isBlankSourceCell(cell: SourceCell): boolean {
  if (!cell) return true
  const hasValue = cell.v !== null && cell.v !== undefined && cell.v !== ''
  return !hasValue && !cell.f && !cell.p
}

function numericValue(cell: SourceCell | ICellData | null | undefined): number | null {
  if (!cell || cell.v === null || cell.v === undefined || cell.v === '') return null
  if (cell.t === CellValueType.BOOLEAN) return null
  if (typeof cell.v === 'number') return cell.v
  if (typeof cell.v === 'boolean') return null
  if (cell.t === CellValueType.STRING || cell.t === CellValueType.FORCE_STRING) return null
  const n = Number(cell.v)
  return Number.isFinite(n) ? n : null
}

const MAX_EXCEL_ROW = 1_048_575
const MAX_EXCEL_COL = 16_383

const OPERATION_SYMBOLS: Readonly<Record<Exclude<PasteSpecialOperation, 'none'>, string>> = {
  add: '+',
  subtract: '-',
  multiply: '*',
  divide: '/',
}

function formulaExpressionBody(formula: string): string {
  const trimmed = formula.trim()
  return trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed
}

function formatNumericOperand(value: number): string {
  return value < 0 ? `(${value})` : String(value)
}

export interface ApplyOperationOptions {
  /// Pre-relocated source formula, when the paste type preserves formulas.
  readonly sourceFormula?: string | null
  /// When false (e.g. Paste Values + Operation), source contributes its cached
  /// numeric value rather than its formula; target's own formula is still wrapped.
  readonly useSourceFormula?: boolean
}

/**
 * Excel's Operation on one cell: combines the pasted operand with the value or
 * formula already in the target. When either side is a live formula, wraps the
 * operands into a live formula (e.g. `=(old)+(new)`) instead of flattening to
 * static numbers. Text or boolean on a non-formula side leaves the target
 * alone; a blank target counts as 0, a blank source changes nothing.
 * Returns null when the target must stay as it is.
 */
export function applyOperation(
  target: Nullable<ICellData>,
  source: SourceCell,
  operation: PasteSpecialOperation,
  options?: ApplyOperationOptions,
): ICellData | null {
  if (operation === 'none') return null
  if (isBlankSourceCell(source)) return null

  const useSourceFormula = options?.useSourceFormula !== false
  const rawSourceFormula =
    useSourceFormula && options?.sourceFormula !== undefined
      ? options.sourceFormula
      : useSourceFormula && typeof source?.f === 'string' && source.f.trim() !== ''
        ? source.f
        : null
  const rawTargetFormula = typeof target?.f === 'string' && target.f.trim() !== '' ? target.f : null

  if (rawSourceFormula !== null || rawTargetFormula !== null) {
    const s = rawSourceFormula === null ? numericValue(source) : null
    if (rawSourceFormula === null && s === null) return null
    const hasTarget = !!target && target.v !== null && target.v !== undefined && target.v !== ''
    const tv = rawTargetFormula === null ? (hasTarget ? numericValue(target) : 0) : null
    if (rawTargetFormula === null && tv === null) return null

    const lhs =
      rawTargetFormula !== null
        ? `(${formulaExpressionBody(rawTargetFormula)})`
        : formatNumericOperand(tv as number)
    const rhs =
      rawSourceFormula !== null
        ? `(${formulaExpressionBody(rawSourceFormula)})`
        : formatNumericOperand(s as number)
    return {
      f: `=${lhs}${OPERATION_SYMBOLS[operation]}${rhs}`,
      si: null,
      v: null,
      p: null,
    }
  }

  const s = numericValue(source)
  if (s === null) return null
  const hasTarget = !!target && target.v !== null && target.v !== undefined && target.v !== ''
  const tv = hasTarget ? numericValue(target) : 0
  if (tv === null) return null
  switch (operation) {
    case 'add':
      return { v: tv + s, t: CellValueType.NUMBER, f: null, si: null }
    case 'subtract':
      return { v: tv - s, t: CellValueType.NUMBER, f: null, si: null }
    case 'multiply':
      return { v: tv * s, t: CellValueType.NUMBER, f: null, si: null }
    case 'divide':
      return s === 0
        ? { v: '#DIV/0!', t: CellValueType.STRING, f: null, si: null }
        : { v: tv / s, t: CellValueType.NUMBER, f: null, si: null }
  }
}

/// Pure A1 formula reference relocator: shifts relative column/row coordinates
/// by `(rowDelta, columnDelta)`, honoring `$` absolute locks, string literals,
/// quoted sheet qualifiers, and out-of-bounds `#REF!` collapse.
export function relocateFormulaA1(formula: string, rowDelta: number, columnDelta: number): string {
  if ((rowDelta === 0 && columnDelta === 0) || !formula.startsWith('=')) return formula

  const shiftRef = (
    colAbs: string,
    colLetters: string,
    rowAbs: string,
    rowDigits: string,
  ): string | null => {
    let col: number
    try {
      col = columnIndex(colLetters.toUpperCase())
    } catch {
      return null
    }
    const row = Number(rowDigits) - 1
    if (col > MAX_EXCEL_COL || row < 0 || row > MAX_EXCEL_ROW) return null
    const nextCol = colAbs ? col : col + columnDelta
    const nextRow = rowAbs ? row : row + rowDelta
    if (nextCol < 0 || nextCol > MAX_EXCEL_COL || nextRow < 0 || nextRow > MAX_EXCEL_ROW) {
      return '#REF!'
    }
    return `${colAbs}${columnLabel(nextCol)}${rowAbs}${nextRow + 1}`
  }

  const refPattern = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?/
  let out = '='
  let i = 1
  while (i < formula.length) {
    const ch = formula[i]!
    // Double-quoted string literal: copy verbatim, including escaped "".
    if (ch === '"') {
      let end = i + 1
      while (end < formula.length) {
        if (formula[end] === '"') {
          if (formula[end + 1] === '"') end += 2
          else {
            end += 1
            break
          }
        } else {
          end += 1
        }
      }
      out += formula.slice(i, end)
      i = end
      continue
    }
    // Single-quoted sheet qualifier: copy verbatim up through '!'.
    if (ch === "'") {
      let end = i + 1
      while (end < formula.length) {
        if (formula[end] === "'") {
          if (formula[end + 1] === "'") end += 2
          else {
            end += 1
            break
          }
        } else {
          end += 1
        }
      }
      if (formula[end] === '!') end += 1
      out += formula.slice(i, end)
      i = end
      continue
    }
    const prev = i > 1 ? formula[i - 1]! : ''
    const boundaryBefore = prev === '' || !/[A-Za-z0-9_.]/.test(prev)
    if (boundaryBefore && (ch === '$' || /[A-Za-z]/.test(ch))) {
      const match = refPattern.exec(formula.slice(i))
      if (match) {
        const nextChar = formula[i + match[0].length] ?? ''
        const boundaryAfter = nextChar === '' || !/[A-Za-z0-9_(!]/.test(nextChar)
        if (boundaryAfter) {
          const first = shiftRef(match[1]!, match[2]!, match[3]!, match[4]!)
          if (first !== null) {
            if (match[6] !== undefined) {
              const second = shiftRef(match[5]!, match[6]!, match[7]!, match[8]!)
              if (second !== null) {
                out += first === '#REF!' || second === '#REF!' ? '#REF!' : `${first}:${second}`
                i += match[0].length
                continue
              }
            } else {
              out += first
              i += match[0].length
              continue
            }
          }
        }
      }
    }
    out += ch
    i += 1
  }
  return out
}

/// `=A1` on the same sheet, `='Q1 data'!A1` across sheets (quoted like Excel).
export function linkFormula(sheetName: string | null, row: number, column: number): string {
  const address = formatAddress(row, column)
  if (sheetName === null) return `=${address}`
  const needsQuotes = !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName)
  const quoted = needsQuotes ? `'${sheetName.replace(/'/g, "''")}'` : sheetName
  return `=${quoted}!${address}`
}

export type RelocateFormula = (formula: string, rowDelta: number, columnDelta: number) => string

function withoutBorders(style: Nullable<IStyleData | string>): Nullable<IStyleData | string> {
  if (!style || typeof style === 'string') return style
  const { bd: _bd, ...rest } = style
  return rest
}

function numfmtOnly(style: Nullable<IStyleData | string>): IStyleData | undefined {
  if (!style || typeof style === 'string' || !style.n) return undefined
  return { n: style.n }
}

export interface TransformCellInput {
  readonly source: SourceCell
  readonly target: Nullable<ICellData>
  /// Offset from the source cell to the target cell (for relative references).
  readonly rowDelta: number
  readonly columnDelta: number
}

/**
 * The cell data to write for one target cell, or null to leave it untouched.
 * Pure: styles arrive composed, formulas as text, values as displayed.
 */
export function transformCell(
  input: TransformCellInput,
  options: PasteSpecialOptions,
  relocate: RelocateFormula,
): ICellData | null {
  const { source, target } = input
  if (options.skipBlanks && isBlankSourceCell(source)) return null
  const formula =
    source?.f && typeof source.f === 'string'
      ? relocate(source.f, input.rowDelta, input.columnDelta)
      : null
  if (options.operation !== 'none' && pasteTypeCarriesValues(options.type)) {
    const useSourceFormula = options.type !== 'values' && options.type !== 'values-numfmt'
    const combined = applyOperation(target, source, options.operation, {
      sourceFormula: useSourceFormula ? formula : null,
      useSourceFormula,
    })
    if (combined === null) return null
    if (options.type === 'values-numfmt' || options.type === 'formulas-numfmt') {
      const n = numfmtOnly(source?.s)
      return n ? { ...combined, s: n } : combined
    }
    if (options.type.startsWith('all')) {
      const s = options.type === 'all-except-borders' ? withoutBorders(source?.s) : source?.s
      return s ? { ...combined, s } : combined
    }
    return combined
  }
  const value: ICellData = formula
    ? { f: formula, si: null, v: null, p: null }
    : { v: source?.v ?? null, t: source?.t ?? null, f: null, si: null, p: source?.p ?? null }
  const plainValue: ICellData = {
    v: source?.v ?? null,
    t: source?.t ?? null,
    f: null,
    si: null,
    p: null,
  }
  switch (options.type) {
    case 'all':
    case 'all-source-theme':
    case 'all-merge-cf':
      return source?.s ? { ...value, s: source.s } : value
    case 'all-except-borders': {
      const s = withoutBorders(source?.s)
      return s ? { ...value, s } : value
    }
    case 'formulas':
      return value
    case 'values':
      return plainValue
    case 'formats':
      return source?.s ? { s: source.s } : null
    case 'formulas-numfmt': {
      const n = numfmtOnly(source?.s)
      return n ? { ...value, s: n } : value
    }
    case 'values-numfmt': {
      const n = numfmtOnly(source?.s)
      return n ? { ...plainValue, s: n } : plainValue
    }
    case 'col-widths':
    case 'comments':
    case 'validation':
      return null
  }
}

export interface SourceGridCell {
  readonly cell: SourceCell
  /// Absolute source coordinates (null for outside text).
  readonly row: number | null
  readonly column: number | null
}

/**
 * The target-shaped grid of writes for a whole paste: transposes first, then
 * tiles when the selection is an exact multiple of the (transposed) source,
 * like Excel's repeat-paste. `null` entries leave the target cell alone.
 */
export function buildPasteGrid(
  source: CellGrid<SourceGridCell>,
  options: PasteSpecialOptions,
  target: {
    readonly startRow: number
    readonly startColumn: number
    readonly rows: number
    readonly columns: number
    readonly cellAt: (row: number, column: number) => Nullable<ICellData>
  },
  relocate: RelocateFormula,
  linkSheetName: string | null,
): { rows: number; columns: number; cells: (ICellData | null)[][] } {
  const grid = options.transpose && !options.link ? transposeGrid(source) : source
  const srcRows = grid.length
  const srcCols = srcRows === 0 ? 0 : Math.max(...grid.map((row) => row.length))
  if (srcRows === 0 || srcCols === 0) return { rows: 0, columns: 0, cells: [] }
  const tile =
    target.rows % srcRows === 0 &&
    target.columns % srcCols === 0 &&
    (target.rows > srcRows || target.columns > srcCols)
  const rows = tile ? target.rows : srcRows
  const columns = tile ? target.columns : srcCols
  const cells: (ICellData | null)[][] = []
  for (let r = 0; r < rows; r++) {
    const line: (ICellData | null)[] = []
    for (let c = 0; c < columns; c++) {
      const entry = grid[r % srcRows]?.[c % srcCols] ?? null
      const targetRow = target.startRow + r
      const targetColumn = target.startColumn + c
      if (!entry) {
        line.push(null)
        continue
      }
      if (options.link) {
        if (entry.row === null || entry.column === null) {
          line.push(null)
          continue
        }
        if (options.skipBlanks && isBlankSourceCell(entry.cell)) {
          line.push(null)
          continue
        }
        line.push({ f: linkFormula(linkSheetName, entry.row, entry.column), si: null, v: null })
        continue
      }
      line.push(
        transformCell(
          {
            source: entry.cell,
            target: target.cellAt(targetRow, targetColumn),
            rowDelta: entry.row === null ? 0 : targetRow - entry.row,
            columnDelta: entry.column === null ? 0 : targetColumn - entry.column,
          },
          options,
          relocate,
        ),
      )
    }
    cells.push(line)
  }
  return { rows, columns, cells }
}

/// Clipboard plain text → grid; quoted fields follow the TSV writer's rules.
export function parseClipboardText(text: string): string[][] {
  const normalized = text.replace(/\r\n|\r/g, '\n').replace(/\n$/, '')
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let quoted = false
  for (let i = 0; i < normalized.length; i++) {
    const ch = normalized[i]!
    if (quoted) {
      if (ch === '"') {
        if (normalized[i + 1] === '"') {
          field += '"'
          i++
        } else quoted = false
      } else field += ch
      continue
    }
    if (ch === '"' && field === '') quoted = true
    else if (ch === '\t') {
      row.push(field)
      field = ''
    } else if (ch === '\n') {
      row.push(field)
      rows.push(row)
      row = []
      field = ''
    } else field += ch
  }
  row.push(field)
  rows.push(row)
  return rows
}

export function textCell(text: string): SourceCell {
  if (text === '') return null
  if (/^(TRUE|FALSE)$/i.test(text)) {
    return { v: text.toUpperCase() === 'TRUE' ? 1 : 0, t: CellValueType.BOOLEAN }
  }
  if (/^-?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(text)) {
    const n = Number(text)
    if (Number.isFinite(n)) return { v: n, t: CellValueType.NUMBER }
  }
  return { v: text, t: CellValueType.STRING }
}

interface CopyCache {
  get(id: string):
    | {
        unitId: string
        subUnitId: string
        range: { rows: number[]; cols: number[] }
        copyType: unknown
      }
    | undefined
  getLastCopyId(): string | null
}

function copyCache(runtime: UniverRuntime): CopyCache | undefined {
  // Univer keeps the cache private on its clipboard service singleton.
  return (
    runtime.univer.__getInjector().get(ISheetClipboardService) as unknown as {
      _copyContentCache?: CopyCache
    }
  )._copyContentCache
}

function internalSource(
  cache: CopyCache | undefined,
  copyId: string | null,
): PasteSpecialSource | null {
  const entry = copyId ? cache?.get(copyId) : undefined
  if (!entry || !copyId) return null
  return {
    kind: 'internal',
    unitId: entry.unitId,
    subUnitId: entry.subUnitId,
    rows: entry.range.rows,
    cols: entry.range.cols,
    cut: entry.copyType === COPY_TYPE.CUT,
  }
}

/// The copy the dialog will paste: Univer's cache when the clipboard still
/// carries its copy id, the clipboard text when another app wrote it, else
/// the last in-app copy (the Clipboard API may be unreadable or hold only
/// an image while Univer's cache still has the copy).
export async function readPasteSpecialSource(runtime: UniverRuntime): Promise<PasteSpecialSource> {
  const cache = copyCache(runtime)
  const lastCopy = internalSource(cache, cache?.getLastCopyId() ?? null)
  let html = ''
  let text = ''
  try {
    const items = await navigator.clipboard.read()
    const item = items[0]
    if (item) {
      if (item.types.includes('text/html')) html = await (await item.getType('text/html')).text()
      if (item.types.includes('text/plain')) text = await (await item.getType('text/plain')).text()
    }
  } catch {
    return lastCopy ?? { kind: 'none' }
  }
  const copyId = /data-copy-id="([^\s"]+)"/.exec(html)?.[1] ?? null
  const internal = internalSource(cache, copyId)
  if (internal) return internal
  if (text.trim() !== '') return { kind: 'text', rows: parseClipboardText(text) }
  return lastCopy ?? { kind: 'none' }
}

function readSourceGrid(
  runtime: UniverRuntime,
  source: Extract<PasteSpecialSource, { kind: 'internal' }>,
  workbook: Workbook,
): CellGrid<SourceGridCell> | null {
  const worksheet = workbook.getSheetBySheetId(source.subUnitId)
  if (!worksheet) return null
  const resolveShared = sharedFormulaResolverFor(runtime, source.subUnitId)
  return source.rows.map((row) =>
    source.cols.map((column) => {
      const raw = worksheet.getCellRaw(row, column)
      const shown = worksheet.getCell(row, column)
      const f = raw?.f ?? (raw?.si ? resolveShared(row, column, raw.si) : null) ?? null
      const style = worksheet.getComposedCellStyleByCellData(row, column, raw)
      const cell: SourceCell =
        raw || shown
          ? {
              v: shown?.v ?? raw?.v ?? null,
              t: shown?.t ?? raw?.t ?? null,
              f,
              p: raw?.p ?? null,
              s: style && Object.keys(style).length > 0 ? style : null,
            }
          : null
      return { cell, row, column }
    }),
  )
}

export type PasteSpecialResult =
  { ok: true } | { ok: false; reason: 'no-selection' | 'out-of-bounds' | 'nothing' }

/// Runs the dialog's choice; Univer's own command for plain variants.
export async function applyPasteSpecial(
  runtime: UniverRuntime,
  source: PasteSpecialSource,
  options: PasteSpecialOptions,
): Promise<PasteSpecialResult> {
  if (source.kind === 'none') return { ok: false, reason: 'nothing' }
  if (!needsOwnLayer(options) || (source.kind === 'internal' && source.cut)) {
    const id = UNIVER_DELEGATE[options.type] ?? UNIVER_DELEGATE.all!
    await runtime.univerAPI.executeCommand(id)
    return { ok: true }
  }
  const injector = runtime.univer.__getInjector()
  const fWorkbook = runtime.univerAPI.getActiveWorkbook()
  const fSheet = fWorkbook?.getActiveSheet()
  const selection = fWorkbook?.getActiveRange()
  if (!fWorkbook || !fSheet || !selection) return { ok: false, reason: 'no-selection' }
  const targetSheet: Worksheet = fSheet.getSheet()
  let grid: CellGrid<SourceGridCell> | null
  let linkSheetName: string | null = null
  if (source.kind === 'internal') {
    const sourceWorkbook = injector.get(IUniverInstanceService).getUnit<Workbook>(source.unitId)
    if (!sourceWorkbook) return { ok: false, reason: 'nothing' }
    grid = readSourceGrid(runtime, source, sourceWorkbook)
    const sourceSheet = sourceWorkbook.getSheetBySheetId(source.subUnitId)
    linkSheetName =
      sourceSheet && source.subUnitId !== targetSheet.getSheetId() ? sourceSheet.getName() : null
  } else {
    grid = source.rows.map((row) =>
      row.map((text) => ({ cell: textCell(text), row: null, column: null })),
    )
  }
  if (!grid) return { ok: false, reason: 'nothing' }
  const lexer = injector.get(LexerTreeBuilder)
  const relocate: RelocateFormula = (formula, rowDelta, columnDelta) =>
    lexer
      ? lexer.moveFormulaRefOffset(formula, columnDelta, rowDelta)
      : relocateFormulaA1(formula, rowDelta, columnDelta)
  const resolveTargetShared = sharedFormulaResolverFor(runtime, targetSheet.getSheetId())
  const startRow = selection.getRow()
  const startColumn = selection.getColumn()
  const built = buildPasteGrid(
    grid,
    options,
    {
      startRow,
      startColumn,
      rows: selection.getHeight(),
      columns: selection.getWidth(),
      cellAt: (row, column) => {
        const shown = targetSheet.getCell(row, column)
        const raw = targetSheet.getCellRaw(row, column)
        const f =
          raw?.f ?? (raw?.si ? resolveTargetShared(row, column, raw.si) : null) ?? shown?.f ?? null
        if (!shown && !raw) return null
        return f ? { ...(shown ?? raw), f } : shown
      },
    },
    relocate,
    linkSheetName,
  )
  if (built.rows === 0) return { ok: false, reason: 'nothing' }
  const endRow = startRow + built.rows - 1
  const endColumn = startColumn + built.columns - 1
  const unitId = fWorkbook.getId()
  const subUnitId = targetSheet.getSheetId()
  // Like Univer's paste, grow the sheet instead of refusing the block.
  const rowCount = targetSheet.getRowCount()
  if (endRow >= rowCount) {
    await runtime.univerAPI.executeCommand(InsertRowCommand.id, {
      unitId,
      subUnitId,
      direction: Direction.DOWN,
      range: { startRow: rowCount, endRow, startColumn: 0, endColumn: 0 },
    })
  }
  const columnCount = targetSheet.getColumnCount()
  if (endColumn >= columnCount) {
    await runtime.univerAPI.executeCommand(InsertColCommand.id, {
      unitId,
      subUnitId,
      direction: Direction.RIGHT,
      range: { startRow: 0, endRow: 0, startColumn: columnCount, endColumn },
    })
  }
  if (endRow >= targetSheet.getRowCount() || endColumn >= targetSheet.getColumnCount()) {
    return { ok: false, reason: 'out-of-bounds' }
  }
  const value: Record<number, Record<number, ICellData>> = {}
  built.cells.forEach((line, r) => {
    line.forEach((cell, c) => {
      if (!cell) return
      ;(value[startRow + r] ??= {})[startColumn + c] = cell
    })
  })
  const range = { startRow, startColumn, endRow, endColumn }
  if (Object.keys(value).length > 0) {
    await runtime.univerAPI.executeCommand(SetRangeValuesCommand.id, {
      unitId,
      subUnitId,
      range,
      value,
    })
  }
  injector.get(ICommandService).syncExecuteCommand(SetSelectionsOperation.id, {
    unitId,
    subUnitId,
    type: SelectionMoveType.MOVE_END,
    selections: [{ range, primary: null }],
  })
  return { ok: true }
}

/// Keys recognized after tapping Ctrl when Univer's floating Paste Options
/// popup (`ClipboardPopupMenu`) is visible right after paste.
export const PASTE_POPUP_SHORTCUTS = {
  v: 'values',
  f: 'formulas',
  r: 'formats',
  w: 'col-widths',
  t: 'transpose',
} as const
export type PastePopupShortcutAction =
  (typeof PASTE_POPUP_SHORTCUTS)[keyof typeof PASTE_POPUP_SHORTCUTS]

const OPTIONAL_PASTE_COMMAND_ID = 'sheet.command.optional-paste'
const OPTIONAL_PASTE_TYPES: Readonly<
  Record<Exclude<PastePopupShortcutAction, 'transpose'>, string>
> = {
  values: 'SPECIAL_PASTE_VALUE',
  formulas: 'SPECIAL_PASTE_FORMULA',
  formats: 'SPECIAL_PASTE_FORMAT',
  'col-widths': 'SPECIAL_PASTE_COL_WIDTH',
}

interface ClipboardPopupServiceLike {
  getPasteMenuVisible?: () => boolean
  setShowMenu?: (show: boolean) => void
  showMenu$?: {
    subscribe: (observer: (visible: boolean) => void) => { unsubscribe: () => void }
  }
}

export interface PastePopupShortcutsOptions {
  /// Event target receiving keyboard/pointer events (defaults to `window`).
  readonly eventTarget?: EventTarget
  /// Root node queried for Univer's floating ClipboardPopupMenu trigger (defaults to `document`).
  readonly root?: ParentNode
  /// Custom handler for Transpose (`T`); defaults to undoing the paste and applying Transpose.
  readonly onTranspose?: () => Promise<void>
}

function findPastePopupTrigger(root: ParentNode | null): HTMLElement | null {
  if (!root) return null
  const icon = root.querySelector('.univerjs-icon-paste-special-double-icon')
  if (!icon) return null
  const trigger =
    icon.closest<HTMLElement>('button, [role="button"], [aria-haspopup], .univer-flex') ??
    icon.parentElement
  return trigger instanceof HTMLElement ? trigger : null
}

function isEditableFormTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false
  const tag = target.tagName
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return true
  if (target.isContentEditable && !target.closest('[data-u-comp="editor"]')) return true
  return false
}

/**
 * Installs Excel-style `(Ctrl)` Paste Options popup keyboard shortcuts:
 * when Univer's floating `ClipboardPopupMenu` is visible right after paste,
 * tapping `Ctrl` focuses/opens the popup and pressing `V` (Values),
 * `F` (Formulas), `R` (Formats), `W` (Col Widths), or `T` (Transpose)
 * executes that paste variant immediately.
 *
 * Returns a disposer that removes all listeners and subscriptions.
 */
export function installPastePopupShortcuts(
  runtime: UniverRuntime,
  options: PastePopupShortcutsOptions = {},
): () => void {
  const eventTarget = options.eventTarget ?? (typeof window !== 'undefined' ? window : null)
  const root = options.root ?? (typeof document !== 'undefined' ? document : null)
  if (!eventTarget) return () => {}

  let clipboardService: ClipboardPopupServiceLike | null = null
  try {
    clipboardService = runtime.univer
      .__getInjector()
      .get(ISheetClipboardService) as unknown as ClipboardPopupServiceLike
  } catch {
    clipboardService = null
  }

  let ctrlTapPending = false
  let armed = false

  const isMenuVisible = (): boolean => {
    if (clipboardService?.getPasteMenuVisible) {
      return clipboardService.getPasteMenuVisible()
    }
    const trigger = findPastePopupTrigger(root)
    return trigger !== null && trigger.isConnected
  }

  const focusAndOpenPopup = (): void => {
    const trigger = findPastePopupTrigger(root)
    if (!trigger) return
    if (trigger.tabIndex < 0) trigger.tabIndex = 0
    trigger.focus()
    if (trigger.getAttribute('aria-expanded') !== 'true') {
      trigger.click()
    }
  }

  const executeAction = (action: PastePopupShortcutAction): void => {
    if (action === 'transpose') {
      void (async () => {
        if (options.onTranspose) {
          await options.onTranspose()
        } else {
          const source = await readPasteSpecialSource(runtime)
          await runtime.univerAPI.executeCommand('univer.command.undo')
          await applyPasteSpecial(runtime, source, {
            type: 'all',
            operation: 'none',
            skipBlanks: false,
            transpose: true,
            link: false,
          })
        }
        clipboardService?.setShowMenu?.(false)
      })()
      return
    }
    void runtime.univerAPI
      .executeCommand(OPTIONAL_PASTE_COMMAND_ID, { type: OPTIONAL_PASTE_TYPES[action] })
      .then(() => {
        clipboardService?.setShowMenu?.(false)
      })
  }

  const onKeyDown = (rawEvent: Event): void => {
    const event = rawEvent as KeyboardEvent
    if (event.key === 'Control') {
      if (
        !event.repeat &&
        !event.altKey &&
        !event.shiftKey &&
        !event.metaKey &&
        !isEditableFormTarget(event.target) &&
        isMenuVisible()
      ) {
        ctrlTapPending = true
      } else {
        ctrlTapPending = false
      }
      return
    }

    // Any key pressed while Control is held cancels a standalone Ctrl tap.
    ctrlTapPending = false

    if (!armed) return

    if (event.key === 'Escape') {
      armed = false
      event.preventDefault()
      clipboardService?.setShowMenu?.(false)
      return
    }

    if (event.ctrlKey || event.metaKey || event.altKey) {
      armed = false
      return
    }

    const key = event.key.toLowerCase()
    if (!(key in PASTE_POPUP_SHORTCUTS)) {
      armed = false
      return
    }

    if (!isMenuVisible()) {
      armed = false
      return
    }

    const action = PASTE_POPUP_SHORTCUTS[key as keyof typeof PASTE_POPUP_SHORTCUTS]
    armed = false
    event.preventDefault()
    event.stopPropagation()
    executeAction(action)
  }

  const onKeyUp = (rawEvent: Event): void => {
    const event = rawEvent as KeyboardEvent
    if (event.key !== 'Control') return
    if (!ctrlTapPending) return
    ctrlTapPending = false
    if (!isMenuVisible()) return
    armed = true
    event.preventDefault()
    focusAndOpenPopup()
  }

  const onPointerDown = (): void => {
    ctrlTapPending = false
    armed = false
  }

  const subscription = clipboardService?.showMenu$?.subscribe((visible) => {
    if (!visible) {
      ctrlTapPending = false
      armed = false
    }
  })

  eventTarget.addEventListener('keydown', onKeyDown, true)
  eventTarget.addEventListener('keyup', onKeyUp, true)
  eventTarget.addEventListener('pointerdown', onPointerDown, true)

  return () => {
    eventTarget.removeEventListener('keydown', onKeyDown, true)
    eventTarget.removeEventListener('keyup', onKeyUp, true)
    eventTarget.removeEventListener('pointerdown', onPointerDown, true)
    subscription?.unsubscribe()
  }
}
