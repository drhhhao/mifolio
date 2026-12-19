/**
 * Excel-style Find & Replace: glue between the app's own dialog and Univer's
 * find-replace service, plus format-aware search/replace and Ctrl+A multi-range
 * selection helpers.
 *
 * The stock Univer dialog is a 350px panel without a results list, input
 * history or an Excel-shaped layout. The app replaces the VIEW only: sessions,
 * matching, navigation and replace stay on IFindReplaceService (including the
 * lazy-workbook provider bridge); the stock dialog stays mounted for its
 * session lifecycle but is hidden by a styles.css rule keyed on its
 * `data-u-comp="find-replace-dialog"` marker. The service exposes no way to
 * leave replace mode or to enumerate matches, so `hideReplace` and
 * `getSessionMatches` reach documented-shape internals with fail-soft guards
 * (pinned Univer 0.25.1).
 */
import {
  FindBy,
  FindDirection,
  FindScope,
  type IFindMatch,
  type IFindReplaceService,
  type IFindReplaceState,
} from '@univerjs/find-replace'
import {
  BooleanNumber,
  type IRange,
  type IStyleData,
  type Nullable,
  type Workbook,
} from '@univerjs/core'
import { formatAddress, type RangeBounds } from '@genoffice/xlsx-gateway/domain/cell-address'
import { scalarToText } from './lazy-find'
import { normalizeHexColor } from './selection-format'

interface FindReplaceServiceInternals {
  _state?: { changeState(update: { replaceRevealed: boolean }): void }
  _toggleRevealReplace?: (revealed: boolean) => void
  _model?: Nullable<{ _matches?: IFindMatch[] }>
}

/**
 * Leave replace mode (the service only exposes one-way `revealReplace`).
 * `replaceRevealed` is not a research trigger, so the session and its matches
 * survive the switch. The context flag flips before the state emission so a
 * synchronous subscriber never observes the panel in replace mode with the
 * flag already cleared, or the reverse.
 */
export function hideReplace(service: IFindReplaceService): void {
  const internals = service as unknown as FindReplaceServiceInternals
  internals._toggleRevealReplace?.(false)
  internals._state?.changeState({ replaceRevealed: false })
}

/**
 * True while the Find what box holds text the session has not searched yet.
 * Replace / Replace All act on the searched string, so they must wait (or
 * search first) rather than rewrite the previous query's matches.
 */
export function hasUncommittedQuery(
  state: Pick<IFindReplaceState, 'findString' | 'inputtingFindString'>,
): boolean {
  return state.inputtingFindString !== state.findString
}

/**
 * The current session's composite match list — the same array the service's
 * `matchesCount` counts. Empty when no session is live or the internal shape
 * moved.
 */
export function getSessionMatches(service: IFindReplaceService): IFindMatch[] {
  const internals = service as unknown as FindReplaceServiceInternals
  const matches = internals._model?._matches
  return Array.isArray(matches) ? matches : []
}

/** One row of the Find All results table. */
export interface FindAllRow {
  readonly sheetId: string
  readonly sheetName: string
  readonly address: string
  readonly content: string
  readonly bounds: RangeBounds
}

/** Format filter/patch criteria for Find by Format & Replace with Format. */
export interface CellFormatFilter {
  readonly bold?: boolean | null
  readonly italic?: boolean | null
  readonly fontColor?: string | null
  readonly fillColor?: string | null
  readonly numberFormat?: string | null
}

export const EMPTY_FORMAT_FILTER: CellFormatFilter = {}

export function hasFormatFilter(filter: CellFormatFilter | null | undefined): boolean {
  if (!filter) return false
  return (
    filter.bold != null ||
    filter.italic != null ||
    Boolean(filter.fontColor && filter.fontColor.trim() !== '') ||
    Boolean(filter.fillColor && filter.fillColor.trim() !== '') ||
    Boolean(filter.numberFormat && filter.numberFormat.trim() !== '')
  )
}

export function describeFormatFilter(filter: CellFormatFilter | null | undefined): string {
  if (!filter || !hasFormatFilter(filter)) return 'No Format Set'
  const parts: string[] = []
  if (filter.bold === true) parts.push('Bold')
  else if (filter.bold === false) parts.push('Not Bold')
  if (filter.italic === true) parts.push('Italic')
  else if (filter.italic === false) parts.push('Not Italic')
  if (filter.fontColor) parts.push(`Font ${filter.fontColor.toUpperCase()}`)
  if (filter.fillColor) parts.push(`Fill ${filter.fillColor.toUpperCase()}`)
  if (filter.numberFormat) parts.push(`Fmt ${filter.numberFormat}`)
  return parts.join(', ')
}

/// Checks whether a cell's resolved Univer style satisfies all active criteria
/// in `filter`.
export function cellMatchesFormat(
  style: IStyleData | null | undefined,
  filter: CellFormatFilter,
): boolean {
  if (!hasFormatFilter(filter)) return true
  const s = style ?? {}
  if (filter.bold != null) {
    const isBold = s.bl === BooleanNumber.TRUE
    if (isBold !== filter.bold) return false
  }
  if (filter.italic != null) {
    const isItalic = s.it === BooleanNumber.TRUE
    if (isItalic !== filter.italic) return false
  }
  if (filter.fontColor && filter.fontColor.trim() !== '') {
    const want = normalizeHexColor(filter.fontColor)
    const got = normalizeHexColor(s.cl?.rgb ?? null)
    if (!want || got !== want) return false
  }
  if (filter.fillColor && filter.fillColor.trim() !== '') {
    const want = normalizeHexColor(filter.fillColor)
    const got = normalizeHexColor(s.bg?.rgb ?? null)
    if (!want || got !== want) return false
  }
  if (filter.numberFormat && filter.numberFormat.trim() !== '') {
    const want = filter.numberFormat.trim()
    const got = (s.n?.pattern ?? 'General').trim()
    if (got !== want) return false
  }
  return true
}

/// Produces the style patch object to merge onto a cell for Replace with Format.
export function buildFormatReplacePatch(replacement: CellFormatFilter): IStyleData {
  const patch: IStyleData = {}
  if (replacement.bold != null) {
    patch.bl = replacement.bold ? BooleanNumber.TRUE : BooleanNumber.FALSE
  }
  if (replacement.italic != null) {
    patch.it = replacement.italic ? BooleanNumber.TRUE : BooleanNumber.FALSE
  }
  if (replacement.fontColor && replacement.fontColor.trim() !== '') {
    patch.cl = { rgb: replacement.fontColor.trim() }
  }
  if (replacement.fillColor && replacement.fillColor.trim() !== '') {
    patch.bg = { rgb: replacement.fillColor.trim() }
  }
  if (replacement.numberFormat && replacement.numberFormat.trim() !== '') {
    patch.n = { pattern: replacement.numberFormat.trim() }
  }
  return patch
}

export interface FormatSearchOptions {
  readonly query: string
  readonly format: CellFormatFilter
  readonly scope: FindScope
  readonly direction: FindDirection
  readonly findBy: FindBy
  readonly caseSensitive: boolean
  readonly matchesTheWholeCell: boolean
  readonly limit?: number
}

function resolveCellStyle(
  workbook: Workbook,
  rawStyle: Nullable<string | IStyleData>,
): IStyleData | null {
  if (!rawStyle) return null
  if (typeof rawStyle === 'string') {
    return workbook.getStyles?.()?.get(rawStyle) ?? null
  }
  return rawStyle
}

function textMatchesQuery(
  haystack: string,
  query: string,
  caseSensitive: boolean,
  wholeCell: boolean,
): boolean {
  if (query === '') return true
  const a = caseSensitive ? haystack : haystack.toLowerCase()
  const b = caseSensitive ? query : query.toLowerCase()
  return wholeCell ? a === b : a.includes(b)
}

/// Scans the active sheet (or all sheets when `scope === FindScope.UNIT`) for
/// cells matching `options.format` and optional `options.query`. Supports
/// format-only searches when `options.query === ''`.
export function findCellsMatchingFormat(
  workbook: Workbook,
  options: FormatSearchOptions,
): { rows: FindAllRow[]; total: number } {
  const limit = options.limit ?? 500
  const sheets =
    options.scope === FindScope.UNIT
      ? (workbook.getSheets?.() ?? [])
      : [workbook.getActiveSheet?.()].filter((s): s is NonNullable<typeof s> => Boolean(s))

  const rows: FindAllRow[] = []
  let total = 0

  for (const sheet of sheets) {
    const sheetId = sheet.getSheetId()
    const sheetName = sheet.getName()
    const matrix = sheet.getCellMatrix?.()
    if (!matrix) continue

    const coords: { row: number; col: number }[] = []
    matrix.forValue((row: number, col: number) => {
      coords.push({ row, col })
    })

    coords.sort((a, b) =>
      options.direction === FindDirection.COLUMN
        ? a.col - b.col || a.row - b.row
        : a.row - b.row || a.col - b.col,
    )

    for (const { row, col } of coords) {
      const cell = sheet.getCellRaw(row, col)
      if (!cell) continue
      const style = resolveCellStyle(workbook, cell.s)
      if (!cellMatchesFormat(style, options.format)) continue

      const valueText = scalarToText(cell.v ?? null) ?? ''
      const formulaText = cell.f ?? ''
      const targetText =
        options.findBy === FindBy.FORMULA ? formulaText || valueText : valueText || formulaText
      if (
        !textMatchesQuery(
          targetText,
          options.query,
          options.caseSensitive,
          options.matchesTheWholeCell,
        )
      ) {
        continue
      }

      total += 1
      if (rows.length >= limit) continue
      rows.push({
        sheetId,
        sheetName,
        address: formatAddress(row, col),
        content: valueText || formulaText,
        bounds: { startRow: row, startColumn: col, endRow: row, endColumn: col },
      })
    }
  }

  return { rows, total }
}

/// Groups Find All rows by sheetId into arrays of `RangeBounds` for `Ctrl+A`
/// simultaneous non-contiguous multi-range selection.
export function groupFindRowsBySheet(rows: readonly FindAllRow[]): Map<string, RangeBounds[]> {
  const bySheet = new Map<string, RangeBounds[]>()
  for (const row of rows) {
    let list = bySheet.get(row.sheetId)
    if (!list) {
      list = []
      bySheet.set(row.sheetId, list)
    }
    list.push(row.bounds)
  }
  return bySheet
}

/** Cell-match shape the sheets provider (and the lazy bridge) produces. */
interface SheetCellMatchLike {
  unitId: string
  range?: { subUnitId?: string; range?: IRange }
  /** Lazy out-of-window hits carry their display text along. */
  matchedText?: string | null
}

const asCellMatch = (match: IFindMatch): SheetCellMatchLike =>
  match as unknown as SheetCellMatchLike

function cellContent(workbook: Workbook, sheetId: string, row: number, column: number): string {
  const worksheet = workbook.getSheetBySheetId(sheetId)
  const cell = worksheet?.getCellRaw(row, column)
  if (!cell) return ''
  const value = scalarToText(cell.v ?? null)
  return value ?? cell.f ?? ''
}

/**
 * Shapes session matches into display rows. Matches from other units or with
 * an unexpected shape are skipped; `total` still counts every kept row so the
 * table can say how many the `limit` hid.
 */
export function buildFindAllRows(
  matches: readonly IFindMatch[],
  workbook: Workbook,
  limit: number,
): { rows: FindAllRow[]; total: number } {
  const unitId = workbook.getUnitId()
  const rows: FindAllRow[] = []
  let total = 0
  for (const match of matches) {
    const cell = asCellMatch(match)
    const subUnitId = cell.range?.subUnitId
    const range = cell.range?.range
    if (cell.unitId !== unitId || !subUnitId || !range) continue
    total += 1
    if (rows.length >= limit) continue
    const sheetName = workbook.getSheetBySheetId(subUnitId)?.getName() ?? ''
    rows.push({
      sheetId: subUnitId,
      sheetName,
      address: formatAddress(range.startRow, range.startColumn),
      content:
        cell.matchedText ?? cellContent(workbook, subUnitId, range.startRow, range.startColumn),
      bounds: {
        startRow: range.startRow,
        startColumn: range.startColumn,
        endRow: range.endRow,
        endColumn: range.endColumn,
      },
    })
  }
  return { rows, total }
}

export const FIND_HISTORY_KEY = 'genoffice.sheets.findHistory'
export const REPLACE_HISTORY_KEY = 'genoffice.sheets.replaceHistory'
export const HISTORY_LIMIT = 10

type StorageLike = Pick<Storage, 'getItem' | 'setItem'>

/** Recent inputs, newest first. Malformed or unavailable storage reads as empty. */
export function loadHistory(storage: StorageLike | undefined, key: string): string[] {
  try {
    const raw = storage?.getItem(key)
    if (!raw) return []
    const parsed: unknown = JSON.parse(raw)
    if (!Array.isArray(parsed)) return []
    return parsed
      .filter((entry): entry is string => typeof entry === 'string')
      .slice(0, HISTORY_LIMIT)
  } catch {
    return []
  }
}

/** Prepends a committed input, deduplicated, capped; returns the new list. */
export function pushHistory(
  storage: StorageLike | undefined,
  key: string,
  value: string,
): string[] {
  const trimmed = value.trim()
  const current = loadHistory(storage, key)
  if (trimmed === '') return current
  const next = [trimmed, ...current.filter((entry) => entry !== trimmed)].slice(0, HISTORY_LIMIT)
  try {
    storage?.setItem(key, JSON.stringify(next))
  } catch {
    // quota/private-mode failures just lose history persistence
  }
  return next
}
