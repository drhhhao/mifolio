import { useState } from 'react'
import type { RangeBounds } from '@genoffice/xlsx-gateway/domain/cell-address'

import { useI18n } from './i18n/locale'
import type { GoToNameEntry } from './goto'
import { useModalDialog } from './modal-dialog'
import './GoToDialog.css'

/// Excel's Go To (Ctrl+G / Cmd+G) dialog with built-in Go To Special mode:
/// Blanks, Constants (Numbers/Text/Logicals/Errors), Formulas (Numbers/Text/
/// Logicals/Errors), Comments/Notes, Visible cells only, Current region,
/// Last cell, Conditional formats, and Data validation.

export type GoToSpecialKind =
  | 'comments'
  | 'constants'
  | 'formulas'
  | 'blanks'
  | 'currentRegion'
  | 'lastCell'
  | 'visibleCells'
  | 'conditionalFormats'
  | 'dataValidation'

export interface GoToSpecialValueTypes {
  readonly numbers: boolean
  readonly text: boolean
  readonly logicals: boolean
  readonly errors: boolean
}

export interface GoToSpecialCriteria {
  readonly kind: GoToSpecialKind
  readonly valueTypes?: GoToSpecialValueTypes
}

export interface SpecialCellInfo {
  readonly value: string | number | boolean | null | undefined
  readonly formula?: string | null
  readonly hasComment?: boolean
  readonly hasConditionalFormat?: boolean
  readonly hasDataValidation?: boolean
  readonly hasStyle?: boolean
}

export interface SpecialSheetSnapshot {
  readonly rowCount: number
  readonly colCount: number
  readonly activeCell: { readonly row: number; readonly col: number }
  /// Active selection bounds; single-cell selections search the whole used sheet.
  readonly selection?: RangeBounds | null
  readonly hiddenRows?: ReadonlySet<number>
  readonly hiddenCols?: ReadonlySet<number>
  readonly getCell: (row: number, col: number) => SpecialCellInfo | null | undefined
}

const EXCEL_ERROR_LITERALS = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#UNKNOWN!',
])

export function isExcelErrorValue(value: unknown): boolean {
  return typeof value === 'string' && EXCEL_ERROR_LITERALS.has(value.toUpperCase())
}

function cellHasContent(cell: SpecialCellInfo | null | undefined): boolean {
  if (!cell) return false
  if (cell.formula && cell.formula.trim() !== '') return true
  return cell.value !== null && cell.value !== undefined && cell.value !== ''
}

function matchesValueTypes(value: SpecialCellInfo['value'], types: GoToSpecialValueTypes): boolean {
  if (value === null || value === undefined || value === '') return false
  if (typeof value === 'boolean') return types.logicals
  if (typeof value === 'number') return Number.isFinite(value) ? types.numbers : types.errors
  if (typeof value === 'string') {
    return isExcelErrorValue(value) ? types.errors : types.text
  }
  return false
}

/// Coalesces an arbitrary set of `(row, col)` coordinates into compact,
/// non-overlapping horizontal/rectangular `RangeBounds` blocks.
export function coalesceCellRanges(cells: readonly { row: number; col: number }[]): RangeBounds[] {
  if (cells.length === 0) return []
  const byRow = new Map<number, number[]>()
  for (const { row, col } of cells) {
    let cols = byRow.get(row)
    if (!cols) {
      cols = []
      byRow.set(row, cols)
    }
    cols.push(col)
  }

  // First merge contiguous columns within each row into horizontal runs.
  const runs: RangeBounds[] = []
  const sortedRows = [...byRow.keys()].sort((a, b) => a - b)
  for (const row of sortedRows) {
    const cols = [...new Set(byRow.get(row)!)].sort((a, b) => a - b)
    let startCol = cols[0]!
    let prevCol = cols[0]!
    for (let i = 1; i < cols.length; i += 1) {
      const col = cols[i]!
      if (col === prevCol + 1) {
        prevCol = col
      } else {
        runs.push({ startRow: row, endRow: row, startColumn: startCol, endColumn: prevCol })
        startCol = col
        prevCol = col
      }
    }
    runs.push({ startRow: row, endRow: row, startColumn: startCol, endColumn: prevCol })
  }

  // Next merge vertically adjacent runs with identical column spans.
  const merged: RangeBounds[] = []
  const activeBySpan = new Map<string, RangeBounds>()
  for (const run of runs) {
    const key = `${run.startColumn}:${run.endColumn}`
    const existing = activeBySpan.get(key)
    if (existing && existing.endRow + 1 === run.startRow) {
      const extended: RangeBounds = { ...existing, endRow: run.endRow }
      activeBySpan.set(key, extended)
      const idx = merged.indexOf(existing)
      if (idx !== -1) merged[idx] = extended
    } else {
      merged.push(run)
      activeBySpan.set(key, run)
    }
  }
  return merged
}

function usedBounds(snapshot: SpecialSheetSnapshot): RangeBounds | null {
  let maxRow = -1
  let maxCol = -1
  for (let r = 0; r < snapshot.rowCount; r += 1) {
    for (let c = 0; c < snapshot.colCount; c += 1) {
      const cell = snapshot.getCell(r, c)
      if (
        cellHasContent(cell) ||
        cell?.hasComment ||
        cell?.hasConditionalFormat ||
        cell?.hasDataValidation ||
        cell?.hasStyle
      ) {
        if (r > maxRow) maxRow = r
        if (c > maxCol) maxCol = c
      }
    }
  }
  if (maxRow < 0 || maxCol < 0) return null
  return { startRow: 0, endRow: maxRow, startColumn: 0, endColumn: maxCol }
}

function searchScope(snapshot: SpecialSheetSnapshot): RangeBounds | null {
  const sel = snapshot.selection
  if (sel && (sel.startRow !== sel.endRow || sel.startColumn !== sel.endColumn)) {
    return sel
  }
  return usedBounds(snapshot)
}

/// Excel Current Region: minimal bounding rectangle containing `activeCell` and
/// every 8-connected non-empty cell around it, expanding until bordered on all
/// four sides by empty rows/columns (or sheet edges).
function computeCurrentRegion(snapshot: SpecialSheetSnapshot): RangeBounds {
  const { row, col } = snapshot.activeCell
  let top = row
  let bottom = row
  let left = col
  let right = col

  const hasAny = (r: number, c: number): boolean =>
    r >= 0 &&
    r < snapshot.rowCount &&
    c >= 0 &&
    c < snapshot.colCount &&
    cellHasContent(snapshot.getCell(r, c))

  // Also check 8-neighbors of active cell when active cell itself is blank.
  let expanded = true
  while (expanded) {
    expanded = false
    // Expand top
    if (top > 0) {
      for (let c = Math.max(0, left - 1); c <= Math.min(snapshot.colCount - 1, right + 1); c += 1) {
        if (hasAny(top - 1, c)) {
          top -= 1
          expanded = true
          break
        }
      }
    }
    // Expand bottom
    if (bottom < snapshot.rowCount - 1) {
      for (let c = Math.max(0, left - 1); c <= Math.min(snapshot.colCount - 1, right + 1); c += 1) {
        if (hasAny(bottom + 1, c)) {
          bottom += 1
          expanded = true
          break
        }
      }
    }
    // Expand left
    if (left > 0) {
      for (let r = Math.max(0, top - 1); r <= Math.min(snapshot.rowCount - 1, bottom + 1); r += 1) {
        if (hasAny(r, left - 1)) {
          left -= 1
          expanded = true
          break
        }
      }
    }
    // Expand right
    if (right < snapshot.colCount - 1) {
      for (let r = Math.max(0, top - 1); r <= Math.min(snapshot.rowCount - 1, bottom + 1); r += 1) {
        if (hasAny(r, right + 1)) {
          right += 1
          expanded = true
          break
        }
      }
    }
  }

  return { startRow: top, endRow: bottom, startColumn: left, endColumn: right }
}

/// Evaluates an Excel Go To Special selection criteria against a sheet snapshot
/// and returns compact `RangeBounds[]` ready for multi-range selection.
export function evaluateGoToSpecial(
  snapshot: SpecialSheetSnapshot,
  criteria: GoToSpecialCriteria,
): RangeBounds[] {
  const valueTypes: GoToSpecialValueTypes = criteria.valueTypes ?? {
    numbers: true,
    text: true,
    logicals: true,
    errors: true,
  }

  if (criteria.kind === 'currentRegion') {
    return [computeCurrentRegion(snapshot)]
  }

  if (criteria.kind === 'lastCell') {
    const used = usedBounds(snapshot)
    if (!used) {
      return [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }]
    }
    return [
      {
        startRow: used.endRow,
        endRow: used.endRow,
        startColumn: used.endColumn,
        endColumn: used.endColumn,
      },
    ]
  }

  const scope = searchScope(snapshot)
  if (!scope) return []

  const hiddenRows = snapshot.hiddenRows ?? new Set<number>()
  const hiddenCols = snapshot.hiddenCols ?? new Set<number>()
  const matched: { row: number; col: number }[] = []

  for (let r = scope.startRow; r <= scope.endRow; r += 1) {
    for (let c = scope.startColumn; c <= scope.endColumn; c += 1) {
      const cell = snapshot.getCell(r, c)
      switch (criteria.kind) {
        case 'blanks':
          if (!cellHasContent(cell)) matched.push({ row: r, col: c })
          break
        case 'constants':
          if (cell && !cell.formula && matchesValueTypes(cell.value, valueTypes)) {
            matched.push({ row: r, col: c })
          }
          break
        case 'formulas':
          if (cell?.formula && matchesValueTypes(cell.value, valueTypes)) {
            matched.push({ row: r, col: c })
          }
          break
        case 'comments':
          if (cell?.hasComment) matched.push({ row: r, col: c })
          break
        case 'visibleCells':
          if (!hiddenRows.has(r) && !hiddenCols.has(c)) matched.push({ row: r, col: c })
          break
        case 'conditionalFormats':
          if (cell?.hasConditionalFormat) matched.push({ row: r, col: c })
          break
        case 'dataValidation':
          if (cell?.hasDataValidation) matched.push({ row: r, col: c })
          break
      }
    }
  }

  return coalesceCellRanges(matched)
}

const DEFAULT_VALUE_TYPES: GoToSpecialValueTypes = {
  numbers: true,
  text: true,
  logicals: true,
  errors: true,
}

export function GoToDialog({
  names,
  onGo,
  onGoToSpecial,
  onClose,
}: {
  readonly names: readonly GoToNameEntry[]
  /// Returns an error message, or null on success.
  readonly onGo: (ref: string) => string | null
  /// Optional Go To Special callback; returns an error message or null on success.
  readonly onGoToSpecial?: (criteria: GoToSpecialCriteria) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [mode, setMode] = useState<'goto' | 'special'>('goto')
  const [reference, setReference] = useState('')
  const [error, setError] = useState<string | null>(null)

  const [specialKind, setSpecialKind] = useState<GoToSpecialKind>('blanks')
  const [valueTypes, setValueTypes] = useState<GoToSpecialValueTypes>(DEFAULT_VALUE_TYPES)

  const go = (ref: string): void => {
    const failure = onGo(ref)
    setError(failure)
    if (failure === null) onClose()
  }

  const applySpecial = (): void => {
    if (!onGoToSpecial) {
      setError('No matching cells found.')
      return
    }
    const criteria: GoToSpecialCriteria =
      specialKind === 'constants' || specialKind === 'formulas'
        ? { kind: specialKind, valueTypes }
        : { kind: specialKind }
    const failure = onGoToSpecial(criteria)
    setError(failure)
    if (failure === null) onClose()
  }

  const toggleType = (key: keyof GoToSpecialValueTypes): void => {
    setValueTypes((prev) => ({ ...prev, [key]: !prev[key] }))
  }

  const modal = useModalDialog(onClose)
  const subChecksEnabled = specialKind === 'constants' || specialKind === 'formulas'

  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog"
        role="dialog"
        {...modal}
        aria-label={mode === 'special' ? 'Go To Special' : t('dlgGoToTitle')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{mode === 'special' ? 'Go To Special' : t('dlgGoToTitle')}</header>

        {mode === 'goto' ? (
          <>
            <section className="dialog-body">
              <div className="dialog-grid">
                <label className="dialog-span">
                  {t('dlgGoToRef')}
                  <input
                    autoFocus
                    value={reference}
                    placeholder={t('dlgGoToRefPlaceholder')}
                    onChange={(event) => setReference(event.target.value)}
                    onKeyDown={(event) => {
                      if (event.key === 'Enter' && reference.trim() !== '') go(reference)
                    }}
                  />
                </label>
              </div>
              {names.length > 0 && (
                <ul className="goto-name-list">
                  {names.map((entry) => (
                    <li key={entry.name}>
                      <button
                        type="button"
                        data-tip={t('dlgGoToNameHint', { ref: entry.ref })}
                        onClick={() => setReference(entry.name)}
                        onDoubleClick={() => go(entry.name)}
                      >
                        <strong>{entry.name}</strong>
                        <span>{entry.ref}</span>
                      </button>
                    </li>
                  ))}
                </ul>
              )}
              <p className="dialog-note">{t('dlgGoToNote')}</p>
              {error && (
                <p className="dialog-note dialog-error" role="alert">
                  {error}
                </p>
              )}
            </section>
            <div className="dialog-actions goto-footer-split">
              <button
                type="button"
                className="secondary"
                onClick={() => {
                  setError(null)
                  setMode('special')
                }}
              >
                Special…
              </button>
              <div className="goto-footer-right">
                <button type="button" className="secondary" onClick={onClose}>
                  {t('dlgCancel')}
                </button>
                <button
                  type="button"
                  className="primary-action"
                  disabled={reference.trim() === ''}
                  onClick={() => go(reference)}
                >
                  {t('dlgGoToGo')}
                </button>
              </div>
            </div>
          </>
        ) : (
          <>
            <section className="dialog-body">
              <div
                className="goto-special-grid"
                role="radiogroup"
                aria-label="Select special cells"
              >
                <div>
                  <label className="goto-special-option">
                    <input
                      type="radio"
                      name="goto-special"
                      checked={specialKind === 'comments'}
                      onChange={() => setSpecialKind('comments')}
                    />
                    Comments / Notes
                  </label>
                  <label className="goto-special-option">
                    <input
                      type="radio"
                      name="goto-special"
                      checked={specialKind === 'constants'}
                      onChange={() => setSpecialKind('constants')}
                    />
                    Constants
                  </label>
                  <label className="goto-special-option">
                    <input
                      type="radio"
                      name="goto-special"
                      checked={specialKind === 'formulas'}
                      onChange={() => setSpecialKind('formulas')}
                    />
                    Formulas
                  </label>
                  <div
                    className={`goto-special-subchecks ${subChecksEnabled ? '' : 'disabled'}`}
                    aria-label="Value subtypes"
                  >
                    <label className="dialog-check">
                      <input
                        type="checkbox"
                        disabled={!subChecksEnabled}
                        checked={valueTypes.numbers}
                        onChange={() => toggleType('numbers')}
                      />
                      Numbers
                    </label>
                    <label className="dialog-check">
                      <input
                        type="checkbox"
                        disabled={!subChecksEnabled}
                        checked={valueTypes.text}
                        onChange={() => toggleType('text')}
                      />
                      Text
                    </label>
                    <label className="dialog-check">
                      <input
                        type="checkbox"
                        disabled={!subChecksEnabled}
                        checked={valueTypes.logicals}
                        onChange={() => toggleType('logicals')}
                      />
                      Logicals
                    </label>
                    <label className="dialog-check">
                      <input
                        type="checkbox"
                        disabled={!subChecksEnabled}
                        checked={valueTypes.errors}
                        onChange={() => toggleType('errors')}
                      />
                      Errors
                    </label>
                  </div>
                  <label className="goto-special-option" style={{ marginTop: 6 }}>
                    <input
                      type="radio"
                      name="goto-special"
                      checked={specialKind === 'blanks'}
                      onChange={() => setSpecialKind('blanks')}
                    />
                    Blanks
                  </label>
                </div>

                <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                  <label className="goto-special-option">
                    <input
                      type="radio"
                      name="goto-special"
                      checked={specialKind === 'currentRegion'}
                      onChange={() => setSpecialKind('currentRegion')}
                    />
                    Current region
                  </label>
                  <label className="goto-special-option">
                    <input
                      type="radio"
                      name="goto-special"
                      checked={specialKind === 'lastCell'}
                      onChange={() => setSpecialKind('lastCell')}
                    />
                    Last cell
                  </label>
                  <label className="goto-special-option">
                    <input
                      type="radio"
                      name="goto-special"
                      checked={specialKind === 'visibleCells'}
                      onChange={() => setSpecialKind('visibleCells')}
                    />
                    Visible cells only
                  </label>
                  <label className="goto-special-option">
                    <input
                      type="radio"
                      name="goto-special"
                      checked={specialKind === 'conditionalFormats'}
                      onChange={() => setSpecialKind('conditionalFormats')}
                    />
                    Conditional formats
                  </label>
                  <label className="goto-special-option">
                    <input
                      type="radio"
                      name="goto-special"
                      checked={specialKind === 'dataValidation'}
                      onChange={() => setSpecialKind('dataValidation')}
                    />
                    Data validation
                  </label>
                </div>
              </div>
              {error && (
                <p className="dialog-note dialog-error" role="alert">
                  {error}
                </p>
              )}
            </section>
            <div className="dialog-actions goto-footer-split">
              <button
                type="button"
                className="secondary"
                onClick={() => {
                  setError(null)
                  setMode('goto')
                }}
              >
                ← Go To
              </button>
              <div className="goto-footer-right">
                <button type="button" className="secondary" onClick={onClose}>
                  {t('dlgCancel')}
                </button>
                <button type="button" className="primary-action" onClick={applySpecial}>
                  {t('dlgOk')}
                </button>
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  )
}
