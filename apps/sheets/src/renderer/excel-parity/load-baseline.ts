/**
 * Keeps Excel's cached results where only the engine disagrees with them.
 *
 * Before the first edit a file formula has one correct value: the one Excel
 * stored. When the recalculation on open produces something else, that is an
 * engine difference, so the cell keeps showing the file's value and a save
 * leaves its cache alone, until an edit makes the engine produce a new result.
 * Formulas that depend on the clock or on chance are expected to differ.
 */
import { CellValueType, ICommandService, ObjectMatrix, type ICellData } from '@univerjs/core'
import { SetRangeValuesMutation, type ISetRangeValuesMutationParams } from '@univerjs/sheets'

import type { LazyWorkbookState, UniverRuntime } from '../univer-state'

type Scalar = string | number | boolean

const baselines = new WeakMap<LazyWorkbookState, Map<string, Map<string, Scalar>>>()
const volatileCells = new WeakMap<LazyWorkbookState, { size: number; cells: Set<string> | 'all' }>()

const VOLATILE = /(?<![A-Z0-9_.])(?:NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY)\s*\(/i
const REFERENCE =
  /(?:('(?:[^']|'')+'|[\p{L}\p{N}_.]+)!)?(?:\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?|\$?([A-Z]{1,3}):\$?([A-Z]{1,3})|\$?(\d+):\$?(\d+))(?![\p{L}\p{N}_(])/gu
const NAME = /(?<![\p{L}\p{N}_.!$])[\p{L}_\\][\p{L}\p{N}_.]*(?![\p{L}\p{N}_.!(])/gu
const MAX_TAINT_WORK = 5_000_000

function normalized(value: unknown, type?: number): Scalar | undefined {
  if (type === CellValueType.BOOLEAN) return Boolean(Number(value))
  return typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean'
    ? value
    : undefined
}

function same(a: Scalar, b: Scalar): boolean {
  if (typeof a === 'number' && typeof b === 'number') {
    return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b))
  }
  return a === b
}

interface Area {
  readonly sheet: string
  readonly top: number
  readonly bottom: number
  readonly left: number
  readonly right: number
}

const column = (letters: string): number =>
  [...letters.toUpperCase()].reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0) - 1

/**
 * The formula cells ("sheetId!row:col") whose value moves with the clock or
 * chance, directly or through a reference. A defined name counts as moving:
 * what it covers is not traced here.
 */
export function volatileFormulaCells(
  formulas: ReadonlyMap<string, ReadonlyMap<string, string>>,
  sheetIdByName: ReadonlyMap<string, string>,
): Set<string> | 'all' {
  const pending: { id: string; sheet: string; row: number; col: number }[] = []
  const tainted = new Set<string>()
  const readers: { id: string; sheet: string; row: number; col: number; areas: Area[] }[] = []
  let anyVolatile = false
  for (const cells of formulas.values()) {
    for (const formula of cells.values()) if (VOLATILE.test(formula)) anyVolatile = true
  }
  if (!anyVolatile) return tainted
  for (const [sheet, cells] of formulas) {
    for (const [key, formula] of cells) {
      const [row, col] = key.split(':').map(Number) as [number, number]
      const cell = { id: `${sheet}!${key}`, sheet, row, col }
      const body = formula.replace(/^=/, '').replace(/"(?:[^"]|"")*"/g, '""')
      const areas: Area[] = []
      const rest = body.replace(
        REFERENCE,
        (_text, prefix, c1, r1, c2, r2, columnFrom, columnTo, rowFrom, rowTo) => {
          const name = (prefix as string | undefined)?.replace(/^'|'$/g, '').replace(/''/g, "'")
          const target = name === undefined ? sheet : (sheetIdByName.get(name) ?? '')
          const all = Number.MAX_SAFE_INTEGER
          if (c1) {
            const rows = [Number(r1), Number(r2 ?? r1)].map((n) => n - 1)
            const columns = [column(c1 as string), column((c2 ?? c1) as string)]
            areas.push({
              sheet: target,
              top: Math.min(...rows),
              bottom: Math.max(...rows),
              left: Math.min(...columns),
              right: Math.max(...columns),
            })
          } else if (columnFrom) {
            const left = column(columnFrom as string)
            const right = column(columnTo as string)
            areas.push({ sheet: target, top: 0, bottom: all, left, right })
          } else {
            const top = Number(rowFrom) - 1
            const bottom = Number(rowTo) - 1
            areas.push({ sheet: target, top, bottom, left: 0, right: all })
          }
          return ' '
        },
      )
      const named = (rest.match(NAME) ?? []).some((word) => !/^(?:TRUE|FALSE)$/i.test(word))
      if (VOLATILE.test(body) || named) {
        tainted.add(cell.id)
        pending.push(cell)
      } else if (areas.length > 0) readers.push({ ...cell, areas })
    }
  }
  let work = 0
  for (let next = pending.pop(); next; next = pending.pop()) {
    work += readers.length
    if (work > MAX_TAINT_WORK) return 'all'
    for (const reader of readers) {
      if (tainted.has(reader.id)) continue
      const reads = reader.areas.some(
        (area) =>
          area.sheet === next.sheet &&
          next.row >= area.top &&
          next.row <= area.bottom &&
          next.col >= area.left &&
          next.col <= area.right,
      )
      if (!reads) continue
      tainted.add(reader.id)
      pending.push(reader)
    }
  }
  return tainted
}

const hasContentEdits = (state: LazyWorkbookState): boolean => {
  for (const cells of state.editJournal.cells.values()) {
    for (const entry of cells.values()) {
      if (entry.hasValue || entry.formula !== undefined) return true
    }
  }
  return [...state.editJournal.structuralOps.values()].some((ops) => ops.length > 0)
}

function volatile(state: LazyWorkbookState, sheetId: string, key: string): boolean {
  let size = 0
  for (const cells of state.formulaText.values()) size += cells.size
  let known = volatileCells.get(state)
  if (!known || known.size !== size) {
    const names = new Map(state.file.sheets.map((sheet) => [sheet.name, sheet.id]))
    known = { size, cells: volatileFormulaCells(state.formulaText, names) }
    volatileCells.set(state, known)
  }
  return known.cells === 'all' || known.cells.has(`${sheetId}!${key}`)
}

/** Records a result the engine produced while the workbook was still unedited. */
export function noteEngineResult(
  state: LazyWorkbookState,
  sheetId: string,
  key: string,
  cell: Pick<ICellData, 'v' | 't'>,
): void {
  const cache = state.cachedFormulaValues.get(sheetId)?.get(key)
  const live = normalized(cell.v, cell.t ?? undefined)
  if (cache === undefined || live === undefined) return
  let bySheet = baselines.get(state)
  if (!bySheet) baselines.set(state, (bySheet = new Map()))
  let cells = bySheet.get(sheetId)
  if (!cells) bySheet.set(sheetId, (cells = new Map()))
  if (same(cache, live)) cells.delete(key)
  else cells.set(key, live)
}

/**
 * True when `live` is still the engine's own disagreement with the file's
 * cache from before any edit, so the cache stands.
 */
export function keepsLoadedCache(
  state: LazyWorkbookState,
  sheetId: string,
  key: string,
  live: unknown,
  type?: number,
): boolean {
  const baseline = baselines.get(state)?.get(sheetId)?.get(key)
  const value = normalized(live, type)
  if (baseline === undefined || value === undefined || !same(baseline, value)) return false
  return !volatile(state, sheetId, key)
}

export function installLoadBaseline(
  runtime: UniverRuntime,
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null },
): { dispose(): void } {
  const commands = runtime.univer.__getInjector().get(ICommandService)
  return commands.onCommandExecuted((command, options) => {
    if (command.id !== SetRangeValuesMutation.id || !options?.fromFormula) return
    const state = lazyWorkbookRef.current
    if (!state || state.file.fullCalcOnLoad === true) return
    const { unitId, subUnitId, cellValue } = command.params as ISetRangeValuesMutationParams
    if (unitId !== `file-${state.file.sha256}` || !cellValue) return
    const cached = state.cachedFormulaValues.get(subUnitId)
    if (!cached || hasContentEdits(state)) return
    new ObjectMatrix<ICellData>(cellValue as never).forValue((row, col, cell) => {
      if (cell) noteEngineResult(state, subUnitId, `${row}:${col}`, cell)
    })
  })
}
