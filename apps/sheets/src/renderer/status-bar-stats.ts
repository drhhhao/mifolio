/**
 * Excel-style status bar statistics preferences: which of the six aggregates
 * the footer shows. Univer's IStatusBarService has no visibility filter, so
 * the installed hook wraps its setState and drops unticked functions before
 * the React footer sees them (an item missing from the values list renders
 * as disabled, i.e. hidden). Click-to-copy and the streamed-file recompute
 * are untouched: both go through the same wrapped setState.
 */
import {
  IUniverInstanceService,
  RANGE_TYPE,
  UniverInstanceType,
  type IRange,
  type Workbook,
} from '@univerjs/core'
import { IStatusBarService, StatusBarController } from '@univerjs/sheets-ui'

import type { UniverRuntime } from './univer-state'

export const STATUS_BAR_FUNCS = ['AVERAGE', 'COUNTA', 'COUNT', 'MIN', 'MAX', 'SUM'] as const
export type StatusBarFunc = (typeof STATUS_BAR_FUNCS)[number]

/** Excel's out-of-the-box ticks: Average, Count, Sum. */
export const DEFAULT_STATUS_BAR_FUNCS: readonly StatusBarFunc[] = ['AVERAGE', 'COUNTA', 'SUM']

export const STATUS_BAR_STATS_STORAGE_KEY = 'sheets.statusBarStats'

interface StorageLike {
  getItem(key: string): string | null
  setItem(key: string, value: string): void
}

export function readStatusBarFuncs(storage: StorageLike | null | undefined): StatusBarFunc[] {
  try {
    const raw = storage?.getItem(STATUS_BAR_STATS_STORAGE_KEY)
    if (raw === null || raw === undefined) return [...DEFAULT_STATUS_BAR_FUNCS]
    const parsed: unknown = JSON.parse(raw)
    if (!Array.isArray(parsed)) return [...DEFAULT_STATUS_BAR_FUNCS]
    return STATUS_BAR_FUNCS.filter((func) => parsed.includes(func))
  } catch {
    return [...DEFAULT_STATUS_BAR_FUNCS]
  }
}

export function writeStatusBarFuncs(
  storage: StorageLike | null | undefined,
  funcs: readonly StatusBarFunc[],
): void {
  try {
    storage?.setItem(STATUS_BAR_STATS_STORAGE_KEY, JSON.stringify(funcs))
  } catch {
    // Storage may be full or disabled; the in-memory choice still applies.
  }
}

export function toggleStatusBarFunc(
  funcs: readonly StatusBarFunc[],
  func: StatusBarFunc,
): StatusBarFunc[] {
  const next = funcs.includes(func) ? funcs.filter((item) => item !== func) : [...funcs, func]
  return STATUS_BAR_FUNCS.filter((item) => next.includes(item))
}

interface StatusBarValue {
  func: string
  value: number
}

interface StatusBarState {
  values: StatusBarValue[]
  pattern: string | null
}

export function filterStatusBarState(
  state: StatusBarState | null,
  enabled: readonly StatusBarFunc[],
): StatusBarState | null {
  if (!state) return null
  return {
    values: state.values.filter((item) => (enabled as readonly string[]).includes(item.func)),
    pattern: state.pattern,
  }
}

export interface StatusBarStatsFilter {
  /** Re-applies the last upstream state after the preference changes. */
  refresh(): void
  dispose(): void
}

interface StatusBarServiceFunction {
  func: string
  filter?: ((state: StatusBarState) => boolean) | undefined
}

/**
 * Univer's StatusBarService decides per-function visibility (SUM/AVERAGE/
 * MIN/MAX need COUNTA > 1 and COUNT > 0) by reading COUNT/COUNTA out of the
 * values list it is given. Those rules must run on the FULL upstream state:
 * once the preference filter removes an unticked COUNT entry, the service
 * reads COUNT as 0 and hides every numeric statistic (the footer kept only
 * the COUNTA count for any selection). Run the service's own rules here, then hand it a
 * pre-decided list with the rules neutralized.
 */
export function applyStatusBarVisibilityRules(
  state: StatusBarState | null,
  rules: ReadonlyMap<string, ((state: StatusBarState) => boolean) | undefined>,
): StatusBarState | null {
  if (!state) return null
  return {
    values: state.values.filter((item) => {
      const rule = rules.get(item.func)
      return rule === undefined || rule(state)
    }),
    pattern: state.pattern,
  }
}

export interface PopulatedBounds {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

/**
 * Clamps selection ranges (including RANGE_TYPE.ALL / COLUMN / ROW on a
 * 1,048,576 x 16,384 sheet) to the sheet's sparse populated bounds so
 * StatusBarController never runs dense billion-cell scans on empty areas.
 */
export function clampSelectionsToPopulatedBounds(
  selections: readonly IRange[],
  bounds: PopulatedBounds | null,
  rowCount: number,
  colCount: number,
): IRange[] {
  if (!bounds || selections.length === 0) return []
  const clamped: IRange[] = []
  for (const sel of selections) {
    const rawStartRow =
      sel.rangeType === RANGE_TYPE.ALL || sel.rangeType === RANGE_TYPE.COLUMN ? 0 : sel.startRow
    const rawEndRow =
      sel.rangeType === RANGE_TYPE.ALL || sel.rangeType === RANGE_TYPE.COLUMN
        ? rowCount - 1
        : sel.endRow
    const rawStartCol =
      sel.rangeType === RANGE_TYPE.ALL || sel.rangeType === RANGE_TYPE.ROW ? 0 : sel.startColumn
    const rawEndCol =
      sel.rangeType === RANGE_TYPE.ALL || sel.rangeType === RANGE_TYPE.ROW
        ? colCount - 1
        : sel.endColumn
    const startRow = Math.max(rawStartRow, bounds.startRow)
    const endRow = Math.min(rawEndRow, bounds.endRow)
    const startColumn = Math.max(rawStartCol, bounds.startColumn)
    const endColumn = Math.min(rawEndCol, bounds.endColumn)
    if (startRow <= endRow && startColumn <= endColumn) {
      clamped.push({
        startRow,
        endRow,
        startColumn,
        endColumn,
        rangeType: RANGE_TYPE.NORMAL,
      })
    }
  }
  return clamped
}

function resolveSheetPopulatedBounds(
  sheet: {
    getCellMatrix(): {
      getLength(): number
      getDataRange(): PopulatedBounds
    }
  },
  arrayFormulaMap: Record<number, Record<number, unknown>> | undefined,
): PopulatedBounds | null {
  let startRow = Infinity
  let endRow = -1
  let startColumn = Infinity
  let endColumn = -1

  const matrix = sheet.getCellMatrix()
  if (matrix.getLength() > 0) {
    const dr = matrix.getDataRange()
    if (dr.endRow >= dr.startRow && dr.endColumn >= dr.startColumn) {
      startRow = Math.min(startRow, dr.startRow)
      endRow = Math.max(endRow, dr.endRow)
      startColumn = Math.min(startColumn, dr.startColumn)
      endColumn = Math.max(endColumn, dr.endColumn)
    }
  }

  if (arrayFormulaMap) {
    for (const rKey of Object.keys(arrayFormulaMap)) {
      const r = Number(rKey)
      const cols = arrayFormulaMap[r]
      if (!cols || !Number.isFinite(r)) continue
      for (const cKey of Object.keys(cols)) {
        const c = Number(cKey)
        if (!Number.isFinite(c)) continue
        startRow = Math.min(startRow, r)
        endRow = Math.max(endRow, r)
        startColumn = Math.min(startColumn, c)
        endColumn = Math.max(endColumn, c)
      }
    }
  }

  if (endRow < startRow || endColumn < startColumn) return null
  return { startRow, endRow, startColumn, endColumn }
}

export function installStatusBarStatsFilter(
  runtime: UniverRuntime,
  getEnabled: () => readonly StatusBarFunc[],
): StatusBarStatsFilter {
  const injector = runtime.univer.__getInjector()
  // Univer's status types are not exported; the service's `pattern` is a
  // wider Nullable, so the cast has to go through unknown.
  const service = injector.get(IStatusBarService) as unknown as {
    setState(state: StatusBarState | null): void
    getFunctions?(): StatusBarServiceFunction[]
  }
  const upstreamSetState = service.setState.bind(service)
  const entries = service.getFunctions?.() ?? []
  const rules = new Map(entries.map((entry) => [entry.func, entry.filter]))
  for (const entry of entries) entry.filter = undefined
  let lastState: StatusBarState | null = null
  const publish = (state: StatusBarState | null): void => {
    upstreamSetState(
      filterStatusBarState(applyStatusBarVisibilityRules(state, rules), getEnabled()),
    )
  }
  service.setState = (state) => {
    lastState = state
    publish(state)
  }

  // Clamp StatusBarController._calculateSelection to sparse populated bounds so
  // Ctrl+A / Ctrl+Space / Shift+Space on a 1,048,576 x 16,384 sheet stay O(data).
  let restoreCalc: (() => void) | null = null
  try {
    const controller = injector.get(StatusBarController) as unknown as {
      _calculateSelection?: (selections: IRange[], primary?: unknown) => void
      _clearResult?: () => void
      _formulaDataModel?: {
        getArrayFormulaCellData?: () => Record<
          string,
          Record<string, Record<number, Record<number, unknown>>>
        >
      }
    }
    const instanceService = injector.get(IUniverInstanceService)
    if (controller && typeof controller._calculateSelection === 'function') {
      const originalCalc = controller._calculateSelection.bind(controller)
      controller._calculateSelection = (selections: IRange[], primary?: unknown) => {
        if (!selections?.length) {
          controller._clearResult?.()
          return
        }
        const workbook = instanceService.getCurrentUnitOfType<Workbook>(
          UniverInstanceType.UNIVER_SHEET,
        )
        const sheet = workbook?.getActiveSheet()
        if (!workbook || !sheet) {
          controller._clearResult?.()
          return
        }
        const arrayFormulaMap =
          controller._formulaDataModel?.getArrayFormulaCellData?.()?.[workbook.getUnitId()]?.[
            sheet.getSheetId()
          ]
        const bounds = resolveSheetPopulatedBounds(sheet, arrayFormulaMap)
        const clamped = clampSelectionsToPopulatedBounds(
          selections,
          bounds,
          sheet.getRowCount(),
          sheet.getColumnCount(),
        )
        if (clamped.length === 0) {
          controller._clearResult?.()
          return
        }
        originalCalc(clamped, primary)
      }
      restoreCalc = () => {
        controller._calculateSelection = originalCalc
      }
    }
  } catch {
    // StatusBarController may not be registered in minimal unit-test harnesses.
  }

  return {
    refresh() {
      publish(lastState)
    },
    dispose() {
      restoreCalc?.()
      service.setState = upstreamSetState
      for (const entry of entries) entry.filter = rules.get(entry.func)
    },
  }
}
