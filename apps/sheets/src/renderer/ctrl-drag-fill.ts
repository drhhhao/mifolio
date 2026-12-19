/**
 * Excel's Ctrl+drag on the fill handle (Cmd on Mac): a lone number fills a
 * series (1008, 1009, …) instead of repeating, and a source that would fill
 * a series repeats instead. Univer's default hook picks COPY for a single
 * numeric cell and SERIES otherwise; an APPEND hook's answer outranks it,
 * so this one flips the choice whenever the modifier was down when the drag
 * ended (public issue genoffice#808).
 *
 * Also exports Excel AutoFill date-series helpers (Fill Weekdays, Fill Months,
 * Fill Years) built on the workbook's 1900/1904 serial date math.
 */
import {
  CellValueType,
  type ICellData,
  IUniverInstanceService,
  type Nullable,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core'
import {
  AUTO_FILL_APPLY_TYPE,
  AUTO_FILL_HOOK_TYPE,
  IAutoFillService,
  type IAutoFillLocation,
} from '@univerjs/sheets'

import { stepDate } from './fill-series'
import type { UniverRuntime } from './univer-state'

export type AutoFillDateOption = 'days' | 'weekdays' | 'months' | 'years'

export const AUTO_FILL_DATE_OPTIONS: readonly AutoFillDateOption[] = [
  'days',
  'weekdays',
  'months',
  'years',
]

/// Generates `count` Excel date serials starting at `startSerial`, stepping by
/// `step` weekdays (skipping Saturday and Sunday). Preserves any fractional time.
export function fillWeekdays(
  startSerial: number,
  count: number,
  step = 1,
  date1904 = false,
): number[] {
  if (!Number.isFinite(startSerial) || count <= 0) return []
  const result: number[] = [startSerial]
  let current = startSerial
  const effectiveStep = step === 0 ? 1 : Math.trunc(step)
  for (let index = 1; index < count; index += 1) {
    current = stepDate(current, 'weekday', effectiveStep, date1904)
    result.push(current)
  }
  return result
}

/// Generates `count` Excel date serials starting at `startSerial`, stepping by
/// `step` calendar months from the anchor so month-end clamping (e.g. Jan 31 ->
/// Feb 28 -> Mar 31) does not permanently drift to the 28th.
export function fillMonths(
  startSerial: number,
  count: number,
  step = 1,
  date1904 = false,
): number[] {
  if (!Number.isFinite(startSerial) || count <= 0) return []
  const result: number[] = [startSerial]
  const effectiveStep = step === 0 ? 1 : Math.trunc(step)
  for (let index = 1; index < count; index += 1) {
    result.push(stepDate(startSerial, 'month', effectiveStep * index, date1904))
  }
  return result
}

/// Generates `count` Excel date serials starting at `startSerial`, stepping by
/// `step` calendar years from the anchor (preserving leap-day clamping).
export function fillYears(
  startSerial: number,
  count: number,
  step = 1,
  date1904 = false,
): number[] {
  if (!Number.isFinite(startSerial) || count <= 0) return []
  const result: number[] = [startSerial]
  const effectiveStep = step === 0 ? 1 : Math.trunc(step)
  for (let index = 1; index < count; index += 1) {
    result.push(stepDate(startSerial, 'year', effectiveStep * index, date1904))
  }
  return result
}

/// Dispatches an Excel AutoFill Options date mode (`days` | `weekdays` |
/// `months` | `years`) from `startSerial` for `count` total cells.
export function applyAutoFillDateOption(
  startSerial: number,
  count: number,
  option: AutoFillDateOption,
  step = 1,
  date1904 = false,
): number[] {
  if (!Number.isFinite(startSerial) || count <= 0) return []
  switch (option) {
    case 'days': {
      const effectiveStep = step === 0 ? 1 : Math.trunc(step)
      return Array.from({ length: count }, (_, index) => startSerial + effectiveStep * index)
    }
    case 'weekdays':
      return fillWeekdays(startSerial, count, step, date1904)
    case 'months':
      return fillMonths(startSerial, count, step, date1904)
    case 'years':
      return fillYears(startSerial, count, step, date1904)
  }
}

export function invertedFillType(
  source: IAutoFillLocation['source'],
  cellAt: (row: number, column: number) => Nullable<ICellData>,
): AUTO_FILL_APPLY_TYPE {
  const [row, ...moreRows] = source.rows
  const [column, ...moreColumns] = source.cols
  if (row === undefined || column === undefined || moreRows.length || moreColumns.length) {
    return AUTO_FILL_APPLY_TYPE.COPY
  }
  const cell = cellAt(row, column)
  // a formula's cached result is numeric too; the formula itself repeats
  if (cell?.f || cell?.si) return AUTO_FILL_APPLY_TYPE.COPY
  const numeric = typeof cell?.v === 'number' || cell?.t === CellValueType.NUMBER
  return numeric ? AUTO_FILL_APPLY_TYPE.SERIES : AUTO_FILL_APPLY_TYPE.COPY
}

export function installCtrlDragFill(runtime: UniverRuntime): { dispose(): void } {
  // the fill handle's pointerup dispatches the auto-fill command; a capture
  // listener sees the same event first
  let modifier = false
  const onPointerDown = () => {
    modifier = false
  }
  const onPointerUp = (event: PointerEvent) => {
    modifier = event.ctrlKey || event.metaKey
  }
  window.addEventListener('pointerdown', onPointerDown, true)
  window.addEventListener('pointerup', onPointerUp, true)
  const injector = runtime.univer.__getInjector()
  const hook = injector.get(IAutoFillService).addHook({
    id: 'genoffice.ctrl-drag-fill',
    type: AUTO_FILL_HOOK_TYPE.APPEND,
    onBeforeFillData: (location) => {
      if (!modifier) return undefined
      const sheet = injector
        .get(IUniverInstanceService)
        .getUnit<Workbook>(location.unitId, UniverInstanceType.UNIVER_SHEET)
        ?.getSheetBySheetId(location.subUnitId)
      if (!sheet) return undefined
      return invertedFillType(location.source, (row, column) => sheet.getCellRaw(row, column))
    },
  })
  return {
    dispose() {
      hook.dispose()
      window.removeEventListener('pointerdown', onPointerDown, true)
      window.removeEventListener('pointerup', onPointerUp, true)
    },
  }
}
