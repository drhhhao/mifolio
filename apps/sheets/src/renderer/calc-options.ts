/**
 * Excel's Calculation Options. Univer has no runtime auto/manual switch —
 * `initialFormulaComputing` only applies at workbook construction — so Manual
 * is a veto: a beforeCommandExecuted hook cancels the engine's calculation
 * kick-off mutation. (Cancelling — rather than letting the mutation run with
 * an emptied payload — matters: even an empty calculation cycle refreshes
 * volatile functions and fires calculationEnd, which manual mode must not
 * do.) Recalc requests we issue ourselves either carry `forceCalculation`
 * (Calculate Now / Ctrl+Alt+F9 full rebuild) or set `allowNext` (Calculate Sheet).
 *
 * Also manages Excel's three calculation modes (`auto`, `autoNoTable`, `manual`)
 * and iterative calculation settings (`enabled`, `maxIterations`, `maxChange`),
 * syncing `maxIterations` to Univer's `formulaEngine.setMaxIteration(...)` and
 * producing `<calcPr>` payloads for persistence on save.
 */
import { ICommandService } from '@univerjs/core'

import type { UniverRuntime } from './univer-state'
import { vetoUniverCommand } from './very-hidden-sheets'

const START_MUTATION = 'formula.mutation.set-formula-calculation-start'

export type CalcMode = 'auto' | 'autoNoTable' | 'manual'

export interface IterativeCalcSettings {
  readonly enabled: boolean
  readonly maxIterations: number
  readonly maxChange: number
}

export const DEFAULT_ITERATIVE_CALC: IterativeCalcSettings = {
  enabled: false,
  maxIterations: 100,
  maxChange: 0.001,
}

export interface WorkbookCalcOptionsPayload {
  readonly calcMode?: CalcMode | undefined
  readonly iterate?: boolean | undefined
  readonly iterateCount?: number | undefined
  readonly iterateDelta?: number | undefined
  readonly fullCalcOnLoad?: boolean | undefined
}

interface CalcState {
  mode: CalcMode
  iterative: IterativeCalcSettings
  allowNext: boolean
}

/// Keyed by runtime so a disposed Univer instance takes its veto hook and
/// mode with it instead of poisoning the next one.
const states = new WeakMap<UniverRuntime, CalcState>()

function syncMaxIteration(runtime: UniverRuntime, iterative: IterativeCalcSettings): void {
  const formulaEngine = (
    runtime.univerAPI as unknown as {
      getFormula?: () => { setMaxIteration?: (maxIteration: number) => void } | undefined
    }
  ).getFormula?.()
  formulaEngine?.setMaxIteration?.(iterative.enabled ? iterative.maxIterations : 1)
}

export function normalizeIterativeCalcSettings(
  patch: Partial<IterativeCalcSettings>,
  base: IterativeCalcSettings = DEFAULT_ITERATIVE_CALC,
): IterativeCalcSettings {
  const enabled = patch.enabled ?? base.enabled
  const rawIterations = patch.maxIterations ?? base.maxIterations
  const maxIterations =
    Number.isFinite(rawIterations) && rawIterations >= 1
      ? Math.min(32767, Math.round(rawIterations))
      : base.maxIterations
  const rawChange = patch.maxChange ?? base.maxChange
  const maxChange = Number.isFinite(rawChange) && rawChange > 0 ? rawChange : base.maxChange
  return { enabled, maxIterations, maxChange }
}

function isDataTableOnlyTrigger(
  params: { commands?: readonly { id?: string }[] } | undefined,
): boolean {
  const commands = params?.commands
  if (!commands || commands.length === 0) return false
  return commands.every(
    (entry) => typeof entry.id === 'string' && /data-table|what-if-table/i.test(entry.id),
  )
}

function stateFor(runtime: UniverRuntime): CalcState {
  const existing = states.get(runtime)
  if (existing) return existing
  const state: CalcState = {
    mode: 'auto',
    iterative: { ...DEFAULT_ITERATIVE_CALC },
    allowNext: false,
  }
  states.set(runtime, state)
  const commandService = runtime.univer.__getInjector().get(ICommandService)
  commandService.beforeCommandExecuted((command) => {
    if (command.id !== START_MUTATION || state.allowNext) return
    const params = command.params as
      { forceCalculation?: boolean; commands?: readonly { id?: string }[] } | undefined
    if (params?.forceCalculation) return
    if (state.mode === 'manual') {
      vetoUniverCommand(commandService, command, 'manual calculation mode')
      return
    }
    if (state.mode === 'autoNoTable' && isDataTableOnlyTrigger(params)) {
      vetoUniverCommand(commandService, command, 'automatic except for data tables mode')
    }
  })
  return state
}

export function getCalculationMode(runtime: UniverRuntime | null): CalcMode {
  return runtime === null ? 'auto' : stateFor(runtime).mode
}

export function setCalculationMode(runtime: UniverRuntime, mode: CalcMode): void {
  stateFor(runtime).mode = mode
}

export function isManualCalculation(runtime: UniverRuntime | null): boolean {
  return getCalculationMode(runtime) === 'manual'
}

export function setManualCalculation(runtime: UniverRuntime, manual: boolean): void {
  setCalculationMode(runtime, manual ? 'manual' : 'auto')
}

export function getIterativeCalcSettings(runtime: UniverRuntime | null): IterativeCalcSettings {
  return runtime === null ? { ...DEFAULT_ITERATIVE_CALC } : { ...stateFor(runtime).iterative }
}

export function setIterativeCalcSettings(
  runtime: UniverRuntime,
  patch: Partial<IterativeCalcSettings>,
): IterativeCalcSettings {
  const state = stateFor(runtime)
  const next = normalizeIterativeCalcSettings(patch, state.iterative)
  state.iterative = next
  syncMaxIteration(runtime, next)
  return { ...next }
}

/// Hydrates calculation mode and iterative calculation settings from a loaded
/// workbook's `<calcPr>` metadata and syncs Univer's formula engine.
export function applyWorkbookCalcOptions(
  runtime: UniverRuntime,
  options?: WorkbookCalcOptionsPayload | null,
): void {
  const state = stateFor(runtime)
  state.mode = options?.calcMode ?? 'auto'
  state.iterative = normalizeIterativeCalcSettings(
    {
      enabled: options?.iterate ?? false,
      maxIterations: options?.iterateCount ?? DEFAULT_ITERATIVE_CALC.maxIterations,
      maxChange: options?.iterateDelta ?? DEFAULT_ITERATIVE_CALC.maxChange,
    },
    DEFAULT_ITERATIVE_CALC,
  )
  syncMaxIteration(runtime, state.iterative)
}

/// Returns the `<calcPr>` payload representing the runtime's current
/// calculation mode and iterative settings for workbook persistence on save.
export function getWorkbookCalcOptionsForSave(
  runtime: UniverRuntime | null,
): WorkbookCalcOptionsPayload {
  if (runtime === null) {
    return {
      calcMode: 'auto',
      iterate: false,
      iterateCount: DEFAULT_ITERATIVE_CALC.maxIterations,
      iterateDelta: DEFAULT_ITERATIVE_CALC.maxChange,
    }
  }
  const state = stateFor(runtime)
  return {
    calcMode: state.mode,
    iterate: state.iterative.enabled,
    iterateCount: state.iterative.maxIterations,
    iterateDelta: state.iterative.maxChange,
  }
}

/// Opening another file in the same runtime starts back at automatic —
/// calculation mode and iterative settings are workbook state, not editor state.
export function resetCalculationMode(runtime: UniverRuntime | null): void {
  if (!runtime) return
  const state = stateFor(runtime)
  state.mode = 'auto'
  state.iterative = { ...DEFAULT_ITERATIVE_CALC }
  syncMaxIteration(runtime, state.iterative)
}

export function calculateNow(runtime: UniverRuntime): void {
  runtime.univerAPI.getFormula().executeCalculation()
}

/// F9's little sibling: recalc only the active sheet. dirtyNameMap marks
/// every formula on the sheet dirty (Shift+F9 semantics — formulas whose
/// precedents live on other sheets recalc too); dirtyRanges additionally
/// dirties dependents of this sheet's cells elsewhere in the workbook.
export function calculateSheet(runtime: UniverRuntime): void {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!workbook || !worksheet) return
  const sheet = worksheet.getSheet()
  const commandService = runtime.univer.__getInjector().get(ICommandService)
  const unitId = workbook.getId()
  const sheetId = worksheet.getSheetId()
  const state = stateFor(runtime)
  state.allowNext = true
  try {
    commandService.syncExecuteCommand(START_MUTATION, {
      commands: [],
      dirtyRanges: [
        {
          unitId,
          sheetId,
          range: {
            startRow: 0,
            endRow: sheet.getRowCount() - 1,
            startColumn: 0,
            endColumn: sheet.getColumnCount() - 1,
          },
        },
      ],
      dirtyNameMap: { [unitId]: { [sheetId]: worksheet.getSheetName() } },
    })
  } finally {
    state.allowNext = false
  }
}

/// Excel's Ctrl+Alt+F9 (full calculation across all worksheets) and
/// Ctrl+Alt+Shift+F9 (rebuild dependency tree and full calculation).
/// Marks every sheet dirty and issues a forced calculation mutation so even
/// unchanged formulas and manual-mode workbooks fully re-evaluate.
export function calculateFullRebuild(runtime: UniverRuntime, rebuildDependencies = false): void {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return
  type SheetHandle = ReturnType<typeof workbook.getActiveSheet>
  const maybeMulti = workbook as unknown as { getSheets?: () => SheetHandle[] }
  const allSheets: SheetHandle[] =
    typeof maybeMulti.getSheets === 'function'
      ? maybeMulti.getSheets()
      : [workbook.getActiveSheet()]
  const worksheets = allSheets.filter((sheet): sheet is NonNullable<SheetHandle> => sheet != null)
  if (worksheets.length === 0) return

  const commandService = runtime.univer.__getInjector().get(ICommandService)
  const unitId = workbook.getId()
  const dirtyRanges = worksheets.map((worksheet) => {
    const sheet = worksheet.getSheet()
    return {
      unitId,
      sheetId: worksheet.getSheetId(),
      range: {
        startRow: 0,
        endRow: Math.max(0, sheet.getRowCount() - 1),
        startColumn: 0,
        endColumn: Math.max(0, sheet.getColumnCount() - 1),
      },
    }
  })
  const dirtyNameMap: Record<string, Record<string, string>> = { [unitId]: {} }
  for (const worksheet of worksheets) {
    dirtyNameMap[unitId]![worksheet.getSheetId()] = worksheet.getSheetName()
  }

  const state = stateFor(runtime)
  state.allowNext = true
  try {
    commandService.syncExecuteCommand(START_MUTATION, {
      commands: [],
      forceCalculation: true,
      dirtyRanges,
      dirtyNameMap,
      ...(rebuildDependencies ? { forceRebuildDependencyTree: true } : {}),
    })
  } finally {
    state.allowNext = false
  }
}
