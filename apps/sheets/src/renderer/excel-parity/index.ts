/**
 * Excel parity for the formula engine: corrected builtins and engine patches,
 * so a workbook recalculated here holds the values Excel would compute.
 */
import {
  FormulaDataModel,
  FunctionType,
  IFormulaRuntimeService,
  IFunctionService,
  type BaseFunction,
  type IFunctionInfo,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from '../univer-state'
import {
  ExcelChoose,
  ExcelChooseCols,
  ExcelChooseRows,
  ExcelSort,
  ExcelSortBy,
  ExcelUnique,
} from './array-functions'
import { createDateExecutors } from './date-functions'
import { installFormulaFormatInheritance } from './format-inherit'
import {
  installEnginePatches,
  installSpillReferenceOperator,
  type EnginePatchOptions,
} from './engine-patches'
import { createMiscExecutors, spillReader } from './misc-functions'
import { createTextExecutors, type ParityLocale } from './text-functions'

export type { CircularCell } from './engine-patches'

export interface FormulaParityOptions extends Partial<EnginePatchOptions> {
  readonly locale?: Partial<ParityLocale> | undefined
}

const DEFAULT_LOCALE: ParityLocale = {
  lang: () => 'zh',
  currencySymbol: () => '¥',
  longDate: () => 'yyyy"年"m"月"d"日"',
}

const ANCHORARRAY_INFO: IFunctionInfo = {
  functionName: 'ANCHORARRAY',
  functionType: FunctionType.Lookup,
  description: 'Returns the whole range a dynamic array formula spills into.',
  abstract: 'The spill range of a cell (A1#)',
  functionParameter: [
    { name: 'cell', detail: 'The spilling cell.', example: 'A1', require: 1, repeat: 0 },
  ],
}

export function installFormulaParity(
  runtime: UniverRuntime,
  options: FormulaParityOptions = {},
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const functionService = injector.get(IFunctionService)
  const locale: ParityLocale = { ...DEFAULT_LOCALE, ...options.locale }
  const spill = spillReader(
    () => injector.get(FormulaDataModel),
    () => injector.get(IFormulaRuntimeService),
  )
  const executors = [
    new ExcelSort('SORT' as never),
    new ExcelSortBy('SORTBY' as never),
    new ExcelUnique('UNIQUE' as never),
    new ExcelChoose('CHOOSE' as never),
    new ExcelChooseRows('CHOOSEROWS' as never),
    new ExcelChooseCols('CHOOSECOLS' as never),
    ...createDateExecutors(),
    ...createTextExecutors(locale),
    ...createMiscExecutors(spill),
  ].filter((executor): executor is BaseFunction => executor !== null)
  const originals = executors.map((executor) => functionService.getExecutor(executor.name))
  const register = () => {
    const stale = executors.filter(
      (executor) => functionService.getExecutor(executor.name) !== executor,
    )
    if (stale.length > 0) functionService.registerExecutors(...stale)
    functionService.registerDescriptions(ANCHORARRAY_INFO)
  }
  register()
  // The builtins can land in the registry after this installer runs.
  const timer = setTimeout(register, 0)

  const patches = installEnginePatches(runtime, {
    isIterative: options.isIterative ?? (() => false),
    onCircularReference: options.onCircularReference,
  })
  const operator = installSpillReferenceOperator(runtime, (anchor) => spill(null, anchor))
  const inheritance = installFormulaFormatInheritance(runtime, {
    currencySymbol: locale.currencySymbol,
    lang: locale.lang,
  })

  return {
    dispose() {
      clearTimeout(timer)
      executors.forEach((executor, i) => {
        const original = originals[i]
        if (original) functionService.registerExecutors(original)
        else functionService.unregisterExecutors(executor.name)
      })
      inheritance.dispose()
      operator.dispose()
      patches.dispose()
    },
  }
}
