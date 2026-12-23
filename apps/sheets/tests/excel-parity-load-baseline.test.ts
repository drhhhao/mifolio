import { ICommandService, LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { SetRangeValuesMutation, UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { describe, expect, it } from 'vitest'

import {
  installLoadBaseline,
  keepsLoadedCache,
  noteEngineResult,
  volatileFormulaCells,
} from '../src/renderer/excel-parity/load-baseline'
import { liveFormulaCacheValues } from '../src/renderer/save-actions'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'
import type { CellState } from '@mifolio/xlsx-gateway/domain/workbook.types'

const formulas = () =>
  new Map([
    [
      's1',
      new Map([
        ['0:1', '=MATCH(5,A1:A5,-1)'],
        ['1:1', '=TODAY()'],
        ['2:1', '=B2+1'],
        ['3:1', '=SUM(Sheet2!A:A)'],
        ['4:1', '=SUM(B3:B4)'],
      ]),
    ],
    ['s2', new Map([['9:0', '=RAND()']])],
  ])

function state(): LazyWorkbookState {
  return {
    file: {
      sheets: [
        { id: 's1', name: 'Sheet1' },
        { id: 's2', name: 'Sheet2' },
      ],
    },
    editJournal: { cells: new Map(), sheets: { removed: new Set() }, structuralOps: new Map() },
    recalc: { overlay: new Map(), externalOverlay: new Map(), incompleteRuns: new Set() },
    formulaText: formulas(),
    cachedFormulaValues: new Map([
      [
        's1',
        new Map<string, number>([
          ['0:1', 1],
          ['1:1', 45000],
          ['2:1', 45001],
        ]),
      ],
    ]),
    sharedFormulaGroups: new Map(),
  } as unknown as LazyWorkbookState
}

describe('volatile formulas', () => {
  it('follows references from the clock and from chance, across sheets', () => {
    const names = new Map([
      ['Sheet1', 's1'],
      ['Sheet2', 's2'],
    ])
    expect(volatileFormulaCells(formulas(), names)).toEqual(
      new Set(['s1!1:1', 's2!9:0', 's1!2:1', 's1!3:1', 's1!4:1']),
    )
  })
})

describe('the cache of a file Excel computed', () => {
  const read = (values: Record<string, number>) => () =>
    Object.fromEntries(
      Object.entries(values).map(([address, value]) => [
        address,
        { value, formula: '=x', rawValue: value } as CellState,
      ]),
    )

  it('survives an engine that disagrees before any edit', () => {
    const workbook = state()
    noteEngineResult(workbook, 's1', '0:1', { v: 2 })
    expect(keepsLoadedCache(workbook, 's1', '0:1', 2)).toBe(true)
    expect(liveFormulaCacheValues(workbook, read({ B1: 2, B2: 45000, B3: 45001 }))).toEqual([])
  })

  it('gives way once an edit changes what the engine computes', () => {
    const workbook = state()
    noteEngineResult(workbook, 's1', '0:1', { v: 2 })
    expect(liveFormulaCacheValues(workbook, read({ B1: 7, B2: 45000, B3: 45001 }))).toEqual([
      { sheetId: 's1', row: 0, column: 1, value: 7 },
    ])
  })

  it('does not hold on to values that move with the clock', () => {
    const workbook = state()
    noteEngineResult(workbook, 's1', '2:1', { v: 46000 })
    expect(keepsLoadedCache(workbook, 's1', '2:1', 46000)).toBe(false)
  })

  it('forgets a disagreement that a fuller load resolves', () => {
    const workbook = state()
    noteEngineResult(workbook, 's1', '0:1', { v: 2 })
    noteEngineResult(workbook, 's1', '0:1', { v: 1 })
    expect(keepsLoadedCache(workbook, 's1', '0:1', 2)).toBe(false)
  })
})

describe('recording results from the engine', () => {
  it('sees what the recalculation on open writes into file cells', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    const workbook = state()
    Object.assign(workbook.file, { sha256: 'abc' })
    const installed = installLoadBaseline({ univer } as unknown as UniverRuntime, {
      current: workbook,
    })
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'file-abc',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          rowCount: 10,
          columnCount: 4,
          cellData: {},
        },
      },
    })
    // The app streams file cells in after the workbook exists, which makes the
    // engine recalculate them; the file cached 1 here.
    await univer
      .__getInjector()
      .get(ICommandService)
      .executeCommand(SetRangeValuesMutation.id, {
        unitId: 'file-abc',
        subUnitId: 's1',
        cellValue: { 0: { 1: { f: '=1+1', v: 1 } } },
      })
    await new Promise((resolve) => setTimeout(resolve, 1500))
    expect(keepsLoadedCache(workbook, 's1', '0:1', 2)).toBe(true)
    installed.dispose()
    univer.dispose()
  }, 30_000)
})
