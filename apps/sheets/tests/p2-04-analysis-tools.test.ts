import { describe, expect, it, beforeEach } from 'vitest'
import { ErrorType, StringValueObject } from '@univerjs/engine-formula'
import type { PivotDefinition } from '@genoffice/xlsx-gateway/gateway/xlsx-pivot'

import {
  createEvaluateSession,
  type EvaluateFormulaResolver,
} from '../src/renderer/evaluate-formula'
import {
  collectDependentsMultiLevel,
  collectPrecedentsMultiLevel,
  type DependentsSource,
} from '../src/renderer/trace-arrows'
import {
  TABLE_TOTAL_FUNCTIONS,
  buildTotalRowFormula,
  detectTableAutoExpand,
  planCalculatedColumnFill,
  shiftFormulaRowRefs,
  type AutoExpandTableDescriptor,
} from '../src/renderer/table-design'
import {
  applyPivotCollapse,
  clearRegisteredPivotTables,
  drillDownPivotCell,
  registerPivotTable,
  togglePivotCollapseKey,
} from '../src/renderer/pivot-engine'
import { GetPivotData } from '../src/renderer/excel-365-functions'
import {
  formatGroupBannerText,
  installSheetGroupEditing,
  isTabDuplicateModifier,
  resolveTabDragTarget,
} from '../src/renderer/sheet-tab-actions'
import {
  computeDraggedSplit,
  freezeSpecToSplitPane,
  parseSplitPaneXml,
  serializeSplitPaneXml,
} from '../src/renderer/sheet-split'

describe('P2-04a: evaluate-formula debugger', () => {
  const resolver: EvaluateFormulaResolver = {
    activeSheetName: 'Sheet1',
    getCell: (sheet, row, col) => {
      if (sheet === 'Sheet1' && row === 0 && col === 0) return { value: 10 }
      if (sheet === 'Sheet1' && row === 0 && col === 1) {
        return { value: 20, formula: '=A1*2' }
      }
      if (sheet === 'Sheet1' && row === 0 && col === 2) return { value: 5 }
      return { value: null }
    },
  }

  it('underlines innermost expressions and steps through Evaluate, Step In, Step Out, and Restart', () => {
    const session = createEvaluateSession('=IF(A1+B1>25,B1+C1,0)', 'Sheet1!$D$1', resolver)
    const s0 = session.snapshot()
    expect(
      s0.activeFrame.expression.slice(s0.activeFrame.underlineStart, s0.activeFrame.underlineEnd),
    ).toBe('A1')
    expect(s0.activeFrame.canStepIn).toBe(false)

    // Evaluate A1 -> 10
    const s1 = session.evaluate()
    expect(s1.activeFrame.expression).toBe('=IF(10+B1>25,B1+C1,0)')
    expect(
      s1.activeFrame.expression.slice(s1.activeFrame.underlineStart, s1.activeFrame.underlineEnd),
    ).toBe('B1')
    expect(s1.activeFrame.canStepIn).toBe(true)

    // Step In to B1 (=A1*2)
    const s2 = session.stepIn()
    expect(s2.stackDepth).toBe(1)
    expect(s2.activeFrame.expression).toBe('=A1*2')
    expect(
      s2.activeFrame.expression.slice(s2.activeFrame.underlineStart, s2.activeFrame.underlineEnd),
    ).toBe('A1')

    // Evaluate A1 inside B1, then Step Out back to parent with B1 substituted to 20
    session.evaluate()
    const s3 = session.stepOut()
    expect(s3.stackDepth).toBe(0)
    expect(s3.activeFrame.expression).toBe('=IF(10+20>25,B1+C1,0)')

    // Step all the way to final result 25
    let cur = s3
    let guard = 0
    while (!cur.activeFrame.done && guard < 20) {
      cur = session.evaluate()
      guard += 1
    }
    expect(cur.activeFrame.done).toBe(true)
    expect(cur.activeFrame.expression).toBe('25')

    // Restart resets to original formula
    const reset = session.restart()
    expect(reset.activeFrame.expression).toBe('=IF(A1+B1>25,B1+C1,0)')
    expect(reset.activeFrame.done).toBe(false)
  })
})

describe('P2-04a: cross-sheet multi-level trace arrows', () => {
  const bounds = { lastRow: 20, lastColumn: 10, maxRows: 1000, maxColumns: 100 }
  const source: DependentsSource = {
    sheets: {
      s1: {
        name: 'Sheet1',
        cellData: {
          0: {
            0: { f: '=Sheet2!A1+5' }, // A1 -> off-sheet Sheet2!A1
            1: { f: '=A1*2' }, // B1 -> A1
            2: { f: '=B1+10' }, // C1 -> B1
          },
        },
      },
      s2: {
        name: 'Sheet2',
        cellData: {
          0: { 0: { f: '=100' }, 1: { f: '=Sheet1!C1*3' } },
        },
      },
    },
  }

  it('expands precedents across multiple hops and extracts cross-sheet refs', () => {
    const lvl1 = collectPrecedentsMultiLevel(source, 'Sheet1', { row: 0, column: 2 }, bounds, 1)
    expect(lvl1.arrows).toEqual([{ from: { row: 0, column: 1 }, to: { row: 0, column: 2 } }])
    expect(lvl1.crossSheetRefs).toHaveLength(0)

    const lvl3 = collectPrecedentsMultiLevel(source, 'Sheet1', { row: 0, column: 2 }, bounds, 3)
    expect(lvl3.arrows).toHaveLength(2)
    expect(lvl3.crossSheetRefs).toHaveLength(1)
    expect(lvl3.crossSheetRefs[0]!.displayRef).toBe('Sheet2!A1')
    expect(lvl3.crossSheetRefs[0]!.direction).toBe('precedent')
  })

  it('expands dependents across multiple hops and captures cross-sheet dependents', () => {
    const dep3 = collectDependentsMultiLevel(source, 'Sheet1', { row: 0, column: 0 }, 3)
    expect(dep3.arrows).toEqual([
      { from: { row: 0, column: 0 }, to: { row: 0, column: 1 } },
      { from: { row: 0, column: 1 }, to: { row: 0, column: 2 } },
    ])
    expect(dep3.crossSheetRefs).toHaveLength(1)
    expect(dep3.crossSheetRefs[0]!.displayRef).toBe('Sheet2!B1')
    expect(dep3.crossSheetRefs[0]!.direction).toBe('dependent')
  })
})

describe('P2-04b: Table auto-expand, calculated columns & Total Row dropdown', () => {
  const tableA: AutoExpandTableDescriptor = {
    id: 't1',
    name: 'SalesTable',
    area: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 },
    headerRow: true,
    totalsRow: false,
  }

  it('detects adjacent row and column expansion and avoids overlaps', () => {
    const rowMatch = detectTableAutoExpand([tableA], 4, 1)
    expect(rowMatch?.direction).toBe('row')
    expect(rowMatch?.nextArea.endRow).toBe(4)

    const colMatch = detectTableAutoExpand([tableA], 2, 3)
    expect(colMatch?.direction).toBe('column')
    expect(colMatch?.nextArea.endColumn).toBe(3)

    // Gap row does not expand
    expect(detectTableAutoExpand([tableA], 5, 1)).toBeNull()

    // Totals row prevents row auto-expand below totals band
    expect(detectTableAutoExpand([{ ...tableA, totalsRow: true }], 4, 1)).toBeNull()
  })

  it('shifts relative row refs and plans calculated column auto-fill for empty columns', () => {
    expect(shiftFormulaRowRefs('=B2*$C$1+"A2"', 3)).toBe('=B5*$C$1+"A2"')
    const fills = planCalculatedColumnFill(
      tableA.area,
      { headerRow: true, totalsRow: false },
      1,
      2,
      '=A2*B2',
      ['=A2*B2', null, ''],
    )
    expect(fills).toEqual([
      { row: 2, column: 2, formula: '=A3*B3' },
      { row: 3, column: 2, formula: '=A4*B4' },
    ])

    // Non-empty column does not auto-overwrite existing data
    expect(
      planCalculatedColumnFill(tableA.area, { headerRow: true, totalsRow: false }, 1, 2, '=A2*B2', [
        '=A2*B2',
        99,
        null,
      ]),
    ).toEqual([])
  })

  it('supports all 9 Excel Total Row dropdown functions', () => {
    expect(TABLE_TOTAL_FUNCTIONS.map((f) => f.code)).toEqual([
      null,
      101,
      103,
      102,
      104,
      105,
      109,
      107,
      110,
    ])
    const areaWithTotals = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 }
    expect(buildTotalRowFormula(109, 2, areaWithTotals, true)).toBe('=SUBTOTAL(109,C2:C4)')
    expect(buildTotalRowFormula(101, 1, areaWithTotals, true)).toBe('=SUBTOTAL(101,B2:B4)')
    expect(buildTotalRowFormula(null, 2, areaWithTotals, true)).toBeNull()
  })
})

describe('P2-04c: Pivot drill-down, +/- collapse & GETPIVOTDATA', () => {
  const sampleSource = [
    ['Region', 'Product', 'Sales'],
    ['East', 'Alpha', 100],
    ['East', 'Beta', 200],
    ['West', 'Alpha', 150],
    ['West', 'Beta', 50],
  ]

  const samplePivot: PivotDefinition = {
    sourceSheet: 'Data',
    sourceRef: 'A1:C5',
    outputRef: 'E1:F7',
    firstDataRow: 1,
    firstDataCol: 2,
    fields: [
      { name: 'Region', sharedItems: ['East', 'West'] },
      { name: 'Product', sharedItems: ['Alpha', 'Beta'] },
      { name: 'Sales', sharedItems: [] },
    ],
    fieldItems: [
      [
        { x: 0, hidden: false },
        { x: 1, hidden: false },
      ],
      [
        { x: 0, hidden: false },
        { x: 1, hidden: false },
      ],
      [],
    ],
    rowFields: [0, 1],
    colFields: [],
    pageFields: [],
    dataFields: [{ name: 'Sum of Sales', field: 2, subtotal: 'sum' }],
    rowLines: [
      { t: 'data', depth: 2, members: [0, 0], dataField: 0 },
      { t: 'data', depth: 2, members: [0, 1], dataField: 0 },
      { t: 'subtotal', depth: 1, members: [0, null], dataField: 0 },
      { t: 'data', depth: 2, members: [1, 0], dataField: 0 },
      { t: 'data', depth: 2, members: [1, 1], dataField: 0 },
      { t: 'subtotal', depth: 1, members: [1, null], dataField: 0 },
      { t: 'grand', depth: 0, members: [null, null], dataField: 0 },
    ],
    colLines: [{ t: 'grand', depth: 0, members: [], dataField: 0 }],
    filters: [],
    unsupported: [],
  }

  beforeEach(() => {
    clearRegisteredPivotTables()
  })

  it('drills down to exact matching records for detail, subtotal, and grand total cells', () => {
    const detail = drillDownPivotCell(samplePivot, 1, 0, sampleSource)
    expect(detail.headers).toEqual(['Region', 'Product', 'Sales'])
    expect(detail.rows).toEqual([['East', 'Beta', 200]])

    const subtotal = drillDownPivotCell(samplePivot, 2, 0, sampleSource)
    expect(subtotal.rows).toEqual([
      ['East', 'Alpha', 100],
      ['East', 'Beta', 200],
    ])

    const grand = drillDownPivotCell(samplePivot, 6, 0, sampleSource)
    expect(grand.matchCount).toBe(4)
  })

  it('collapses and expands parent row groups with +/- markers', () => {
    const expanded = applyPivotCollapse(samplePivot, sampleSource, new Set())
    expect(expanded.rowLines).toHaveLength(7)
    expect(expanded.rowMarkers.every((m) => m.symbol === '-')).toBe(true)

    const eastKey = expanded.rowMarkers[0]!.key
    const collapsedKeys = togglePivotCollapseKey(new Set(), eastKey)
    const collapsed = applyPivotCollapse(samplePivot, sampleSource, collapsedKeys)
    // East's 2 detail rows hide; East subtotal stays with value 300 and '+' marker.
    expect(collapsed.rowLines).toHaveLength(5)
    expect(collapsed.data[0]?.[0]).toBe(300)
    expect(collapsed.rowMarkers.find((m) => m.key === eastKey)?.symbol).toBe('+')
  })

  it('evaluates GETPIVOTDATA against registered PivotTables', () => {
    registerPivotTable({
      sheetId: 's1',
      sheetName: 'Report',
      outputBounds: { startRow: 0, endRow: 6, startColumn: 4, endColumn: 5 },
      definition: samplePivot,
      sourceRows: sampleSource,
    })

    const fn = new GetPivotData('GETPIVOTDATA')
    const grand = fn.calculate(
      StringValueObject.create('Sales'),
      StringValueObject.create('Report!E1'),
    )
    expect(grand.getValue()).toBe(500)

    const eastBeta = fn.calculate(
      StringValueObject.create('Sum of Sales'),
      StringValueObject.create('Report!E2'),
      StringValueObject.create('Region'),
      StringValueObject.create('East'),
      StringValueObject.create('Product'),
      StringValueObject.create('Beta'),
    )
    expect(eastBeta.getValue()).toBe(200)

    const missing = fn.calculate(
      StringValueObject.create('Sales'),
      StringValueObject.create('Report!E1'),
      StringValueObject.create('Region'),
      StringValueObject.create('North'),
    )
    expect(missing.isError()).toBe(true)
    expect(missing.getValue()).toBe(ErrorType.REF)

    const oddArgs = fn.calculate(
      StringValueObject.create('Sales'),
      StringValueObject.create('Report!E1'),
      StringValueObject.create('Region'),
    )
    expect(oddArgs.isError()).toBe(true)
    expect(oddArgs.getValue()).toBe(ErrorType.VALUE)
  })
})

describe('P2-04d: Sheet group editing, Ctrl+drag tab duplicate & persistent split pane', () => {
  it('detects Ctrl+drag (Win/Linux) and Option+drag (Mac) and resolves drop target', () => {
    expect(isTabDuplicateModifier({ ctrlKey: true, altKey: false }, false)).toBe(true)
    expect(isTabDuplicateModifier({ ctrlKey: false, altKey: true }, false)).toBe(false)
    expect(isTabDuplicateModifier({ ctrlKey: false, altKey: true }, true)).toBe(true)
    expect(isTabDuplicateModifier({ ctrlKey: true, altKey: false }, true)).toBe(false)

    const tabs = [
      { id: 's1', left: 0, width: 80 },
      { id: 's2', left: 80, width: 80 },
    ]
    expect(resolveTabDragTarget(tabs, 30, 's1')).toEqual({ sourceId: 's1', beforeId: 's1' })
    expect(resolveTabDragTarget(tabs, 100, 's1')).toEqual({ sourceId: 's1', beforeId: 's2' })
    expect(resolveTabDragTarget(tabs, 170, 's1')).toEqual({ sourceId: 's1', beforeId: null })
    expect(formatGroupBannerText('Budget.xlsx', ['s1'])).toBe('Budget.xlsx')
    expect(formatGroupBannerText('Budget.xlsx', ['s1', 's2'])).toBe('Budget.xlsx [Group]')
  })

  it('mirrors cell mutations across grouped sheets without recursion', () => {
    const listeners: Array<(cmd: { id?: string; params?: unknown }) => void> = []
    const mirrored: Array<{ id: string; params: Record<string, unknown> }> = []
    const fakeApi = {
      onCommandExecuted: (cb: (cmd: { id?: string; params?: unknown }) => void) => {
        listeners.push(cb)
        return {
          dispose: () => {
            listeners.length = 0
          },
        }
      },
      getActiveWorkbook: () => ({
        getSheetBySheetId: (id: string) => ({ id }),
      }),
      syncExecuteCommand: (id: string, params: Record<string, unknown>) => {
        mirrored.push({ id, params })
        // Re-emit into listeners to verify re-entrancy guard prevents infinite recursion.
        for (const fn of listeners) fn({ id, params })
        return true
      },
    }

    const handle = installSheetGroupEditing(fakeApi as never, () => ['s1', 's2', 's3'])
    for (const fn of listeners) {
      fn({
        id: 'sheet.mutation.set-range-values',
        params: { unitId: 'u1', subUnitId: 's1', cellValue: { 0: { 0: { v: 'Hello' } } } },
      })
    }
    expect(mirrored.map((m) => m.params.subUnitId)).toEqual(['s2', 's3'])
    handle.dispose()
  })

  it('serializes, parses, and drags persistent 4-quadrant split pane metadata', () => {
    const pane = freezeSpecToSplitPane({ startRow: 5, startColumn: 3, ySplit: 5, xSplit: 3 })
    const xml = serializeSplitPaneXml(pane)
    expect(xml).toBe(
      '<pane xSplit="3" ySplit="5" topLeftCell="D6" activePane="bottomRight" state="split"/>',
    )

    const parsed = parseSplitPaneXml(xml)
    expect(parsed).not.toBeNull()
    expect(parsed!.xSplit).toBe(3)
    expect(parsed!.ySplit).toBe(5)
    expect(parsed!.state).toBe('split')
    expect(parsed!.topLeftCell).toBe('D6')
    expect(parseSplitPaneXml('<pane xSplit="2" ySplit="2" state="frozen"/>')).toBeNull()

    const dragged = computeDraggedSplit(
      { startRow: 5, startColumn: 3, ySplit: 5, xSplit: 3 },
      'rows',
      2,
      100,
    )
    expect(dragged.ySplit).toBe(7)
    expect(dragged.startRow).toBe(7)
    const collapsed = computeDraggedSplit(dragged, 'rows', -10, 100)
    expect(collapsed.ySplit).toBe(0)
    expect(collapsed.startRow).toBe(-1)
  })
})
