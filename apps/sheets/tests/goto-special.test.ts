import { describe, expect, it } from 'vitest'

import {
  coalesceCellRanges,
  evaluateGoToSpecial,
  isExcelErrorValue,
  type SpecialCellInfo,
  type SpecialSheetSnapshot,
} from '../src/renderer/GoToDialog'

function makeSnapshot(
  cells: Record<string, SpecialCellInfo>,
  overrides: Partial<SpecialSheetSnapshot> = {},
): SpecialSheetSnapshot {
  return {
    rowCount: 10,
    colCount: 6,
    activeCell: { row: 1, col: 1 },
    getCell: (r, c) => cells[`${r}:${c}`],
    ...overrides,
  }
}

describe('Go To Special predicates', () => {
  const sheetCells: Record<string, SpecialCellInfo> = {
    '0:0': { value: 'Header', hasStyle: true },
    '0:1': { value: 'Amount', hasComment: true },
    '1:0': { value: 'Alpha', hasDataValidation: true },
    '1:1': { value: 42, hasConditionalFormat: true },
    '1:2': { value: true },
    '2:0': { value: '#DIV/0!' },
    '2:1': { value: 84, formula: '=B2*2' },
    '2:2': { value: '#REF!', formula: '=BAD()' },
    '3:0': { value: 'Result', formula: '="Result"' },
    '3:1': { value: false, formula: '=1>2' },
    // Separate region far away at (6, 4)
    '6:4': { value: 'Isolated' },
  }

  it('recognizes Excel error literals', () => {
    expect(isExcelErrorValue('#DIV/0!')).toBe(true)
    expect(isExcelErrorValue('#N/A')).toBe(true)
    expect(isExcelErrorValue('#SPILL!')).toBe(true)
    expect(isExcelErrorValue('normal text')).toBe(false)
  })

  it('finds Blanks inside an explicit multi-cell selection', () => {
    const snap = makeSnapshot(sheetCells, {
      selection: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 },
    })
    // (0,2) is the only blank cell inside A1:C3
    expect(evaluateGoToSpecial(snap, { kind: 'blanks' })).toEqual([
      { startRow: 0, endRow: 0, startColumn: 2, endColumn: 2 },
    ])
  })

  it('filters Constants and Formulas by Numbers / Text / Logicals / Errors subtypes', () => {
    const snap = makeSnapshot(sheetCells, {
      selection: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 },
    })

    // Constants -> Numbers only: (1,1)=42
    expect(
      evaluateGoToSpecial(snap, {
        kind: 'constants',
        valueTypes: { numbers: true, text: false, logicals: false, errors: false },
      }),
    ).toEqual([{ startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }])

    // Constants -> Errors only: (2,0)='#DIV/0!'
    expect(
      evaluateGoToSpecial(snap, {
        kind: 'constants',
        valueTypes: { numbers: false, text: false, logicals: false, errors: true },
      }),
    ).toEqual([{ startRow: 2, endRow: 2, startColumn: 0, endColumn: 0 }])

    // Formulas -> Numbers + Logicals: (2,1)=84 and (3,1)=false
    expect(
      evaluateGoToSpecial(snap, {
        kind: 'formulas',
        valueTypes: { numbers: true, text: false, logicals: true, errors: false },
      }),
    ).toEqual([{ startRow: 2, endRow: 3, startColumn: 1, endColumn: 1 }])

    // Formulas -> Errors only: (2,2)='#REF!'
    expect(
      evaluateGoToSpecial(snap, {
        kind: 'formulas',
        valueTypes: { numbers: false, text: false, logicals: false, errors: true },
      }),
    ).toEqual([{ startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 }])
  })

  it('finds Comments, Conditional Formats, Data Validation, Visible Cells, Current Region, and Last Cell', () => {
    const snap = makeSnapshot(sheetCells, {
      selection: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 },
      hiddenRows: new Set([1]),
      hiddenCols: new Set([2]),
    })

    expect(evaluateGoToSpecial(snap, { kind: 'comments' })).toEqual([
      { startRow: 0, endRow: 0, startColumn: 1, endColumn: 1 },
    ])
    expect(evaluateGoToSpecial(snap, { kind: 'conditionalFormats' })).toEqual([
      { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 },
    ])
    expect(evaluateGoToSpecial(snap, { kind: 'dataValidation' })).toEqual([
      { startRow: 1, endRow: 1, startColumn: 0, endColumn: 0 },
    ])

    // Visible cells in A1:C4 with row 1 and col 2 hidden -> A1:B1 and A3:B4
    expect(evaluateGoToSpecial(snap, { kind: 'visibleCells' })).toEqual([
      { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 },
      { startRow: 2, endRow: 3, startColumn: 0, endColumn: 1 },
    ])

    // Current region around (1,1) expands to A1:C4, stopping before isolated (6,4)
    expect(evaluateGoToSpecial(snap, { kind: 'currentRegion' })).toEqual([
      { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 },
    ])

    // Last cell across the sheet is (6,4)
    expect(evaluateGoToSpecial(snap, { kind: 'lastCell' })).toEqual([
      { startRow: 6, endRow: 6, startColumn: 4, endColumn: 4 },
    ])
  })

  it('coalesces adjacent cell coordinates into minimal rectangles', () => {
    expect(
      coalesceCellRanges([
        { row: 0, col: 0 },
        { row: 0, col: 1 },
        { row: 1, col: 0 },
        { row: 1, col: 1 },
        { row: 4, col: 3 },
      ]),
    ).toEqual([
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
      { startRow: 4, endRow: 4, startColumn: 3, endColumn: 3 },
    ])
  })
})
