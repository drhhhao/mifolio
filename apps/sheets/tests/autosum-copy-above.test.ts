import { describe, expect, it } from 'vitest'
import { CellValueType } from '@univerjs/core'

import {
  buildAutoSumFormulaDraft,
  detectAutoSumRange,
  isAutoSumNumericCell,
  isCellEmptyForAutoSum,
  resolveCopyAboveText,
  type CellProbe,
} from '../src/renderer/autosum-copy-above'

function gridLookup(cells: Record<string, CellProbe>): (r: number, c: number) => CellProbe {
  return (r, c) => cells[`${r}:${c}`]
}

describe('single-cell AutoSum detection (Alt+=)', () => {
  it('recognizes numeric cells and rejects headers, strings, booleans, and blanks', () => {
    expect(isAutoSumNumericCell({ v: 42 })).toBe(true)
    expect(isAutoSumNumericCell({ v: 0, t: CellValueType.NUMBER })).toBe(true)
    expect(isAutoSumNumericCell({ v: 12.5, f: '=A1+1' })).toBe(true)
    expect(isAutoSumNumericCell({ v: 'Total', t: CellValueType.STRING })).toBe(false)
    expect(isAutoSumNumericCell({ v: '123', t: CellValueType.FORCE_STRING })).toBe(false)
    expect(isAutoSumNumericCell({ v: 1, t: CellValueType.BOOLEAN })).toBe(false)
    expect(isAutoSumNumericCell(null)).toBe(false)
  })

  it('detects empty cells accurately', () => {
    expect(isCellEmptyForAutoSum(null)).toBe(true)
    expect(isCellEmptyForAutoSum({ v: null })).toBe(true)
    expect(isCellEmptyForAutoSum({ v: '' })).toBe(true)
    expect(isCellEmptyForAutoSum({ v: 0 })).toBe(false)
    expect(isCellEmptyForAutoSum({ f: '=SUM(A1:A2)' })).toBe(false)
    expect(isCellEmptyForAutoSum({ si: 'shared1' })).toBe(false)
  })

  it('detects contiguous numeric block immediately above, stopping at text header or blank', () => {
    const cellAt = gridLookup({
      '0:0': { v: 'Sales', t: CellValueType.STRING },
      '1:0': { v: 10 },
      '2:0': { v: 20 },
      '3:0': { v: 30 },
    })
    expect(detectAutoSumRange(4, 0, cellAt)).toEqual({
      startRow: 1,
      endRow: 3,
      startColumn: 0,
      endColumn: 0,
    })
  })

  it('falls back to contiguous numeric block immediately to the left when above is not numeric', () => {
    const cellAt = gridLookup({
      '2:0': { v: 'Q1', t: CellValueType.STRING },
      '2:1': { v: 100 },
      '2:2': { v: 200 },
      '2:3': { v: 300 },
    })
    expect(detectAutoSumRange(2, 4, cellAt)).toEqual({
      startRow: 2,
      endRow: 2,
      startColumn: 1,
      endColumn: 3,
    })
  })

  it('prefers numbers above over numbers to the left', () => {
    const cellAt = gridLookup({
      '1:2': { v: 5 },
      '2:1': { v: 9 },
    })
    expect(detectAutoSumRange(2, 2, cellAt)).toEqual({
      startRow: 1,
      endRow: 1,
      startColumn: 2,
      endColumn: 2,
    })
  })

  it('returns null when neither above nor left contains numbers', () => {
    expect(detectAutoSumRange(0, 0, gridLookup({}))).toBeNull()
    expect(detectAutoSumRange(3, 3, gridLookup({ '2:3': { v: 'Header' } }))).toBeNull()
  })

  it('builds the formula draft with exact range highlight offsets', () => {
    expect(
      buildAutoSumFormulaDraft('SUM', { startRow: 0, endRow: 9, startColumn: 0, endColumn: 0 }),
    ).toEqual({
      text: '=SUM(A1:A10)',
      selectStart: 5,
      selectEnd: 11,
    })
    expect(
      buildAutoSumFormulaDraft('AVERAGE', { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }),
    ).toEqual({
      text: '=AVERAGE(B2)',
      selectStart: 9,
      selectEnd: 11,
    })
    expect(buildAutoSumFormulaDraft('SUM', null)).toEqual({
      text: '=SUM()',
      selectStart: 5,
      selectEnd: 5,
    })
  })
})

describe('copy from cell above (Ctrl+\' / Ctrl+Shift+")', () => {
  it("copies direct formula verbatim on Ctrl+'", () => {
    expect(
      resolveCopyAboveText(
        { f: '=SUM(A1:A5)', v: 15 },
        { f: '=SUM(A1:A5)', v: 15 },
        'formula',
        () => null,
      ),
    ).toBe('=SUM(A1:A5)')
  })

  it("resolves shared-formula `si` follower on Ctrl+'", () => {
    expect(
      resolveCopyAboveText({ si: 'group-1', v: 42 }, { si: 'group-1', v: 42 }, 'formula', (si) =>
        si === 'group-1' ? '=B2*C2' : null,
      ),
    ).toBe('=B2*C2')
  })

  it("copies plain value on Ctrl+' when the cell above has no formula", () => {
    expect(resolveCopyAboveText({ v: 123 }, { v: 123 }, 'formula', () => null)).toBe('123')
  })

  it('copies evaluated value (not formula) on Ctrl+Shift+"', () => {
    expect(
      resolveCopyAboveText(
        { f: '=SUM(A1:A5)', v: 15 },
        { f: '=SUM(A1:A5)', v: 15 },
        'value',
        () => '=SUM(A1:A5)',
      ),
    ).toBe('15')
  })

  it('returns null when the cell above is empty', () => {
    expect(resolveCopyAboveText(null, null, 'formula', () => null)).toBeNull()
    expect(resolveCopyAboveText(null, null, 'value', () => null)).toBeNull()
  })
})
