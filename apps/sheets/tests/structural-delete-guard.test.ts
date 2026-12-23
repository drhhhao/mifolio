import { describe, expect, it } from 'vitest'

import {
  structuralDeleteFormulaError,
  structuralDeleteFormulaErrorSync,
} from '../src/renderer/plan-operations'
import { applyStructuralOps } from '@mifolio/xlsx-gateway/gateway/xlsx-structure'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

function state(): LazyWorkbookState {
  return {
    file: {
      sessionId: 'session-1',
      sheets: [
        { id: 'sh1', name: 'Data', rowCount: 100, columnCount: 26, pivotRanges: [] },
        { id: 'sh2', name: 'Other', rowCount: 100, columnCount: 26, pivotRanges: [] },
      ],
      visuals: [],
    },
    editJournal: {
      cells: new Map(),
      structuralOps: new Map(),
      sheets: { added: new Set(), removed: new Set() },
    },
  } as unknown as LazyWorkbookState
}

const workbook = {
  getSheets: () => [
    {
      getSheetId: () => 'sh1',
      getSheetName: () => 'Data',
      getMaxRows: () => 20,
      getMaxColumns: () => 10,
      getRange: () => ({ getFormulas: () => [['=A3*2']] }),
    },
  ],
}

describe('D-H5: deleting rows/columns solely referenced by formulas is allowed', () => {
  it('does not block row or column deletions in async or sync guards', async () => {
    const delRow3 = { op: 'delete_rows' as const, sheetId: 'sh1', row: 3, count: 1 }
    const delColA = { op: 'delete_cols' as const, sheetId: 'sh1', column: 'A', count: 1 }
    expect(await structuralDeleteFormulaError(state(), workbook, delRow3)).toBeNull()
    expect(await structuralDeleteFormulaError(state(), workbook, delColA)).toBeNull()
    expect(structuralDeleteFormulaErrorSync(state(), workbook, delRow3)).toBeNull()
    expect(structuralDeleteFormulaErrorSync(state(), workbook, delColA)).toBeNull()
  })

  it('rewrites strictly-deleted row and column references to #REF! on save', () => {
    const xml =
      '<worksheet><sheetData>' +
      '<row r="1"><c r="B1"><f>A3*2</f><v>6</v></c><c r="C1"><f>SUM(A1:A3)</f><v>6</v></c></row>' +
      '<row r="3"><c r="A3"><v>3</v></c></row>' +
      '</sheetData></worksheet>'
    const afterRowDel = applyStructuralOps(xml, [{ kind: 'remove-rows', index: 2, count: 1 }], 'Data')
    expect(afterRowDel).toContain('<f>#REF!*2</f>')
    expect(afterRowDel).toContain('<f>SUM(A1:A2)</f>')

    const afterColDel = applyStructuralOps(xml, [{ kind: 'remove-cols', index: 0, count: 1 }], 'Data')
    expect(afterColDel).toContain('<f>#REF!*2</f>')
    expect(afterColDel).toContain('<f>SUM(#REF!)</f>')
  })
})
