import { describe, expect, it } from 'vitest'

import { precheckStructuralDeletes } from '../src/renderer/op-executor'
import { applyAiTableRowDelete } from '../src/renderer/workbook-ops'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

const HEADER = 2

function state(): LazyWorkbookState {
  return {
    file: {
      sessionId: 'session-1',
      sheets: [{ id: 'sh1', name: 'Data', rowCount: 100, columnCount: 26, pivotRanges: [] }],
      visuals: [],
    },
    editJournal: {
      cells: new Map(),
      structuralOps: new Map(),
      sheets: { added: new Set(), removed: new Set() },
      tableAdds: [
        {
          sheetId: 'sh1',
          name: 'Sales',
          area: { startRow: HEADER, startColumn: 0, endRow: 8, endColumn: 3 },
          columnNames: ['A', 'B', 'C', 'D'],
        },
      ],
    },
  } as unknown as LazyWorkbookState
}

const workbook = {
  getSheets: () => [{ getSheetId: () => 'sh1', getSheetName: () => 'Data' }],
} as unknown as Parameters<typeof precheckStructuralDeletes>[1]

const op = (row: number, count = 1) =>
  ({ op: 'delete_table_row', sheetId: 'sh1', tableName: 'Sales', row, count }) as never

describe('delete_table_row addressing and D-H5 allowance', () => {
  it('deletes the 0-based sheet row below the table header and allows formula-referenced deletes', async () => {
    for (const row of [1, 2, 3]) {
      const calls: number[] = []
      const runtime = {
        univerAPI: {
          getActiveWorkbook: () => ({
            getSheetBySheetId: () => ({
              deleteRows: (rowIndex: number) => calls.push(rowIndex),
            }),
          }),
        },
      } as never
      applyAiTableRowDelete(runtime, state(), op(row, 1))
      expect(calls[0]).toBe(HEADER + row)
      expect(await precheckStructuralDeletes(state(), workbook, [op(row, 1)])).toBeNull()
    }
  })
})
