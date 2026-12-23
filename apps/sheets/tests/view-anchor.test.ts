import { describe, expect, it, vi } from 'vitest'
import type { FWorkbook } from '@univerjs/sheets/facade'

import { readViewAnchor, resolveViewAnchor, showViewAnchor } from '../src/renderer/view-anchor'

function fakeSheet(id: string, name: string) {
  const activate = vi.fn()
  return {
    getSheetId: () => id,
    getSheetName: () => name,
    getMaxRows: () => 100,
    getMaxColumns: () => 26,
    getSheet: () => ({ getFreeze: () => ({ xSplit: 0, ySplit: 1 }) }),
    getRange: vi.fn(() => ({ activate })),
    scrollToCell: vi.fn(),
    activate,
  }
}

function fakeWorkbook(sheets: ReturnType<typeof fakeSheet>[], active = sheets[0]!) {
  return {
    getActiveSheet: () => active,
    getActiveRange: () => ({ getRow: () => 41, getColumn: () => 2 }),
    getScrollStateBySheetId: () => ({ sheetViewStartRow: 29, sheetViewStartColumn: 0 }),
    getSheetBySheetId: (id: string) => sheets.find((s) => s.getSheetId() === id) ?? null,
    getSheets: () => sheets,
    setActiveSheet: vi.fn(),
  }
}

const asWorkbook = (fake: ReturnType<typeof fakeWorkbook>) => fake as unknown as FWorkbook

describe('sheet view anchor', () => {
  it('records the sheet, the selected cell and the top-left cell below the freeze', () => {
    expect(readViewAnchor(asWorkbook(fakeWorkbook([fakeSheet('s1', 'Data')])))).toEqual({
      sheetId: 's1',
      sheetName: 'Data',
      row: 41,
      column: 2,
      viewRow: 30,
      viewColumn: 0,
    })
  })

  it('puts the sheet, selection and scroll back', () => {
    const second = fakeSheet('s2', 'Summary')
    const workbook = fakeWorkbook([fakeSheet('s1', 'Data'), second])
    const target = resolveViewAnchor(asWorkbook(workbook), {
      sheetId: 's2',
      row: 41,
      column: 2,
      viewRow: 30,
      viewColumn: 1,
    })!
    showViewAnchor(asWorkbook(workbook), target)
    expect(workbook.setActiveSheet).toHaveBeenCalledWith(second)
    expect(second.getRange).toHaveBeenCalledWith(41, 2, 1, 1)
    expect(second.scrollToCell).toHaveBeenCalledWith(30, 1)
  })

  it('finds a renumbered sheet by name and clamps to what it still holds', () => {
    const workbook = fakeWorkbook([fakeSheet('new-id', 'Data')])
    const target = resolveViewAnchor(asWorkbook(workbook), {
      sheetId: 'old-id',
      sheetName: 'Data',
      row: 500,
      column: 99,
      viewRow: 480,
      viewColumn: 30,
    })!
    expect(target.anchor).toMatchObject({ row: 99, column: 25, viewRow: 99, viewColumn: 25 })
  })

  it('gives nothing to show when the sheet is gone', () => {
    const workbook = fakeWorkbook([fakeSheet('s1', 'Data')])
    const anchor = { sheetId: 'gone', row: 0, column: 0, viewRow: 0, viewColumn: 0 }
    expect(resolveViewAnchor(asWorkbook(workbook), anchor)).toBeNull()
  })
})
