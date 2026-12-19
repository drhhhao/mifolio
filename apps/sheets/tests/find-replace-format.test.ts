import { describe, expect, it } from 'vitest'
import { BooleanNumber, type IStyleData, type Workbook } from '@univerjs/core'
import { FindBy, FindDirection, FindScope } from '@univerjs/find-replace'

import {
  buildFormatReplacePatch,
  cellMatchesFormat,
  describeFormatFilter,
  findCellsMatchingFormat,
  groupFindRowsBySheet,
  hasFormatFilter,
} from '../src/renderer/find-replace-session'

interface FakeCell {
  v?: string | number | boolean | null
  f?: string
  s?: string | IStyleData
}

function makeFakeWorkbook(
  sheets: Record<string, { name: string; cells: Record<string, FakeCell> }>,
  styles: Record<string, IStyleData> = {},
): Workbook {
  const sheetList = Object.entries(sheets).map(([sheetId, def]) => ({
    getSheetId: () => sheetId,
    getName: () => def.name,
    getCellRaw: (r: number, c: number) => def.cells[`${r}:${c}`],
    getCellMatrix: () => ({
      forValue: (cb: (row: number, col: number) => void) => {
        for (const key of Object.keys(def.cells)) {
          const [r, c] = key.split(':').map(Number)
          cb(r!, c!)
        }
      },
    }),
  }))

  return {
    getUnitId: () => 'unit-1',
    getActiveSheet: () => sheetList[0],
    getSheets: () => sheetList,
    getSheetBySheetId: (id: string) => sheetList.find((s) => s.getSheetId() === id) ?? null,
    getStyles: () => ({
      get: (id: string) => styles[id] ?? null,
    }),
  } as unknown as Workbook
}

describe('Find & Replace format matching and Ctrl+A selection grouping', () => {
  it('detects active format filters and describes them clearly', () => {
    expect(hasFormatFilter({})).toBe(false)
    expect(describeFormatFilter({})).toBe('No Format Set')
    expect(hasFormatFilter({ bold: true })).toBe(true)
    expect(
      describeFormatFilter({
        bold: true,
        italic: false,
        fillColor: '#ffeb9c',
        numberFormat: '0.0%',
      }),
    ).toBe('Bold, Not Italic, Fill #FFEB9C, Fmt 0.0%')
  })

  it('matches cell styles against Bold, Italic, Font Color, Fill Color, and Number Format', () => {
    const style: IStyleData = {
      bl: BooleanNumber.TRUE,
      it: BooleanNumber.FALSE,
      cl: { rgb: '#c00000' },
      bg: { rgb: '#FFF2CC' },
      n: { pattern: '#,##0.00' },
    }
    expect(
      cellMatchesFormat(style, {
        bold: true,
        italic: false,
        fontColor: '#C00000',
        fillColor: '#fff2cc',
        numberFormat: '#,##0.00',
      }),
    ).toBe(true)
    expect(cellMatchesFormat(style, { bold: false })).toBe(false)
    expect(cellMatchesFormat(style, { fillColor: '#00ff00' })).toBe(false)
  })

  it('supports format-only search when Find text is empty across sheet or workbook', () => {
    const wb = makeFakeWorkbook(
      {
        s1: {
          name: 'Sheet1',
          cells: {
            '0:0': { v: 'Total', s: 'boldYellow' },
            '1:0': { v: 100, s: 'plain' },
            '2:1': { v: 250, s: 'boldYellow' },
          },
        },
        s2: {
          name: 'Sheet2',
          cells: {
            '0:2': { v: 'Summary', s: 'boldYellow' },
          },
        },
      },
      {
        boldYellow: { bl: BooleanNumber.TRUE, bg: { rgb: '#FFFF00' } },
        plain: { bl: BooleanNumber.FALSE },
      },
    )

    // Empty query + format filter on active sheet
    const sheetOnly = findCellsMatchingFormat(wb, {
      query: '',
      format: { bold: true, fillColor: '#ffff00' },
      scope: FindScope.SUBUNIT,
      direction: FindDirection.ROW,
      findBy: FindBy.VALUE,
      caseSensitive: false,
      matchesTheWholeCell: false,
    })
    expect(sheetOnly.total).toBe(2)
    expect(sheetOnly.rows.map((r) => `${r.sheetName}!${r.address}`)).toEqual([
      'Sheet1!A1',
      'Sheet1!B3',
    ])

    // Whole workbook scope + text filter combined with format filter
    const wbCombined = findCellsMatchingFormat(wb, {
      query: 'sum',
      format: { bold: true },
      scope: FindScope.UNIT,
      direction: FindDirection.ROW,
      findBy: FindBy.VALUE,
      caseSensitive: false,
      matchesTheWholeCell: false,
    })
    expect(wbCombined.total).toBe(1)
    expect(wbCombined.rows[0]?.address).toBe('C1')
    expect(wbCombined.rows[0]?.sheetName).toBe('Sheet2')

    // Ctrl+A grouping returns non-contiguous RangeBounds per sheet
    const grouped = groupFindRowsBySheet(sheetOnly.rows)
    expect(grouped.get('s1')).toEqual([
      { startRow: 0, startColumn: 0, endRow: 0, endColumn: 0 },
      { startRow: 2, startColumn: 1, endRow: 2, endColumn: 1 },
    ])
  })

  it('builds Replace with Format style patches accurately', () => {
    expect(
      buildFormatReplacePatch({
        bold: true,
        italic: false,
        fontColor: '#1f5aa8',
        fillColor: '#eaf7ef',
        numberFormat: '0.0%',
      }),
    ).toEqual({
      bl: BooleanNumber.TRUE,
      it: BooleanNumber.FALSE,
      cl: { rgb: '#1f5aa8' },
      bg: { rgb: '#eaf7ef' },
      n: { pattern: '0.0%' },
    })
  })
})
