// Expected orders are what Excel (zh-CN) produces for the same cells.
import {
  CellValueType,
  ICommandService,
  LocaleType,
  LogLevel,
  Univer,
  UniverInstanceType,
  type ICellData,
  type Workbook,
} from '@univerjs/core'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsSortPlugin } from '@univerjs/sheets-sort'
import { afterEach, describe, expect, it } from 'vitest'

import { computeCustomSortOrder, createSortLevel } from '../src/renderer/CustomSortDialog'
import { dedupeRows, typedDedupeValues } from '../src/renderer/dedupe'
import { installExcelSortOrder, planExcelSort } from '../src/renderer/excel-parity/sort-order'
import type { UniverRuntime } from '../src/renderer/univer-state'

const text = (v: string): ICellData => ({ v, t: CellValueType.STRING })
const num = (v: number): ICellData => ({ v, t: CellValueType.NUMBER })
const bool = (v: boolean): ICellData => ({ v: v ? 1 : 0, t: CellValueType.BOOLEAN })

let univer: Univer | null = null
afterEach(() => univer?.dispose())

async function open(rows: (ICellData | null)[][]) {
  univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsSortPlugin)
  const cellData: Record<number, Record<number, ICellData>> = {}
  rows.forEach((row, r) =>
    row.forEach((cell, c) => {
      if (cell) (cellData[r] ??= {})[c] = cell
    }),
  )
  const workbook = univer.createUnit<object, Workbook>(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 30, columnCount: 8, cellData } },
  })
  await new Promise((resolve) => setTimeout(resolve, 0))
  installExcelSortOrder({ univer } as unknown as UniverRuntime)
  const worksheet = workbook.getSheetBySheetId('s1')!
  const column = (index: number, count: number) =>
    Array.from({ length: count }, (_, row) => worksheet.getCellRaw(row, index)?.v)
  const sort = (range: object, colIndex: number, type: 'asc' | 'desc', hasTitle: boolean) =>
    univer!
      .__getInjector()
      .get(ICommandService)
      .executeCommand('sheet.command.sort-range', {
        unitId: 'wb',
        subUnitId: 's1',
        range,
        orderRules: [{ type, colIndex }],
        hasTitle,
      })
  return { worksheet, column, sort }
}

const range = (startRow: number, endRow: number, startColumn: number, endColumn: number) => ({
  startRow,
  endRow,
  startColumn,
  endColumn,
})

describe('data sorting like Excel', () => {
  it('orders numbers, text by pinyin, logicals, then blanks', async () => {
    const cells = [
      text('张三'),
      bool(true),
      text('李四'),
      null,
      text('apple'),
      text('Apple'),
      num(10),
      text('王五'),
      text('阿明'),
      bool(false),
      num(2),
      text("o'neil"),
      text('one'),
    ]
    const { column, sort } = await open(cells.map((cell) => [cell]))
    await sort(range(0, cells.length - 1, 0, 0), 0, 'asc', false)
    expect(column(0, cells.length)).toEqual([
      2,
      10,
      'apple',
      'Apple',
      // the apostrophe is ignored, so "oneil" follows "one"
      'one',
      "o'neil",
      '阿明',
      '李四',
      '王五',
      '张三',
      0,
      1,
      undefined,
    ])
  })

  it('grows a single cell to its region, keeps the header and uses the active column', async () => {
    const { worksheet } = await open([
      [text('Name'), text('Score'), text('Grp')],
      [text('b'), num(2), text('x')],
      [text('a'), num(3), text('y')],
      [text('c'), num(1), text('x')],
    ])
    expect(planExcelSort(worksheet, range(2, 2, 1, 1), 1)).toEqual({
      range: range(0, 3, 0, 2),
      column: 1,
      hasTitle: true,
    })
  })

  it('treats an all-text column as data', async () => {
    const { worksheet } = await open([[text('pear')], [text('apple')], [text('fig')]])
    expect(planExcelSort(worksheet, range(0, 2, 0, 0), 0)).toMatchObject({ hasTitle: false })
  })

  it('does not sort numeric text naturally in the custom sort dialog', () => {
    const matrix = [[{ value: 'a2' }], [{ value: 'a10' }], [{ value: '王五' }], [{ value: '阿明' }]]
    const order = computeCustomSortOrder(matrix, {
      hasHeader: false,
      levels: [createSortLevel(0, { sortOn: 'value', order: 'asc' })],
      options: { caseSensitive: false, orientation: 'topToBottom' },
    })
    expect(order).toEqual([1, 0, 3, 2])
  })
})

describe('remove duplicates', () => {
  it('keeps TRUE apart from 1', () => {
    const values = typedDedupeValues([[1], [1], [1]], (row) => row === 1)
    expect(dedupeRows(values, false)).toEqual({ rows: [[1], [true]], removed: 1 })
  })
})
