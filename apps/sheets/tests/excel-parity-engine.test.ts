// Expected values are what Excel (zh-CN) computes for the same inputs, read
// back through its object model.
import { CellValueType, LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { FormulaDataModel, UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installFormulaParity, type CircularCell } from '../src/renderer/excel-parity'
import { installFormulaNullResultFix } from '../src/renderer/formula-null-result'
import type { UniverRuntime } from '../src/renderer/univer-state'

const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

// A2:A6 text, B2:B6 numbers, C2 text digits, D2 a date, E2 a percentage.
const data: [string, string | number][] = [
  ['A2', '王五'],
  ['A3', 'banana'],
  ['A4', '阿明'],
  ['A5', 'Apple'],
  ['A6', 'apple'],
  ['B2', 30],
  ['B3', 10],
  ['B4', 40],
  ['B5', 20],
  ['B6', 50],
]

const scalars: [cell: string, formula: string, expected: string | number][] = [
  ['G1', '=MATCH(40,B2:B6,0)', 3],
  ['G2', '=EDATE(45322,1)', 45351],
  ['G3', '=DATEVALUE("2024年1月15日")', 45306],
  ['G4', '=SEARCH("?c","abcb")', 2],
  ['G5', '=AVERAGEA(C2:C2,B2:B2)', 15],
  ['G6', '=TEXT(45306,"aaaa")', '星期一'],
  ['G7', '=TEXT(1234,"[DBNum1][$-804]G/通用格式")', '一千二百三十四'],
  ['G8', '=TEXT(1234,"[DBNum2]")', '壹仟贰佰叁拾肆'],
  ['G9', '=TEXT(45306.75,"上午/下午h时mm分")', '下午6时00分'],
  ['G10', '=TEXT(1000000000000,"[DBNum1]")', '一兆'],
  ['G11', '="a"&1.0', 'a1'],
  ['G12', '=POWER(-8,1/3)', -2],
  ['G13', '=DAY(60)', 29],
  ['G14', '=DATE(1900,2,29)', 60],
  ['G15', '=IF("","y","n")', '#VALUE!'],
  ['G16', '=IFERROR(Z9,"err")', 0],
  ['G17', '=LEFTB("苹果abc",3)', '苹 '],
  ['G18', '=DOLLAR(1234.567)', '¥1,234.57'],
  ['G19', '=12345678901234567890+0', 12345678901234500000],
  ['G20', '=-0.0000000001', -1e-10],
]

describe('formula engine parity with Excel', () => {
  let univer: Univer
  let api: FUniver
  const installed: { dispose(): void }[] = []
  const circular: CircularCell[] = []

  const sheet = () => api.getActiveWorkbook()!.getActiveSheet()
  const cellAt = (cell: string) => sheet().getRange(cell).getCellData()
  const valueAt = (cell: string) => cellAt(cell)?.v
  /** The values of a spilled result, read from the engine's array data. */
  const spillAt = (row: number, column: number, rows: number) => {
    const model = univer.__getInjector().get(FormulaDataModel)
    const cells = model.getArrayFormulaCellData()['wb']?.['s1']
    return Array.from({ length: rows }, (_, i) => cells?.[row + i]?.[column]?.v)
  }

  beforeAll(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 60, columnCount: 30, cellData: {} } },
    })
    const runtime = { univer } as unknown as UniverRuntime
    installed.push(installFormulaNullResultFix(runtime))
    installed.push(
      installFormulaParity(runtime, {
        onCircularReference: (cells) => circular.push(...cells),
      }),
    )
    await wait(0)
    api = FUniver.newAPI(univer)
    for (const [cell, value] of data) sheet().getRange(cell).setValue(value)
    // A number stored as text, as imported files hold it.
    sheet().getRange('C2').setValue({ v: '1e3', t: CellValueType.STRING })
    sheet()
      .getRange('D2')
      .setValue({ v: 45322, s: { n: { pattern: 'yyyy-mm-dd' } } })
    sheet()
      .getRange('E2')
      .setValue({ v: 0.5, s: { n: { pattern: '0%' } } })
    // SORT and SORTBY go first: they must not reorder what others read.
    sheet().getRange('I2').setFormula('=SORT(B2:B6)')
    sheet().getRange('J2').setFormula('=SORT(A2:A6)')
    sheet().getRange('K2').setFormula('=UNIQUE(A5:A6)')
    for (const [cell, formula] of scalars) sheet().getRange(cell).setFormula(formula)
    await wait(1500)
    sheet().getRange('L1').setFormula('=SUM(I2#)')
    sheet().getRange('M1').setFormula('=L1+M1')
    sheet().getRange('N2').setFormula('=D2+1')
    sheet().getRange('N3').setFormula('=E2+E2')
    sheet().getRange('N4').setFormula('=DATE(2024,1,1)')
    sheet().getRange('N5').setFormula('=D2-D2')
    api.getActiveWorkbook()!.insertDefinedName('myRange', 'Sheet1!$B$2:$B$6')
    sheet().getRange('O1').setFormula('=SUM(myRange)')
    await wait(1500)
  }, 30_000)

  afterAll(() => {
    installed.reverse().forEach((disposable) => disposable.dispose())
    univer.dispose()
  })

  it.each(scalars)('%s %s', (cell, _formula, expected) => {
    if (typeof expected === 'number') expect(valueAt(cell)).toBeCloseTo(expected, 12)
    else expect(valueAt(cell)).toBe(expected)
  })

  it('sorts a copy of the range, so later lookups read the sheet order', () => {
    expect(spillAt(1, 8, 5)).toEqual([10, 20, 30, 40, 50])
    expect(valueAt('G1')).toBe(3)
  })

  it('sorts text like Excel: English before Chinese, pinyin, stable across case', () => {
    expect(spillAt(1, 9, 5)).toEqual(['Apple', 'apple', 'banana', '阿明', '王五'])
  })

  it('keeps one of two values differing only in case in UNIQUE', () => {
    expect(valueAt('K2')).toBe('Apple')
    expect(spillAt(2, 10, 1)).toEqual([undefined])
  })

  it('reads a spill range through A1#', () => {
    expect(valueAt('L1')).toBe(150)
  })

  it('gives 0 and reports the cell on a circular reference', () => {
    expect(valueAt('M1')).toBe(0)
    expect(circular).toContainEqual(expect.objectContaining({ row: 0, column: 12 }))
  })

  it('formats a General formula cell from what it references, once, at entry', () => {
    const pattern = (cell: string) => sheet().getRange(cell).getCellStyleData()?.n?.pattern
    expect(pattern('N2')).toBe('yyyy-mm-dd')
    expect(pattern('N3')).toBe('0%')
    expect(pattern('N4')).toBe('yyyy/m/d')
    expect(['', 'General']).toContain(pattern('N5') ?? '')
    expect(cellAt('N2')?.t).toBe(CellValueType.NUMBER)
  })

  it('recalculates a defined name after rows are inserted inside it', async () => {
    expect(valueAt('O1')).toBe(150)
    sheet().insertRowBefore(3)
    await wait(1500)
    expect(valueAt('O1')).toBe(150)
  }, 30_000)
})
