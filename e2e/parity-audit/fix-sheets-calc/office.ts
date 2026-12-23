// Builds an xlsx the way a save would (engine values as caches, inherited number
// formats, A1# formulas) for office.ps1 to open in Excel.
// Usage: npx tsx office.ts <out.xlsx> <expected.json>
import { writeFileSync } from 'node:fs'
import { CellValueType } from '@univerjs/core'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { blankXlsxBuffer } from '../../../packages/xlsx-gateway/src/gateway/csv-import-xlsx'
import {
  applyCellEditsToXlsx,
  type CellEdit,
} from '../../../packages/xlsx-gateway/src/gateway/xlsx-gateway'
import { evaluate, parseA1 } from './engine'

const inputs: [string, string | number, string?][] = [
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
  ['D2', 45322, 'yyyy-mm-dd'],
  ['E2', 0.5, '0%'],
  ['M1', 45306.75, 'dddd'],
  ['M2', 45306.75, 'h:mm AM/PM'],
  ['M3', 45306.75, '[$-804]h:mm AM/PM'],
  ['M4', 45306.75, '[DBNum1][$-804]yyyy"年"m"月"d"日"'],
  ['M5', 45306.75, 'yyyy-mm-dd aaaa'],
  ['M6', 7.25741561530799e306],
]
const formulas: [string, string][] = [
  ['F2', '=SORT(B2:B6)'],
  ['G2', '=SORT(A2:A6)'],
  ['H2', '=UNIQUE(A5:A6)'],
  ['I1', '=SUM(F2#)'],
  ['J2', '=F2#'],
  ['K1', '=EDATE(45322,1)'],
  ['K2', '=DATEVALUE("2024年1月15日")'],
  ['K3', '=SEARCH("?c","abcb")'],
  ['K4', '=AVERAGEA(A2:A3,B2:B3)'],
  ['K5', '=TEXT(45306,"aaaa")'],
  ['K6', '=TEXT(1234,"[DBNum1][$-804]G/通用格式")'],
  ['K7', '=TEXT(1234,"[DBNum2]")'],
  ['K8', '=TEXT(45306.75,"上午/下午h时mm分")'],
  ['K9', '="a"&1.0'],
  ['K10', '=POWER(-8,1/3)'],
  ['K11', '=DAY(60)'],
  ['K12', '=DATE(1900,2,29)'],
  ['K13', '=IF("","y","n")'],
  ['K14', '=IFERROR(Z9,"err")'],
  ['K15', '=LEFTB("苹果abc",3)'],
  ['K16', '=DOLLAR(1234.567)'],
  ['K17', '=D2+1'],
  ['K18', '=E2+E2'],
  ['K19', '=DATE(2024,1,1)'],
  ['K20', '=PMT(0.01,10,1000)'],
  ['K21', '=MATCH(40,B2:B6,0)'],
]

const [out, expectedPath] = process.argv.slice(2) as [string, string]

async function main() {
const { sheet, univer } = await evaluate({ data: {}, cases: [{ f: '=1' }] })
const wait = () => new Promise((resolve) => setTimeout(resolve, 2000))
for (const [cell, v, pattern] of inputs) {
  const t = typeof v === 'number' ? CellValueType.NUMBER : CellValueType.STRING
  sheet.getRange(cell).setValue({ v, t, ...(pattern ? { s: { n: { pattern } } } : {}) })
}
for (const [cell, f] of formulas) {
  sheet.getRange(cell).setFormula(f)
  if (cell === 'H2') await wait()
}
await wait()

const spilled = univer.__getInjector().get(FormulaDataModel).getArrayFormulaCellData()?.wb?.s1
const edits: CellEdit[] = []
const caches: { row: number; column: number; value: never }[] = []
const expected: { cell: string; value: unknown; pattern: string }[] = []
for (const [cell, v, pattern] of inputs) {
  const [row, column] = parseA1(cell)
  edits.push({
    sheetName: 'Sheet1',
    row,
    column,
    writeValue: true,
    cell: { value: v },
    ...(pattern ? { style: { numberFormat: pattern } } : {}),
  })
  if (cell.startsWith('M')) expected.push({ cell, value: v, pattern: pattern ?? '' })
}
for (const [cell, f] of formulas) {
  const [row, column] = parseA1(cell)
  const range = sheet.getRange(cell)
  const data = spilled?.[row]?.[column] ?? sheet.getSheet().getCellRaw(row, column)
  const value = data?.t === CellValueType.BOOLEAN ? Boolean(data.v) : (data?.v ?? '')
  const pattern = range.getCellStyleData()?.n?.pattern ?? ''
  edits.push({
    sheetName: 'Sheet1',
    row,
    column,
    writeValue: true,
    cell: { value: null, formula: f },
    ...(pattern && pattern !== 'General' ? { style: { numberFormat: pattern } } : {}),
  })
  const isError = typeof value === 'string' && /^#[A-Z/0!?]+$/.test(value)
  caches.push({ row, column, value: (isError ? { error: value } : value) as never })
  expected.push({ cell, value, pattern })
}
const result = await applyCellEditsToXlsx(
  await blankXlsxBuffer('Sheet1'),
  edits,
  [],
  [],
  undefined,
  [],
  [],
  [],
  [],
  [],
  null,
  [],
  [],
  [{ sheetName: 'Sheet1', cells: caches }],
)
writeFileSync(out, result.buffer)
writeFileSync(expectedPath, JSON.stringify(expected))
process.exit(0)
}
void main()
