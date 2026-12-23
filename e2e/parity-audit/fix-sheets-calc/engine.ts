// Scratch harness: evaluates a case list in the headless Univer formula engine with the
// app's formula patches installed. Usage: npx tsx engine.ts <cases.json> <out.json> [--bare]
import { readFileSync, writeFileSync } from 'node:fs'
import { CellValueType, LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { FormulaDataModel, IFunctionService, UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { installExcel365Aggregators } from '../../../apps/sheets/src/renderer/excel-365-aggregators'
import { installExcel365Functions } from '../../../apps/sheets/src/renderer/excel-365-functions'
import { installIfsEmptySetFix } from '../../../apps/sheets/src/renderer/ifs-empty-set'
import { installFormulaLexerFix } from '../../../apps/sheets/src/renderer/formula-lexer-fix'
import { installFormulaNullResultFix } from '../../../apps/sheets/src/renderer/formula-null-result'
import { installLookupArrayVectorFix } from '../../../apps/sheets/src/renderer/lookup-vector'
import { installRateFallback } from '../../../apps/sheets/src/renderer/rate-function'
import { installCriteriaCompareCacheFix } from '../../../apps/sheets/src/renderer/criteria-compare-cache'

export type CellSpec = number | string | boolean | null | { f: string }
export interface Case {
  f: string
  cat?: string
}
export interface CaseFile {
  data: Record<string, CellSpec>
  names?: Record<string, string>
  cases: Case[]
}

export const BLOCK_ROWS = 12
export const BLOCK_COLS = 8
export const FIRST_COL = 13 // column N

export function parseA1(a1: string): [number, number] {
  const m = /^([A-Z]+)(\d+)$/.exec(a1)!
  let col = 0
  for (const ch of m[1]!) col = col * 26 + (ch.charCodeAt(0) - 64)
  return [Number(m[2]) - 1, col - 1]
}

function toCell(spec: CellSpec): Record<string, unknown> | null {
  if (spec === null) return null
  if (typeof spec === 'number') return { v: spec, t: CellValueType.NUMBER }
  if (typeof spec === 'boolean') return { v: spec ? 1 : 0, t: CellValueType.BOOLEAN }
  if (typeof spec === 'string') return { v: spec, t: CellValueType.STRING }
  return { f: spec.f }
}

export async function evaluate(file: CaseFile, bare = false) {
  const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  const rowCount = file.cases.length * BLOCK_ROWS + 100
  const cellData: Record<number, Record<number, unknown>> = {}
  for (const [a1, spec] of Object.entries(file.data)) {
    const [r, c] = parseA1(a1)
    const cell = toCell(spec)
    if (cell) (cellData[r] ??= {})[c] = cell
  }
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Sheet1', rowCount, columnCount: 40, cellData } },
  })
  const runtime = { univer, univerAPI: FUniver.newAPI(univer) } as never
  if (!bare) {
    installExcel365Aggregators(runtime)
    installExcel365Functions(runtime)
    installIfsEmptySetFix(runtime)
    installFormulaLexerFix(runtime)
    installLookupArrayVectorFix(runtime)
    installRateFallback(runtime)
    installCriteriaCompareCacheFix()
  }
  await new Promise((r) => setTimeout(r, 30))
  if (!bare) installFormulaNullResultFix(runtime)
  const parity = bare
    ? null
    : await import('../../../apps/sheets/src/renderer/excel-parity').catch((error) => {
        if (String(error).includes('Cannot find module')) return null
        throw error
      })
  parity?.installFormulaParity(runtime)
  await new Promise((r) => setTimeout(r, 30))
  const api = (runtime as { univerAPI: FUniver }).univerAPI
  const sheet = api.getActiveWorkbook()!.getActiveSheet()
  const formula = api.getFormula()
  const waitCalc = () =>
    new Promise<void>((resolve) => {
      let done = false
      let timer: NodeJS.Timeout
      const finish = () => {
        if (done) return
        done = true
        sub.dispose()
        resolve()
      }
      const sub = formula.calculationEnd(() => {
        clearTimeout(timer)
        timer = setTimeout(finish, 800)
      })
      timer = setTimeout(finish, 30000)
    })
  for (const [name, ref] of Object.entries(file.names ?? {})) {
    ;(api.getActiveWorkbook() as never as { insertDefinedName(n: string, r: string): void }).insertDefinedName(name, ref)
  }
  const chunk = 40
  for (let at = 0; at < file.cases.length; at += chunk) {
    const pending = waitCalc()
    file.cases.slice(at, at + chunk).forEach((c, i) => {
      sheet.getRange((at + i) * BLOCK_ROWS, FIRST_COL).setValues([[{ f: c.f }]])
    })
    await pending
  }
  const model = sheet.getSheet()
  const spilled = univer.__getInjector().get(FormulaDataModel).getArrayFormulaCellData()?.wb?.s1
  const spillAt = (row: number, column: number) => spilled?.[row]?.[column]
  const results = file.cases.map((c, i) => {
    const top = i * BLOCK_ROWS
    const grid: (string | number | boolean | null)[][] = []
    for (let r = 0; r < BLOCK_ROWS - 1; r += 1) {
      const line: (string | number | boolean | null)[] = []
      for (let col = 0; col < BLOCK_COLS; col += 1) {
        const raw = model.getCellRaw(top + r, FIRST_COL + col)
        const cell = spillAt(top + r, FIRST_COL + col) ?? raw
        if (!cell || cell.v === undefined || cell.v === null) line.push(null)
        else if (cell.t === CellValueType.BOOLEAN) line.push(cell.v === 1 || cell.v === true)
        else line.push(cell.v as string | number)
      }
      grid.push(line)
    }
    return { f: c.f, cat: c.cat, grid, custom: model.getCellRaw(top, FIRST_COL)?.custom }
  })
  const functionNames = [
    ...(univer.__getInjector().get(IFunctionService).getExecutors() as Map<string, unknown>).keys(),
  ]
  return { results, functionNames, runtime, sheet, univer }
}

const [casesPath, outPath] = process.argv.slice(2)
if (casesPath && outPath && process.argv[1]?.endsWith('engine.ts')) {
  const file = JSON.parse(readFileSync(casesPath, 'utf8')) as CaseFile
  evaluate(file, process.argv.includes('--bare')).then(({ results, functionNames }) => {
    writeFileSync(outPath, JSON.stringify({ results, functionNames }))
    process.exit(0)
  })
}
