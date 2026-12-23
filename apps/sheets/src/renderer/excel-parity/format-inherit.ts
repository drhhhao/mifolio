/**
 * Excel gives a General cell a number format when a formula is typed into it:
 * the format of the referenced cells through + and -, or the function's own
 * (dates for DATE, currency for PMT). The format is applied once, at entry, so
 * it is saved with the file and a later recalculation never changes it.
 */
import {
  IUniverInstanceService,
  numfmt,
  ObjectMatrix,
  type ICellData,
  type Workbook,
  type Worksheet,
} from '@univerjs/core'
import {
  RemoveNumfmtMutation,
  SetNumfmtMutation,
  SetRangeValuesCommand,
  SheetInterceptorService,
  transformCellsToRange,
  type ISetRangeValuesMutationParams,
} from '@univerjs/sheets'

import { journalSuppression, type UniverRuntime } from '../univer-state'

export interface InheritContext {
  /** The number format of a referenced cell (top-left of a range). */
  formatAt(sheetName: string | null, row: number, column: number): string | undefined
  currencySymbol(): string
  lang(): string
}

const MAX_CELLS = 10_000
const MAX_DEPTH = 16

const INHERITING_FUNCTIONS = new Set([
  'SUM',
  'AVERAGE',
  'MIN',
  'MAX',
  'ROUND',
  'ROUNDUP',
  'ROUNDDOWN',
  'INT',
  'TRUNC',
  'MEDIAN',
  'MOD',
])
const CURRENCY_FUNCTIONS = new Set([
  'PMT',
  'FV',
  'PV',
  'NPV',
  'IPMT',
  'PPMT',
  'SLN',
  'SYD',
  'DB',
  'DDB',
])
const PERCENT_FUNCTIONS = new Set(['IRR', 'RATE', 'MIRR'])

const isDateFormat = (pattern: string): boolean => {
  const { type } = numfmt.getFormatInfo(pattern)
  return type === 'date' || type === 'datetime' || type === 'time'
}

function functionFormat(name: string, context: InheritContext): string | undefined {
  const zh = context.lang().startsWith('zh')
  if (name === 'DATE' || name === 'TODAY') return zh ? 'yyyy/m/d' : 'm/d/yyyy'
  if (name === 'NOW') return zh ? 'yyyy/m/d h:mm' : 'm/d/yyyy h:mm'
  if (name === 'TIME') return 'h:mm AM/PM'
  if (PERCENT_FUNCTIONS.has(name)) return '0%'
  if (!CURRENCY_FUNCTIONS.has(name)) return undefined
  const symbol = context.currencySymbol()
  if (symbol === '¥') return '"¥"#,##0.00;[Red]"¥"-#,##0.00'
  return `"${symbol}"#,##0.00_);[Red]("${symbol}"#,##0.00)`
}

interface Split {
  readonly parts: string[]
  /** operators[i] joins parts[i] and parts[i + 1]. */
  readonly operators: string[]
}

/**
 * Splits at the top level on the given separators; null when the text holds a
 * top-level operator under which Excel leaves the result General.
 */
function splitTopLevel(text: string, separators: string): Split | null {
  const parts: string[] = []
  const operators: string[] = []
  let depth = 0
  let quote = ''
  let current = ''
  for (const char of text) {
    if (quote) {
      if (char === quote) quote = ''
      current += char
      continue
    }
    if (char === '"' || char === "'") quote = char
    else if (char === '(' || char === '{') depth += 1
    else if (char === ')' || char === '}') depth -= 1
    else if (depth === 0) {
      if ('*/^&=<>%'.includes(char)) return null
      if (separators.includes(char)) {
        const before = current.trimEnd()
        const binary =
          char === ',' || (before !== '' && !/(^|[^A-Za-z0-9_$.])\d+(\.\d*)?[eE]$/.test(before))
        if (binary) {
          parts.push(current)
          operators.push(char)
          current = ''
          continue
        }
      }
    }
    current += char
  }
  parts.push(current)
  return { parts, operators }
}

const REFERENCE =
  /^(?:('(?:[^']|'')+'|[^'!()+\-,\s]+)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?[A-Z]{1,3}\$?\d+)?$/i

function columnIndex(letters: string): number {
  let index = 0
  for (const letter of letters.toUpperCase()) index = index * 26 + letter.charCodeAt(0) - 64
  return index - 1
}

function termFormat(term: string, context: InheritContext, depth: number): string | undefined {
  const text = term.trim().replace(/^[+\-\s]+/, '')
  const call = /^([A-Za-z_][A-Za-z0-9_.]*)?\(([\s\S]*)\)$/.exec(text)
  if (call) {
    const name = call[1]?.toUpperCase()
    if (name === undefined) return expressionFormat(call[2]!, context, depth + 1)
    const own = functionFormat(name, context)
    if (own) return own
    if (!INHERITING_FUNCTIONS.has(name)) return undefined
    const args = splitTopLevelArguments(call[2]!)
    let found: string | undefined
    for (const argument of args) {
      const format = expressionFormat(argument, context, depth + 1)
      if (!format) continue
      // Two different date formats cancel out, as in MAX(A1,B1).
      if (found && isDateFormat(found) && isDateFormat(format) && found !== format) return undefined
      found ??= format
    }
    return found
  }
  const reference = REFERENCE.exec(text)
  if (!reference) return undefined
  const sheet = reference[1]?.replace(/^'|'$/g, '').replace(/''/g, "'") ?? null
  const pattern = context.formatAt(sheet, Number(reference[3]) - 1, columnIndex(reference[2]!))
  return pattern && pattern !== 'General' && pattern !== '@' ? pattern : undefined
}

function splitTopLevelArguments(text: string): string[] {
  const out: string[] = []
  let depth = 0
  let quote = ''
  let current = ''
  for (const char of text) {
    if (quote) {
      if (char === quote) quote = ''
    } else if (char === '"' || char === "'") quote = char
    else if (char === '(' || char === '{') depth += 1
    else if (char === ')' || char === '}') depth -= 1
    else if (char === ',' && depth === 0) {
      out.push(current)
      current = ''
      continue
    }
    current += char
  }
  out.push(current)
  return out
}

function expressionFormat(
  expression: string,
  context: InheritContext,
  depth: number,
): string | undefined {
  if (depth > MAX_DEPTH) return undefined
  const split = splitTopLevel(expression.trim(), '+-')
  if (!split) return undefined
  let result: string | undefined
  for (let i = 0; i < split.parts.length; i += 1) {
    const format = termFormat(split.parts[i]!, context, depth)
    if (!format) continue
    // A date minus a date is a day count, not a date.
    if (result && split.operators[i - 1] === '-' && isDateFormat(result) && isDateFormat(format)) {
      return undefined
    }
    result ??= format
  }
  return result
}

/** The format Excel would give a General cell receiving `formula`. */
export function inheritedFormat(formula: string, context: InheritContext): string | undefined {
  return expressionFormat(formula.replace(/^=/, ''), context, 0)
}

export function installFormulaFormatInheritance(
  runtime: UniverRuntime,
  options: Pick<InheritContext, 'currencySymbol' | 'lang'>,
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instances = injector.get(IUniverInstanceService)
  const none = () => ({ redos: [], undos: [] })

  return injector.get(SheetInterceptorService).interceptCommand({
    getMutations(command) {
      if (command.id !== SetRangeValuesCommand.id || journalSuppression.active) return none()
      const { unitId, subUnitId, cellValue } = command.params as ISetRangeValuesMutationParams
      const workbook = instances.getUnit<Workbook>(unitId)
      const worksheet = workbook?.getSheetBySheetId(subUnitId)
      if (!workbook || !worksheet || !cellValue) return none()

      const assigned = new Map<string, string>()
      const patternOf = (sheet: Worksheet, row: number, column: number): string | undefined =>
        (sheet === worksheet ? assigned.get(`${row}:${column}`) : undefined) ??
        sheet.getComposedCellStyle(row, column)?.n?.pattern
      const context: InheritContext = {
        ...options,
        formatAt: (name, row, column) => {
          const sheet = name === null ? worksheet : workbook.getSheetBySheetName(name)
          return sheet ? patternOf(sheet, row, column) : undefined
        },
      }

      const cells: { row: number; col: number; pattern: string }[] = []
      let seen = 0
      new ObjectMatrix<ICellData>(cellValue as never).forValue((row, column, cell) => {
        if (seen++ >= MAX_CELLS) return false
        const formula = cell?.f
        if (typeof formula !== 'string' || !formula.startsWith('=')) return
        const current = worksheet.getComposedCellStyle(row, column)?.n?.pattern
        if (current && current !== 'General') return
        const pattern = inheritedFormat(formula, context)
        if (!pattern) return
        assigned.set(`${row}:${column}`, pattern)
        cells.push({ row, col: column, pattern })
      })
      if (cells.length === 0) return none()

      const redo = transformCellsToRange(unitId, subUnitId, cells)
      const ranges = cells.map(({ row, col }) => ({
        startRow: row,
        endRow: row,
        startColumn: col,
        endColumn: col,
      }))
      return {
        redos: [{ id: SetNumfmtMutation.id, params: redo }],
        undos: [{ id: RemoveNumfmtMutation.id, params: { unitId, subUnitId, ranges } }],
      }
    },
  })
}
