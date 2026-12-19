/// Excel-compatible Evaluate Formula debugger: parses a formula into an AST
/// with exact character spans, underlines the innermost next-to-evaluate node,
/// and supports Evaluate, Step In, Step Out, and Restart.

import { columnLabel, parseAddress, parseRange } from '@genoffice/xlsx-gateway/domain/cell-address'

export type FormulaScalar = number | string | boolean | null

export interface FormulaErrorValue {
  readonly kind: 'error'
  readonly code: string
}

export interface FormulaArrayValue {
  readonly kind: 'array'
  readonly rows: readonly (readonly FormulaValue[])[]
}

export type FormulaValue = FormulaScalar | FormulaErrorValue | FormulaArrayValue

export function isFormulaError(value: FormulaValue): value is FormulaErrorValue {
  return typeof value === 'object' && value !== null && 'kind' in value && value.kind === 'error'
}

export function isFormulaArray(value: FormulaValue): value is FormulaArrayValue {
  return typeof value === 'object' && value !== null && 'kind' in value && value.kind === 'array'
}

export function makeFormulaError(code: string): FormulaErrorValue {
  return { kind: 'error', code }
}

export interface CellLookupResult {
  /// Evaluated cached value of the cell.
  readonly value: FormulaValue
  /// Raw formula string (starting with `=`) if the cell contains a formula;
  /// enables Excel's "Step In" button.
  readonly formula?: string | undefined
}

export interface EvaluateFormulaResolver {
  readonly activeSheetName: string
  /// Resolves a single cell by sheet name and 0-based (row, column).
  readonly getCell: (sheetName: string, row: number, column: number) => CellLookupResult
  /// Resolves a rectangular range by sheet name and 0-based bounds.
  readonly getRange?: (
    sheetName: string,
    startRow: number,
    startColumn: number,
    endRow: number,
    endColumn: number,
  ) => readonly (readonly FormulaValue[])[]
  /// Optional fallback for workbook-defined names.
  readonly getDefinedName?: (name: string) => CellLookupResult | undefined
  /// Optional fallback for workbook/Univer functions outside the built-in set.
  readonly evaluateFunction?: (
    name: string,
    args: readonly FormulaValue[],
  ) => FormulaValue | undefined
}

// ─── AST Nodes ─────────────────────────────────────────────────────────────

export type FormulaAstNode =
  | {
      readonly type: 'number'
      readonly value: number
      readonly start: number
      readonly end: number
    }
  | {
      readonly type: 'string'
      readonly value: string
      readonly start: number
      readonly end: number
    }
  | {
      readonly type: 'boolean'
      readonly value: boolean
      readonly start: number
      readonly end: number
    }
  | { readonly type: 'error'; readonly code: string; readonly start: number; readonly end: number }
  | {
      readonly type: 'cell'
      readonly sheetName?: string | undefined
      readonly ref: string
      readonly row: number
      readonly column: number
      readonly start: number
      readonly end: number
    }
  | {
      readonly type: 'range'
      readonly sheetName?: string | undefined
      readonly ref: string
      readonly startRow: number
      readonly startColumn: number
      readonly endRow: number
      readonly endColumn: number
      readonly start: number
      readonly end: number
    }
  | { readonly type: 'name'; readonly name: string; readonly start: number; readonly end: number }
  | {
      readonly type: 'unary'
      readonly operator: '+' | '-' | '%'
      readonly operand: FormulaAstNode
      readonly start: number
      readonly end: number
    }
  | {
      readonly type: 'binary'
      readonly operator: string
      readonly left: FormulaAstNode
      readonly right: FormulaAstNode
      readonly start: number
      readonly end: number
    }
  | {
      readonly type: 'call'
      readonly name: string
      readonly args: readonly FormulaAstNode[]
      readonly start: number
      readonly end: number
    }
  | {
      readonly type: 'paren'
      readonly inner: FormulaAstNode
      readonly start: number
      readonly end: number
    }

// ─── Tokenizer ─────────────────────────────────────────────────────────────

type TokenKind =
  | 'number'
  | 'string'
  | 'error'
  | 'ident'
  | 'quoted_sheet'
  | 'op'
  | 'lparen'
  | 'rparen'
  | 'comma'
  | 'colon'
  | 'bang'
  | 'percent'
  | 'eof'

interface Token {
  readonly kind: TokenKind
  readonly text: string
  readonly start: number
  readonly end: number
}

const ERROR_LITERALS = [
  '#DIV/0!',
  '#N/A',
  '#NAME?',
  '#NULL!',
  '#NUM!',
  '#REF!',
  '#VALUE!',
  '#SPILL!',
  '#CALC!',
] as const

function tokenizeFormula(source: string): Token[] {
  const tokens: Token[] = []
  let i = 0
  const n = source.length
  while (i < n) {
    const ch = source[i]!
    if (ch === ' ' || ch === '\t' || ch === '\r' || ch === '\n') {
      i += 1
      continue
    }
    if (ch === '"') {
      const start = i
      i += 1
      while (i < n) {
        if (source[i] === '"') {
          if (source[i + 1] === '"') {
            i += 2
            continue
          }
          i += 1
          break
        }
        i += 1
      }
      tokens.push({ kind: 'string', text: source.slice(start, i), start, end: i })
      continue
    }
    if (ch === "'") {
      const start = i
      i += 1
      while (i < n) {
        if (source[i] === "'") {
          if (source[i + 1] === "'") {
            i += 2
            continue
          }
          i += 1
          break
        }
        i += 1
      }
      tokens.push({ kind: 'quoted_sheet', text: source.slice(start, i), start, end: i })
      continue
    }
    if (ch === '#') {
      const rest = source.slice(i).toUpperCase()
      const matched = ERROR_LITERALS.find((literal) => rest.startsWith(literal))
      if (matched) {
        tokens.push({
          kind: 'error',
          text: source.slice(i, i + matched.length),
          start: i,
          end: i + matched.length,
        })
        i += matched.length
        continue
      }
    }
    if (
      (ch >= '0' && ch <= '9') ||
      (ch === '.' && i + 1 < n && source[i + 1]! >= '0' && source[i + 1]! <= '9')
    ) {
      const start = i
      while (i < n && source[i]! >= '0' && source[i]! <= '9') i += 1
      if (i < n && source[i] === '.') {
        i += 1
        while (i < n && source[i]! >= '0' && source[i]! <= '9') i += 1
      }
      if (i < n && (source[i] === 'e' || source[i] === 'E')) {
        let expPos = i + 1
        if (expPos < n && (source[expPos] === '+' || source[expPos] === '-')) expPos += 1
        if (expPos < n && source[expPos]! >= '0' && source[expPos]! <= '9') {
          i = expPos
          while (i < n && source[i]! >= '0' && source[i]! <= '9') i += 1
        }
      }
      tokens.push({ kind: 'number', text: source.slice(start, i), start, end: i })
      continue
    }
    if (ch === '(') {
      tokens.push({ kind: 'lparen', text: ch, start: i, end: i + 1 })
      i += 1
      continue
    }
    if (ch === ')') {
      tokens.push({ kind: 'rparen', text: ch, start: i, end: i + 1 })
      i += 1
      continue
    }
    if (ch === ',') {
      tokens.push({ kind: 'comma', text: ch, start: i, end: i + 1 })
      i += 1
      continue
    }
    if (ch === ':') {
      tokens.push({ kind: 'colon', text: ch, start: i, end: i + 1 })
      i += 1
      continue
    }
    if (ch === '!') {
      tokens.push({ kind: 'bang', text: ch, start: i, end: i + 1 })
      i += 1
      continue
    }
    if (ch === '%') {
      tokens.push({ kind: 'percent', text: ch, start: i, end: i + 1 })
      i += 1
      continue
    }
    const two = source.slice(i, i + 2)
    if (two === '<=' || two === '>=' || two === '<>') {
      tokens.push({ kind: 'op', text: two, start: i, end: i + 2 })
      i += 2
      continue
    }
    if ('+-*/^&=<>'.includes(ch)) {
      tokens.push({ kind: 'op', text: ch, start: i, end: i + 1 })
      i += 1
      continue
    }
    if (/[$A-Za-z_\\]/.test(ch)) {
      const start = i
      i += 1
      while (i < n && /[$A-Za-z0-9_.\\]/.test(source[i]!)) i += 1
      tokens.push({ kind: 'ident', text: source.slice(start, i), start, end: i })
      continue
    }
    // Skip unrecognized character to stay resilient.
    i += 1
  }
  tokens.push({ kind: 'eof', text: '', start: n, end: n })
  return tokens
}

// ─── Recursive-Descent Parser ──────────────────────────────────────────────

const A1_CELL_PATTERN = /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/

function isCellRefToken(text: string): boolean {
  if (!A1_CELL_PATTERN.test(text)) return false
  try {
    parseAddress(text.replace(/\$/g, '').toUpperCase())
    return true
  } catch {
    return false
  }
}

function unquoteSheet(raw: string): string {
  return raw.slice(1, -1).replace(/''/g, "'")
}

function unquoteString(raw: string): string {
  return raw.slice(1, -1).replace(/""/g, '"')
}

export function parseFormulaAst(formula: string): FormulaAstNode {
  const offset = formula.startsWith('=') ? 1 : 0
  const tokens = tokenizeFormula(formula.slice(offset)).map((token) => ({
    ...token,
    start: token.start + offset,
    end: token.end + offset,
  }))
  let cursor = 0

  const peek = (delta = 0): Token => tokens[Math.min(cursor + delta, tokens.length - 1)]!
  const consume = (): Token => {
    const token = peek()
    if (cursor < tokens.length - 1) cursor += 1
    return token
  }

  function parseComparison(): FormulaAstNode {
    let left = parseConcat()
    while (
      peek().kind === 'op' &&
      (peek().text === '=' ||
        peek().text === '<>' ||
        peek().text === '<' ||
        peek().text === '<=' ||
        peek().text === '>' ||
        peek().text === '>=')
    ) {
      const op = consume()
      const right = parseConcat()
      left = { type: 'binary', operator: op.text, left, right, start: left.start, end: right.end }
    }
    return left
  }

  function parseConcat(): FormulaAstNode {
    let left = parseAddSub()
    while (peek().kind === 'op' && peek().text === '&') {
      const op = consume()
      const right = parseAddSub()
      left = { type: 'binary', operator: op.text, left, right, start: left.start, end: right.end }
    }
    return left
  }

  function parseAddSub(): FormulaAstNode {
    let left = parseMulDiv()
    while (peek().kind === 'op' && (peek().text === '+' || peek().text === '-')) {
      const op = consume()
      const right = parseMulDiv()
      left = { type: 'binary', operator: op.text, left, right, start: left.start, end: right.end }
    }
    return left
  }

  function parseMulDiv(): FormulaAstNode {
    let left = parsePower()
    while (peek().kind === 'op' && (peek().text === '*' || peek().text === '/')) {
      const op = consume()
      const right = parsePower()
      left = { type: 'binary', operator: op.text, left, right, start: left.start, end: right.end }
    }
    return left
  }

  function parsePower(): FormulaAstNode {
    let left = parseUnary()
    while (peek().kind === 'op' && peek().text === '^') {
      const op = consume()
      const right = parseUnary()
      left = { type: 'binary', operator: op.text, left, right, start: left.start, end: right.end }
    }
    return left
  }

  function parseUnary(): FormulaAstNode {
    if (peek().kind === 'op' && (peek().text === '+' || peek().text === '-')) {
      const op = consume()
      const operand = parseUnary()
      return {
        type: 'unary',
        operator: op.text as '+' | '-',
        operand,
        start: op.start,
        end: operand.end,
      }
    }
    return parsePostfix()
  }

  function parsePostfix(): FormulaAstNode {
    let node = parsePrimary()
    while (peek().kind === 'percent') {
      const pct = consume()
      node = { type: 'unary', operator: '%', operand: node, start: node.start, end: pct.end }
    }
    return node
  }

  function parseRefAfterSheet(sheetName: string, sheetStart: number): FormulaAstNode {
    const first = consume()
    if (peek().kind === 'colon' && peek(1).kind === 'ident') {
      consume()
      const second = consume()
      const refText = `${first.text}:${second.text}`
      try {
        const bounds = parseRange(refText.replace(/\$/g, '').toUpperCase())
        return {
          type: 'range',
          sheetName,
          ref: refText,
          startRow: bounds.startRow,
          startColumn: bounds.startColumn,
          endRow: bounds.endRow,
          endColumn: bounds.endColumn,
          start: sheetStart,
          end: second.end,
        }
      } catch {
        return { type: 'error', code: '#REF!', start: sheetStart, end: second.end }
      }
    }
    if (isCellRefToken(first.text)) {
      const addr = parseAddress(first.text.replace(/\$/g, '').toUpperCase())
      return {
        type: 'cell',
        sheetName,
        ref: first.text,
        row: addr.row,
        column: addr.column,
        start: sheetStart,
        end: first.end,
      }
    }
    return { type: 'error', code: '#REF!', start: sheetStart, end: first.end }
  }

  function parsePrimary(): FormulaAstNode {
    const token = peek()
    if (token.kind === 'number') {
      consume()
      return { type: 'number', value: Number(token.text), start: token.start, end: token.end }
    }
    if (token.kind === 'string') {
      consume()
      return {
        type: 'string',
        value: unquoteString(token.text),
        start: token.start,
        end: token.end,
      }
    }
    if (token.kind === 'error') {
      consume()
      return { type: 'error', code: token.text.toUpperCase(), start: token.start, end: token.end }
    }
    if (token.kind === 'lparen') {
      const open = consume()
      const inner = parseComparison()
      const close = peek().kind === 'rparen' ? consume() : { end: inner.end }
      return { type: 'paren', inner, start: open.start, end: close.end }
    }
    if (token.kind === 'quoted_sheet' && peek(1).kind === 'bang') {
      const sheetToken = consume()
      consume()
      return parseRefAfterSheet(unquoteSheet(sheetToken.text), sheetToken.start)
    }
    if (token.kind === 'ident') {
      if (peek(1).kind === 'bang') {
        const sheetToken = consume()
        consume()
        return parseRefAfterSheet(sheetToken.text, sheetToken.start)
      }
      if (peek(1).kind === 'lparen') {
        const fnToken = consume()
        consume()
        const args: FormulaAstNode[] = []
        if (peek().kind !== 'rparen' && peek().kind !== 'eof') {
          args.push(parseComparison())
          while (peek().kind === 'comma') {
            consume()
            if (peek().kind === 'comma' || peek().kind === 'rparen') {
              args.push({ type: 'string', value: '', start: peek().start, end: peek().start })
            } else {
              args.push(parseComparison())
            }
          }
        }
        const close = peek().kind === 'rparen' ? consume() : { end: fnToken.end }
        return {
          type: 'call',
          name: fnToken.text.toUpperCase(),
          args,
          start: fnToken.start,
          end: close.end,
        }
      }
      if (peek(1).kind === 'colon' && peek(2).kind === 'ident') {
        const first = consume()
        consume()
        const second = consume()
        const refText = `${first.text}:${second.text}`
        try {
          const bounds = parseRange(refText.replace(/\$/g, '').toUpperCase())
          return {
            type: 'range',
            ref: refText,
            startRow: bounds.startRow,
            startColumn: bounds.startColumn,
            endRow: bounds.endRow,
            endColumn: bounds.endColumn,
            start: first.start,
            end: second.end,
          }
        } catch {
          return { type: 'error', code: '#REF!', start: first.start, end: second.end }
        }
      }
      const ident = consume()
      const upper = ident.text.toUpperCase()
      if (upper === 'TRUE') {
        return { type: 'boolean', value: true, start: ident.start, end: ident.end }
      }
      if (upper === 'FALSE') {
        return { type: 'boolean', value: false, start: ident.start, end: ident.end }
      }
      if (isCellRefToken(ident.text)) {
        const addr = parseAddress(ident.text.replace(/\$/g, '').toUpperCase())
        return {
          type: 'cell',
          ref: ident.text,
          row: addr.row,
          column: addr.column,
          start: ident.start,
          end: ident.end,
        }
      }
      return { type: 'name', name: ident.text, start: ident.start, end: ident.end }
    }
    return { type: 'error', code: '#VALUE!', start: token.start, end: token.end }
  }

  return parseComparison()
}

// ─── Value Formatting & Evaluation ─────────────────────────────────────────

export function formatFormulaValue(value: FormulaValue): string {
  if (isFormulaError(value)) return value.code
  if (isFormulaArray(value)) {
    const body = value.rows.map((row) => row.map(formatFormulaValue).join(',')).join(';')
    return `{${body}}`
  }
  if (value === null || value === undefined) return '0'
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (typeof value === 'string') return `"${value.replace(/"/g, '""')}"`
  if (!Number.isFinite(value)) return '#NUM!'
  return String(Number(value.toPrecision(15)))
}

function toNumber(value: FormulaValue): number | FormulaErrorValue {
  if (isFormulaError(value)) return value
  if (isFormulaArray(value)) return toNumber(value.rows[0]?.[0] ?? null)
  if (value === null || value === undefined || value === '') return 0
  if (typeof value === 'boolean') return value ? 1 : 0
  if (typeof value === 'number') return value
  const parsed = Number(value.trim())
  return Number.isFinite(parsed) ? parsed : makeFormulaError('#VALUE!')
}

function toStringVal(value: FormulaValue): string | FormulaErrorValue {
  if (isFormulaError(value)) return value
  if (isFormulaArray(value)) return toStringVal(value.rows[0]?.[0] ?? null)
  if (value === null || value === undefined) return ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return String(value)
}

function toBoolean(value: FormulaValue): boolean | FormulaErrorValue {
  if (isFormulaError(value)) return value
  if (isFormulaArray(value)) return toBoolean(value.rows[0]?.[0] ?? null)
  if (typeof value === 'boolean') return value
  if (typeof value === 'number') return value !== 0
  if (value === null || value === '') return false
  const upper = value.trim().toUpperCase()
  if (upper === 'TRUE') return true
  if (upper === 'FALSE') return false
  return makeFormulaError('#VALUE!')
}

function flattenValues(args: readonly FormulaValue[]): FormulaValue[] {
  const flat: FormulaValue[] = []
  for (const arg of args) {
    if (isFormulaArray(arg)) {
      for (const row of arg.rows) flat.push(...row)
    } else {
      flat.push(arg)
    }
  }
  return flat
}

function compareValues(left: FormulaValue, right: FormulaValue): number {
  const rank = (v: FormulaValue): number => {
    if (typeof v === 'number' || v === null) return 0
    if (typeof v === 'string') return 1
    if (typeof v === 'boolean') return 2
    return 3
  }
  const l = isFormulaArray(left) ? (left.rows[0]?.[0] ?? null) : left
  const r = isFormulaArray(right) ? (right.rows[0]?.[0] ?? null) : right
  if (rank(l) !== rank(r)) return rank(l) - rank(r)
  if (typeof l === 'string' && typeof r === 'string') {
    return l.toLowerCase().localeCompare(r.toLowerCase())
  }
  if (typeof l === 'boolean' && typeof r === 'boolean') return Number(l) - Number(r)
  return Number(l ?? 0) - Number(r ?? 0)
}

function evaluateBuiltinFunction(
  name: string,
  args: readonly FormulaValue[],
  resolver: EvaluateFormulaResolver,
): FormulaValue {
  const upper = name.toUpperCase()
  if (upper === 'IFERROR') {
    const first = args[0] ?? null
    return isFormulaError(first) ? (args[1] ?? null) : first
  }
  if (upper === 'IFNA') {
    const first = args[0] ?? null
    return isFormulaError(first) && first.code === '#N/A' ? (args[1] ?? null) : first
  }
  if (upper === 'IF') {
    const cond = toBoolean(args[0] ?? false)
    if (isFormulaError(cond)) return cond
    return cond ? (args[1] ?? true) : (args[2] ?? false)
  }
  if (upper === 'ISERROR') return isFormulaError(args[0] ?? null)
  if (upper === 'ISNA') {
    const first = args[0] ?? null
    return isFormulaError(first) && first.code === '#N/A'
  }
  if (upper === 'ISBLANK') return args[0] === null || args[0] === undefined
  if (upper === 'ISNUMBER') return typeof args[0] === 'number'
  if (upper === 'ISTEXT') return typeof args[0] === 'string'
  if (upper === 'TRUE') return true
  if (upper === 'FALSE') return false
  if (upper === 'PI') return Math.PI

  // Propagate errors for standard functions.
  const flat = flattenValues(args)
  if (
    upper === 'SUM' ||
    upper === 'AVERAGE' ||
    upper === 'MIN' ||
    upper === 'MAX' ||
    upper === 'COUNT'
  ) {
    for (const item of flat) {
      if (isFormulaError(item)) return item
    }
    const nums = flat.filter((item): item is number => typeof item === 'number')
    if (upper === 'COUNT') return nums.length
    if (upper === 'SUM') return nums.reduce((acc, v) => acc + v, 0)
    if (upper === 'AVERAGE') {
      return nums.length === 0
        ? makeFormulaError('#DIV/0!')
        : nums.reduce((a, b) => a + b, 0) / nums.length
    }
    if (upper === 'MIN') return nums.length === 0 ? 0 : Math.min(...nums)
    return nums.length === 0 ? 0 : Math.max(...nums)
  }
  if (upper === 'COUNTA') {
    return flat.filter((item) => item !== null && item !== undefined && item !== '').length
  }
  if (upper === 'AND' || upper === 'OR') {
    const bools: boolean[] = []
    for (const item of flat) {
      if (isFormulaError(item)) return item
      if (typeof item === 'boolean') bools.push(item)
      else if (typeof item === 'number') bools.push(item !== 0)
    }
    if (bools.length === 0) return makeFormulaError('#VALUE!')
    return upper === 'AND' ? bools.every(Boolean) : bools.some(Boolean)
  }
  if (upper === 'NOT') {
    const b = toBoolean(args[0] ?? false)
    return isFormulaError(b) ? b : !b
  }
  if (upper === 'ABS' || upper === 'SQRT' || upper === 'INT') {
    const n = toNumber(args[0] ?? 0)
    if (isFormulaError(n)) return n
    if (upper === 'ABS') return Math.abs(n)
    if (upper === 'INT') return Math.floor(n)
    return n < 0 ? makeFormulaError('#NUM!') : Math.sqrt(n)
  }
  if (upper === 'ROUND' || upper === 'ROUNDUP' || upper === 'ROUNDDOWN') {
    const n = toNumber(args[0] ?? 0)
    const digits = toNumber(args[1] ?? 0)
    if (isFormulaError(n)) return n
    if (isFormulaError(digits)) return digits
    const factor = 10 ** Math.trunc(digits)
    if (upper === 'ROUND') return Math.round(n * factor) / factor
    if (upper === 'ROUNDUP')
      return (n >= 0 ? Math.ceil(n * factor) : Math.floor(n * factor)) / factor
    return Math.trunc(n * factor) / factor
  }
  if (upper === 'POWER' || upper === 'MOD') {
    const a = toNumber(args[0] ?? 0)
    const b = toNumber(args[1] ?? 0)
    if (isFormulaError(a)) return a
    if (isFormulaError(b)) return b
    if (upper === 'POWER') return a ** b
    return b === 0 ? makeFormulaError('#DIV/0!') : a - b * Math.floor(a / b)
  }
  if (upper === 'LEN' || upper === 'UPPER' || upper === 'LOWER' || upper === 'TRIM') {
    const s = toStringVal(args[0] ?? '')
    if (isFormulaError(s)) return s
    if (upper === 'LEN') return s.length
    if (upper === 'UPPER') return s.toUpperCase()
    if (upper === 'LOWER') return s.toLowerCase()
    return s.trim().replace(/\s+/g, ' ')
  }
  if (upper === 'LEFT' || upper === 'RIGHT') {
    const s = toStringVal(args[0] ?? '')
    const count = toNumber(args[1] ?? 1)
    if (isFormulaError(s)) return s
    if (isFormulaError(count)) return count
    if (count < 0) return makeFormulaError('#VALUE!')
    return upper === 'LEFT'
      ? s.slice(0, Math.trunc(count))
      : s.slice(Math.max(0, s.length - Math.trunc(count)))
  }
  if (upper === 'MID') {
    const s = toStringVal(args[0] ?? '')
    const start = toNumber(args[1] ?? 1)
    const count = toNumber(args[2] ?? 0)
    if (isFormulaError(s)) return s
    if (isFormulaError(start)) return start
    if (isFormulaError(count)) return count
    if (start < 1 || count < 0) return makeFormulaError('#VALUE!')
    return s.slice(Math.trunc(start) - 1, Math.trunc(start) - 1 + Math.trunc(count))
  }
  if (upper === 'CONCAT' || upper === 'CONCATENATE') {
    let out = ''
    for (const item of flat) {
      const s = toStringVal(item)
      if (isFormulaError(s)) return s
      out += s
    }
    return out
  }
  if (upper === 'INDEX') {
    const arrayArg = args[0]
    const rowNum = toNumber(args[1] ?? 1)
    const colNum = toNumber(args[2] ?? 1)
    if (isFormulaError(rowNum)) return rowNum
    if (isFormulaError(colNum)) return colNum
    if (!arrayArg || !isFormulaArray(arrayArg)) return arrayArg ?? makeFormulaError('#REF!')
    const r = Math.trunc(rowNum) - 1
    const c = Math.trunc(colNum) - 1
    const row = arrayArg.rows[r]
    if (!row || c < 0 || c >= row.length) return makeFormulaError('#REF!')
    return row[c] ?? null
  }
  if (upper === 'VLOOKUP') {
    const needle = args[0] ?? null
    const table = args[1]
    const colIndex = toNumber(args[2] ?? 1)
    const exact = args[3] === undefined ? true : toBoolean(args[3])
    if (isFormulaError(needle)) return needle
    if (isFormulaError(colIndex)) return colIndex
    if (isFormulaError(exact)) return exact
    if (!table || !isFormulaArray(table)) return makeFormulaError('#N/A')
    const col = Math.trunc(colIndex) - 1
    if (col < 0) return makeFormulaError('#VALUE!')
    if (!exact) {
      for (const row of table.rows) {
        if (compareValues(row[0] ?? null, needle) === 0) {
          return col < row.length ? (row[col] ?? null) : makeFormulaError('#REF!')
        }
      }
      return makeFormulaError('#N/A')
    }
    let lastMatch: readonly FormulaValue[] | null = null
    for (const row of table.rows) {
      if (compareValues(row[0] ?? null, needle) <= 0) lastMatch = row
    }
    if (!lastMatch) return makeFormulaError('#N/A')
    return col < lastMatch.length ? (lastMatch[col] ?? null) : makeFormulaError('#REF!')
  }
  const custom = resolver.evaluateFunction?.(upper, args)
  if (custom !== undefined) return custom
  return makeFormulaError('#NAME?')
}

export function evaluateAstNode(
  node: FormulaAstNode,
  resolver: EvaluateFormulaResolver,
): FormulaValue {
  switch (node.type) {
    case 'number':
      return node.value
    case 'string':
      return node.value
    case 'boolean':
      return node.value
    case 'error':
      return makeFormulaError(node.code)
    case 'paren':
      return evaluateAstNode(node.inner, resolver)
    case 'cell':
      return resolver.getCell(node.sheetName ?? resolver.activeSheetName, node.row, node.column)
        .value
    case 'range': {
      const sheetName = node.sheetName ?? resolver.activeSheetName
      if (resolver.getRange) {
        return {
          kind: 'array',
          rows: resolver.getRange(
            sheetName,
            node.startRow,
            node.startColumn,
            node.endRow,
            node.endColumn,
          ),
        }
      }
      const rows: FormulaValue[][] = []
      for (let r = node.startRow; r <= node.endRow; r += 1) {
        const line: FormulaValue[] = []
        for (let c = node.startColumn; c <= node.endColumn; c += 1) {
          line.push(resolver.getCell(sheetName, r, c).value)
        }
        rows.push(line)
      }
      return { kind: 'array', rows }
    }
    case 'name': {
      const resolved = resolver.getDefinedName?.(node.name)
      return resolved ? resolved.value : makeFormulaError('#NAME?')
    }
    case 'unary': {
      const operand = evaluateAstNode(node.operand, resolver)
      const num = toNumber(operand)
      if (isFormulaError(num)) return num
      if (node.operator === '-') return -num
      if (node.operator === '%') return num / 100
      return num
    }
    case 'binary': {
      const left = evaluateAstNode(node.left, resolver)
      if (isFormulaError(left)) return left
      const right = evaluateAstNode(node.right, resolver)
      if (isFormulaError(right)) return right
      if (node.operator === '&') {
        const ls = toStringVal(left)
        const rs = toStringVal(right)
        if (isFormulaError(ls)) return ls
        if (isFormulaError(rs)) return rs
        return ls + rs
      }
      if (
        node.operator === '=' ||
        node.operator === '<>' ||
        node.operator === '<' ||
        node.operator === '<=' ||
        node.operator === '>' ||
        node.operator === '>='
      ) {
        const cmp = compareValues(left, right)
        if (node.operator === '=') return cmp === 0
        if (node.operator === '<>') return cmp !== 0
        if (node.operator === '<') return cmp < 0
        if (node.operator === '<=') return cmp <= 0
        if (node.operator === '>') return cmp > 0
        return cmp >= 0
      }
      const ln = toNumber(left)
      if (isFormulaError(ln)) return ln
      const rn = toNumber(right)
      if (isFormulaError(rn)) return rn
      if (node.operator === '+') return ln + rn
      if (node.operator === '-') return ln - rn
      if (node.operator === '*') return ln * rn
      if (node.operator === '/') return rn === 0 ? makeFormulaError('#DIV/0!') : ln / rn
      if (node.operator === '^') return ln ** rn
      return makeFormulaError('#VALUE!')
    }
    case 'call': {
      const upper = node.name.toUpperCase()
      if (upper === 'IF') {
        const cond = toBoolean(node.args[0] ? evaluateAstNode(node.args[0], resolver) : false)
        if (isFormulaError(cond)) return cond
        const branch = cond ? node.args[1] : node.args[2]
        return branch ? evaluateAstNode(branch, resolver) : cond
      }
      if (upper === 'IFERROR' || upper === 'IFNA') {
        const first = node.args[0] ? evaluateAstNode(node.args[0], resolver) : null
        const matches =
          upper === 'IFERROR'
            ? isFormulaError(first)
            : isFormulaError(first) && first.code === '#N/A'
        if (!matches) return first
        return node.args[1] ? evaluateAstNode(node.args[1], resolver) : null
      }
      const evaluatedArgs = node.args.map((arg) => evaluateAstNode(arg, resolver))
      return evaluateBuiltinFunction(upper, evaluatedArgs, resolver)
    }
  }
}

// ─── Next-to-Evaluate Selection & Debugger Session ─────────────────────────

function isAtomicLiteral(node: FormulaAstNode): boolean {
  return (
    node.type === 'number' ||
    node.type === 'string' ||
    node.type === 'boolean' ||
    node.type === 'error'
  )
}

/// Finds the innermost next-to-evaluate AST node (Excel order: left-to-right
/// deepest non-literal expression, respecting short-circuiting on IF/IFERROR,
/// and keeping range arguments intact inside functions like SUM(A1:A3)).
export function findNextEvaluationNode(
  node: FormulaAstNode,
  resolver: EvaluateFormulaResolver,
): FormulaAstNode | null {
  if (isAtomicLiteral(node)) return null
  switch (node.type) {
    case 'cell':
    case 'name':
    case 'range':
      return node
    case 'paren': {
      const inner = findNextEvaluationNode(node.inner, resolver)
      // Once the inside is a literal, strip the parens by evaluating the paren node.
      return inner ?? node
    }
    case 'unary': {
      const inner = findNextEvaluationNode(node.operand, resolver)
      return inner ?? node
    }
    case 'binary': {
      const left = findNextEvaluationNode(node.left, resolver)
      if (left) return left
      const right = findNextEvaluationNode(node.right, resolver)
      if (right) return right
      return node
    }
    case 'call': {
      const upper = node.name.toUpperCase()
      if (upper === 'IF' && node.args.length >= 1) {
        const condNode = node.args[0]!
        const nextCond = findNextEvaluationNode(condNode, resolver)
        if (nextCond) return nextCond
        const condVal = toBoolean(evaluateAstNode(condNode, resolver))
        if (!isFormulaError(condVal)) {
          const chosen = condVal ? node.args[1] : node.args[2]
          if (chosen) {
            const nextBranch = findNextEvaluationNode(chosen, resolver)
            if (nextBranch) return nextBranch
          }
        }
        return node
      }
      if ((upper === 'IFERROR' || upper === 'IFNA') && node.args.length >= 1) {
        const firstNode = node.args[0]!
        const nextFirst = findNextEvaluationNode(firstNode, resolver)
        if (nextFirst) return nextFirst
        const firstVal = evaluateAstNode(firstNode, resolver)
        const trigger =
          upper === 'IFERROR'
            ? isFormulaError(firstVal)
            : isFormulaError(firstVal) && firstVal.code === '#N/A'
        if (trigger && node.args[1]) {
          const nextFallback = findNextEvaluationNode(node.args[1], resolver)
          if (nextFallback) return nextFallback
        }
        return node
      }
      for (const arg of node.args) {
        // Range arguments (e.g. SUM(A1:A5)) stay unexpanded and evaluate as part of the call.
        if (arg.type === 'range') continue
        const nextArg = findNextEvaluationNode(arg, resolver)
        if (nextArg) return nextArg
      }
      return node
    }
    default:
      return null
  }
}

export interface EvaluateFrameSnapshot {
  readonly cellRef: string
  readonly sheetName: string
  readonly expression: string
  readonly underlineStart: number
  readonly underlineEnd: number
  readonly canStepIn: boolean
  readonly stepInRef: string | null
  readonly done: boolean
}

export interface EvaluateSessionSnapshot {
  readonly activeFrame: EvaluateFrameSnapshot
  readonly stackDepth: number
  readonly breadcrumbs: readonly string[]
}

interface FrameState {
  readonly cellRef: string
  readonly sheetName: string
  readonly originalFormula: string
  expression: string
  /// Character span in `expression` that was stepped into, so Step Out can substitute.
  steppedInSpan?: { readonly start: number; readonly end: number } | undefined
}

export interface EvaluateSession {
  readonly snapshot: () => EvaluateSessionSnapshot
  readonly evaluate: () => EvaluateSessionSnapshot
  readonly stepIn: () => EvaluateSessionSnapshot
  readonly stepOut: () => EvaluateSessionSnapshot
  readonly restart: () => EvaluateSessionSnapshot
}

function formatCellTarget(sheetName: string, row: number, column: number): string {
  const col = columnLabel(column)
  const quoted = /[^A-Za-z0-9_]/.test(sheetName) ? `'${sheetName.replace(/'/g, "''")}'` : sheetName
  return `${quoted}!$${col}$${row + 1}`
}

/// Creates a stateful step-by-step Evaluate Formula session matching Excel's
/// Evaluate / Step In / Step Out / Restart workflow.
export function createEvaluateSession(
  formula: string,
  cellRef: string,
  resolver: EvaluateFormulaResolver,
): EvaluateSession {
  const normalizedRoot = formula.startsWith('=') ? formula : `=${formula}`
  const frames: FrameState[] = [
    {
      cellRef,
      sheetName: resolver.activeSheetName,
      originalFormula: normalizedRoot,
      expression: normalizedRoot,
    },
  ]

  const frameResolver = (frame: FrameState): EvaluateFormulaResolver => ({
    ...resolver,
    activeSheetName: frame.sheetName,
  })

  const inspectFrame = (frame: FrameState) => {
    const localResolver = frameResolver(frame)
    const ast = parseFormulaAst(frame.expression)
    const nextNode = findNextEvaluationNode(ast, localResolver)
    let canStepIn = false
    let stepInRef: string | null = null
    let stepInTarget: { sheetName: string; row: number; column: number; formula: string } | null =
      null
    if (nextNode && nextNode.type === 'cell') {
      const targetSheet = nextNode.sheetName ?? frame.sheetName
      const lookup = resolver.getCell(targetSheet, nextNode.row, nextNode.column)
      if (typeof lookup.formula === 'string' && lookup.formula.startsWith('=')) {
        canStepIn = true
        stepInRef = formatCellTarget(targetSheet, nextNode.row, nextNode.column)
        stepInTarget = {
          sheetName: targetSheet,
          row: nextNode.row,
          column: nextNode.column,
          formula: lookup.formula,
        }
      }
    }
    return { ast, nextNode, canStepIn, stepInRef, stepInTarget, localResolver }
  }

  const snapshot = (): EvaluateSessionSnapshot => {
    const active = frames[frames.length - 1]!
    const { nextNode, canStepIn, stepInRef } = inspectFrame(active)
    const done = nextNode === null
    return {
      activeFrame: {
        cellRef: active.cellRef,
        sheetName: active.sheetName,
        expression: active.expression,
        underlineStart: nextNode ? nextNode.start : 0,
        underlineEnd: nextNode ? nextNode.end : 0,
        canStepIn,
        stepInRef,
        done,
      },
      stackDepth: frames.length - 1,
      breadcrumbs: frames.map((frame) => frame.cellRef),
    }
  }

  const evaluate = (): EvaluateSessionSnapshot => {
    const active = frames[frames.length - 1]!
    const { nextNode, localResolver } = inspectFrame(active)
    if (!nextNode) return snapshot()
    const value = evaluateAstNode(nextNode, localResolver)
    const replacement = formatFormulaValue(value)
    const prefix = active.expression.slice(0, nextNode.start)
    const suffix = active.expression.slice(nextNode.end)
    const nextExpr = `${prefix}${replacement}${suffix}`
    // When the entire formula reduced to a single literal (no leading `=`), drop `=`.
    active.expression =
      nextNode.start === (active.expression.startsWith('=') ? 1 : 0) &&
      nextNode.end === active.expression.length
        ? replacement
        : nextExpr
    return snapshot()
  }

  const stepIn = (): EvaluateSessionSnapshot => {
    const active = frames[frames.length - 1]!
    const { nextNode, stepInTarget, stepInRef } = inspectFrame(active)
    if (!nextNode || !stepInTarget || !stepInRef) return snapshot()
    active.steppedInSpan = { start: nextNode.start, end: nextNode.end }
    frames.push({
      cellRef: stepInRef,
      sheetName: stepInTarget.sheetName,
      originalFormula: stepInTarget.formula,
      expression: stepInTarget.formula,
    })
    return snapshot()
  }

  const stepOut = (): EvaluateSessionSnapshot => {
    if (frames.length <= 1) return snapshot()
    const child = frames.pop()!
    const parent = frames[frames.length - 1]!
    if (parent.steppedInSpan) {
      const childAst = parseFormulaAst(child.expression)
      const value = evaluateAstNode(childAst, frameResolver(child))
      const replacement = formatFormulaValue(value)
      const { start, end } = parent.steppedInSpan
      parent.steppedInSpan = undefined
      parent.expression =
        start === (parent.expression.startsWith('=') ? 1 : 0) && end === parent.expression.length
          ? replacement
          : `${parent.expression.slice(0, start)}${replacement}${parent.expression.slice(end)}`
    }
    return snapshot()
  }

  const restart = (): EvaluateSessionSnapshot => {
    const root = frames[0]!
    frames.length = 1
    root.expression = root.originalFormula
    root.steppedInSpan = undefined
    return snapshot()
  }

  return { snapshot, evaluate, stepIn, stepOut, restart }
}
