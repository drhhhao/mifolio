/// Formula syntax & Excel compatibility guards shared by the sheets renderer
/// (commit-time auto-balancing & rejection) and xlsx-gateway (save-time
/// safeguard so an Excel-rejected formula can never corrupt the workbook).

export interface RefArgArrayConstantViolation {
  readonly fn: string
  readonly argIndex: number
}

/// Functions that require a real cell/range reference in specific 0-based
/// argument positions and cause Excel to reject input (0x800A03EC) and refuse
/// to open the entire workbook if an array constant `{...}` is written there.
/// Empirically verified against Excel 2024 ProPlus (16.0.17932).
type RefArgRule = (argIndex: number) => boolean

const REF_ONLY_ARG_RULES: Readonly<Record<string, RefArgRule>> = {
  RANK: (i) => i === 1,
  'RANK.EQ': (i) => i === 1,
  'RANK.AVG': (i) => i === 1,
  SUMIF: (i) => i === 0 || i === 2,
  AVERAGEIF: (i) => i === 0 || i === 2,
  COUNTIF: (i) => i === 0,
  COUNTBLANK: (i) => i === 0,
  SUMIFS: (i) => i === 0 || i % 2 === 1,
  AVERAGEIFS: (i) => i === 0 || i % 2 === 1,
  MAXIFS: (i) => i === 0 || i % 2 === 1,
  MINIFS: (i) => i === 0 || i % 2 === 1,
  COUNTIFS: (i) => i % 2 === 0,
  OFFSET: (i) => i === 0,
  CELL: (i) => i === 1,
  FORMULATEXT: (i) => i === 0,
  ROW: (i) => i === 0,
  COLUMN: (i) => i === 0,
  AREAS: (i) => i === 0,
  PHONETIC: (i) => i === 0,
  SUBTOTAL: (i) => i >= 1,
  DSUM: (i) => i === 0 || i === 2,
  DCOUNT: (i) => i === 0 || i === 2,
  DCOUNTA: (i) => i === 0 || i === 2,
  DAVERAGE: (i) => i === 0 || i === 2,
  DGET: (i) => i === 0 || i === 2,
  DMAX: (i) => i === 0 || i === 2,
  DMIN: (i) => i === 0 || i === 2,
  DPRODUCT: (i) => i === 0 || i === 2,
  DSTDEV: (i) => i === 0 || i === 2,
  DSTDEVP: (i) => i === 0 || i === 2,
  DVAR: (i) => i === 0 || i === 2,
  DVARP: (i) => i === 0 || i === 2,
}

function isNameChar(ch: string): boolean {
  return ch === '_' || ch === '.' || ch === '\\' || ch === '$' || /[\p{L}\p{N}]/u.test(ch)
}

function skipQuoted(formula: string, start: number): { end: number; closed: boolean } {
  const quote = formula[start]
  let i = start + 1
  while (i < formula.length) {
    if (formula[i] === quote) {
      if (formula[i + 1] === quote) {
        i += 2
        continue
      }
      return { end: i + 1, closed: true }
    }
    i += 1
  }
  return { end: formula.length, closed: false }
}

function skipBracketed(formula: string, start: number): { end: number; closed: boolean } {
  let depth = 1
  let i = start + 1
  while (i < formula.length && depth > 0) {
    const ch = formula[i]
    if (ch === "'") {
      // Structured reference escape sequence (`'[`, `']`, etc.)
      i += 2
      continue
    }
    if (ch === '[') depth += 1
    else if (ch === ']') depth -= 1
    i += 1
  }
  return { end: i, closed: depth === 0 }
}

/// Counts missing trailing closing parentheses in a formula (outside strings,
/// quoted sheet names, structured references, and array braces). Returns 0 if
/// already balanced, if there are excess closing parens, or if quotes/braces
/// are unclosed.
export function missingClosingParenthesesCount(formula: string): number {
  let parenDepth = 0
  let braceDepth = 0
  let i = 0
  while (i < formula.length) {
    const ch = formula[i]!
    if (ch === '"' || ch === "'") {
      const q = skipQuoted(formula, i)
      if (!q.closed) return 0
      i = q.end
      continue
    }
    if (ch === '[') {
      const b = skipBracketed(formula, i)
      i = b.end
      continue
    }
    if (ch === '{') {
      braceDepth += 1
    } else if (ch === '}') {
      braceDepth -= 1
      if (braceDepth < 0) return 0
    } else if (braceDepth === 0) {
      if (ch === '(') parenDepth += 1
      else if (ch === ')') {
        parenDepth -= 1
        if (parenDepth < 0) return 0
      }
    }
    i += 1
  }
  if (braceDepth !== 0 || parenDepth <= 0) return 0
  return parenDepth
}

/// Appends missing closing `)` to a formula (matching Excel's auto-correction
/// on commit, e.g. `=2*(3+4` -> `=2*(3+4)`). Leaves already-balanced or
/// otherwise malformed formulas untouched.
export function balanceFormulaParentheses(formula: string): string {
  const missing = missingClosingParenthesesCount(formula)
  return missing > 0 ? `${formula}${')'.repeat(missing)}` : formula
}

/// Unwraps outer balanced parentheses around an expression slice and reports
/// whether the inner expression is an array constant `{...}`.
function isArrayConstantExpression(expr: string): boolean {
  let text = expr.trim()
  while (text.startsWith('(') && text.endsWith(')')) {
    // Only unwrap if the opening `(` actually matches the final `)`.
    let depth = 0
    let matchesEnd = true
    for (let i = 0; i < text.length; i += 1) {
      const ch = text[i]!
      if (ch === '"' || ch === "'") {
        i = skipQuoted(text, i).end - 1
        continue
      }
      if (ch === '(') depth += 1
      else if (ch === ')') {
        depth -= 1
        if (depth === 0 && i < text.length - 1) {
          matchesEnd = false
          break
        }
      }
    }
    if (!matchesEnd) break
    text = text.slice(1, -1).trim()
  }
  if (!text.startsWith('{') || !text.endsWith('}')) return false
  // Ensure the opening `{` matches the final `}` (not `{1}+{2}`).
  let depth = 0
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i]!
    if (ch === '"') {
      i = skipQuoted(text, i).end - 1
      continue
    }
    if (ch === '{') depth += 1
    else if (ch === '}') {
      depth -= 1
      if (depth === 0 && i < text.length - 1) return false
    }
  }
  return depth === 0
}

/// Splits top-level comma-separated argument slices inside `(...)`, starting
/// at the index right after `(` and ending at the matching `)`.
function splitCallArguments(formula: string, openParenIndex: number): {
  readonly args: readonly string[]
  readonly closeParenIndex: number
} | null {
  const args: string[] = []
  let depthParen = 0
  let depthBrace = 0
  let argStart = openParenIndex + 1
  let i = openParenIndex + 1
  while (i < formula.length) {
    const ch = formula[i]!
    if (ch === '"' || ch === "'") {
      const q = skipQuoted(formula, i)
      if (!q.closed) return null
      i = q.end
      continue
    }
    if (ch === '[') {
      i = skipBracketed(formula, i).end
      continue
    }
    if (ch === '(') {
      depthParen += 1
    } else if (ch === ')') {
      if (depthParen === 0 && depthBrace === 0) {
        args.push(formula.slice(argStart, i))
        return { args, closeParenIndex: i }
      }
      depthParen -= 1
    } else if (ch === '{') {
      depthBrace += 1
    } else if (ch === '}') {
      depthBrace -= 1
    } else if (ch === ',' && depthParen === 0 && depthBrace === 0) {
      args.push(formula.slice(argStart, i))
      argStart = i + 1
    }
    i += 1
  }
  return null
}

/// Scans a formula (with or without leading `=`) for any function call that
/// passes an array constant `{...}` into a reference-only argument position
/// (e.g. `=RANK.AVG(2.5,{1,2.5,2.5,4})`).
export function findRefArgArrayConstantViolation(
  formula: string,
): RefArgArrayConstantViolation | null {
  let i = 0
  while (i < formula.length) {
    const ch = formula[i]!
    if (ch === '"' || ch === "'") {
      i = skipQuoted(formula, i).end
      continue
    }
    if (ch === '[') {
      i = skipBracketed(formula, i).end
      continue
    }
    const cp = formula.codePointAt(i)!
    const sym = String.fromCodePoint(cp)
    if (!isNameChar(sym)) {
      i += sym.length
      continue
    }
    const start = i
    let end = i
    while (end < formula.length) {
      const cur = String.fromCodePoint(formula.codePointAt(end)!)
      if (!isNameChar(cur)) break
      end += cur.length
    }
    let after = end
    while (after < formula.length && /\s/.test(formula[after]!)) after += 1
    if (formula[after] === '(') {
      const rawName = formula.slice(start, end)
      const canonical = rawName
        .replace(/^_xlfn\.(?:_xlws\.)?/i, '')
        .replace(/^_xlws\./i, '')
        .toUpperCase()
      const rule = REF_ONLY_ARG_RULES[canonical]
      const parsed = splitCallArguments(formula, after)
      if (parsed) {
        if (rule) {
          for (let argIndex = 0; argIndex < parsed.args.length; argIndex += 1) {
            if (rule(argIndex) && isArrayConstantExpression(parsed.args[argIndex]!)) {
              return { fn: canonical, argIndex }
            }
          }
        }
        for (const arg of parsed.args) {
          const nested = findRefArgArrayConstantViolation(arg)
          if (nested) return nested
        }
        i = parsed.closeParenIndex + 1
        continue
      }
    }
    i = end
  }
  return null
}

/// Returns a non-null reason if a formula (already passed through
/// `balanceFormulaParentheses`) still contains an Excel-corrupting construct
/// that would make Excel refuse to open or demand repair of the workbook.
export function formulaXlsxUnsafeReason(formula: string): string | null {
  let parenDepth = 0
  let braceDepth = 0
  let i = 0
  while (i < formula.length) {
    const ch = formula[i]!
    if (ch === '"') {
      const q = skipQuoted(formula, i)
      if (!q.closed) return 'unclosed-string'
      i = q.end
      continue
    }
    if (ch === "'") {
      const q = skipQuoted(formula, i)
      if (!q.closed) return 'unclosed-quote'
      i = q.end
      continue
    }
    if (ch === '[') {
      const b = skipBracketed(formula, i)
      if (!b.closed) return 'unclosed-bracket'
      i = b.end
      continue
    }
    if (ch === '{') {
      braceDepth += 1
    } else if (ch === '}') {
      braceDepth -= 1
      if (braceDepth < 0) return 'unbalanced-braces'
    } else if (ch === '(') {
      parenDepth += 1
    } else if (ch === ')') {
      parenDepth -= 1
      if (parenDepth < 0) return 'unbalanced-parentheses'
    }
    i += 1
  }
  if (braceDepth !== 0) return 'unbalanced-braces'
  if (parenDepth !== 0) return 'unbalanced-parentheses'
  const refViolation = findRefArgArrayConstantViolation(formula)
  if (refViolation) {
    return `array-constant-in-ref-arg:${refViolation.fn}#${refViolation.argIndex + 1}`
  }
  return null
}
