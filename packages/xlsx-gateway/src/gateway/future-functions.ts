/// Excel stores post-2007 function names in file formulas behind an
/// `_xlfn.` marker (worksheet-scope dynamic-array functions behind
/// `_xlfn._xlws.`) and shows the plain name in the UI. The sidecar strips
/// the markers on read; this restores them when a formula is serialized
/// back into sheet XML — without the marker Excel repairs the call to
/// #NAME?.

/// Functions Excel 2007 does not know, keyed by the marker they need.
const XLWS_FUNCTIONS = new Set(['FILTER', 'SORT'])

const XLFN_FUNCTIONS = new Set([
  // Excel 2010
  'AGGREGATE',
  'BETA.DIST',
  'BETA.INV',
  'BINOM.DIST',
  'BINOM.INV',
  'CEILING.PRECISE',
  'CHISQ.DIST',
  'CHISQ.DIST.RT',
  'CHISQ.INV',
  'CHISQ.INV.RT',
  'CHISQ.TEST',
  'CONFIDENCE.NORM',
  'CONFIDENCE.T',
  'COVARIANCE.P',
  'COVARIANCE.S',
  'ERF.PRECISE',
  'ERFC.PRECISE',
  'EXPON.DIST',
  'F.DIST',
  'F.DIST.RT',
  'F.INV',
  'F.INV.RT',
  'F.TEST',
  'FLOOR.PRECISE',
  'GAMMA.DIST',
  'GAMMA.INV',
  'GAMMALN.PRECISE',
  'HYPGEOM.DIST',
  'LOGNORM.DIST',
  'LOGNORM.INV',
  'MODE.MULT',
  'MODE.SNGL',
  'NEGBINOM.DIST',
  'NETWORKDAYS.INTL',
  'NORM.DIST',
  'NORM.INV',
  'NORM.S.DIST',
  'NORM.S.INV',
  'PERCENTILE.EXC',
  'PERCENTILE.INC',
  'PERCENTRANK.EXC',
  'PERCENTRANK.INC',
  'POISSON.DIST',
  'QUARTILE.EXC',
  'QUARTILE.INC',
  'RANK.AVG',
  'RANK.EQ',
  'STDEV.P',
  'STDEV.S',
  'T.DIST',
  'T.DIST.2T',
  'T.DIST.RT',
  'T.INV',
  'T.INV.2T',
  'T.TEST',
  'VAR.P',
  'VAR.S',
  'WEIBULL.DIST',
  'WORKDAY.INTL',
  'Z.TEST',
  // Excel 2013
  'ACOT',
  'ACOTH',
  'ARABIC',
  'BASE',
  'BINOM.DIST.RANGE',
  'BITAND',
  'BITLSHIFT',
  'BITOR',
  'BITRSHIFT',
  'BITXOR',
  'CEILING.MATH',
  'COMBINA',
  'COT',
  'COTH',
  'CSC',
  'CSCH',
  'DAYS',
  'DECIMAL',
  'ENCODEURL',
  'FILTERXML',
  'FLOOR.MATH',
  'FORMULATEXT',
  'GAMMA',
  'GAUSS',
  'IFNA',
  'IMCOSH',
  'IMCOT',
  'IMCSC',
  'IMCSCH',
  'IMSEC',
  'IMSECH',
  'IMSINH',
  'IMTAN',
  'ISFORMULA',
  'ISOWEEKNUM',
  'MUNIT',
  'NUMBERVALUE',
  'PDURATION',
  'PERMUTATIONA',
  'PHI',
  'RRI',
  'SEC',
  'SECH',
  'SHEET',
  'SHEETS',
  'SKEW.P',
  'UNICHAR',
  'UNICODE',
  'WEBSERVICE',
  'XOR',
  // Excel 2016
  'CONCAT',
  'FORECAST.ETS',
  'FORECAST.ETS.CONFINT',
  'FORECAST.ETS.SEASONALITY',
  'FORECAST.ETS.STAT',
  'FORECAST.LINEAR',
  'IFS',
  'MAXIFS',
  'MINIFS',
  'SWITCH',
  'TEXTJOIN',
  // Microsoft 365
  'BYCOL',
  'BYROW',
  'CHOOSECOLS',
  'CHOOSEROWS',
  'DROP',
  'EXPAND',
  'GROUPBY',
  'HSTACK',
  'IMAGE',
  'ISOMITTED',
  'LAMBDA',
  'LET',
  'MAKEARRAY',
  'MAP',
  'PIVOTBY',
  'RANDARRAY',
  'REDUCE',
  'SCAN',
  'SEQUENCE',
  'SORTBY',
  'STOCKHISTORY',
  'TAKE',
  'TEXTAFTER',
  'TEXTBEFORE',
  'TEXTSPLIT',
  'TOCOL',
  'TOROW',
  'UNIQUE',
  'VSTACK',
  'WRAPCOLS',
  'WRAPROWS',
  'XLOOKUP',
  'XMATCH',
  'ARRAYTOTEXT',
  'PERCENTOF',
  'REGEXEXTRACT',
  'REGEXREPLACE',
  'REGEXTEST',
  'VALUETOTEXT',
  // Storage forms of the @ implicit-intersection and # spill operators.
  'SINGLE',
  'ANCHORARRAY',
])

/// Functions whose result spills into neighbouring cells. Excel 365 only
/// spills a stored formula that is marked as a dynamic array (`t="array"` on
/// the <f> plus `cm="1"` on the cell); an unmarked call is read as `@FILTER`
/// and returns one value.
const SPILL_FUNCTIONS = new Set([
  'BYCOL',
  'BYROW',
  'CHOOSECOLS',
  'CHOOSEROWS',
  'DROP',
  'EXPAND',
  'FILTER',
  'GROUPBY',
  'HSTACK',
  'LAMBDA',
  'MAKEARRAY',
  'MAP',
  'PIVOTBY',
  'RANDARRAY',
  'REDUCE',
  'REGEXEXTRACT',
  'SCAN',
  'SEQUENCE',
  'SORT',
  'SORTBY',
  'TAKE',
  'TEXTSPLIT',
  'TOCOL',
  'TOROW',
  'UNIQUE',
  'VSTACK',
  'WRAPCOLS',
  'WRAPROWS',
])

interface FormulaCall {
  start: number
  end: number
  name: string
  marked: boolean
}

function isNameCharacter(character: string): boolean {
  return (
    character === '_' ||
    character === '.' ||
    character === '\\' ||
    character === '$' ||
    /[\p{L}\p{N}]/u.test(character)
  )
}

function quotedEnd(formula: string, start: number): number {
  const quote = formula[start]
  let index = start + 1
  while (index < formula.length) {
    if (formula[index] === quote) {
      if (formula[index + 1] === quote) {
        index += 2
        continue
      }
      return index + 1
    }
    index += 1
  }
  return formula.length
}

function bracketedEnd(formula: string, start: number): number {
  let depth = 1
  let index = start + 1
  while (index < formula.length && depth > 0) {
    const ch = formula[index]
    if (ch === "'") {
      index += 2
      continue
    }
    if (ch === '[') depth += 1
    else if (ch === ']') depth -= 1
    index += 1
  }
  return index
}

function functionCalls(formula: string): FormulaCall[] {
  const calls: FormulaCall[] = []
  let cursor = 0
  while (cursor < formula.length) {
    const character = formula[cursor]!
    if (character === '"' || character === "'") {
      cursor = quotedEnd(formula, cursor)
      continue
    }
    if (character === '[') {
      cursor = bracketedEnd(formula, cursor)
      continue
    }
    const codePoint = formula.codePointAt(cursor)!
    const symbol = String.fromCodePoint(codePoint)
    if (!isNameCharacter(symbol)) {
      cursor += symbol.length
      continue
    }
    const start = cursor
    let end = cursor
    while (end < formula.length) {
      const current = String.fromCodePoint(formula.codePointAt(end)!)
      if (!isNameCharacter(current)) break
      end += current.length
    }
    let after = end
    while (after < formula.length && /\s/.test(formula[after]!)) after += 1
    if (formula[after] === '(') {
      const token = formula.slice(start, end)
      const marked = /^_xlfn\.(?:_xlws\.)?/i.test(token) || /^_xlws\./i.test(token)
      const name = token.replace(/^_xlfn\.(?:_xlws\.)?/i, '').replace(/^_xlws\./i, '')
      calls.push({ start, end, name, marked })
    }
    cursor = end
  }
  return calls
}

export function spillsDynamicArray(formula: string): boolean {
  return (
    /^\s*=?\s*ANCHORARRAY\(/i.test(spillReferencesAsAnchorArray(formula)) ||
    functionCalls(formula).some((call) => SPILL_FUNCTIONS.has(call.name.toUpperCase()))
  )
}

/// The file format has no `A1#`: Excel stores it as ANCHORARRAY(A1) and
/// rejects the bare operator. Text, quoted sheet names and bracketed table
/// references are left alone.
function spillReferencesAsAnchorArray(formula: string): string {
  if (!formula.includes('#')) return formula
  return formula.replace(
    /("(?:[^"]|"")*"|\[(?:[^[\]]|\[[^\]]*\])*\])|((?:(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!)?(?<![\p{L}\p{N}_.])\$?[A-Za-z]{1,3}\$?\d+)#(?![\p{L}\p{N}_])/gu,
    (text: string, skipped: string | undefined, reference: string | undefined) =>
      skipped === undefined ? `ANCHORARRAY(${reference})` : text,
  )
}

interface ArgSpan {
  readonly start: number
  readonly end: number
}

function splitTopLevelArgs(formula: string, openParen: number): {
  readonly args: readonly ArgSpan[]
  readonly closeParen: number
} | null {
  const args: ArgSpan[] = []
  let depthParen = 0
  let depthBrace = 0
  let argStart = openParen + 1
  let index = openParen + 1
  while (index < formula.length) {
    const ch = formula[index]!
    if (ch === '"' || ch === "'") {
      index = quotedEnd(formula, index)
      continue
    }
    if (ch === '[') {
      index = bracketedEnd(formula, index)
      continue
    }
    if (ch === '(') {
      depthParen += 1
    } else if (ch === ')') {
      if (depthParen === 0 && depthBrace === 0) {
        args.push({ start: argStart, end: index })
        return { args, closeParen: index }
      }
      depthParen -= 1
    } else if (ch === '{') {
      depthBrace += 1
    } else if (ch === '}') {
      depthBrace -= 1
    } else if (ch === ',' && depthParen === 0 && depthBrace === 0) {
      args.push({ start: argStart, end: index })
      argStart = index + 1
    }
    index += 1
  }
  return null
}

/// Formats a LET/LAMBDA parameter declaration argument with `_xlpm.`,
/// preserving surrounding whitespace and returning its upper-case bare name.
function markParameterDeclaration(rawArg: string): { text: string; key: string } | null {
  const match = /^(\s*)(?:_xlpm\.)?([\p{L}_\\][\p{L}\p{N}_.\\]*)(\s*)$/iu.exec(rawArg)
  if (!match) return null
  const [, leading = '', name = '', trailing = ''] = match
  return {
    text: `${leading}_xlpm.${name}${trailing}`,
    key: name.toUpperCase(),
  }
}

function rewriteSegmentWithMarkers(segment: string, scope: ReadonlySet<string>): string {
  let out = ''
  let cursor = 0
  while (cursor < segment.length) {
    const character = segment[cursor]!
    if (character === '"' || character === "'") {
      const end = quotedEnd(segment, cursor)
      out += segment.slice(cursor, end)
      cursor = end
      continue
    }
    if (character === '[') {
      const end = bracketedEnd(segment, cursor)
      out += segment.slice(cursor, end)
      cursor = end
      continue
    }
    const codePoint = segment.codePointAt(cursor)!
    const symbol = String.fromCodePoint(codePoint)
    if (!isNameCharacter(symbol)) {
      out += symbol
      cursor += symbol.length
      continue
    }
    const start = cursor
    let end = cursor
    while (end < segment.length) {
      const current = String.fromCodePoint(segment.codePointAt(end)!)
      if (!isNameCharacter(current)) break
      end += current.length
    }
    const token = segment.slice(start, end)
    let after = end
    while (after < segment.length && /\s/.test(segment[after]!)) after += 1
    const prevChar = start > 0 ? segment[start - 1] : ''
    const nextChar = segment[after] ?? ''
    const isCall = nextChar === '('
    const isQualifiedOrSheet = prevChar === '!' || prevChar === '.' || nextChar === '!'

    if (isCall) {
      const hasXlpm = /^_xlpm\./i.test(token)
      const bareIfXlpm = hasXlpm ? token.slice(6) : token
      const markedFn = /^_xlfn\.(?:_xlws\.)?/i.test(token) || /^_xlws\./i.test(token)
      const fnName = token.replace(/^_xlfn\.(?:_xlws\.)?/i, '').replace(/^_xlws\./i, '')
      const canonical = fnName.toUpperCase()
      const callArgs = splitTopLevelArgs(segment, after)

      // Calling a bound LAMBDA parameter, e.g. LET(f, LAMBDA(x, x+1), f(10)).
      if (!isQualifiedOrSheet && (hasXlpm || scope.has(bareIfXlpm.toUpperCase()))) {
        const emittedName = hasXlpm ? token : `_xlpm.${token}`
        if (callArgs) {
          const rewrittenArgs = callArgs.args
            .map((arg) => rewriteSegmentWithMarkers(segment.slice(arg.start, arg.end), scope))
            .join(',')
          out += `${emittedName}${segment.slice(end, after)}(${rewrittenArgs})`
          cursor = callArgs.closeParen + 1
          continue
        }
        out += emittedName
        cursor = end
        continue
      }

      const emittedFn = markedFn
        ? token
        : XLWS_FUNCTIONS.has(canonical)
          ? `_xlfn._xlws.${canonical}`
          : XLFN_FUNCTIONS.has(canonical)
            ? `_xlfn.${canonical}`
            : token

      if (callArgs && canonical === 'LET' && callArgs.args.length >= 3 && callArgs.args.length % 2 === 1) {
        const localScope = new Set(scope)
        const parts: string[] = []
        for (let i = 0; i < callArgs.args.length - 1; i += 2) {
          const nameSlice = segment.slice(callArgs.args[i]!.start, callArgs.args[i]!.end)
          const valueSlice = segment.slice(callArgs.args[i + 1]!.start, callArgs.args[i + 1]!.end)
          const decl = markParameterDeclaration(nameSlice)
          parts.push(decl ? decl.text : rewriteSegmentWithMarkers(nameSlice, localScope))
          // Initializer evaluates before the newly declared name enters scope.
          parts.push(rewriteSegmentWithMarkers(valueSlice, localScope))
          if (decl) localScope.add(decl.key)
        }
        const bodyArg = callArgs.args[callArgs.args.length - 1]!
        parts.push(rewriteSegmentWithMarkers(segment.slice(bodyArg.start, bodyArg.end), localScope))
        out += `${emittedFn}${segment.slice(end, after)}(${parts.join(',')})`
        cursor = callArgs.closeParen + 1
        continue
      }

      if (callArgs && canonical === 'LAMBDA' && callArgs.args.length >= 2) {
        const localScope = new Set(scope)
        const parts: string[] = []
        for (let i = 0; i < callArgs.args.length - 1; i += 1) {
          const paramSlice = segment.slice(callArgs.args[i]!.start, callArgs.args[i]!.end)
          const decl = markParameterDeclaration(paramSlice)
          parts.push(decl ? decl.text : rewriteSegmentWithMarkers(paramSlice, localScope))
          if (decl) localScope.add(decl.key)
        }
        const bodyArg = callArgs.args[callArgs.args.length - 1]!
        parts.push(rewriteSegmentWithMarkers(segment.slice(bodyArg.start, bodyArg.end), localScope))
        out += `${emittedFn}${segment.slice(end, after)}(${parts.join(',')})`
        cursor = callArgs.closeParen + 1
        continue
      }

      if (callArgs) {
        const rewrittenArgs = callArgs.args
          .map((arg) => rewriteSegmentWithMarkers(segment.slice(arg.start, arg.end), scope))
          .join(',')
        out += `${emittedFn}${segment.slice(end, after)}(${rewrittenArgs})`
        cursor = callArgs.closeParen + 1
        continue
      }

      out += emittedFn
      cursor = end
      continue
    }

    // Non-call identifier: prefix with `_xlpm.` when bound by an enclosing LET/LAMBDA.
    if (!isQualifiedOrSheet && !/^_xlpm\./i.test(token) && scope.has(token.toUpperCase())) {
      out += `_xlpm.${token}`
    } else {
      out += token
    }
    cursor = end
  }
  return out
}

/// Prefixes future-function calls with `_xlfn.` / `_xlfn._xlws.` and
/// LET/LAMBDA parameter declarations and references with `_xlpm.`, outside
/// string literals, quoted sheet names and structured references.
export function withFutureFunctionMarkers(source: string): string {
  const formula = spillReferencesAsAnchorArray(source)
  return rewriteSegmentWithMarkers(formula, new Set())
}

/// Inverse of `withFutureFunctionMarkers` for read paths: strips `_xlfn.`,
/// `_xlfn._xlws.`, `_xlws.` (on calls) and `_xlpm.` (on LET/LAMBDA parameters)
/// outside string literals and quoted sheet names so the UI and formula engine
/// see clean names.
export function stripFutureFunctionMarkers(formula: string): string {
  if (
    !/(_xlfn\.|_xlws\.|_xlpm\.)/i.test(formula)
  ) {
    return formula
  }
  let out = ''
  let cursor = 0
  while (cursor < formula.length) {
    const ch = formula[cursor]!
    if (ch === '"' || ch === "'") {
      const end = quotedEnd(formula, cursor)
      out += formula.slice(cursor, end)
      cursor = end
      continue
    }
    if (ch === '[') {
      const end = bracketedEnd(formula, cursor)
      out += formula.slice(cursor, end)
      cursor = end
      continue
    }
    const codePoint = formula.codePointAt(cursor)!
    const symbol = String.fromCodePoint(codePoint)
    if (!isNameCharacter(symbol)) {
      out += symbol
      cursor += symbol.length
      continue
    }
    const start = cursor
    let end = cursor
    while (end < formula.length) {
      const current = String.fromCodePoint(formula.codePointAt(end)!)
      if (!isNameCharacter(current)) break
      end += current.length
    }
    const token = formula.slice(start, end)
    let after = end
    while (after < formula.length && /\s/.test(formula[after]!)) after += 1
    if (/^_xlpm\./i.test(token) && token.length > 6) {
      out += token.slice(6)
    } else if (formula[after] === '(') {
      const stripped = token
        .replace(/^_xlfn\._xlws\./i, '')
        .replace(/^_xlfn\./i, '')
        .replace(/^_xlws\./i, '')
      out += stripped.length > 0 ? stripped : token
    } else {
      out += token
    }
    cursor = end
  }
  return out
}
