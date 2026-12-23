import {
  CellValueType,
  WrapStrategy,
  type ICellData,
  type IStyleData,
  type Nullable,
} from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import { excelRowPitchPx } from '../src/renderer/autofit-line-pitch'
import {
  createEditJournal,
  recordSetRangeValues,
  toSaveEdits,
} from '../src/renderer/edit-journal'
import {
  buildCtrlEnterFormulaMatrix,
  ERROR_LITERAL_CUSTOM_KEY,
  normalizeTypedCellInput,
  parseCjkDate,
  parseDurationOrTime,
  parseLocaleDate,
  parseMixedFraction,
  truncateExcel15Digits,
} from '../src/renderer/excel-input-parity'
import { formatGeneral } from '../src/renderer/numfmt-fix'

const FIXED_NOW = new Date(2026, 2, 15) // 2026-03-15

function patternOf(cell: Nullable<ICellData>): string | undefined {
  const s = cell?.s as IStyleData | undefined
  return s?.n?.pattern
}

describe('I-H1: Typed TRUE/FALSE -> boolean cell', () => {
  it('converts exact TRUE/FALSE to CellValueType.BOOLEAN and leaves trailing-space text alone', () => {
    for (const [input, expected] of [
      ['TRUE', 1],
      ['true', 1],
      ['FALSE', 0],
      ['false', 0],
    ] as const) {
      const res = normalizeTypedCellInput({ v: input }, undefined)
      expect(res.bypassNumfmtParser).toBe(true)
      expect(res.cell?.t).toBe(CellValueType.BOOLEAN)
      expect(res.cell?.v).toBe(expected)
    }

    const withSpace = normalizeTypedCellInput({ v: 'TRUE ' }, undefined)
    expect(withSpace.bypassNumfmtParser).toBe(false)
    expect(withSpace.cell?.t).toBeUndefined()

    const textFormatted = normalizeTypedCellInput({ v: 'TRUE' }, '@')
    expect(textFormatted.bypassNumfmtParser).toBe(false)

    const apostrophe = normalizeTypedCellInput({ v: 'TRUE', t: CellValueType.FORCE_STRING }, undefined)
    expect(apostrophe.bypassNumfmtParser).toBe(false)
  })

  it('journals typed TRUE/FALSE as real booleans even when SetRangeValuesMutation omits t or includes plain p', () => {
    const journal = createEditJournal()
    recordSetRangeValues(
      journal,
      's1',
      {
        0: { 0: { v: 1, t: CellValueType.BOOLEAN, p: { body: { dataStream: 'TRUE\r\n' } } } },
        1: { 0: { v: 'FALSE' } },
      },
      undefined,
      (row) => (row === 1 ? CellValueType.BOOLEAN : undefined),
    )
    const edits = toSaveEdits(journal)
    expect(edits[0]?.value).toBe(true)
    expect(edits[1]?.value).toBe(false)
  })
})

describe('I-M15: Typed error literals -> error cell (t="e")', () => {
  it('recognizes all 7 Excel error literals (case-insensitive) and ignores #SPILL!/#CALC!/text cells', () => {
    for (const [input, normalized] of [
      ['#N/A', '#N/A'],
      ['#n/a', '#N/A'],
      ['#DIV/0!', '#DIV/0!'],
      ['#VALUE!', '#VALUE!'],
      ['#REF!', '#REF!'],
      ['#NAME?', '#NAME?'],
      ['#NUM!', '#NUM!'],
      ['#NULL!', '#NULL!'],
    ] as const) {
      const res = normalizeTypedCellInput({ v: input }, undefined)
      expect(res.bypassNumfmtParser).toBe(true)
      expect(res.cell?.v).toBe(normalized)
      expect((res.cell?.custom as Record<string, unknown>)?.[ERROR_LITERAL_CUSTOM_KEY]).toBe(true)
    }

    // #SPILL! and #CALC! stay plain strings when typed in Excel
    expect(normalizeTypedCellInput({ v: '#SPILL!' }, undefined).bypassNumfmtParser).toBe(false)
    expect(normalizeTypedCellInput({ v: '#CALC!' }, undefined).bypassNumfmtParser).toBe(false)

    // Apostrophe and @ text-formatted cells remain plain strings
    const forced = normalizeTypedCellInput({ v: '#N/A', t: CellValueType.FORCE_STRING }, undefined)
    expect((forced.cell?.custom as Record<string, unknown> | undefined)?.[ERROR_LITERAL_CUSTOM_KEY]).toBeUndefined()
    const textCell = normalizeTypedCellInput({ v: '#N/A' }, '@')
    expect((textCell.cell?.custom as Record<string, unknown> | undefined)?.[ERROR_LITERAL_CUSTOM_KEY]).toBeUndefined()
  })

  it('propagates isError through edit-journal to toSaveEdits', () => {
    const journal = createEditJournal()
    const normalized = normalizeTypedCellInput({ v: '#n/a' }, undefined)
    recordSetRangeValues(journal, 's1', {
      0: { 0: normalized.cell },
      1: { 0: { v: '#N/A', t: CellValueType.FORCE_STRING } },
    })
    const edits = toSaveEdits(journal)
    expect(edits[0]).toMatchObject({ value: '#N/A', isError: true })
    expect(edits[1]?.value).toBe('#N/A')
    expect(edits[1]?.isError).toBeUndefined()
  })
})

describe('I-H3: Numbers > 15 significant digits', () => {
  it('truncates >15 significant digits toward zero to IEEE-754 numbers and keeps text/apostrophe/overflow as text', () => {
    expect(truncateExcel15Digits('123456789012345678')).toBe(123456789012345000)
    expect(truncateExcel15Digits('1.23456789012345678')).toBe(1.23456789012345)
    expect(truncateExcel15Digits('12345678901234567890')).toBe(12345678901234500000)
    expect(truncateExcel15Digits('1E+400')).toBe('overflow')
    expect(truncateExcel15Digits('123456789012345')).toBeNull()

    const intRes = normalizeTypedCellInput({ v: '123456789012345678' }, undefined)
    expect(intRes.bypassNumfmtParser).toBe(true)
    expect(intRes.cell?.t).toBe(CellValueType.NUMBER)
    expect(intRes.cell?.v).toBe(123456789012345000)

    const decRes = normalizeTypedCellInput({ v: '1.23456789012345678' }, undefined)
    expect(decRes.cell?.t).toBe(CellValueType.NUMBER)
    expect(decRes.cell?.v).toBe(1.23456789012345)

    // Apostrophe and @ text format MUST remain text
    const apo = normalizeTypedCellInput(
      { v: '123456789012345678', t: CellValueType.FORCE_STRING },
      undefined,
    )
    expect(apo.cell?.t).toBe(CellValueType.FORCE_STRING)
    expect(apo.cell?.v).toBe('123456789012345678')

    const textFmt = normalizeTypedCellInput({ v: '123456789012345678' }, '@')
    expect(textFmt.bypassNumfmtParser).toBe(false)
    expect(textFmt.cell?.v).toBe('123456789012345678')
  })
})

describe('I-M6: Alt+Enter multiline text enables wrapText', () => {
  it('sets WrapStrategy.WRAP on multiline rich text or string and journals wrapText=true', () => {
    const richMultiline: ICellData = {
      p: {
        id: 'd1',
        body: {
          dataStream: 'line1\rline2\r\n',
          paragraphs: [{ startIndex: 5 }, { startIndex: 11 }],
        },
        documentStyle: {},
      },
    }
    const res = normalizeTypedCellInput(richMultiline, undefined)
    expect((res.cell?.s as IStyleData)?.tb).toBe(WrapStrategy.WRAP)

    const journal = createEditJournal()
    recordSetRangeValues(journal, 's1', { 0: { 0: res.cell } })
    const edits = toSaveEdits(journal)
    expect(edits[0]?.value).toBe('line1\nline2')
    expect(edits[0]?.style?.wrapText).toBe(true)
  })
})

describe('I-H2, I-M8, I-M9, I-M16, L1, L2, L14: Locale-aware input parsing and formatting', () => {
  it('parses Chinese and Korean dates (I-H2) and rejects invalid calendar dates', () => {
    expect(parseCjkDate('2024年3月5日', FIXED_NOW)).toEqual({
      v: 45356,
      z: 'yyyy"年"m"月"d"日"',
    })
    expect(parseCjkDate('3月5日', FIXED_NOW)).toEqual({
      v: 46086,
      z: 'm"月"d"日"',
    })
    expect(parseCjkDate('2024年3月', FIXED_NOW)).toEqual({
      v: 45352,
      z: 'yyyy"年"m"月"',
    })
    expect(parseCjkDate('2024年2月30日', FIXED_NOW)).toBeNull()
    expect(parseCjkDate('2024년 3월 5일', FIXED_NOW)).toEqual({
      v: 45356,
      z: 'yyyy"년" m"월" d"일"',
    })
  })

  it('parses mixed fractions (I-M8) and rejects zero denominator', () => {
    expect(parseMixedFraction('1 1/2')).toEqual({ v: 1.5, z: '# ?/?' })
    expect(parseMixedFraction('0 1/2')).toEqual({ v: 0.5, z: '# ?/?' })
    expect(parseMixedFraction('-1 1/2')).toEqual({ v: -1.5, z: '# ?/?' })
    expect(parseMixedFraction('-0 1/2')).toEqual({ v: -0.5, z: '# ?/?' })
    expect(parseMixedFraction('1 3/16')).toEqual({ v: 1.1875, z: '# ??/??' })
    expect(parseMixedFraction('1 1/0')).toBeNull()
  })

  it('parses durations >= 24h (I-M16) and Excel time formats (L2)', () => {
    expect(parseDurationOrTime('24:00')).toEqual({ v: 1, z: '[h]:mm:ss' })
    const d25 = parseDurationOrTime('25:00')
    expect(d25).not.toBeNull()
    expect(d25).not.toBe('force-text')
    if (d25 && d25 !== 'force-text') {
      expect(d25.v).toBeCloseTo(25 / 24, 12)
      expect(d25.z).toBe('[h]:mm:ss')
    }
    expect(parseDurationOrTime('24:60')).toBe('force-text')
    expect(parseDurationOrTime('12:30')).toEqual({ v: 12.5 / 24, z: 'h:mm' })
    expect(parseDurationOrTime('12:30:45')).toMatchObject({ z: 'h:mm:ss' })
    expect(parseDurationOrTime('3:')).toEqual({ v: 0.125, z: 'h:mm' })
  })

  it('respects locale date order (I-M9): zh-CN YMD vs en-US MDY, plus Mar-24', () => {
    // zh-CN (YMD): 3/5/2024 is text, 1/2/3 is 2001/2/3, 2024-3-5 is yyyy/m/d, 1/2 is CJK month-day format
    expect(parseLocaleDate('3/5/2024', 'yyyy/m/d', 'zh', FIXED_NOW)).toBe('force-text')
    expect(parseLocaleDate('1/2/3', 'yyyy/m/d', 'zh', FIXED_NOW)).toEqual({
      v: 36925,
      z: 'yyyy/m/d',
    })
    expect(parseLocaleDate('2024-3-5', 'yyyy/m/d', 'zh', FIXED_NOW)).toEqual({
      v: 45356,
      z: 'yyyy/m/d',
    })
    expect(parseLocaleDate('1/2', 'yyyy/m/d', 'zh', FIXED_NOW)).toEqual({
      v: 46024,
      z: 'm"月"d"日"',
    })
    expect(parseLocaleDate('Mar-24', 'yyyy/m/d', 'zh', FIXED_NOW)).toEqual({
      v: 46105,
      z: 'd-mmm',
    })

    // en-US (MDY): 3/5/2024 must NOT be forced to text
    expect(parseLocaleDate('3/5/2024', 'm/d/yyyy', 'en', FIXED_NOW)).toBeNull()
    expect(parseLocaleDate('1/2/3', 'm/d/yyyy', 'en', FIXED_NOW)).toEqual({
      v: 37623,
      z: 'm/d/yyyy',
    })
  })

  it('upgrades currency input patterns to Excel two-section red negative format (L1) and trims scientific zeros (L14)', () => {
    const usd = normalizeTypedCellInput({ v: '$1,234.5' }, undefined)
    expect(usd.cell?.v).toBe(1234.5)
    expect(patternOf(usd.cell)).toBe('$#,##0.00_);[Red]($#,##0.00)')

    const negUsd = normalizeTypedCellInput({ v: '$-5' }, undefined)
    expect(negUsd.cell?.v).toBe(-5)
    expect(patternOf(negUsd.cell)).toBe('$#,##0_);[Red]($#,##0)')

    const cny = normalizeTypedCellInput({ v: '¥100' }, undefined)
    expect(cny.cell?.v).toBe(100)
    expect(patternOf(cny.cell)).toBe('¥#,##0;[Red]¥-#,##0')

    expect(formatGeneral(99999999999, 8)).toBe('1E+11')
  })
})

describe('D-H3, D-M13, I-L4: Ctrl+Enter formula translation, paren balancing, and DengXian row height', () => {
  it('translates relative references per cell across selection on Ctrl+Enter (D-H3)', () => {
    const matrix = buildCtrlEnterFormulaMatrix(
      '=A1*10+$B$1',
      0,
      3,
      [{ startRow: 0, endRow: 3, startColumn: 3, endColumn: 3 }],
      { f: '=A1*10+$B$1' },
    )
    expect(matrix[0]![3]!.f).toBe('=A1*10+$B$1')
    expect(matrix[1]![3]!.f).toBe('=A2*10+$B$1')
    expect(matrix[2]![3]!.f).toBe('=A3*10+$B$1')
    expect(matrix[3]![3]!.f).toBe('=A4*10+$B$1')

    // Reverse selection where anchor is at bottom-right (D4)
    const rev = buildCtrlEnterFormulaMatrix(
      '=A4*10',
      3,
      3,
      [{ startRow: 0, endRow: 3, startColumn: 3, endColumn: 3 }],
      { f: '=A4*10' },
    )
    expect(rev[0]![3]!.f).toBe('=A1*10')
    expect(rev[3]![3]!.f).toBe('=A4*10')
  })

  it('auto-balances missing closing parentheses on formula commit (D-M13)', () => {
    const res = normalizeTypedCellInput({ f: '=2*(3+4' }, undefined)
    expect(res.cell?.f).toBe('=2*(3+4)')
  })

  it('computes 14pt (18.67px) row pitch for DengXian / 等线 11pt (I-L4)', () => {
    const px = excelRowPitchPx('等线', 11, {
      fontBoundingBoxAscent: 0,
      fontBoundingBoxDescent: 0,
    })
    expect((px * 72) / 96).toBeCloseTo(14, 5)
  })
})

describe('D-L14 & D-H1: Engine-level HYPERLINK plain string and stripped LET/LAMBDA evaluation', () => {
  it('patches IHyperlinkEngineFormulaService.generateCellValue to omit rich-text \\r\\n', async () => {
    const { IHyperlinkEngineFormulaService, LexerTreeBuilder } = await import(
      '@univerjs/engine-formula'
    )
    const { INumfmtService, SheetInterceptorService } = await import('@univerjs/sheets')
    const { installExcelInputParity } = await import('../src/renderer/excel-input-parity')

    const hyperlinkSvc = {
      generateCellValue: (_url: string, label: string) => ({
        p: { body: { dataStream: `${label}\r\n` } },
      }),
    }
    const lexer = { checkIfAddBracket: (_formula: string) => 0 }
    let registeredPriority = 0
    let registeredHandler:
      | ((v: unknown, ctx: unknown, next: (x: unknown) => unknown) => unknown)
      | null = null
    const interceptorSvc = {
      writeCellInterceptor: {
        intercept: (_key: unknown, cfg: { priority: number; handler: typeof registeredHandler }) => {
          registeredPriority = cfg.priority
          registeredHandler = cfg.handler
          return () => {}
        },
      },
    }
    const numfmtSvc = { getValue: () => null }
    const map = new Map<unknown, unknown>([
      [SheetInterceptorService, interceptorSvc],
      [INumfmtService, numfmtSvc],
      [LexerTreeBuilder, lexer],
      [IHyperlinkEngineFormulaService, hyperlinkSvc],
    ])
    const fakeRuntime = {
      univer: {
        __getInjector: () => ({
          get: (token: unknown) => {
            if (!map.has(token)) throw new Error('missing')
            return map.get(token)
          },
        }),
      },
    }

    const disposable = installExcelInputParity(fakeRuntime as never)
    expect(registeredPriority).toBe(95)
    let nextCalls = 0
    const next = (x: unknown) => {
      nextCalls++
      return x
    }
    const ctx = { unitId: 'u', subUnitId: 's', row: 0, col: 0 }
    expect(registeredHandler!({ v: 'TRUE' }, ctx, next)).toMatchObject({
      v: 1,
      t: CellValueType.BOOLEAN,
    })
    expect(registeredHandler!({ v: '123456789012345678' }, ctx, next)).toMatchObject({
      v: 123456789012345000,
      t: CellValueType.NUMBER,
    })
    expect(registeredHandler!({ v: '25:00' }, ctx, next)).toMatchObject({
      v: 25 / 24,
      t: CellValueType.NUMBER,
    })
    expect(registeredHandler!({ v: '2024\u5E743\u67085\u65E5' }, ctx, next)).toMatchObject({
      v: 45356,
      t: CellValueType.NUMBER,
      s: { n: { pattern: 'yyyy"\u5E74"m"\u6708"d"\u65E5"' } },
    })
    // Short-circuits Univer's linear interceptor loop before date-entry (90) and sheets-numfmt-ui (0).
    expect(nextCalls).toBe(0)
    expect(hyperlinkSvc.generateCellValue('https://example.com', 'link')).toEqual({
      v: 'link',
      t: CellValueType.STRING,
    })
    expect(lexer.checkIfAddBracket('=2*(3+4')).toBe(1)
    expect(lexer.checkIfAddBracket('=2*(3+(4+5')).toBe(2)
    disposable.dispose()
    expect(hyperlinkSvc.generateCellValue('https://example.com', 'link')).toEqual({
      p: { body: { dataStream: 'link\r\n' } },
    })
  })
})
