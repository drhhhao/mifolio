import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import { blankXlsxBuffer } from '../src/gateway/csv-import-xlsx'
import {
  balanceFormulaParentheses,
  findRefArgArrayConstantViolation,
  formulaXlsxUnsafeReason,
} from '../src/gateway/formula-safety'
import {
  stripFutureFunctionMarkers,
  withFutureFunctionMarkers,
} from '../src/gateway/future-functions'
import { applyCfRules } from '../src/gateway/xlsx-cf'
import { defaultWorkbookStyleForLocale } from '../src/gateway/xlsx-default-styles'
import { applyDvRules } from '../src/gateway/xlsx-dv'
import { applyCellEditsToXlsx, readBasicWorkbook } from '../src/gateway/xlsx-gateway'
import { StylesheetEditor } from '../src/gateway/xlsx-styles'

describe('D-H1: LET / LAMBDA _xlpm. parameter markers (write + read-back)', () => {
  it('adds _xlfn. and _xlpm. prefixes to LET, LAMBDA, REDUCE, MAP, SCAN, MAKEARRAY, BYROW, BYCOL, ISOMITTED', () => {
    expect(withFutureFunctionMarkers('LET(a,2,a*3)')).toBe('_xlfn.LET(_xlpm.a,2,_xlpm.a*3)')
    expect(withFutureFunctionMarkers('LET(a,2,b,a+1,a*b)')).toBe(
      '_xlfn.LET(_xlpm.a,2,_xlpm.b,_xlpm.a+1,_xlpm.a*_xlpm.b)',
    )
    expect(withFutureFunctionMarkers('REDUCE(0,B2:B4,LAMBDA(a,v,a+v))')).toBe(
      '_xlfn.REDUCE(0,B2:B4,_xlfn.LAMBDA(_xlpm.a,_xlpm.v,_xlpm.a+_xlpm.v))',
    )
    expect(withFutureFunctionMarkers('MAP(A1:A3,LAMBDA(x,x*2))')).toBe(
      '_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2))',
    )
    expect(withFutureFunctionMarkers('SCAN(0,A1:A3,LAMBDA(a,v,a+v))')).toBe(
      '_xlfn.SCAN(0,A1:A3,_xlfn.LAMBDA(_xlpm.a,_xlpm.v,_xlpm.a+_xlpm.v))',
    )
    expect(withFutureFunctionMarkers('MAKEARRAY(2,2,LAMBDA(r,c,r*10+c))')).toBe(
      '_xlfn.MAKEARRAY(2,2,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,_xlpm.r*10+_xlpm.c))',
    )
    expect(withFutureFunctionMarkers('BYROW(A1:A3,LAMBDA(r,SUM(r)))')).toBe(
      '_xlfn.BYROW(A1:A3,_xlfn.LAMBDA(_xlpm.r,SUM(_xlpm.r)))',
    )
    expect(withFutureFunctionMarkers('BYCOL(A1:A3,LAMBDA(c,SUM(c)))')).toBe(
      '_xlfn.BYCOL(A1:A3,_xlfn.LAMBDA(_xlpm.c,SUM(_xlpm.c)))',
    )
    expect(withFutureFunctionMarkers('LAMBDA(x,y,IF(ISOMITTED(y),x*2,x+y))(5)')).toBe(
      '_xlfn.LAMBDA(_xlpm.x,_xlpm.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x*2,_xlpm.x+_xlpm.y))(5)',
    )
    // Calling a LET-bound lambda variable
    expect(withFutureFunctionMarkers('LET(f,LAMBDA(x,x+1),f(10))')).toBe(
      '_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(10))',
    )
  })

  it('respects strings, sheet qualifiers, case-insensitivity, scoping, and idempotency', () => {
    expect(withFutureFunctionMarkers('LET(a,"a",A&"a")')).toBe(
      '_xlfn.LET(_xlpm.a,"a",_xlpm.A&"a")',
    )
    expect(withFutureFunctionMarkers('LET(Sheet1,1,Sheet1!A1+Sheet1)')).toBe(
      '_xlfn.LET(_xlpm.Sheet1,1,Sheet1!A1+_xlpm.Sheet1)',
    )
    // Initializer evaluates before the newly bound name enters scope
    expect(withFutureFunctionMarkers('LET(a,1,LET(a,a+1,a*2))')).toBe(
      '_xlfn.LET(_xlpm.a,1,_xlfn.LET(_xlpm.a,_xlpm.a+1,_xlpm.a*2))',
    )
    // Idempotent when already marked
    const marked = '_xlfn.LET(_xlpm.a,2,_xlpm.a*3)'
    expect(withFutureFunctionMarkers(marked)).toBe(marked)
  })

  it('strips _xlfn., _xlws., and _xlpm. cleanly on read-back while preserving literals', () => {
    expect(stripFutureFunctionMarkers('_xlfn.LET(_xlpm.a,2,_xlpm.a*3)')).toBe('LET(a,2,a*3)')
    expect(
      stripFutureFunctionMarkers(
        '_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(10))',
      ),
    ).toBe('LET(f,LAMBDA(x,x+1),f(10))')
    expect(stripFutureFunctionMarkers('_xlfn._xlws.FILTER(A1:A5,B1:B5>0)')).toBe(
      'FILTER(A1:A5,B1:B5>0)',
    )
    expect(stripFutureFunctionMarkers('"_xlpm.a"&\'Sheet_xlpm.1\'!A1+My_xlpm.x')).toBe(
      '"_xlpm.a"&\'Sheet_xlpm.1\'!A1+My_xlpm.x',
    )
  })

  it('round-trips LET/LAMBDA through applyCellEditsToXlsx and readWorkbookCells', async () => {
    const blank = await blankXlsxBuffer()
    const mutated = await applyCellEditsToXlsx(blank, [
      {
        sheetName: 'Sheet1',
        row: 0,
        column: 0,
        writeValue: true,
        cell: { value: null, formula: '=LET(a,2,a*3)' },
      },
      {
        sheetName: 'Sheet1',
        row: 1,
        column: 0,
        writeValue: true,
        cell: { value: null, formula: '=REDUCE(0,B1:B3,LAMBDA(acc,v,acc+v))' },
      },
    ])
    const zip = await JSZip.loadAsync(mutated.buffer)
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(sheetXml).toContain('<f>_xlfn.LET(_xlpm.a,2,_xlpm.a*3)</f>')
    expect(sheetXml).toContain(
      '<f t="array" ref="A2">_xlfn.REDUCE(0,B1:B3,_xlfn.LAMBDA(_xlpm.acc,_xlpm.v,_xlpm.acc+_xlpm.v))</f>',
    )
    const read = await readBasicWorkbook(mutated.buffer)
    expect(read.snapshot.sheets[0]!.cells['A1']?.formula).toBe('=LET(a,2,a*3)')
    expect(read.snapshot.sheets[0]!.cells['A2']?.formula).toBe(
      '=REDUCE(0,B1:B3,LAMBDA(acc,v,acc+v))',
    )
  })
})

describe('D-H4: Data validation list JSON array serialization', () => {
  it('unwraps Univer JSON array list options into Excel comma-separated list', () => {
    const base =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>'
    const patched = applyDvRules(base, [
      {
        ranges: [{ startRow: 0, endRow: 4, startColumn: 0, endColumn: 0 }],
        rule: {
          type: 'list',
          formula1: '["open","done","hold"]',
          allowBlank: true,
          showDropDown: true,
        },
      },
    ])
    expect(patched).toContain('<formula1>"open,done,hold"</formula1>')
    expect(patched).not.toContain('[""open""')
  })

  it('keeps plain comma-separated lists and non-JSON bracketed text intact', () => {
    const base =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>'
    const patched = applyDvRules(base, [
      {
        ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
        rule: { type: 'list', formula1: '[All],Open,Closed' },
      },
    ])
    expect(patched).toContain('<formula1>"[All],Open,Closed"</formula1>')
  })

  it('marks future functions inside custom DV and CF formulas', () => {
    const base =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>'
    const dvXml = applyDvRules(base, [
      {
        ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
        rule: { type: 'custom', formula1: '=LET(x,A1,x>0)' },
      },
    ])
    expect(dvXml).toContain('<formula1>_xlfn.LET(_xlpm.x,A1,_xlpm.x&gt;0)</formula1>')

    const styles = new StylesheetEditor(
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
        '<borders count="1"><border/></borders>' +
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>' +
        '</styleSheet>',
    )
    const cfXml = applyCfRules(
      base,
      [
        {
          ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
          stopIfTrue: false,
          rule: {
            type: 'highlightCell',
            subType: 'formula',
            value: '=XLOOKUP(A1,B1:B5,C1:C5)>0',
            style: { bg: { rgb: '#FF0000' } },
          },
        },
      ],
      styles,
    )
    expect(cfXml).toContain('<formula>_xlfn.XLOOKUP(A1,B1:B5,C1:C5)&gt;0</formula>')
  })
})

describe('D-M13 & D-M14: Formula safety guards on save', () => {
  it('auto-balances missing closing parens while respecting strings and brackets', () => {
    expect(balanceFormulaParentheses('=2*(3+4')).toBe('=2*(3+4)')
    expect(balanceFormulaParentheses('=SUM(A1:A3')).toBe('=SUM(A1:A3)')
    expect(balanceFormulaParentheses('=2*(3+(4+5')).toBe('=2*(3+(4+5))')
    expect(balanceFormulaParentheses('="hello ("&A1')).toBe('="hello ("&A1')
    expect(balanceFormulaParentheses('=SUM(1,2))')).toBe('=SUM(1,2))')
  })

  it('detects array constants in reference-only arguments and allows criteria array constants', () => {
    expect(findRefArgArrayConstantViolation('=RANK.AVG(2.5,{1,2.5,2.5,4})')).toEqual({
      fn: 'RANK.AVG',
      argIndex: 1,
    })
    expect(findRefArgArrayConstantViolation('=RANK.EQ(2,({1,2,3}))')).toEqual({
      fn: 'RANK.EQ',
      argIndex: 1,
    })
    expect(findRefArgArrayConstantViolation('=SUMIF({1,2,3},">1")')).toEqual({
      fn: 'SUMIF',
      argIndex: 0,
    })
    expect(findRefArgArrayConstantViolation('=SUBTOTAL(9,{1,2,3})')).toEqual({
      fn: 'SUBTOTAL',
      argIndex: 1,
    })
    expect(findRefArgArrayConstantViolation('=OFFSET({1,2},0,0)')).toEqual({
      fn: 'OFFSET',
      argIndex: 0,
    })
    // Valid usages must not trigger false positives
    expect(findRefArgArrayConstantViolation('=RANK.AVG(2.5,A1:A4)')).toBeNull()
    expect(findRefArgArrayConstantViolation('=SUMIF(A1:A3,{"a","b"},C1:C3)')).toBeNull()
    expect(findRefArgArrayConstantViolation('=SUMIFS(A1:A3,B1:B3,{">1",">2"})')).toBeNull()
    expect(findRefArgArrayConstantViolation('=SUM({1,2,3})')).toBeNull()
  })

  it('prevents Excel-corrupting formulas from being written raw into <f>', async () => {
    const blank = await blankXlsxBuffer()
    const mutated = await applyCellEditsToXlsx(blank, [
      // Missing closing paren -> auto-balanced into valid <f>
      {
        sheetName: 'Sheet1',
        row: 0,
        column: 0,
        writeValue: true,
        cell: { value: null, formula: '=2*(3+4' },
      },
      // Ref-arg array constant -> degraded safely to inlineStr instead of corrupting <f>
      {
        sheetName: 'Sheet1',
        row: 1,
        column: 0,
        writeValue: true,
        cell: { value: null, formula: '=RANK.AVG(2.5,{1,2.5,2.5,4})' },
      },
      // Excess closing paren -> degraded safely instead of corrupting <f>
      {
        sheetName: 'Sheet1',
        row: 2,
        column: 0,
        writeValue: true,
        cell: { value: null, formula: '=SUM(1,2))' },
      },
    ])
    const zip = await JSZip.loadAsync(mutated.buffer)
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(sheetXml).toContain('<c r="A1"><f>2*(3+4)</f></c>')
    expect(sheetXml).not.toContain('<f>_xlfn.RANK.AVG(2.5,{1,2.5,2.5,4})</f>')
    expect(sheetXml).toContain('t="inlineStr"><is><t xml:space="preserve">=RANK.AVG(2.5,{1,2.5,2.5,4})</t></is></c>')
    expect(sheetXml).not.toContain('<f>SUM(1,2))</f>')
    expect(formulaXlsxUnsafeReason('SUM(1,2))')).toBe('unbalanced-parentheses')
  })
})

describe('I-H1, I-M15, I-M6, I-L4: Booleans, error cells, wrapText, and locale defaults', () => {
  it('writes boolean cells as t="b" and error cells as t="e" while keeping literal text as inlineStr', async () => {
    const blank = await blankXlsxBuffer()
    const mutated = await applyCellEditsToXlsx(blank, [
      {
        sheetName: 'Sheet1',
        row: 0,
        column: 0,
        writeValue: true,
        cell: { value: true },
      },
      {
        sheetName: 'Sheet1',
        row: 1,
        column: 0,
        writeValue: true,
        cell: { value: false },
      },
      {
        sheetName: 'Sheet1',
        row: 2,
        column: 0,
        writeValue: true,
        cell: { value: '#N/A', isError: true },
      },
      {
        sheetName: 'Sheet1',
        row: 3,
        column: 0,
        writeValue: true,
        cell: { value: '#N/A' },
      },
      {
        sheetName: 'Sheet1',
        row: 4,
        column: 0,
        writeValue: true,
        cell: { value: 'line1\nline2' },
        style: { wrapText: true },
      },
    ])
    const zip = await JSZip.loadAsync(mutated.buffer)
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    const stylesXml = await zip.file('xl/styles.xml')!.async('string')
    expect(sheetXml).toContain('<c r="A1" t="b"><v>1</v></c>')
    expect(sheetXml).toContain('<c r="A2" t="b"><v>0</v></c>')
    expect(sheetXml).toContain('<c r="A3" t="e"><v>#N/A</v></c>')
    expect(sheetXml).toContain('<c r="A4" t="inlineStr"><is><t xml:space="preserve">#N/A</t></is></c>')
    expect(stylesXml).toContain('wrapText="1"')

    const read = await readBasicWorkbook(mutated.buffer)
    expect(read.snapshot.sheets[0]!.cells['A1']).toEqual({ value: true })
    expect(read.snapshot.sheets[0]!.cells['A2']).toEqual({ value: false })
    expect(read.snapshot.sheets[0]!.cells['A3']).toEqual({ value: '#N/A', isError: true })
    expect(read.snapshot.sheets[0]!.cells['A4']).toEqual({ value: '#N/A' })
  })

  it('writes locale-appropriate default font and sheetFormatPr defaultRowHeight in blankXlsxBuffer', async () => {
    expect(defaultWorkbookStyleForLocale('zh')).toMatchObject({
      fontName: '等线',
      fontSize: 11,
      defaultRowHeightPt: 14,
    })
    expect(defaultWorkbookStyleForLocale('en')).toMatchObject({
      fontName: 'Calibri',
      fontSize: 11,
      defaultRowHeightPt: 15,
    })

    const zhBuf = await blankXlsxBuffer('Sheet1', { lang: 'zh' })
    const zhZip = await JSZip.loadAsync(zhBuf)
    const zhStyles = await zhZip.file('xl/styles.xml')!.async('string')
    const zhSheet = await zhZip.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(zhStyles).toContain('<name val="等线"/>')
    expect(zhStyles).toContain('<charset val="134"/>')
    expect(zhSheet).toContain('<sheetFormatPr defaultRowHeight="14"/>')

    const enBuf = await blankXlsxBuffer('Sheet1', { lang: 'en' })
    const enZip = await JSZip.loadAsync(enBuf)
    const enStyles = await enZip.file('xl/styles.xml')!.async('string')
    const enSheet = await enZip.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(enStyles).toContain('<name val="Calibri"/>')
    expect(enSheet).toContain('<sheetFormatPr defaultRowHeight="15"/>')
  })
})
