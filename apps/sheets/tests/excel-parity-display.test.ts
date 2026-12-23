// Expected texts are Excel's (zh-CN), read back through its object model.
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { inheritedFormat } from '../src/renderer/excel-parity/format-inherit'
import {
  fixFormattedValue,
  formatGeneral,
  formatNumberForDisplay,
} from '../src/renderer/numfmt-fix'
import { setRegionalFormat } from '../src/renderer/regional-format'

const SERIAL = 45306.75

describe('cell display of Chinese format codes', () => {
  beforeEach(() => setRegionalFormat('zh-CN', 'zh-CN'))
  afterEach(() => setRegionalFormat(null))

  it.each([
    ['yyyy-mm-dd aaaa', '2024-01-15 星期一'],
    ['[$-804]aaaa', '星期一'],
    ['dddd', 'Monday'],
    ['mmmm', 'January'],
    ['[$-804]dddd', '星期一'],
    ['h:mm AM/PM', '6:00 PM'],
    ['[$-409]h:mm AM/PM', '6:00 PM'],
    ['[$-804]h:mm AM/PM', '6:00 下午'],
    ['[$-411]h:mm AM/PM', '6:00 午後'],
    ['上午/下午h"时"mm"分"', '下午6时00分'],
    ['[DBNum1][$-804]yyyy"年"m"月"d"日"', '二○二四年一月十五日'],
    ['[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy', '2024年1月15日'],
  ])('%s', (pattern, text) => {
    expect(formatNumberForDisplay(pattern, SERIAL)).toBe(text)
  })

  it('corrects the text the grid already rendered', () => {
    expect(fixFormattedValue('h:mm AM/PM', SERIAL, '6:00 下午')).toBe('6:00 PM')
    expect(fixFormattedValue('#,##0', 1234, '1,234')).toBeNull()
  })

  it('keeps General within eleven characters', () => {
    expect(formatGeneral(7.25741561530799e306, 20)).toBe('7.2574E+306')
    expect(formatGeneral(1.23456789e-11, 20)).toBe('1.23457E-11')
    expect(formatGeneral(123456789012, 20)).toBe('1.23457E+11')
  })
})

describe('number format a typed formula takes', () => {
  const formats: Record<string, string> = {
    '0:0': 'yyyy-mm-dd',
    '1:0': '0%',
    '2:0': '"¥"#,##0.00',
    '8:0': 'm"月"d"日"',
  }
  const context = {
    formatAt: (_sheet: string | null, row: number, column: number) => formats[`${row}:${column}`],
    currencySymbol: () => '¥',
    lang: () => 'zh',
  }
  const currency = '"¥"#,##0.00;[Red]"¥"-#,##0.00'

  it.each([
    ['=A1+1', 'yyyy-mm-dd'],
    ['=A10+A1', 'yyyy-mm-dd'],
    ['=A1-A9', undefined],
    ['=A1*2', undefined],
    ['=A2+A1', '0%'],
    ['=-A2', '0%'],
    ['=SUM(A10,A1)', 'yyyy-mm-dd'],
    ['=ROUND(A3*2,1)', undefined],
    ['=MAX(A1,A9)', undefined],
    ['=ROUND(1,A3)', '"¥"#,##0.00'],
    ['=DATE(2024,1,1)', 'yyyy/m/d'],
    ['=TODAY()-A1', undefined],
    ['=PMT(0.1,5,1000)', currency],
    ['=ABS(PMT(0.1,5,1000))', undefined],
    ['=1E+5+A1', 'yyyy-mm-dd'],
    ['=A1&""', undefined],
  ])('%s', (formula, expected) => {
    expect(inheritedFormat(formula, context)).toBe(expected)
  })
})
