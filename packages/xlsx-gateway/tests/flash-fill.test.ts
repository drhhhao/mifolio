import { describe, expect, it } from 'vitest'

import {
  applyFlashFillTemplate,
  flashFillFirstSource,
  flashFillLastSource,
  flashFillSourceColumns,
  inferFlashFillTemplate,
  previewFlashFill,
} from '../src/domain/flash-fill'

describe('Flash Fill upgraded engine', () => {
  it('supports whole-field concatenation and literal glue', () => {
    const template = inferFlashFillTemplate([{ source: ['John', 'Sales'], output: 'John·Sales' }])
    expect(template).not.toBeNull()
    expect(applyFlashFillTemplate(template!, ['Mary', 'Marketing'])).toBe('Mary·Marketing')
  })

  it('extracts first and last names by splitting on spaces', () => {
    const firstName = inferFlashFillTemplate([{ source: ['John Smith'], output: 'John' }])
    expect(firstName).not.toBeNull()
    expect(applyFlashFillTemplate(firstName!, ['Alice Wonderland'])).toBe('Alice')

    const lastName = inferFlashFillTemplate([{ source: ['John Smith'], output: 'Smith' }])
    expect(lastName).not.toBeNull()
    expect(applyFlashFillTemplate(lastName!, ['Alice Wonderland'])).toBe('Wonderland')
    // Negative indexing generalizes across middle names
    expect(applyFlashFillTemplate(lastName!, ['Mary Jane Watson'])).toBe('Watson')
  })

  it('extracts email domains and hyphenated invoice suffixes', () => {
    const domain = inferFlashFillTemplate([{ source: ['alice@acme.com'], output: 'acme.com' }])
    expect(domain).not.toBeNull()
    expect(applyFlashFillTemplate(domain!, ['bob@contoso.org'])).toBe('contoso.org')

    const invoiceNum = inferFlashFillTemplate([{ source: ['INV-2026-042'], output: '042' }])
    expect(invoiceNum).not.toBeNull()
    expect(applyFlashFillTemplate(invoiceNum!, ['INV-2026-108'])).toBe('108')
  })

  it('extracts initials and formatted name abbreviations', () => {
    const initials = inferFlashFillTemplate([{ source: ['John Smith'], output: 'JS' }])
    expect(initials).not.toBeNull()
    expect(applyFlashFillTemplate(initials!, ['Ada Lovelace'])).toBe('AL')
    expect(applyFlashFillTemplate(initials!, ['Mary Jane Watson'])).toBe('MJW')

    const abbrev = inferFlashFillTemplate([{ source: ['John Smith'], output: 'J. Smith' }])
    expect(abbrev).not.toBeNull()
    expect(applyFlashFillTemplate(abbrev!, ['Ada Lovelace'])).toBe('A. Lovelace')
  })

  it('supports UPPER, LOWER, and PROPER case transforms', () => {
    const upper = inferFlashFillTemplate([{ source: ['john smith'], output: 'JOHN SMITH' }])
    expect(upper).not.toBeNull()
    expect(applyFlashFillTemplate(upper!, ['ada lovelace'])).toBe('ADA LOVELACE')

    const lower = inferFlashFillTemplate([{ source: ['JOHN SMITH'], output: 'john smith' }])
    expect(lower).not.toBeNull()
    expect(applyFlashFillTemplate(lower!, ['ADA LOVELACE'])).toBe('ada lovelace')

    const proper = inferFlashFillTemplate([{ source: ['john smith'], output: 'John Smith' }])
    expect(proper).not.toBeNull()
    expect(applyFlashFillTemplate(proper!, ['mary jane watson'])).toBe('Mary Jane Watson')
  })

  it('reformats dates across formats', () => {
    const usDate = inferFlashFillTemplate([{ source: ['2026-05-01'], output: '05/01/2026' }])
    expect(usDate).not.toBeNull()
    expect(applyFlashFillTemplate(usDate!, ['2026-12-25'])).toBe('12/25/2026')
    expect(applyFlashFillTemplate(usDate!, ['2025/3/9'])).toBe('03/09/2025')

    const textDate = inferFlashFillTemplate([{ source: ['2026-05-01'], output: 'May 1, 2026' }])
    expect(textDate).not.toBeNull()
    expect(applyFlashFillTemplate(textDate!, ['2026-11-15'])).toBe('Nov 15, 2026')
  })

  it('reformats phone numbers and numeric strings', () => {
    const phone = inferFlashFillTemplate([{ source: ['1234567890'], output: '(123) 456-7890' }])
    expect(phone).not.toBeNull()
    expect(applyFlashFillTemplate(phone!, ['9876543210'])).toBe('(987) 654-3210')
    expect(applyFlashFillTemplate(phone!, ['555-234-5678'])).toBe('(555) 234-5678')

    const currency = inferFlashFillTemplate([{ source: ['1234.5'], output: '$1,234.50' }])
    expect(currency).not.toBeNull()
    expect(applyFlashFillTemplate(currency!, ['98765.4'])).toBe('$98,765.40')
  })

  it('supports right-side and mixed left+right source columns', () => {
    const populated = new Set([0, 2, 3, 4])
    const hasValues = (col: number) => populated.has(col)

    expect(flashFillFirstSource(1, hasValues)).toBe(0)
    expect(flashFillLastSource(1, 10, hasValues)).toBe(4)
    expect(flashFillSourceColumns(1, 10, hasValues)).toEqual([0, 2, 3, 4])

    // Target at column 0 with source data solely to its right (column 1)
    expect(flashFillSourceColumns(0, 5, (col) => col === 1 || col === 2)).toEqual([1, 2])
  })

  it('returns fast live ghost-text suggestions via previewFlashFill', () => {
    const preview = previewFlashFill({
      rows: [['John Smith'], ['Alice Brown'], ['Bob Miller'], ['']],
      targets: ['Smith, John', '', '', ''],
      minExamples: 1,
    })
    expect(preview).not.toBeNull()
    expect(preview?.suggestions).toEqual([
      { rowIndex: 1, value: 'Brown, Alice' },
      { rowIndex: 2, value: 'Miller, Bob' },
    ])

    // Honors minExamples: 2
    expect(
      previewFlashFill({
        rows: [['John Smith'], ['Alice Brown']],
        targets: ['Smith', ''],
        minExamples: 2,
      }),
    ).toBeNull()
  })

  it('rejects contradictory examples and outputs with no source match', () => {
    expect(
      inferFlashFillTemplate([
        { source: ['a1', 'b1'], output: 'a1-b1' },
        { source: ['a2', 'b2'], output: 'b2/a2' },
      ]),
    ).toBeNull()
    expect(inferFlashFillTemplate([{ source: ['abc', 'def'], output: 'xyz' }])).toBeNull()
  })
})
