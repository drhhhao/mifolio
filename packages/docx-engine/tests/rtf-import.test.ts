import { describe, expect, it } from 'vitest'
import { parseDocx, parseRtf, rtfToDocxBuffer } from '../src'

describe('rtf-import', () => {
  it('converts formatted paragraphs with bold, italic, underline, size, alignment, fonts, and colors into valid DOCX', async () => {
    const rtf = [
      '{\\rtf1\\ansi\\ansicpg1252\\deff0',
      '{\\fonttbl{\\f0\\fnil\\fcharset0 Georgia;}{\\f1\\fswiss\\fcharset0 Arial;}}',
      '{\\colortbl ;\\red200\\green16\\blue46;\\red0\\green102\\blue204;}',
      '{\\*\\generator Custom RTF Generator 1.0;}',
      '\\pard\\qc\\f1\\fs32\\b\\cf2 Centered Title\\b0\\par',
      '\\pard\\qj\\f0\\fs24 Normal {\\b Bold} {\\i Italic} {\\ul Underlined} {\\cf1 Crimson} text.\\par',
      '\\pard\\qr Right aligned\\line Second line\\tab Tabbed\\par',
      '}',
    ].join('')

    const docx = await rtfToDocxBuffer(rtf)
    const parsed = await parseDocx(docx)

    // Ignorable \*\generator destination must never leak into body text
    const allText = parsed.blocks.flatMap((b) => (b.runs ?? []).map((r) => r.text)).join('')
    expect(allText).not.toContain('Custom RTF Generator')

    expect(parsed.blocks.length).toBeGreaterThanOrEqual(3)

    const p0 = parsed.blocks[0]
    expect(p0?.type).toBe('paragraph')
    expect(p0?.format?.align).toBe('center')
    const titleRun = (p0?.runs ?? []).find((r) => r.text.includes('Centered Title'))
    expect(titleRun?.bold).toBe(true)
    expect(titleRun?.font).toBe('Arial')
    expect(titleRun?.sizeHalfPoints).toBe(32)
    expect(titleRun?.color).toBe('0066CC')

    const p1 = parsed.blocks[1]
    expect(p1?.type).toBe('paragraph')
    expect(p1?.format?.align).toBe('justify')
    const p1Runs = p1?.runs ?? []
    expect(p1Runs.find((r) => r.text.includes('Bold'))?.bold).toBe(true)
    expect(p1Runs.find((r) => r.text.includes('Italic'))?.italic).toBe(true)
    expect(p1Runs.find((r) => r.text.includes('Underlined'))?.underline).toBe(true)
    expect(p1Runs.find((r) => r.text.includes('Crimson'))?.color).toBe('C8102E')

    const p2 = parsed.blocks[2]
    expect(p2?.type).toBe('paragraph')
    expect(p2?.format?.align).toBe('right')
    const p2Runs = p2?.runs ?? []
    const joined = p2Runs.map((r) => r.text).join('')
    expect(joined).toContain('Right aligned')
    expect(joined).toContain('Second line')
    expect(joined).toContain('Tabbed')
    expect(joined).toContain('\n')
    expect(joined).toContain('\t')
  })

  it("decodes Unicode \\uN escapes, negative signed 16-bit CJK/emoji code units, and \\'hh hex escapes", async () => {
    const rtf = [
      '{\\rtf1\\ansi\\ansicpg1252\\uc1',
      // CJK via \uN: U+4E2D (20013), U+6587 (25991) + smart quotes via CP1252 hex \'93 / \'94 + cafe via \'e9
      "\\pard \\'93Caf\\'e9 \\u20013?\\u25991?\\'94 and \\u-10179?\\u-8704?\\par",
      '}',
    ].join('')

    const docx = await rtfToDocxBuffer(new TextEncoder().encode(rtf))
    const parsed = await parseDocx(docx)
    const p0 = parsed.blocks[0]
    expect(p0?.type).toBe('paragraph')
    const text = (p0?.runs ?? []).map((r) => r.text).join('')
    expect(text).toContain('\u201CCaf\u00e9 \u4e2d\u6587\u201D')
    expect(text).toContain('\uD83D\uDE00')
  })

  it('decodes multi-byte CJK codepage hex escapes (GBK / cp936)', async () => {
    // GBK bytes for U+4E2D U+6587: 0xD6 0xD0 0xCE 0xC4
    const rtf = "{\\rtf1\\ansi\\ansicpg936\\pard \\'d6\\'d0\\'ce\\'c4\\par}"
    const docx = await rtfToDocxBuffer(rtf)
    const parsed = await parseDocx(docx)
    const p0 = parsed.blocks[0]
    expect(p0?.type).toBe('paragraph')
    expect((p0?.runs ?? []).map((r) => r.text).join('')).toBe('\u4e2d\u6587')
  })

  it('converts RTF tables (\\trowd ... \\cell ... \\row) into valid DOCX tables', async () => {
    const rtf = [
      '{\\rtf1\\ansi\\pard Before table\\par',
      '\\trowd\\cellx2500\\cellx5500\\pard\\intbl\\b Name\\b0\\cell\\b Value\\b0\\cell\\row',
      '\\trowd\\cellx2500\\cellx5500\\pard\\intbl Alpha\\cell 42\\cell\\row',
      '\\pard After table\\par}',
    ].join('')

    const docx = await rtfToDocxBuffer(rtf)
    const parsed = await parseDocx(docx)

    const contentBlocks = parsed.blocks.filter((b) => b.type !== 'passthrough')
    expect(contentBlocks.map((b) => b.type)).toEqual(['paragraph', 'table', 'paragraph'])
    const tbl = contentBlocks[1]?.table
    expect(tbl).toBeDefined()
    expect(tbl?.rows).toHaveLength(2)
    expect(tbl?.rows[0]).toHaveLength(2)
    const cellText = (r: number, c: number) => tbl?.rows[r]?.[c]?.paras[0] ?? ''
    expect(cellText(0, 0)).toBe('Name')
    expect(cellText(0, 1)).toBe('Value')
    expect(cellText(1, 0)).toBe('Alpha')
    expect(cellText(1, 1)).toBe('42')
    expect(tbl?.rows[0]?.[0]?.richParas?.[0]?.runs?.[0]?.bold).toBe(true)
  })

  it('rejects non-RTF input cleanly', () => {
    expect(() => parseRtf('Hello plain text')).toThrow(/Invalid RTF header/)
  })
})
