/** Word's numbered lists rotate 1. / a. / i. from the second level on. */
import { BLANK_NUMBERING_XML } from '../../../packages/docx-engine/src/blank'
import { describe, expect, it } from 'vitest'
import { numberPresetLevels } from '../src/renderer/list-presets'

describe('numbering levels', () => {
  it('a library pick keeps its format on the picked level and rotates the rest', () => {
    const levels = numberPresetLevels('decimal', '%1.')
    expect(levels.slice(0, 4).map((l) => [l.numFmt, l.lvlText])).toEqual([
      ['decimal', '%1.'],
      ['lowerLetter', '%2.'],
      ['lowerRoman', '%3.'],
      ['decimal', '%4.'],
    ])
    const roman = numberPresetLevels('upperRoman', '%1)')
    expect(roman[0]).toMatchObject({ numFmt: 'upperRoman', lvlText: '%1)' })
    expect(roman[1]).toMatchObject({ numFmt: 'lowerLetter', lvlText: '%2.' })
  })

  it('the blank numbered list does the same', () => {
    const ordered = BLANK_NUMBERING_XML.split('<w:abstractNum ')[2]!
    const formats = [...ordered.matchAll(/<w:numFmt w:val="(\w+)"/g)].map((m) => m[1])
    expect(formats).toHaveLength(9)
    expect(formats.slice(0, 3)).toEqual(['decimal', 'lowerLetter', 'lowerRoman'])
  })
})
