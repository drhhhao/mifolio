import { describe, expect, it } from 'vitest'

import {
  KNOWN_UNSUPPORTED_EXTENSIONS,
  OPENABLE_EXTENSIONS,
  OPENABLE_FAMILIES,
} from '../src/openable-files'

describe('openable-files expanded Office formats', () => {
  it('includes rtf, docm, and dotm in the docx family', () => {
    expect(OPENABLE_FAMILIES.docx).toEqual(expect.arrayContaining(['rtf', 'docm', 'dotm']))
  })

  it('includes xlsb, xltx, and xltm in the xlsx family', () => {
    expect(OPENABLE_FAMILIES.xlsx).toEqual(expect.arrayContaining(['xlsb', 'xltx', 'xltm']))
  })

  it('includes pptm, ppsx, ppsm, and potx in the pptx family', () => {
    expect(OPENABLE_FAMILIES.pptx).toEqual(expect.arrayContaining(['pptm', 'ppsx', 'ppsm', 'potx']))
  })

  it('keeps OPENABLE_EXTENSIONS unique and disjoint from KNOWN_UNSUPPORTED_EXTENSIONS', () => {
    expect(new Set(OPENABLE_EXTENSIONS).size).toBe(OPENABLE_EXTENSIONS.length)
    for (const ext of KNOWN_UNSUPPORTED_EXTENSIONS) {
      expect(OPENABLE_EXTENSIONS).not.toContain(ext)
    }
    expect(KNOWN_UNSUPPORTED_EXTENSIONS).not.toContain('rtf')
    expect(KNOWN_UNSUPPORTED_EXTENSIONS).not.toContain('xlsb')
  })
})
