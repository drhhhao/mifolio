import { describe, expect, it } from 'vitest'

import { spillsDynamicArray, withFutureFunctionMarkers } from '../src/gateway/future-functions'

describe('the A1# spill operator on disk', () => {
  it('is stored as ANCHORARRAY, which is what Excel reads', () => {
    expect(withFutureFunctionMarkers('SUM(A1#)')).toBe('SUM(_xlfn.ANCHORARRAY(A1))')
    expect(withFutureFunctionMarkers("'My #1'!$B$2#")).toBe("_xlfn.ANCHORARRAY('My #1'!$B$2)")
  })

  it('leaves text, error literals and table references alone', () => {
    for (const formula of ['"A1#"&B1', 'IFERROR(B1,#N/A)', 'SUM(Table1[[#Headers],[Qty]])']) {
      expect(withFutureFunctionMarkers(formula)).toBe(formula)
    }
  })

  it('writes a bare spill reference as a dynamic array', () => {
    expect(spillsDynamicArray('=A1#')).toBe(true)
    expect(spillsDynamicArray('=SUM(A1#)')).toBe(false)
  })
})
