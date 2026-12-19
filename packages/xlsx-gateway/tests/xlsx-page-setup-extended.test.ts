import { describe, expect, it } from 'vitest'

import {
  applyPageSetupState,
  applyPrintAreas,
  readPageSetupState,
} from '../src/gateway/xlsx-page-setup'

const BARE = '<worksheet><sheetData/></worksheet>'
const WORKBOOK =
  '<workbook><sheets>' +
  '<sheet name="Summary" sheetId="1" r:id="rId1"/>' +
  '<sheet name="Detail" sheetId="2" r:id="rId2"/>' +
  '</sheets></workbook>'

describe('xlsx-page-setup P1-16 round-trip', () => {
  it('persists and parses pageOrder, customMargins, printTitleColumns, centering, blackAndWhite, and draft', () => {
    const customMargins = {
      left: 0.4,
      right: 0.45,
      top: 0.6,
      bottom: 0.65,
      header: 0.2,
      footer: 0.25,
    }
    const ws = applyPageSetupState(BARE, {
      sheetName: 'Summary',
      pageOrder: 'overThenDown',
      customMargins,
      centerHorizontally: true,
      centerVertically: true,
      blackAndWhite: true,
      draft: true,
    })
    const wb = applyPrintAreas(WORKBOOK, [
      { sheetName: 'Summary', printTitles: '1:3', printTitleColumns: 'A:B' },
    ])

    const read = readPageSetupState(ws, wb, 'Summary')
    expect(read.pageOrder).toBe('overThenDown')
    expect(read.customMargins).toEqual(customMargins)
    expect(read.centerHorizontally).toBe(true)
    expect(read.centerVertically).toBe(true)
    expect(read.blackAndWhite).toBe(true)
    expect(read.draft).toBe(true)
    expect(read.printTitles).toBe('1:3')
    expect(read.printTitleColumns).toBe('A:B')
  })
})
