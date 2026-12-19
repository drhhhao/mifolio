import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import { applyCfRules, buildDxfXml } from '../src/gateway/xlsx-cf'
import { applyCellEditsToXlsx, assertOnlyTouchedEntriesChanged } from '../src/gateway/xlsx-gateway'
import { StylesheetEditor } from '../src/gateway/xlsx-styles'

const SML = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const HS = 'http://schemas.haansoft.com/office/spreadsheet/8.0'

const RICH_BORDER =
  '<border>' +
  '<left style="thin"><color rgb="FF1F4E79"/></left>' +
  '<right style="thin"><color rgb="FF1F4E79"/></right>' +
  '<top style="medium"><color rgb="FF1F4E79"/></top>' +
  '<bottom style="double"><color rgb="FF1F4E79"/></bottom>' +
  '</border>'

const RICH_NUMFMT = '<numFmt numFmtId="164" formatCode="$#,##0.00"/>'
const RICH_ALIGNMENT = '<alignment horizontal="right" wrapText="1"/>'
const RICH_PROTECTION = '<protection locked="0" hidden="1"/>'

const RICH_DXF =
  '<dxf>' +
  '<font><b/><color rgb="FF9C0006"/></font>' +
  RICH_NUMFMT +
  '<fill><patternFill patternType="solid"><bgColor rgb="FFFFC7CE"/></patternFill></fill>' +
  RICH_ALIGNMENT +
  RICH_BORDER +
  RICH_PROTECTION +
  '</dxf>'

const SECOND_BORDER = '<border><bottom style="dashed"><color rgb="FF006100"/></bottom></border>'
const SECOND_NUMFMT = '<numFmt numFmtId="165" formatCode="0.0%"/>'
const SECOND_DXF = `<dxf>${SECOND_NUMFMT}${SECOND_BORDER}</dxf>`

function buildStylesXml(dxfs: readonly string[]): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="${SML}">` +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border/></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    `<dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs>` +
    '</styleSheet>'
  )
}

async function buildWorkbook(cfXml: string, dxfs: readonly string[]): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="${SML}" xmlns:r="${R}">` +
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>',
  )
  zip.file('xl/styles.xml', buildStylesXml(dxfs))
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${SML}">` +
      '<sheetData><row r="1"><c r="A1"><v>150</v></c><c r="B1"><v>5</v></c></row></sheetData>' +
      cfXml +
      '</worksheet>',
  )
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

async function readPart(buffer: Buffer, path: string): Promise<string> {
  return (await (await JSZip.loadAsync(buffer)).file(path)?.async('string')) ?? ''
}

describe('CF dxf preservation across xlsx round-trip', () => {
  it('preserves untouched CF dxf border, numFmt, alignment, and protection byte-intact when adding another CF rule', async () => {
    const source = await buildWorkbook(
      '<conditionalFormatting sqref="A1:A10">' +
        '<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>100</formula></cfRule>' +
        '</conditionalFormatting>',
      [RICH_DXF],
    )

    const mutation = await applyCellEditsToXlsx(
      source,
      [],
      [],
      [],
      undefined,
      [],
      [],
      [
        {
          sheetName: 'Sheet1',
          rules: [
            {
              ranges: [{ startRow: 0, endRow: 9, startColumn: 0, endColumn: 0 }],
              stopIfTrue: false,
              rule: {
                type: 'highlightCell',
                subType: 'number',
                operator: 'greaterThan',
                value: 100,
                style: { bl: 1, cl: { rgb: '#9C0006' }, bg: { rgb: '#FFC7CE' } },
              },
            },
            {
              ranges: [{ startRow: 0, endRow: 9, startColumn: 1, endColumn: 1 }],
              stopIfTrue: false,
              rule: {
                type: 'highlightCell',
                subType: 'number',
                operator: 'lessThan',
                value: 10,
                style: { bg: { rgb: '#C6EFCE' } },
              },
            },
          ],
        },
      ],
    )

    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const styles = await readPart(mutation.buffer, 'xl/styles.xml')
    const sheet = await readPart(mutation.buffer, 'xl/worksheets/sheet1.xml')

    // Original dxf 0 survives byte-intact at index 0; new dxf appended at index 1.
    expect(styles).toContain(`<dxfs count="2">${RICH_DXF}`)
    expect(styles).toContain(RICH_BORDER)
    expect(styles).toContain(RICH_NUMFMT)
    expect(styles).toContain(RICH_ALIGNMENT)
    expect(styles).toContain(RICH_PROTECTION)
    expect(styles).toContain(
      '<dxf><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf></dxfs>',
    )

    // Untouched rule still points at dxfId="0"; added rule points at dxfId="1".
    expect(sheet).toContain(
      '<conditionalFormatting sqref="A1:A10"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>100</formula></cfRule></conditionalFormatting>',
    )
    expect(sheet).toContain(
      '<conditionalFormatting sqref="B1:B10"><cfRule type="cellIs" dxfId="1" priority="2" operator="lessThan"><formula>10</formula></cfRule></conditionalFormatting>',
    )
  })

  it('preserves border and numFmt on an untouched rule inside a multi-rule conditionalFormatting block when another rule is edited', async () => {
    const source = await buildWorkbook(
      '<conditionalFormatting sqref="A1:A10">' +
        '<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>100</formula></cfRule>' +
        '<cfRule type="cellIs" dxfId="1" priority="2" operator="lessThan"><formula>0</formula></cfRule>' +
        '</conditionalFormatting>',
      [RICH_DXF, SECOND_DXF],
    )

    // Keep rule 0 untouched, edit rule 1's operator/value/style.
    const mutation = await applyCellEditsToXlsx(
      source,
      [],
      [],
      [],
      undefined,
      [],
      [],
      [
        {
          sheetName: 'Sheet1',
          rules: [
            {
              ranges: [{ startRow: 0, endRow: 9, startColumn: 0, endColumn: 0 }],
              stopIfTrue: false,
              rule: {
                type: 'highlightCell',
                subType: 'number',
                operator: 'greaterThan',
                value: 100,
                style: { bl: 1, cl: { rgb: '#9C0006' }, bg: { rgb: '#FFC7CE' } },
              },
            },
            {
              ranges: [{ startRow: 0, endRow: 9, startColumn: 0, endColumn: 0 }],
              stopIfTrue: false,
              rule: {
                type: 'highlightCell',
                subType: 'number',
                operator: 'equal',
                value: 42,
                style: { it: 1, bg: { rgb: '#FFF2CC' } },
              },
            },
          ],
        },
      ],
    )

    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const styles = await readPart(mutation.buffer, 'xl/styles.xml')
    const sheet = await readPart(mutation.buffer, 'xl/worksheets/sheet1.xml')

    expect(styles).toContain(`<dxfs count="3">${RICH_DXF}${SECOND_DXF}`)
    expect(sheet).toContain('dxfId="0" priority="1" operator="greaterThan"')
    expect(sheet).toContain('dxfId="2" priority="2" operator="equal"')
  })

  it('carries forward border, numFmt, alignment, and protection in strict CT_Dxf order when font/fill of an existing rule is edited', async () => {
    const source = await buildWorkbook(
      '<conditionalFormatting sqref="A1:A10">' +
        '<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>100</formula></cfRule>' +
        '</conditionalFormatting>',
      [RICH_DXF],
    )

    // Edit the font color and fill color of rule 0.
    const mutation = await applyCellEditsToXlsx(
      source,
      [],
      [],
      [],
      undefined,
      [],
      [],
      [
        {
          sheetName: 'Sheet1',
          rules: [
            {
              ranges: [{ startRow: 0, endRow: 9, startColumn: 0, endColumn: 0 }],
              stopIfTrue: false,
              rule: {
                type: 'highlightCell',
                subType: 'number',
                operator: 'greaterThan',
                value: 100,
                style: { it: 1, cl: { rgb: '#006100' }, bg: { rgb: '#C6EFCE' } },
              },
            },
          ],
        },
      ],
    )

    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const styles = await readPart(mutation.buffer, 'xl/styles.xml')
    const sheet = await readPart(mutation.buffer, 'xl/worksheets/sheet1.xml')

    const expectedMergedDxf =
      '<dxf>' +
      '<font><i/><color rgb="FF006100"/></font>' +
      RICH_NUMFMT +
      '<fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill>' +
      RICH_ALIGNMENT +
      RICH_BORDER +
      RICH_PROTECTION +
      '</dxf>'

    expect(styles).toContain(`<dxfs count="2">${RICH_DXF}${expectedMergedDxf}</dxfs>`)
    expect(sheet).toContain('dxfId="1" priority="1" operator="greaterThan"')
  })

  it('reuses original dxfId when only threshold value or range changes on a border/numFmt-only rule', async () => {
    const source = await buildWorkbook(
      '<conditionalFormatting sqref="A1:A10">' +
        '<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>100</formula></cfRule>' +
        '</conditionalFormatting>' +
        '<conditionalFormatting sqref="B1:B5">' +
        '<cfRule type="expression" dxfId="1" priority="2"><formula>B1&gt;0</formula></cfRule>' +
        '</conditionalFormatting>',
      [RICH_DXF, SECOND_DXF],
    )

    // Edit threshold on rule 0 (100 -> 250) and expand range on rule 1 (B1:B5 -> B1:B20), styles unchanged.
    const mutation = await applyCellEditsToXlsx(
      source,
      [],
      [],
      [],
      undefined,
      [],
      [],
      [
        {
          sheetName: 'Sheet1',
          rules: [
            {
              ranges: [{ startRow: 0, endRow: 9, startColumn: 0, endColumn: 0 }],
              stopIfTrue: false,
              rule: {
                type: 'highlightCell',
                subType: 'number',
                operator: 'greaterThan',
                value: 250,
                style: { bl: 1, cl: { rgb: '#9C0006' }, bg: { rgb: '#FFC7CE' } },
              },
            },
            {
              ranges: [{ startRow: 0, endRow: 19, startColumn: 1, endColumn: 1 }],
              stopIfTrue: false,
              rule: {
                type: 'highlightCell',
                subType: 'formula',
                value: '=B1>0',
                style: {},
              },
            },
          ],
        },
      ],
    )

    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const styles = await readPart(mutation.buffer, 'xl/styles.xml')
    const sheet = await readPart(mutation.buffer, 'xl/worksheets/sheet1.xml')

    // Neither dxf needed a duplicate entry; styles.xml keeps exact count="2".
    expect(styles).toContain(`<dxfs count="2">${RICH_DXF}${SECOND_DXF}</dxfs>`)
    expect(sheet).toContain(
      '<conditionalFormatting sqref="A1:A10"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>250</formula></cfRule></conditionalFormatting>',
    )
    expect(sheet).toContain(
      '<conditionalFormatting sqref="B1:B20"><cfRule type="expression" dxfId="1" priority="2"><formula>B1&gt;0</formula></cfRule></conditionalFormatting>',
    )
  })

  it('keeps an mc:AlternateContent-wrapped dxf byte-intact when its CF rule is untouched', async () => {
    const wrappedDxf =
      `<mc:AlternateContent xmlns:mc="${MC}">` +
      `<mc:Choice xmlns:hs="${HS}" Requires="hs"><dxf hs:applyExtension="1"><font><b/></font>${SECOND_NUMFMT}${SECOND_BORDER}</dxf></mc:Choice>` +
      `<mc:Fallback><dxf><font><b/></font>${SECOND_NUMFMT}${SECOND_BORDER}</dxf></mc:Fallback>` +
      '</mc:AlternateContent>'

    const source = await buildWorkbook(
      '<conditionalFormatting sqref="A1:A5">' +
        '<cfRule type="duplicateValues" dxfId="0" priority="1"/>' +
        '</conditionalFormatting>',
      [wrappedDxf],
    )

    const mutation = await applyCellEditsToXlsx(
      source,
      [],
      [],
      [],
      undefined,
      [],
      [],
      [
        {
          sheetName: 'Sheet1',
          rules: [
            {
              ranges: [{ startRow: 0, endRow: 4, startColumn: 0, endColumn: 0 }],
              stopIfTrue: false,
              rule: { type: 'highlightCell', subType: 'duplicateValues', style: { bl: 1 } },
            },
            {
              ranges: [{ startRow: 0, endRow: 4, startColumn: 1, endColumn: 1 }],
              stopIfTrue: false,
              rule: {
                type: 'highlightCell',
                subType: 'uniqueValues',
                style: { bg: { rgb: '#E2EFDA' } },
              },
            },
          ],
        },
      ],
    )

    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const styles = await readPart(mutation.buffer, 'xl/styles.xml')
    const sheet = await readPart(mutation.buffer, 'xl/worksheets/sheet1.xml')

    expect(styles).toContain(`<dxfs count="2">${wrappedDxf}`)
    expect(sheet).toContain('<cfRule type="duplicateValues" dxfId="0" priority="1"/>')
    expect(sheet).toContain('<cfRule type="uniqueValues" dxfId="1" priority="2"/>')
  })

  it('merges unmodeled sections cleanly in buildDxfXml and StylesheetEditor', () => {
    const merged = buildDxfXml({ bl: 1, bg: { rgb: '#FFFF00' } }, RICH_DXF)
    expect(merged).toBe(
      `<dxf><font><b/></font>${RICH_NUMFMT}` +
        '<fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill>' +
        `${RICH_ALIGNMENT}${RICH_BORDER}${RICH_PROTECTION}</dxf>`,
    )

    const editor = new StylesheetEditor(buildStylesXml([RICH_DXF]))
    expect(editor.readDxf(0)).toBe(RICH_DXF)
    expect(editor.readDxf(1)).toBeUndefined()

    const updatedSheet = applyCfRules(
      '<worksheet><sheetData/>' +
        '<conditionalFormatting sqref="A1:A5">' +
        '<cfRule operator="greaterThan" priority="1" dxfId="0" type="cellIs"><formula>100</formula></cfRule>' +
        '</conditionalFormatting></worksheet>',
      [
        {
          ranges: [{ startRow: 0, endRow: 4, startColumn: 0, endColumn: 0 }],
          stopIfTrue: false,
          rule: {
            type: 'highlightCell',
            subType: 'number',
            operator: 'greaterThan',
            value: 100,
            style: { bl: 1, cl: { rgb: '#9C0006' }, bg: { rgb: '#FFC7CE' } },
          },
        },
      ],
      editor,
    )
    expect(updatedSheet).toContain('dxfId="0"')
    expect(editor.changed).toBe(false)
  })
})
