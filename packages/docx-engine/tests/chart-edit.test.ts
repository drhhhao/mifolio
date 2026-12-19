import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  buildChartWorkbookXlsxBase64,
  parseChartPartXml,
  parseDocx,
  patchChartPartXml,
  saveDocx,
} from '../src/index'
import { CHART_PART_XML, buildChartDocx } from './helpers/build-docx'

describe('chart part parsing', () => {
  it('reads kind, title, categories and cached series values', () => {
    const display = parseChartPartXml(CHART_PART_XML, 'word/charts/chart1.xml')
    expect(display).toMatchObject({
      partPath: 'word/charts/chart1.xml',
      kind: 'bar',
      title: '销售统计',
      categories: ['一月', '二月', '三月'],
    })
    expect(display?.series).toEqual([
      { name: '华东', values: [120, 88.5, 96] },
      { name: '华南', values: [70, null, 110] },
    ])
  })

  it('surfaces the chart model on the protected block and keeps the part XML', async () => {
    const parsed = await parseDocx(await buildChartDocx())
    const block = parsed.blocks.find((b) => b.label === 'Chart')
    expect(block?.type).toBe('passthrough')
    expect(block?.chartDisplay?.title).toBe('销售统计')
    expect(block?.chartDisplay?.series[0].values).toEqual([120, 88.5, 96])
    expect(parsed.extras.chartParts['word/charts/chart1.xml']).toBe(CHART_PART_XML)
  })

  it('returns null for parts without cached series', () => {
    const empty =
      '<c:chartSpace xmlns:c="x"><c:chart><c:plotArea><c:scatterChart>' +
      '<c:ser><c:idx val="0"/></c:ser></c:scatterChart></c:plotArea></c:chart></c:chartSpace>'
    expect(parseChartPartXml(empty, 'word/charts/chart2.xml')).toBeNull()
  })
})

describe('patchChartPartXml', () => {
  it('patches title, series name, values and categories; keeps refs and structure', () => {
    const patched = patchChartPartXml(CHART_PART_XML, {
      title: '2026 营收 & 目标',
      categories: [null, '2月', null],
      series: [{ name: '华东大区', values: [null, 99, null] }, null],
    })
    // structure and data references stay byte-identical
    expect(patched).toContain('<c:f>Sheet1!$B$2:$B$4</c:f>')
    expect(patched).toContain('<c:formatCode>General</c:formatCode>')
    expect(patched).toContain('<c:barDir val="col"/>')
    // title collapses into the first run, second run blanked, entities escaped
    expect(patched).toContain('<a:t>2026 营收 &amp; 目标</a:t>')
    expect(patched).toContain('<a:t></a:t>')
    // targeted cache edits only
    expect(patched).toContain('<c:v>华东大区</c:v>')
    expect(patched).toContain('<c:v>华南</c:v>')
    expect(patched).toContain('<c:v>99</c:v>')
    expect(patched).toContain('<c:v>120</c:v>')
    expect(patched).toContain('<c:v>2月</c:v>')
    expect(patched).not.toContain('<c:v>88.5</c:v>')

    const reparsed = parseChartPartXml(patched, 'word/charts/chart1.xml')
    expect(reparsed?.title).toBe('2026 营收 & 目标')
    expect(reparsed?.categories).toEqual(['一月', '2月', '三月'])
    expect(reparsed?.series).toEqual([
      { name: '华东大区', values: [120, 99, 96] },
      { name: '华南', values: [70, null, 110] },
    ])
  })

  it('ignores edits it cannot anchor (gap points, missing title) and empty patches', () => {
    // idx 1 of series 2 has no cached pt: the edit is skipped, not invented
    const gap = patchChartPartXml(CHART_PART_XML, { series: [null, { values: [null, 42, null] }] })
    expect(gap).toBe(CHART_PART_XML)
    const noTitle = CHART_PART_XML.replace(/<c:title>[\s\S]*?<\/c:title>/, '')
    expect(patchChartPartXml(noTitle, { title: '新标题' })).toBe(noTitle)
    expect(patchChartPartXml(CHART_PART_XML, {})).toBe(CHART_PART_XML)
  })
})

describe('chart save round-trip', () => {
  it('saves a patched chart part via partXml and leaves everything else untouched', async () => {
    const source = await buildChartDocx()
    const parsed = await parseDocx(source)
    const originalPart = parsed.extras.chartParts['word/charts/chart1.xml']
    const patchedPart = patchChartPartXml(originalPart, {
      title: '更新后的标题',
      series: [{ values: [200, null, null] }, null],
    })

    const visible = parsed.blocks.filter((b) => !b.hidden)
    const saved = await saveDocx(
      parsed,
      visible.map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
      { partXml: { 'word/charts/chart1.xml': patchedPart } },
    )

    const reparsed = await parseDocx(saved)
    const block = reparsed.blocks.find((b) => b.label === 'Chart')
    expect(block?.chartDisplay?.title).toBe('更新后的标题')
    expect(block?.chartDisplay?.series[0].values).toEqual([200, 88.5, 96])
    // the body paragraph is byte-identical; only the chart part changed
    const [oldZip, newZip] = await Promise.all([JSZip.loadAsync(source), JSZip.loadAsync(saved)])
    expect(await newZip.file('word/document.xml')!.async('string')).toBe(
      await oldZip.file('word/document.xml')!.async('string'),
    )
    expect(await newZip.file('word/styles.xml')!.async('string')).toBe(
      await oldZip.file('word/styles.xml')!.async('string'),
    )
  })

  it('stays byte-stable when no chart edit is made', async () => {
    const source = await buildChartDocx()
    const parsed = await parseDocx(source)
    const visible = parsed.blocks.filter((b) => !b.hidden)
    const saved = await saveDocx(
      parsed,
      visible.map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
    )
    expect(saved).toEqual(source)
  })

  it('syncs the embedded xlsx workbook via c:externalData when saving an edited chart', async () => {
    // Attach an embedded Microsoft_Excel_Worksheet1.xlsx and c:externalData r:id="rId1"
    const baseBytes = await buildChartDocx()
    const zip = await JSZip.loadAsync(baseBytes)
    const chartWithExternalData = CHART_PART_XML.replace(
      '</c:chartSpace>',
      '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>',
    )
    zip.file('word/charts/chart1.xml', chartWithExternalData)
    zip.file(
      'word/charts/_rels/chart1.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet1.xlsx"/>' +
        '</Relationships>',
    )
    const origWbBase64 = await buildChartWorkbookXlsxBase64(
      ['Jan', 'Feb', 'Mar'],
      [
        { name: 'East', values: [120, 88.5, 96] },
        { name: 'South', values: [70, null, 110] },
      ],
    )
    zip.file('word/embeddings/Microsoft_Excel_Worksheet1.xlsx', origWbBase64, { base64: true })
    const source = await zip.generateAsync({ type: 'uint8array' })

    // Parse, edit categories, series name and values, and save via partXml alone
    const parsed = await parseDocx(source)
    const originalPart = parsed.extras.chartParts['word/charts/chart1.xml']
    const patchedPart = patchChartPartXml(originalPart, {
      categories: ['Q1', 'Q2', 'Q3'],
      series: [{ name: 'North', values: [555, 666, 777] }, { values: [null, null, 999] }],
    })
    const visible = parsed.blocks.filter((b) => !b.hidden)
    const saved = await saveDocx(
      parsed,
      visible.map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
      { partXml: { 'word/charts/chart1.xml': patchedPart } },
    )

    // Verify both chart1.xml and the embedded xlsx workbook match updated values and c:f refs
    const savedZip = await JSZip.loadAsync(saved)
    const savedChartXml = await savedZip.file('word/charts/chart1.xml')!.async('string')
    expect(savedChartXml).toContain('<c:f>Sheet1!$A$2:$A$4</c:f>')
    expect(savedChartXml).toContain('<c:f>Sheet1!$B$1</c:f>')
    expect(savedChartXml).toContain('<c:f>Sheet1!$B$2:$B$4</c:f>')
    expect(savedChartXml).toContain('<c:f>Sheet1!$C$2:$C$4</c:f>')
    expect(savedChartXml).toContain('<c:v>555</c:v>')
    expect(savedChartXml).toContain('<c:v>Q1</c:v>')

    const wbEntry = savedZip.file('word/embeddings/Microsoft_Excel_Worksheet1.xlsx')
    expect(wbEntry).toBeTruthy()
    const xlsx = await JSZip.loadAsync(await wbEntry!.async('uint8array'))
    const sheetXml = await xlsx.file('xl/worksheets/sheet1.xml')!.async('string')
    // Categories at A2:A4, series headers at B1:C1, values at B2:C4
    expect(sheetXml).toContain(
      '<c r="A2" t="inlineStr"><is><t xml:space="preserve">Q1</t></is></c>',
    )
    expect(sheetXml).toContain(
      '<c r="A3" t="inlineStr"><is><t xml:space="preserve">Q2</t></is></c>',
    )
    expect(sheetXml).toContain(
      '<c r="A4" t="inlineStr"><is><t xml:space="preserve">Q3</t></is></c>',
    )
    expect(sheetXml).toContain(
      '<c r="B1" t="inlineStr"><is><t xml:space="preserve">North</t></is></c>',
    )
    expect(sheetXml).toContain('<c r="B2"><v>555</v></c>')
    expect(sheetXml).toContain('<c r="B3"><v>666</v></c>')
    expect(sheetXml).toContain('<c r="B4"><v>777</v></c>')
    expect(sheetXml).toContain('<c r="C2"><v>70</v></c>')
    expect(sheetXml).toContain('<c r="C4"><v>999</v></c>')
    expect(sheetXml).not.toContain('<v>120</v>')
    expect(sheetXml).not.toContain('<v>88.5</v>')
  })

  it('syncs custom worksheet and non-A1 cell ranges referenced by c:f formulas', async () => {
    const baseBytes = await buildChartDocx()
    const zip = await JSZip.loadAsync(baseBytes)
    // Chart references sheet "SalesData" starting at C4:D6 instead of Sheet1!A2:B4
    const customChartXml = CHART_PART_XML.replaceAll('Sheet1!$A$2:$A$4', 'SalesData!$C$4:$C$6')
      .replace('Sheet1!$B$1', 'SalesData!$D$3')
      .replace('Sheet1!$B$2:$B$4', 'SalesData!$D$4:$D$6')
      .replace('Sheet1!$C$1', 'SalesData!$E$3')
      .replace('Sheet1!$C$2:$C$4', 'SalesData!$E$4:$E$6')
      .replace(
        '</c:chartSpace>',
        '<c:externalData r:id="rId2"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>',
      )
    zip.file('word/charts/chart1.xml', customChartXml)
    zip.file(
      'word/charts/_rels/chart1.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes" Target="../drawings/drawing1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/custom.xlsx"/>' +
        '</Relationships>',
    )
    // Build a two-sheet workbook where SalesData lives on xl/worksheets/sheet2.xml
    const wbZip = new JSZip()
    wbZip.file(
      'xl/workbook.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="Overview" sheetId="1" r:id="rId1"/><sheet name="SalesData" sheetId="2" r:id="rId2"/></sheets>' +
        '</workbook>',
    )
    wbZip.file(
      'xl/_rels/workbook.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
        '</Relationships>',
    )
    wbZip.file(
      'xl/worksheets/sheet1.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>UntouchedOverview</t></is></c></row></sheetData></worksheet>',
    )
    wbZip.file(
      'xl/worksheets/sheet2.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<sheetData>' +
        '<row r="1"><c r="A1" t="inlineStr"><is><t>HeaderNote</t></is></c></row>' +
        '<row r="3"><c r="D3" t="inlineStr"><is><t>OldEast</t></is></c><c r="E3" t="inlineStr"><is><t>OldSouth</t></is></c></row>' +
        '<row r="4"><c r="C4" t="inlineStr"><is><t>OldM1</t></is></c><c r="D4"><v>120</v></c><c r="E4"><v>70</v></c></row>' +
        '<row r="5"><c r="C5" t="inlineStr"><is><t>OldM2</t></is></c><c r="D5"><v>88.5</v></c></row>' +
        '<row r="6"><c r="C6" t="inlineStr"><is><t>OldM3</t></is></c><c r="D6"><v>96</v></c><c r="E6"><v>110</v></c></row>' +
        '</sheetData></worksheet>',
    )
    zip.file('word/embeddings/custom.xlsx', await wbZip.generateAsync({ type: 'uint8array' }))
    const source = await zip.generateAsync({ type: 'uint8array' })

    const parsed = await parseDocx(source)
    const patchedPart = patchChartPartXml(parsed.extras.chartParts['word/charts/chart1.xml'], {
      categories: ['Apr', null, null],
      series: [{ name: 'West', values: [420, null, null] }, null],
    })
    const visible = parsed.blocks.filter((b) => !b.hidden)
    const saved = await saveDocx(
      parsed,
      visible.map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
      { partXml: { 'word/charts/chart1.xml': patchedPart } },
    )

    const savedZip = await JSZip.loadAsync(saved)
    const xlsx = await JSZip.loadAsync(
      await savedZip.file('word/embeddings/custom.xlsx')!.async('uint8array'),
    )
    // Sheet1 remains untouched; Sheet2 updates only the referenced range while keeping A1 HeaderNote
    expect(await xlsx.file('xl/worksheets/sheet1.xml')!.async('string')).toContain(
      'UntouchedOverview',
    )
    const sheet2 = await xlsx.file('xl/worksheets/sheet2.xml')!.async('string')
    expect(sheet2).toContain('HeaderNote')
    expect(sheet2).toContain(
      '<c r="D3" t="inlineStr"><is><t xml:space="preserve">West</t></is></c>',
    )
    expect(sheet2).toContain('<c r="C4" t="inlineStr"><is><t xml:space="preserve">Apr</t></is></c>')
    expect(sheet2).toContain('<c r="D4"><v>420</v></c>')
    expect(sheet2).toContain('<c r="D5"><v>88.5</v></c>')
    expect(sheet2).not.toContain('<v>120</v>')
  })
})
