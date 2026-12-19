import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import { applyChartEdit } from '../src/gateway/xlsx-chart'
import { applyCellEditsToXlsx, assertOnlyTouchedEntriesChanged } from '../src/gateway/xlsx-gateway'
import { childElements } from '../src/gateway/xlsx-style-entries'

const SML = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

const SERIES_SPPR =
  '<c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>' +
  '<a:ln w="19050"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:ln></c:spPr>'

const SERIES_DPT_0 =
  '<c:dPt><c:idx val="0"/><c:bubble3D val="0"/>' +
  '<c:spPr><a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill></c:spPr></c:dPt>'

const SERIES_DPT_2 =
  '<c:dPt><c:idx val="2"/><c:bubble3D val="0"/>' +
  '<c:spPr><a:solidFill><a:srgbClr val="70AD47"/></a:solidFill></c:spPr></c:dPt>'

const SERIES_DLBLS =
  '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/>' +
  '<c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>'

const TRENDLINE_LINEAR =
  '<c:trendline><c:name>Linear Forecast</c:name>' +
  '<c:spPr><a:ln w="12700"><a:prstDash val="sysDot"/></a:ln></c:spPr>' +
  '<c:trendlineType val="linear"/><c:forward val="1"/><c:dispRSqr val="1"/><c:dispEq val="1"/></c:trendline>'

const TRENDLINE_POLY = '<c:trendline><c:trendlineType val="poly"/><c:order val="2"/></c:trendline>'

const ERR_BARS_Y =
  '<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="percentage"/>' +
  '<c:val val="5"/><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:ln></c:spPr></c:errBars>'

const ERR_BARS_X =
  '<c:errBars><c:errDir val="x"/><c:errBarType val="both"/><c:errValType val="fixedVal"/>' +
  '<c:val val="0.5"/></c:errBars>'

const SERIES_MARKER =
  '<c:marker><c:symbol val="diamond"/><c:size val="7"/>' +
  '<c:spPr><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></c:spPr></c:marker>'

const SERIES_EXTLST =
  '<c:extLst><c:ext uri="{C3380CC4-5D6E-409C-BE32-E72D297353CC}">' +
  '<c16:uniqueId val="{11111111-2222-3333-4444-555555555555}"/></c:ext></c:extLst>'

function buildBarChartXml(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}">` +
    '<c:chart><c:plotArea><c:layout/>' +
    '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
    '<c:ser><c:idx val="0"/><c:order val="0"/>' +
    '<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx>' +
    SERIES_SPPR +
    '<c:invertIfNegative val="0"/>' +
    SERIES_DPT_0 +
    SERIES_DPT_2 +
    SERIES_DLBLS +
    TRENDLINE_LINEAR +
    TRENDLINE_POLY +
    ERR_BARS_Y +
    '<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/>' +
    '<c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat>' +
    '<c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/>' +
    '<c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val>' +
    SERIES_EXTLST +
    '</c:ser>' +
    '<c:gapWidth val="150"/><c:overlap val="-27"/>' +
    '<c:axId val="100"/><c:axId val="200"/></c:barChart>' +
    '<c:catAx><c:axId val="100"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="200"/></c:catAx>' +
    '<c:valAx><c:axId val="200"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="100"/></c:valAx>' +
    '</c:plotArea></c:chart></c:chartSpace>'
  )
}

async function buildWorkbookWithChart(chartXml: string): Promise<Buffer> {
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
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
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
  zip.file(
    'xl/styles.xml',
    `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="${SML}">` +
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border/></borders>' +
      '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>' +
      '</styleSheet>',
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${SML}"><sheetData/></worksheet>`,
  )
  zip.file('xl/charts/chart1.xml', chartXml)
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

function directTagNames(serXml: string): string[] {
  const inner = /<c:ser\b[^>]*>([\s\S]*?)<\/c:ser>/.exec(serXml)?.[1] ?? ''
  return childElements(inner).map((child) => child.name)
}

describe('chart seriesSet baggage preservation across xlsx round-trip', () => {
  it('preserves c:trendline, c:errBars, c:dPt, c:dLbls, c:spPr, c:invertIfNegative, and c:extLst in valid CT_BarSer order across full xlsx save', async () => {
    const source = await buildWorkbookWithChart(buildBarChartXml())
    const mutation = await applyCellEditsToXlsx(
      source,
      [],
      [],
      [
        {
          chartPath: 'xl/charts/chart1.xml',
          seriesSet: [
            {
              name: 'Updated Revenue',
              values: [15, 25, 35, 45],
              valuesRef: 'Sheet1!$C$2:$C$5',
              categories: ['Q1', 'Q2', 'Q3', 'Q4'],
              categoriesRef: 'Sheet1!$A$2:$A$5',
            },
          ],
        },
      ],
    )

    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const chartXml =
      (await (
        await JSZip.loadAsync(mutation.buffer)
      )
        .file('xl/charts/chart1.xml')
        ?.async('string')) ?? ''

    // Updated series data and references written cleanly.
    expect(chartXml).toContain('<c:tx><c:v>Updated Revenue</c:v></c:tx>')
    expect(chartXml).toContain('<c:f>Sheet1!$A$2:$A$5</c:f>')
    expect(chartXml).toContain('<c:f>Sheet1!$C$2:$C$5</c:f>')
    expect(chartXml).toContain('<c:pt idx="3"><c:v>45</c:v></c:pt>')
    expect(chartXml).not.toContain('Sheet1!$B$2:$B$4')

    // Unmodeled series children survive byte-intact.
    expect(chartXml).toContain(SERIES_SPPR)
    expect(chartXml).toContain('<c:invertIfNegative val="0"/>')
    expect(chartXml).toContain(SERIES_DPT_0)
    expect(chartXml).toContain(SERIES_DPT_2)
    expect(chartXml).toContain(SERIES_DLBLS)
    expect(chartXml).toContain(TRENDLINE_LINEAR)
    expect(chartXml).toContain(TRENDLINE_POLY)
    expect(chartXml).toContain(ERR_BARS_Y)
    expect(chartXml).toContain(SERIES_EXTLST)

    // Strict ECMA-376 CT_BarSer child element order.
    const serXml = /<c:ser>[\s\S]*?<\/c:ser>/.exec(chartXml)?.[0] ?? ''
    expect(directTagNames(serXml)).toEqual([
      'c:idx',
      'c:order',
      'c:tx',
      'c:spPr',
      'c:invertIfNegative',
      'c:dPt',
      'c:dPt',
      'c:dLbls',
      'c:trendline',
      'c:trendline',
      'c:errBars',
      'c:cat',
      'c:val',
      'c:extLst',
    ])
  })

  it('replaces series c:spPr when color is explicitly given while still preserving dPt, trendline, and errBars', () => {
    const xml = applyChartEdit(buildBarChartXml(), {
      chartPath: 'xl/charts/chart1.xml',
      seriesSet: [
        {
          name: 'Recolored',
          values: [5, 6],
          valuesRef: 'Sheet1!$D$2:$D$3',
          categories: ['A', 'B'],
          categoriesRef: 'Sheet1!$A$2:$A$3',
          color: '#336699',
        },
        {
          name: 'Brand New',
          values: [7, 8],
          valuesRef: 'Sheet1!$E$2:$E$3',
        },
      ],
    })

    const series = [...xml.matchAll(/<c:ser>[\s\S]*?<\/c:ser>/g)].map((m) => m[0])
    expect(series).toHaveLength(2)

    // Series 0 gets the new spPr color, keeps all other baggage.
    expect(series[0]).toContain(
      '<c:spPr><a:solidFill><a:srgbClr val="336699"/></a:solidFill></c:spPr>',
    )
    expect(series[0]).not.toContain('schemeClr')
    expect(series[0]).toContain(SERIES_DPT_0)
    expect(series[0]).toContain(TRENDLINE_LINEAR)
    expect(series[0]).toContain(ERR_BARS_Y)
    expect(series[0]).toContain(SERIES_EXTLST)

    // Newly added series 1 has no stale baggage from series 0.
    expect(series[1]).not.toContain('<c:trendline>')
    expect(series[1]).not.toContain('<c:errBars>')
    expect(series[1]).not.toContain('<c:dPt>')
  })

  it('preserves lineChart marker, dPt, dLbls, trendline, errBars, smooth, and extLst in CT_LineSer order', () => {
    const lineChart =
      `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:layout/>` +
      '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
      `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Old</c:v></c:tx>` +
      `${SERIES_SPPR}${SERIES_MARKER}${SERIES_DPT_0}${SERIES_DLBLS}${TRENDLINE_LINEAR}${ERR_BARS_Y}` +
      '<c:cat/><c:val/><c:smooth val="1"/>' +
      `${SERIES_EXTLST}</c:ser>` +
      '<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>' +
      '<c:catAx/><c:valAx/></c:plotArea></c:chart></c:chartSpace>'

    const xml = applyChartEdit(lineChart, {
      chartPath: 'xl/charts/chart1.xml',
      seriesSet: [
        {
          name: 'Updated Line',
          values: [10, 20],
          valuesRef: 'Sheet1!$B$2:$B$3',
          categories: ['Jan', 'Feb'],
          categoriesRef: 'Sheet1!$A$2:$A$3',
        },
      ],
    })

    const serXml = /<c:ser>[\s\S]*?<\/c:ser>/.exec(xml)?.[0] ?? ''
    expect(serXml).toContain(SERIES_MARKER)
    expect(serXml).toContain(SERIES_DPT_0)
    expect(serXml).toContain(SERIES_DLBLS)
    expect(serXml).toContain(TRENDLINE_LINEAR)
    expect(serXml).toContain(ERR_BARS_Y)
    expect(serXml).toContain('<c:smooth val="1"/>')
    expect(serXml).toContain(SERIES_EXTLST)
    expect(directTagNames(serXml)).toEqual([
      'c:idx',
      'c:order',
      'c:tx',
      'c:spPr',
      'c:marker',
      'c:dPt',
      'c:dLbls',
      'c:trendline',
      'c:errBars',
      'c:cat',
      'c:val',
      'c:smooth',
      'c:extLst',
    ])
  })

  it('preserves scatterChart marker, dPt, dLbls, trendline, dual errBars, smooth, and extLst in CT_ScatterSer order', () => {
    const scatterChart =
      `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:layout/>` +
      '<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>' +
      `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Scatter</c:v></c:tx>` +
      `${SERIES_SPPR}${SERIES_MARKER}${SERIES_DPT_0}${SERIES_DLBLS}${TRENDLINE_LINEAR}${ERR_BARS_X}${ERR_BARS_Y}` +
      '<c:xVal><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:xVal>' +
      '<c:yVal><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt></c:numLit></c:yVal>' +
      `<c:smooth val="1"/>${SERIES_EXTLST}</c:ser>` +
      '<c:axId val="1"/><c:axId val="2"/></c:scatterChart>' +
      '<c:valAx/><c:valAx/></c:plotArea></c:chart></c:chartSpace>'

    const xml = applyChartEdit(scatterChart, {
      chartPath: 'xl/charts/chart1.xml',
      seriesSet: [
        {
          name: 'Updated Scatter',
          values: [10, 20, 30],
          valuesRef: 'Sheet1!$B$2:$B$4',
          categories: ['1', '2', '3'],
          categoriesRef: 'Sheet1!$A$2:$A$4',
        },
      ],
    })

    const serXml = /<c:ser>[\s\S]*?<\/c:ser>/.exec(xml)?.[0] ?? ''
    expect(serXml).toContain(SERIES_MARKER)
    expect(serXml).toContain(SERIES_DPT_0)
    expect(serXml).toContain(SERIES_DLBLS)
    expect(serXml).toContain(TRENDLINE_LINEAR)
    expect(serXml).toContain(ERR_BARS_X)
    expect(serXml).toContain(ERR_BARS_Y)
    expect(serXml).toContain('<c:smooth val="1"/>')
    expect(serXml).toContain(SERIES_EXTLST)
    expect(directTagNames(serXml)).toEqual([
      'c:idx',
      'c:order',
      'c:tx',
      'c:spPr',
      'c:marker',
      'c:dPt',
      'c:dLbls',
      'c:trendline',
      'c:errBars',
      'c:errBars',
      'c:xVal',
      'c:yVal',
      'c:smooth',
      'c:extLst',
    ])
  })

  it('preserves pieChart explosion and dPt without promoting nested dPt spPr or explosion to series level', () => {
    const pieDpt =
      '<c:dPt><c:idx val="1"/><c:bubble3D val="0"/><c:explosion val="20"/>' +
      '<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>'
    const pieChart =
      `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea>` +
      '<c:pieChart><c:varyColors val="1"/>' +
      `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Slices</c:v></c:tx>` +
      `<c:explosion val="10"/>${pieDpt}${SERIES_DLBLS}<c:cat/><c:val/>${SERIES_EXTLST}</c:ser>` +
      '</c:pieChart></c:plotArea></c:chart></c:chartSpace>'

    const xml = applyChartEdit(pieChart, {
      chartPath: 'xl/charts/chart1.xml',
      seriesSet: [
        {
          name: 'New Slices',
          values: [30, 70],
          valuesRef: 'Sheet1!$B$2:$B$3',
          categories: ['X', 'Y'],
          categoriesRef: 'Sheet1!$A$2:$A$3',
        },
      ],
    })

    const serXml = /<c:ser>[\s\S]*?<\/c:ser>/.exec(xml)?.[0] ?? ''
    expect(serXml).toContain('<c:explosion val="10"/>')
    expect(serXml).toContain(pieDpt)
    expect(serXml).toContain(SERIES_DLBLS)
    expect(serXml).toContain(SERIES_EXTLST)
    // Series had no direct c:spPr, so nested c:dPt/c:spPr must NOT be duplicated at series level.
    expect(directTagNames(serXml)).toEqual([
      'c:idx',
      'c:order',
      'c:tx',
      'c:explosion',
      'c:dPt',
      'c:dLbls',
      'c:cat',
      'c:val',
      'c:extLst',
    ])
  })

  it('preserves combo series baggage and drops plot-incompatible options when switching family', () => {
    const combo =
      `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:layout/>` +
      '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
      `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Bars</c:v></c:tx>` +
      `<c:invertIfNegative val="0"/>${SERIES_DPT_0}${TRENDLINE_LINEAR}${ERR_BARS_Y}<c:cat/><c:val/></c:ser>` +
      '<c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart>' +
      '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
      `<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Line</c:v></c:tx>` +
      `${SERIES_MARKER}${TRENDLINE_POLY}<c:cat/><c:val/><c:smooth val="1"/></c:ser>` +
      '<c:marker val="1"/><c:axId val="3"/><c:axId val="4"/></c:lineChart>' +
      '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
      '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>' +
      '<c:valAx><c:axId val="4"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="r"/><c:crossAx val="3"/><c:crosses val="max"/></c:valAx>' +
      '<c:catAx><c:axId val="3"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="4"/></c:catAx>' +
      '</c:plotArea></c:chart></c:chartSpace>'

    // Swap families: series 0 moves from barChart -> lineChart, series 1 moves from lineChart -> barChart.
    const xml = applyChartEdit(combo, {
      chartPath: 'xl/charts/chart1.xml',
      seriesSet: [
        { name: 'Now Line', values: [1, 2], plot: 'lineChart', secondaryAxis: true },
        { name: 'Now Bar', values: [3, 4], plot: 'barChart' },
      ],
    })

    const barSer =
      /<c:barChart>[\s\S]*?(<c:ser>[\s\S]*?<\/c:ser>)[\s\S]*?<\/c:barChart>/.exec(xml)?.[1] ?? ''
    const lineSer =
      /<c:lineChart>[\s\S]*?(<c:ser>[\s\S]*?<\/c:ser>)[\s\S]*?<\/c:lineChart>/.exec(xml)?.[1] ?? ''

    // Series 0 (moved to lineChart) keeps dPt, trendline, errBars; drops bar-only invertIfNegative.
    expect(lineSer).toContain(SERIES_DPT_0)
    expect(lineSer).toContain(TRENDLINE_LINEAR)
    expect(lineSer).toContain(ERR_BARS_Y)
    expect(lineSer).not.toContain('invertIfNegative')

    // Series 1 (moved to barChart) keeps trendline; drops line-only marker and smooth.
    expect(barSer).toContain(TRENDLINE_POLY)
    expect(barSer).not.toContain('<c:marker>')
    expect(barSer).not.toContain('<c:smooth')
  })
})
