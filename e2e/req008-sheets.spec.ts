import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

const SCREENSHOT_DIR = resolve(__dirname, 'artifacts', 'req008-sheets')

interface CellRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

interface DebugApi {
  univerAPI: {
    getActiveWorkbook(): {
      getActiveRange(): { getRange(): CellRange } | null
      setActiveRange(range: unknown): unknown
      getActiveSheet(): {
        getRange(
          rowOrA1: number | string,
          col?: number,
          numRows?: number,
          numCols?: number,
        ): {
          getValue(): unknown
          getFormula(): string
          setValue(v: number | string): Promise<unknown>
        }
        getConditionalFormattingRules?(): readonly {
          cfId: string
          ranges: CellRange[]
          rule: Record<string, unknown>
          stopIfTrue?: boolean
        }[]
        setConditionalFormattingRule?(cfId: string, rule: unknown): void
      }
    }
  }
}

declare global {
  interface Window {
    __genofficeDebug?: DebugApi
  }
}

async function ensureScreenshotDir(): Promise<void> {
  await mkdir(SCREENSHOT_DIR, { recursive: true })
}

async function snap(app: ElectronApplication, filename: string): Promise<void> {
  await ensureScreenshotDir()
  const base64 = await Promise.race([
    app
      .evaluate(async ({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        if (!wc) return null
        const img = await wc.capturePage()
        if (img.isEmpty()) return null
        return img.toPNG().toString('base64')
      })
      .catch(() => null),
    new Promise<null>((resolve) => setTimeout(() => resolve(null), 5_000)),
  ])
  if (typeof base64 === 'string' && base64.length > 0) {
    await writeFile(join(SCREENSHOT_DIR, filename), Buffer.from(base64, 'base64'))
  }
}

async function waitForSheetsReady(page: Page, expectedSheetName = 'Sheet1'): Promise<void> {
  await page.waitForSelector('[data-ribbon-body]', { timeout: 30_000 })
  await page.waitForFunction(
    (name) => Boolean(document.body.textContent?.includes(name)),
    expectedSheetName,
    { timeout: 30_000 },
  )
  await page.waitForTimeout(1_200)
}

async function getGridCanvasBox(
  page: Page,
): Promise<{ x: number; y: number; width: number; height: number }> {
  const box = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('#univer-container canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 400 && rect.height > 200) {
        return { x: rect.x, y: rect.y, width: rect.width, height: rect.height }
      }
    }
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 400 && rect.height > 200) {
        return { x: rect.x, y: rect.y, width: rect.width, height: rect.height }
      }
    }
    return null
  })
  if (!box) throw new Error('Worksheet canvas not found')
  return box
}

async function focusGridA1(page: Page): Promise<{ x: number; y: number }> {
  const box = await getGridCanvasBox(page)
  const pt = { x: box.x + 46 + 40, y: box.y + 24 + 12 }
  await page.mouse.click(pt.x, pt.y)
  await page.waitForTimeout(250)
  return pt
}

async function activateCell(page: Page, row: number, col: number): Promise<void> {
  await page.evaluate(
    ([r, c]) => {
      const wb = window.__genofficeDebug?.univerAPI.getActiveWorkbook()
      if (!wb) throw new Error('Active workbook unavailable')
      wb.setActiveRange(wb.getActiveSheet().getRange(r, c))
    },
    [row, col],
  )
}

async function activateRange(
  page: Page,
  startRow: number,
  startCol: number,
  numRows: number,
  numCols: number,
): Promise<void> {
  await page.evaluate(
    ([r, c, nr, nc]) => {
      const wb = window.__genofficeDebug?.univerAPI.getActiveWorkbook()
      if (!wb) throw new Error('Active workbook unavailable')
      wb.setActiveRange(wb.getActiveSheet().getRange(r, c, nr, nc))
    },
    [startRow, startCol, numRows, numCols],
  )
}

async function getCellValue(page: Page, a1: string): Promise<unknown> {
  return page.evaluate((ref) => {
    const wb = window.__genofficeDebug?.univerAPI.getActiveWorkbook()
    return wb?.getActiveSheet()?.getRange(ref)?.getValue() ?? null
  }, a1)
}

async function getCellFormula(page: Page, a1: string): Promise<string> {
  return page.evaluate((ref) => {
    const wb = window.__genofficeDebug?.univerAPI.getActiveWorkbook()
    return wb?.getActiveSheet()?.getRange(ref)?.getFormula() ?? ''
  }, a1)
}

async function getActiveSelection(page: Page): Promise<CellRange | null> {
  return page.evaluate(() => {
    const r = window.__genofficeDebug?.univerAPI.getActiveWorkbook()?.getActiveRange()?.getRange()
    return r
      ? {
          startRow: r.startRow,
          endRow: r.endRow,
          startColumn: r.startColumn,
          endColumn: r.endColumn,
        }
      : null
  })
}

async function clickRibbonTab(page: Page, tabLabel: string): Promise<void> {
  const clicked = await page.evaluate((label) => {
    const btn = [...document.querySelectorAll('.ribbon-tabs > button')].find(
      (el) =>
        el.textContent
          ?.trim()
          .replace(/[A-Z0-9]+$/, '')
          .trim() === label || el.textContent?.trim() === label,
    ) as HTMLElement | undefined
    if (!btn) return false
    btn.click()
    return true
  }, tabLabel)
  expect(clicked, `Ribbon tab "${tabLabel}" not found`).toBe(true)
  await page.waitForTimeout(300)
}

async function buildMinimalXlsx(
  rowsXml: string,
  options?: {
    readonly isTemplate?: boolean
    readonly sheetName?: string
  },
): Promise<Buffer> {
  const zip = new JSZip()
  const sheetName = options?.sheetName ?? 'Sheet1'
  const mainContentType = options?.isTemplate
    ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml'
    : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="${mainContentType}"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="${sheetName}" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
  )
  zip.file(
    'xl/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>`,
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>${rowsXml}</sheetData>
</worksheet>`,
  )
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

async function buildChartExAndCfXlsx(): Promise<Buffer> {
  const zip = new JSZip()

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
  )
  zip.file(
    'xl/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
  <dxfs count="1">
    <dxf>
      <font><b/><color rgb="FF006100"/></font>
      <numFmt numFmtId="164" formatCode="$#,##0"/>
      <fill><patternFill patternType="solid"><bgColor rgb="FFC6EFCE"/></patternFill></fill>
      <border><bottom style="thin"><color rgb="FF0000FF"/></bottom></border>
    </dxf>
  </dxfs>
</styleSheet>`,
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Stage</t></is></c><c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>Start</t></is></c><c r="B2"><v>100</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>Delta</t></is></c><c r="B3"><v>-25</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>Total</t></is></c><c r="B4"><v>75</v></c></row>
  </sheetData>
  <conditionalFormatting sqref="B2:B4">
    <cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan">
      <formula>0</formula>
    </cfRule>
  </conditionalFormatting>
  <drawing r:id="rId1"/>
</worksheet>`,
  )
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`,
  )
  zip.file(
    'xl/drawings/drawing1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
          xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="2" name="Cash Bridge"/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex">
          <cx:chart r:id="rId1"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>28</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="3" name="Trend Bar"/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart r:id="rId2"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>`,
  )
  zip.file(
    'xl/drawings/_rels/drawing1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="../charts/chartEx1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`,
  )
  zip.file(
    'xl/charts/chartEx1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
  <cx:chartData>
    <cx:data id="0">
      <cx:strDim type="cat">
        <cx:lvl ptCount="3">
          <cx:pt idx="0">Start</cx:pt>
          <cx:pt idx="1">Delta</cx:pt>
          <cx:pt idx="2">Total</cx:pt>
        </cx:lvl>
      </cx:strDim>
      <cx:numDim type="val">
        <cx:lvl ptCount="3">
          <cx:pt idx="0">100</cx:pt>
          <cx:pt idx="1">-25</cx:pt>
          <cx:pt idx="2">75</cx:pt>
        </cx:lvl>
      </cx:numDim>
    </cx:data>
  </cx:chartData>
  <cx:chart>
    <cx:title><cx:tx><cx:txData><cx:v>Cash Bridge</cx:v></cx:txData></cx:tx></cx:title>
    <cx:plotArea>
      <cx:plotAreaRegion>
        <cx:series layoutId="waterfall">
          <cx:tx><cx:txData><cx:v>Cash</cx:v></cx:txData></cx:tx>
          <cx:dataId val="0"/>
          <cx:layoutPr><cx:subtotals><cx:idx val="2"/></cx:subtotals></cx:layoutPr>
        </cx:series>
      </cx:plotAreaRegion>
    </cx:plotArea>
    <cx:legend pos="b"/>
  </cx:chart>
</cx:chartSpace>`,
  )
  zip.file(
    'xl/charts/chart1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title>
      <c:tx>
        <c:rich>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:t>Classic Analytics</a:t></a:r></a:p>
        </c:rich>
      </c:tx>
      <c:overlay val="0"/>
    </c:title>
    <c:plotArea>
      <c:layout/>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          <c:tx><c:v>Amount</c:v></c:tx>
          <c:trendline><c:trendlineType val="linear"/></c:trendline>
          <c:errBars>
            <c:errBarType val="both"/>
            <c:errValType val="fixedVal"/>
            <c:val val="5"/>
          </c:errBars>
          <c:cat>
            <c:strRef>
              <c:f>Sheet1!$A$2:$A$4</c:f>
              <c:strCache>
                <c:ptCount val="3"/>
                <c:pt idx="0"><c:v>Start</c:v></c:pt>
                <c:pt idx="1"><c:v>Delta</c:v></c:pt>
                <c:pt idx="2"><c:v>Total</c:v></c:pt>
              </c:strCache>
            </c:strRef>
          </c:cat>
          <c:val>
            <c:numRef>
              <c:f>Sheet1!$B$2:$B$4</c:f>
              <c:numCache>
                <c:formatCode>General</c:formatCode>
                <c:ptCount val="3"/>
                <c:pt idx="0"><c:v>100</c:v></c:pt>
                <c:pt idx="1"><c:v>-25</c:v></c:pt>
                <c:pt idx="2"><c:v>75</c:v></c:pt>
              </c:numCache>
            </c:numRef>
          </c:val>
        </c:ser>
        <c:axId val="1"/>
        <c:axId val="2"/>
      </c:barChart>
      <c:catAx>
        <c:axId val="1"/>
        <c:scaling><c:orientation val="minMax"/></c:scaling>
        <c:delete val="0"/>
        <c:axPos val="b"/>
        <c:crossAx val="2"/>
      </c:catAx>
      <c:valAx>
        <c:axId val="2"/>
        <c:scaling><c:orientation val="minMax"/></c:scaling>
        <c:delete val="0"/>
        <c:axPos val="l"/>
        <c:crossAx val="1"/>
      </c:valAx>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
</c:chartSpace>`,
  )

  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

test.describe('REQ-008 Sheets real Electron E2E', () => {
  test('Test 1: P0 Chrome, Windows File Tab, Zoom %, zh-TW Univer Localization & Templates', async () => {
    test.setTimeout(180_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-req008-t1-'))
    const workbookPath = join(scratch, 'chrome-fixture.xlsx')
    await writeFile(
      workbookPath,
      await buildMinimalXlsx(
        '<row r="1"><c r="A1"><v>10</v></c></row>' +
          '<row r="2"><c r="A2"><v>20</v></c></row>' +
          '<row r="3"><c r="A3"><v>30</v></c></row>',
      ),
    )

    // Part 1: English Windows chrome, File tab, Templates, Zoom %, bottom bar
    const launchedEn = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      settings: { lang: 'en' },
      videoDir: 'req008-sheets-t1-en',
      openFile: workbookPath,
      env: { GENOFFICE_E2E_SILENT: '1', GENOFFICE_DEBUG_HOOKS: '1' },
    })
    try {
      const sheets = await waitForPageWithUrl(launchedEn.app, '://sheets/')
      const consoleErrors: string[] = []
      sheets.on('console', (msg) => {
        if (msg.type() === 'error') consoleErrors.push(msg.text())
      })
      sheets.on('pageerror', (err) => consoleErrors.push(String(err)))

      await waitForSheetsReady(sheets)

      // Windows File tab visible and opens full menu
      const fileTab = sheets.locator('.ribbon-tab-file')
      await expect(fileTab).toBeVisible()
      await fileTab.click()

      const fileMenu = sheets.locator('.file-menu[role="menu"]')
      await expect(fileMenu).toBeVisible()
      const menuText = await fileMenu.innerText()
      for (const expectedItem of [
        'Open',
        'New from Template',
        'Save',
        'Save As',
        'Save as Template',
        'PDF',
        'CSV',
        'Print',
      ]) {
        expect(menuText, `File menu should contain "${expectedItem}"`).toContain(expectedItem)
      }
      await snap(launchedEn.app, '01-file-menu.png')

      // Click "New from Template…" -> verify all 5 built-in starter templates
      await sheets.locator('[data-testid="file-menu-new-from-template"]').click()
      const gallery = sheets.locator('[data-testid="template-gallery-dialog"]')
      await expect(gallery).toBeVisible()
      await expect(gallery.locator('select option')).toHaveCount(5)
      const optionTexts = await gallery.locator('select option').allTextContents()
      for (const expectedTpl of [
        'Blank Workbook',
        'Monthly Budget',
        'Project Tracker',
        'Invoice',
        'KPI Dashboard',
      ]) {
        expect(optionTexts, `Template gallery missing "${expectedTpl}"`).toContain(expectedTpl)
      }
      await snap(launchedEn.app, '01-template-gallery.png')
      await gallery.getByRole('button', { name: 'Cancel' }).click()
      await expect(gallery).toBeHidden()

      // Single click on Status Bar Zoom % button -> opens ZoomDialog
      const zoomBtn = sheets.locator('.status-bar .zoom-value')
      await expect(zoomBtn).toBeVisible()
      await expect(zoomBtn).toContainText('%')
      await zoomBtn.click()
      const zoomDialog = sheets.locator('.zoom-dialog[role="dialog"]')
      await expect(zoomDialog).toBeVisible()
      await zoomDialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(zoomDialog).toBeHidden()

      // Compact bottom bar + Univer formula bar & sheet tabs clean
      const statusBarBox = await sheets.locator('.status-bar').boundingBox()
      expect(statusBarBox).not.toBeNull()
      expect(statusBarBox!.height).toBeLessThanOrEqual(42)
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toBeVisible()
      await expect(sheets.locator('.workbook-status')).not.toContainText('Error invoking')
      expect(consoleErrors, `Unexpected console errors: ${consoleErrors.join(' | ')}`).toEqual([])
    } finally {
      await closeAndSaveVideo(launchedEn, 'req008-sheets-t1-en')
    }

    // Part 2: zh-TW Univer localization (Traditional Chinese, not English fallback)
    const launchedTw = await launchShell({
      onboardingSeen: true,
      lang: 'zh-TW',
      settings: { lang: 'zh-TW' },
      videoDir: 'req008-sheets-t1-zhtw',
      openFile: workbookPath,
      env: { GENOFFICE_E2E_SILENT: '1', GENOFFICE_DEBUG_HOOKS: '1' },
    })
    try {
      const sheets = await waitForPageWithUrl(launchedTw.app, '://sheets/')
      await waitForSheetsReady(sheets)

      // Select A1:A3 so Univer status bar statistics render
      await focusGridA1(sheets)
      await activateRange(sheets, 0, 0, 3, 1)
      await sheets.waitForTimeout(800)

      // Right-click a cell to open the real Univer context menu
      const grid = await getGridCanvasBox(sheets)
      await sheets.mouse.click(grid.x + 46 + 40, grid.y + 24 + 12, { button: 'right' })
      await sheets.waitForTimeout(500)

      const pageText = await sheets.evaluate(() => document.body.innerText)
      await snap(launchedTw.app, '01-zh-tw-locale.png')

      // Traditional Chinese Univer terms must appear rather than English fallback
      const hasTraditionalChinese =
        pageText.includes('插入儲存格') ||
        pageText.includes('儲存格') ||
        pageText.includes('工作表') ||
        pageText.includes('加總') ||
        pageText.includes('清除內容')
      expect(
        hasTraditionalChinese,
        `Expected Traditional Chinese Univer strings in zh-TW mode; snippet: ${pageText.slice(0, 600)}`,
      ).toBe(true)
      expect(pageText).not.toContain('Clear Contents')
      expect(pageText).not.toContain('Insert Cell')
    } finally {
      await closeAndSaveVideo(launchedTw, 'req008-sheets-t1-zhtw')
    }
  })

  test('Test 2: P0 Core Grid Muscle Memory (Enter paste, Alt+= AutoSum, F2 Point->Edit, Shift+Enter/Tab, Insert Copied/Cut Cells)', async () => {
    test.setTimeout(150_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-req008-t2-'))
    const workbookPath = join(scratch, 'grid-muscle-memory.xlsx')
    await writeFile(workbookPath, await buildMinimalXlsx(''))

    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      settings: { lang: 'en' },
      videoDir: 'req008-sheets-t2',
      openFile: workbookPath,
      env: { GENOFFICE_E2E_SILENT: '1', GENOFFICE_DEBUG_HOOKS: '1' },
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForSheetsReady(sheets)

      // Seed A1=10, A2=20, A3=30 and focus the grid
      await sheets.evaluate(async () => {
        const sheet = window.__genofficeDebug!.univerAPI.getActiveWorkbook().getActiveSheet()
        await sheet.getRange(0, 0).setValue(10)
        await sheet.getRange(1, 0).setValue(20)
        await sheet.getRange(2, 0).setValue(30)
      })
      await focusGridA1(sheets)
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('A1')

      // 1) Copy A1, ArrowRight to B1, plain Enter pastes 10 AND clears marching ants
      const consoleLogsT2: string[] = []
      sheets.on('console', (msg) => {
        if (msg.type() === 'error' || msg.type() === 'warning') {
          consoleLogsT2.push(`[${msg.type()}] ${msg.text()}`)
        }
      })
      sheets.on('pageerror', (err) => consoleLogsT2.push(`[pageerror] ${String(err)}`))
      await sheets.keyboard.press('Control+c')
      await sheets.waitForTimeout(300)
      await sheets.keyboard.press('ArrowRight')
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('B1')
      await sheets.keyboard.press('Enter')
      await sheets.waitForTimeout(500)
      const b1AfterEnter = await getCellValue(sheets, 'B1')
      const nameAfterEnter = await sheets.locator('[data-u-comp="defined-name"] input').inputValue()
      if (b1AfterEnter !== 10) {
        const clipDiag = await sheets.evaluate(async () => {
          let readErr = 'ok'
          try {
            await navigator.clipboard.read()
          } catch (e) {
            readErr = String(e)
          }
          return {
            hasFocus: document.hasFocus(),
            clipboardReadResult: readErr,
          }
        })
        console.log(
          `[DIAG Test 2 Enter-paste] B1=${JSON.stringify(b1AfterEnter)}, activeCell=${nameAfterEnter}, diag=${JSON.stringify(clipDiag)}, console=${JSON.stringify(consoleLogsT2)}`,
        )
        // Dismiss lingering marching ants so subsequent Test 2 checks run cleanly
        await sheets.keyboard.press('Escape')
        await sheets.waitForTimeout(150)
      }
      expect(b1AfterEnter, 'Plain Enter after Ctrl+C must paste 10 into B1').toBe(10)

      // Second plain Enter moves down to B2 without pasting again
      await sheets.keyboard.press('Enter')
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('B2')
      expect(await getCellValue(sheets, 'B2')).toBeFalsy()

      // 2) Single-cell AutoSum (Alt+=) on A4 below 10, 20, 30
      await activateCell(sheets, 3, 0)
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('A4')
      await sheets.keyboard.press('Alt+Equal')
      await sheets.waitForTimeout(400)

      // Alt+= opens the in-cell formula editor with =SUM(A1:A3) preview (not yet committed)
      await expect(sheets.locator('.status-mode')).toHaveText(/Edit|Point/)
      expect(await getCellValue(sheets, 'A4')).toBeFalsy()

      await sheets.keyboard.press('Enter')
      await expect.poll(() => getCellFormula(sheets, 'A4')).toBe('=SUM(A1:A3)')
      await expect.poll(() => getCellValue(sheets, 'A4')).toBe(60)

      // 3) Formula Point mode -> mid-edit F2 toggles to Edit mode
      await activateCell(sheets, 0, 2) // C1
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('C1')
      await sheets.keyboard.type('=A1+', { delay: 40 })
      await expect(sheets.locator('.status-mode')).toHaveText('Point')

      // Press F2 mid-edit: status bar switches to Edit and ArrowLeft moves caret instead of selecting a ref
      await sheets.keyboard.press('F2')
      await expect(sheets.locator('.status-mode')).toHaveText('Edit')
      await sheets.keyboard.press('ArrowLeft')
      await sheets.waitForTimeout(200)
      // In Edit mode, ArrowLeft should NOT insert a cell reference (like B1) after =A1+
      const modeAfterArrow = await sheets.locator('.status-mode').innerText()
      expect(modeAfterArrow).toBe('Edit')
      await sheets.keyboard.press('Escape')
      await expect(sheets.locator('.status-mode')).toHaveText('Ready')

      // 4) Shift+Enter commits and moves UP; Shift+Tab commits and moves LEFT
      await activateCell(sheets, 2, 1) // B3
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('B3')
      await sheets.keyboard.type('up-val', { delay: 30 })
      await sheets.keyboard.press('Shift+Enter')
      await expect.poll(() => getCellValue(sheets, 'B3')).toBe('up-val')
      await sheets.waitForTimeout(300)
      const activeAfterShiftEnter = await sheets
        .locator('[data-u-comp="defined-name"] input')
        .inputValue()
      if (activeAfterShiftEnter !== 'B2') {
        console.log(
          `[DIAG Test 2 Shift+Enter] B3 committed="up-val", activeCell=${activeAfterShiftEnter} (expected B2)`,
        )
      }
      expect(
        activeAfterShiftEnter,
        'Shift+Enter while editing B3 must move active cell UP to B2',
      ).toBe('B2')

      await activateCell(sheets, 1, 2) // C2
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('C2')
      await sheets.keyboard.type('left-val', { delay: 30 })
      await sheets.keyboard.press('Shift+Tab')
      await expect.poll(() => getCellValue(sheets, 'C2')).toBe('left-val')
      await sheets.waitForTimeout(300)
      const activeAfterShiftTab = await sheets
        .locator('[data-u-comp="defined-name"] input')
        .inputValue()
      if (activeAfterShiftTab !== 'B2') {
        console.log(
          `[DIAG Test 2 Shift+Tab] C2 committed="left-val", activeCell=${activeAfterShiftTab} (expected B2)`,
        )
      }
      expect(
        activeAfterShiftTab,
        'Shift+Tab while editing C2 must move active cell LEFT to B2',
      ).toBe('B2')

      // 5) Insert Copied Cells... and Insert Cut Cells... in real Univer context menu
      const grid = await getGridCanvasBox(sheets)
      await activateCell(sheets, 0, 0) // A1
      await sheets.keyboard.press('Control+c')
      await sheets.waitForTimeout(250)
      await sheets.mouse.click(grid.x + 46 + 180, grid.y + 24 + 60, { button: 'right' })
      await expect
        .poll(() => sheets.evaluate(() => document.body.innerText))
        .toContain('Insert Copied Cells')
      await sheets.keyboard.press('Escape')
      await sheets.waitForTimeout(200)

      await activateCell(sheets, 0, 0)
      await sheets.keyboard.press('Control+x')
      await sheets.waitForTimeout(250)
      await sheets.mouse.click(grid.x + 46 + 180, grid.y + 24 + 60, { button: 'right' })
      await expect
        .poll(() => sheets.evaluate(() => document.body.innerText))
        .toContain('Insert Cut Cells')
      await snap(launched.app, '02-insert-cut-cells-menu.png')
      await sheets.keyboard.press('Escape')
    } finally {
      await closeAndSaveVideo(launched, 'req008-sheets-t2')
    }
  })

  test('Test 3: P1 Suite Chrome & Excel-Parity Dialogs', async () => {
    test.setTimeout(180_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-req008-t3-'))
    const workbookPath = join(scratch, 'dialogs-fixture.xlsx')
    await writeFile(
      workbookPath,
      await buildMinimalXlsx(
        '<row r="1">' +
          '<c r="A1" t="inlineStr"><is><t>Item</t></is></c>' +
          '<c r="B1" t="inlineStr"><is><t>Qty</t></is></c>' +
          '<c r="C1" t="inlineStr"><is><t>Total</t></is></c>' +
          '</row>' +
          '<row r="2">' +
          '<c r="A2" t="inlineStr"><is><t>Apple</t></is></c>' +
          '<c r="B2"><v>5</v></c>' +
          '<c r="C2"><f>B2*2</f><v>10</v></c>' +
          '</row>' +
          '<row r="3">' +
          '<c r="A3" t="inlineStr"><is><t>Banana</t></is></c>' +
          '<c r="C3"><f>B3*2</f><v>0</v></c>' +
          '</row>',
      ),
    )

    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      settings: { lang: 'en' },
      videoDir: 'req008-sheets-t3',
      openFile: workbookPath,
      env: { GENOFFICE_E2E_SILENT: '1', GENOFFICE_DEBUG_HOOKS: '1' },
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForSheetsReady(sheets)

      // 1) Right-click grid cell -> MiniToolbar appears above context menu
      const grid = await getGridCanvasBox(sheets)
      const rightClickX = grid.x + 46 + 120
      const rightClickY = grid.y + 24 + 140
      await sheets.mouse.click(rightClickX, rightClickY, { button: 'right' })
      const miniToolbar = sheets.locator('.gs-mini-toolbar[role="toolbar"]')
      await expect(miniToolbar).toBeVisible()
      const miniBox = await miniToolbar.boundingBox()
      expect(miniBox).not.toBeNull()
      // MiniToolbar should sit above the right-click anchor when space permits
      expect(miniBox!.y + miniBox!.height).toBeLessThanOrEqual(rightClickY + 4)
      await snap(launched.app, '03-mini-toolbar.png')
      await sheets.keyboard.press('Escape')
      await expect(miniToolbar).toBeHidden()

      // 2) Standalone Alt -> KeyTipBadge badges on Ribbon tabs
      await focusGridA1(sheets)
      await sheets.keyboard.down('Alt')
      await sheets.keyboard.up('Alt')
      const keyTipBadges = sheets.locator('.gs-keytip-badge')
      await expect(keyTipBadges.first()).toBeVisible()
      expect(await keyTipBadges.count()).toBeGreaterThanOrEqual(5)
      await snap(launched.app, '03-keytips.png')
      await sheets.keyboard.press('Escape')
      await expect(keyTipBadges).toHaveCount(0)

      // 3) Alt+Q -> CommandSearchBox opens
      await sheets.keyboard.press('Alt+q')
      const cmdSearch = sheets.locator('.gs-cmd-search.is-open')
      await expect(cmdSearch).toBeVisible()
      await expect(sheets.locator('.gs-cmd-search-input')).toBeFocused()
      await expect(sheets.locator('.gs-cmd-search-popover [role="option"]').first()).toBeVisible()
      await sheets.keyboard.press('Escape')
      await expect(cmdSearch).toBeHidden()

      // 4) F6 -> cycles focus across workspace landmark panes
      await focusGridA1(sheets)
      const focusedZones: string[] = []
      for (let i = 0; i < 4; i += 1) {
        await sheets.keyboard.press('F6')
        await sheets.waitForTimeout(150)
        const zone = await sheets.evaluate(() => {
          const el = document.activeElement as HTMLElement | null
          if (!el) return 'none'
          if (el.closest('.excel-header')) return 'ribbon'
          if (el.closest('.status-bar')) return 'status-bar'
          if (el.closest('#univer-container')) return 'grid'
          return el.tagName.toLowerCase()
        })
        focusedZones.push(zone)
      }
      expect(
        new Set(focusedZones).size,
        `F6 should move focus across panes, got: ${focusedZones.join(', ')}`,
      ).toBeGreaterThanOrEqual(2)

      // 5) QAT Undo dropdown (make 2 edits so undo stack populates)
      await focusGridA1(sheets)
      await activateCell(sheets, 4, 0)
      await sheets.keyboard.type('undo1', { delay: 20 })
      await sheets.keyboard.press('Enter')
      await sheets.keyboard.type('undo2', { delay: 20 })
      await sheets.keyboard.press('Enter')
      await sheets.waitForTimeout(300)

      const undoCaret = sheets.locator('.gs-qat .gs-qat-split').first().locator('.gs-qat-caret')
      await expect(undoCaret).toBeVisible()
      await expect(undoCaret).toBeEnabled()
      await undoCaret.click()
      const undoPopover = sheets.locator('.gs-qat-popover[role="listbox"]')
      await expect(undoPopover).toBeVisible()
      expect(await undoPopover.locator('[role="option"]').count()).toBeGreaterThanOrEqual(1)
      await sheets.keyboard.press('Escape')
      await expect(undoPopover).toBeHidden()

      // 6) Ribbon Peek Overlay (Ctrl+F1 collapse + tab click peek)
      await focusGridA1(sheets)
      await sheets.keyboard.press('Control+F1')
      await expect(sheets.locator('.excel-header')).toHaveClass(/ribbon-collapsed/)
      await clickRibbonTab(sheets, 'Insert')
      await expect(sheets.locator('.excel-header')).toHaveClass(/ribbon-peeking/)
      // Restore expanded ribbon
      await sheets.keyboard.press('Control+F1')
      await expect(sheets.locator('.excel-header')).not.toHaveClass(/ribbon-collapsed/)
      await clickRibbonTab(sheets, 'Home')

      // 7) Group Dialog Launchers (↘)
      const launchers = sheets.locator('.ribbon-group-launcher')
      expect(await launchers.count()).toBeGreaterThanOrEqual(3)
      await expect(launchers.first()).toContainText('↘')
      await sheets.locator('[data-group-launcher="appGroupFont"]').click()
      const fcDialog = sheets.locator('.format-cells-dialog[role="dialog"]')
      await expect(fcDialog).toBeVisible()
      await fcDialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(fcDialog).toBeHidden()

      // 8) FormatCellsDialog (Ctrl+1): Number (Special & Custom), Alignment (Center Across Selection & angle dial), Border (clickable SVG + diagonals), Fill (Pattern & Gradient)
      await focusGridA1(sheets)
      await sheets.keyboard.press('Control+1')
      await expect(fcDialog).toBeVisible()

      // Number tab: Special & Custom templates
      await fcDialog.locator('.dialog-tabs button', { hasText: 'Number' }).click()
      await fcDialog.getByRole('option', { name: 'Special' }).click()
      await expect(fcDialog.getByRole('option', { name: 'Zip Code', exact: true })).toBeVisible()
      await expect(fcDialog.getByRole('option', { name: 'Phone Number' })).toBeVisible()
      await fcDialog.getByRole('option', { name: 'Custom' }).click()
      const customTemplates = fcDialog.locator('.fc-custom-template-list [role="option"]')
      expect(await customTemplates.count()).toBeGreaterThanOrEqual(10)

      // Alignment tab: Center Across Selection & angle dial
      await fcDialog.locator('.dialog-tabs button', { hasText: 'Alignment' }).click()
      await expect(fcDialog.locator('.fc-angle-dial[role="slider"]')).toBeVisible()
      // Open Horizontal dropdown to confirm Center Across Selection exists
      const hAlignTrigger = fcDialog.locator('[aria-label="Horizontal"]').first()
      await hAlignTrigger.click()
      await expect(sheets.getByText('Center Across Selection')).toBeVisible()
      await sheets.keyboard.press('Escape')

      // Border tab: clickable SVG diagram + diagonals
      await fcDialog.locator('.dialog-tabs button', { hasText: 'Border' }).click()
      const borderSvg = fcDialog.locator(
        'svg.fc-border-diagram[aria-label="Interactive border preview diagram"]',
      )
      await expect(borderSvg).toBeVisible()
      const diagUpBtn = fcDialog.locator('.fc-border-edge-btn', { hasText: 'Diag /' })
      const diagDownBtn = fcDialog.locator('.fc-border-edge-btn', { hasText: 'Diag \\' })
      await expect(diagUpBtn).toBeVisible()
      await expect(diagDownBtn).toBeVisible()
      await diagUpBtn.click()
      await expect(diagUpBtn).toHaveAttribute('aria-pressed', 'true')
      await diagDownBtn.click()
      await expect(diagDownBtn).toHaveAttribute('aria-pressed', 'true')
      await snap(launched.app, '03-format-cells-border.png')

      // Fill tab: Pattern & 2-Color Gradient
      await fcDialog.locator('.dialog-tabs button', { hasText: 'Fill' }).click()
      await expect(fcDialog.getByRole('button', { name: 'Solid / Pattern' })).toBeVisible()
      await expect(fcDialog.locator('[aria-label="Pattern Style"]').first()).toBeVisible()
      await fcDialog.getByRole('button', { name: '2-Color Gradient' }).click()
      await expect(fcDialog.locator('[aria-label="Shading Style"]').first()).toBeVisible()

      await fcDialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(fcDialog).toBeHidden()

      // 9) CustomSortDialog (Data -> Sort -> Custom Sort...)
      await focusGridA1(sheets)
      await activateRange(sheets, 0, 0, 3, 3)
      await clickRibbonTab(sheets, 'Data')
      const sortBtn = sheets.locator('[data-ribbon-body="Data"] button[aria-label="Sort"]')
      await expect(sortBtn).toBeVisible()
      await sortBtn.click()
      await sheets.getByRole('option', { name: /Custom Sort/i }).click()
      const sortDialog = sheets
        .locator('.custom-sort-dialog[role="dialog"], .sort-dialog[role="dialog"]')
        .first()
      await expect(sortDialog).toBeVisible()

      // Add 3 more levels -> verify 4+ levels
      const addLevelBtn = sortDialog.getByRole('button', { name: /Add Level/i })
      await addLevelBtn.click()
      await addLevelBtn.click()
      await addLevelBtn.click()
      expect(await sortDialog.locator('.cs-level-row').count()).toBeGreaterThanOrEqual(4)

      // Sort On includes Cell Color and Font Color
      const sortOnOptions = await sortDialog
        .locator('select[aria-label="Level 1 sort on"] option')
        .allTextContents()
      expect(sortOnOptions).toContain('Cell Color')
      expect(sortOnOptions).toContain('Font Color')

      // Options include Case sensitive & Sort left to right
      await sortDialog.getByRole('button', { name: /Options/i }).click()
      await expect(sortDialog.getByLabel('Case sensitive')).toBeVisible()
      await expect(sortDialog.getByLabel('Sort left to right')).toBeVisible()
      await snap(launched.app, '03-custom-sort.png')
      await sortDialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(sortDialog).toBeHidden()

      // 10) GoToDialog (Ctrl+G) -> Special... (Blanks / Constants / Formulas / Visible Cells)
      await focusGridA1(sheets)
      await activateRange(sheets, 0, 0, 3, 3)
      await sheets.keyboard.press('Control+g')
      const gotoDialog = sheets.locator('.format-cells-dialog[role="dialog"]')
      await expect(gotoDialog).toBeVisible()
      await gotoDialog.getByRole('button', { name: /Special/i }).click()
      await expect(gotoDialog.getByLabel('Blanks')).toBeVisible()
      await expect(gotoDialog.getByLabel('Constants')).toBeVisible()
      await expect(gotoDialog.getByLabel('Formulas')).toBeVisible()
      await expect(gotoDialog.getByLabel('Visible cells only')).toBeVisible()

      // Test Formulas predicate
      await gotoDialog.getByLabel('Formulas').check()
      await gotoDialog.getByRole('button', { name: 'OK' }).click()
      await expect(gotoDialog).toBeHidden()
      const formulasSel = await getActiveSelection(sheets)
      expect(formulasSel).not.toBeNull()
      expect(formulasSel!.startColumn).toBe(2) // Column C contains the formulas

      // Test Blanks predicate on A1:C3 (B3 is blank)
      await activateRange(sheets, 0, 0, 3, 3)
      await sheets.keyboard.press('Control+g')
      await expect(gotoDialog).toBeVisible()
      await gotoDialog.getByRole('button', { name: /Special/i }).click()
      await gotoDialog.getByLabel('Blanks').check()
      await gotoDialog.getByRole('button', { name: 'OK' }).click()
      await expect(gotoDialog).toBeHidden()
      const blanksSel = await getActiveSelection(sheets)
      expect(blanksSel).toEqual({ startRow: 2, endRow: 2, startColumn: 1, endColumn: 1 }) // B3

      // Test Constants predicate on A1:C3
      await activateRange(sheets, 0, 0, 3, 3)
      await sheets.keyboard.press('Control+g')
      await expect(gotoDialog).toBeVisible()
      await gotoDialog.getByRole('button', { name: /Special/i }).click()
      await gotoDialog.getByLabel('Constants').check()
      await gotoDialog.getByRole('button', { name: 'OK' }).click()
      await expect(gotoDialog).toBeHidden()
      const constSel = await getActiveSelection(sheets)
      expect(constSel).not.toBeNull()

      // Test Visible cells only predicate on A1:C3
      await activateRange(sheets, 0, 0, 3, 3)
      await sheets.keyboard.press('Control+g')
      await expect(gotoDialog).toBeVisible()
      await gotoDialog.getByRole('button', { name: /Special/i }).click()
      await gotoDialog.getByLabel('Visible cells only').check()
      await gotoDialog.getByRole('button', { name: 'OK' }).click()
      await expect(gotoDialog).toBeHidden()

      // 11) FindReplacePanel (Ctrl+F) -> Find by Format toggle
      await focusGridA1(sheets)
      await sheets.keyboard.press('Control+f')
      const frPanel = sheets.locator('.find-replace-panel[role="dialog"]')
      await expect(frPanel).toBeVisible()
      const formatToggle = frPanel.locator('.fr-format-row button.fr-format-btn', {
        hasText: 'Format',
      })
      await expect(formatToggle).toBeVisible()
      await formatToggle.click()
      await expect(frPanel.locator('.fr-format-editor')).toBeVisible()
      await sheets.keyboard.press('Escape')
      await expect(frPanel).toBeHidden()

      // 12) PrintDialog (Ctrl+P / File -> Print): Settings-Left / Preview-Right, Page Order, Custom Margins, Print Title Columns, Center H/V, B&W / Draft
      await focusGridA1(sheets)
      await sheets.keyboard.press('Control+p')
      const printDialog = sheets.locator('.print-dialog[role="dialog"]')
      const openedByKey = await printDialog.isVisible().catch(() => false)
      if (!openedByKey) {
        // Fallback through File -> Print menu (Ctrl+P accelerator lives on Electron menu)
        await sheets.locator('.ribbon-tab-file').click()
        await sheets.locator('.file-menu [role="menuitem"]', { hasText: 'Print' }).click()
      }
      await expect(printDialog).toBeVisible()

      const settingsBox = await printDialog.locator('.print-settings').boundingBox()
      const previewBox = await printDialog.locator('.print-preview').boundingBox()
      expect(settingsBox).not.toBeNull()
      expect(previewBox).not.toBeNull()
      expect(settingsBox!.x).toBeLessThan(previewBox!.x)
      expect(settingsBox!.x + settingsBox!.width).toBeLessThanOrEqual(previewBox!.x + 24)

      // Page order includes Over, then down
      const pageOrderSelect = printDialog.locator('select[aria-label="Page order"]')
      await expect(pageOrderSelect).toBeVisible()
      await pageOrderSelect.selectOption('overThenDown')
      await expect(pageOrderSelect).toHaveValue('overThenDown')

      // Custom numeric margins
      const marginsSelect = printDialog.locator('label', { hasText: /Margins/i }).locator('select')
      await marginsSelect.selectOption('custom')
      await expect(printDialog.locator('input[aria-label="Top (in)"]')).toBeVisible()
      await expect(printDialog.locator('input[aria-label="Bottom (in)"]')).toBeVisible()
      await expect(printDialog.locator('input[aria-label="Left (in)"]')).toBeVisible()
      await expect(printDialog.locator('input[aria-label="Right (in)"]')).toBeVisible()

      // Print Title Columns, Center H/V, Black & White, Draft Quality
      await expect(
        printDialog.locator('input[aria-label="Columns to repeat at left"]'),
      ).toBeVisible()
      await expect(printDialog.getByLabel('Center horizontally')).toBeVisible()
      await expect(printDialog.getByLabel('Center vertically')).toBeVisible()
      await expect(printDialog.getByLabel('Black and white')).toBeVisible()
      await expect(printDialog.getByLabel('Draft quality')).toBeVisible()

      await snap(launched.app, '03-print-dialog.png')
      await printDialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(printDialog).toBeHidden()
    } finally {
      await closeAndSaveVideo(launched, 'req008-sheets-t3')
    }
  })

  test('Test 4: P2 Advanced Calc, Formula Audit, Page Layout Inline Edit, chartEx Waterfall, CF/Chart OOXML Preservation & .xltx', async () => {
    test.setTimeout(240_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-req008-t4-'))

    // Part A: Calc Options, Iterative Calc, Ctrl+Alt+F9, Evaluate Formula, Multi-level Trace Precedents, Page Layout inline edit
    const calcPath = join(scratch, 'calc-audit-layout.xlsx')
    await writeFile(
      calcPath,
      await buildMinimalXlsx(
        '<row r="1">' +
          '<c r="A1"><v>10</v></c>' +
          '<c r="B1"><f>A1+A2</f><v>30</v></c>' +
          '<c r="D1"><f>SUM(A1:A3)*2</f><v>120</v></c>' +
          '<c r="E1"><f>B1*3</f><v>90</v></c>' +
          '</row>' +
          '<row r="2"><c r="A2"><v>20</v></c></row>' +
          '<row r="3"><c r="A3"><v>30</v></c></row>',
      ),
    )

    const launchedCalc = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      settings: { lang: 'en' },
      videoDir: 'req008-sheets-t4-calc',
      openFile: calcPath,
      env: { GENOFFICE_E2E_SILENT: '1', GENOFFICE_DEBUG_HOOKS: '1' },
    })
    try {
      const sheets = await waitForPageWithUrl(launchedCalc.app, '://sheets/')
      await waitForSheetsReady(sheets)

      // Formulas -> Calculation Options -> Automatic except for data tables & Iterative Calculation...
      await clickRibbonTab(sheets, 'Formulas')
      const calcBtn = sheets.locator(
        '[data-ribbon-body="Formulas"] button[aria-label="Calculation Options"]',
      )
      await expect(calcBtn).toBeVisible()
      await calcBtn.click()
      const calcOptions = sheets.locator('[role="listbox"] [role="option"]')
      await expect(calcOptions.first()).toBeVisible()
      const calcOptionTexts = await calcOptions.allTextContents()
      expect(calcOptionTexts.some((txt) => txt.includes('Automatic except for data tables'))).toBe(
        true,
      )
      expect(calcOptionTexts.some((txt) => txt.includes('Iterative Calculation'))).toBe(true)

      await sheets.getByRole('option', { name: /Automatic except for data tables/i }).click()
      await sheets.waitForTimeout(200)
      await calcBtn.click()
      await sheets.getByRole('option', { name: /Iterative Calculation/i }).click()

      const iterDialog = sheets.locator('.iterative-calc-dialog[role="dialog"]')
      await expect(iterDialog).toBeVisible()
      await iterDialog.locator('input[type="checkbox"]').check()
      await iterDialog.locator('input[type="number"]').first().fill('50')
      await iterDialog.getByRole('button', { name: 'OK' }).click()
      await expect(iterDialog).toBeHidden()
      await expect(sheets.locator('.status-msg')).toContainText(/Iterative calculation enabled/i)

      // Ctrl+Alt+F9 full rebuild
      await focusGridA1(sheets)
      await sheets.keyboard.press('Control+Alt+F9')
      await sheets.waitForTimeout(400)
      expect(await getCellValue(sheets, 'D1')).toBe(120)

      // Evaluate Formula on D1 (=SUM(A1:A3)*2): steps SUM(A1:A3) -> 60 -> 120
      await activateCell(sheets, 0, 3) // D1
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('D1')
      await clickRibbonTab(sheets, 'Formulas')
      await sheets
        .locator('[data-ribbon-body="Formulas"] button', { hasText: 'Evaluate Formula' })
        .click()

      const evalDialog = sheets.locator('[data-testid="evaluate-formula-dialog"]')
      await expect(evalDialog).toBeVisible()
      const exprBox = evalDialog.locator('[data-testid="evaluate-formula-expression"]')
      const underline = evalDialog.locator('[data-testid="evaluate-formula-underline"]')
      await expect(underline).toBeVisible()
      await expect(exprBox).toContainText('SUM(A1:A3)')
      await snap(launchedCalc.app, '04-evaluate-formula.png')

      const evalBtn = evalDialog.locator('[data-testid="evaluate-formula-btn-evaluate"]')
      await evalBtn.click()
      await expect(exprBox).toContainText('60')
      // Continue stepping until reduced to 120
      for (let step = 0; step < 4; step += 1) {
        const text = (await exprBox.innerText()).trim()
        if (text === '120' || text === '=120') break
        await evalBtn.click()
        await sheets.waitForTimeout(150)
      }
      await expect(exprBox).toContainText('120')
      await evalDialog.locator('[data-testid="evaluate-formula-btn-close"]').click()
      await expect(evalDialog).toBeHidden()

      // Multi-level Trace Precedents on E1 (=B1*3, where B1=A1+A2)
      await activateCell(sheets, 0, 4) // E1
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('E1')
      const tracePrecBtn = sheets.locator('[data-ribbon-body="Formulas"] button', {
        hasText: 'Trace Precedents',
      })
      await tracePrecBtn.click()
      await expect
        .poll(() => sheets.locator('svg.trace-arrow-layer').count())
        .toBeGreaterThanOrEqual(1)
      const level1Arrows = await sheets.locator('svg.trace-arrow-layer').count()

      // Second click traces precedents of B1 (A1 and A2) -> arrow count increases
      await tracePrecBtn.click()
      await expect
        .poll(() => sheets.locator('svg.trace-arrow-layer').count())
        .toBeGreaterThan(level1Arrows)
      await snap(launchedCalc.app, '04-trace-precedents.png')

      await sheets
        .locator('[data-ribbon-body="Formulas"] button', { hasText: 'Remove Arrows' })
        .click()
      await expect.poll(() => sheets.locator('svg.trace-arrow-layer').count()).toBe(0)

      // Page Layout view: inline cell editing on paper (does NOT exit to Normal view) + inline header/footer edit
      const pageLayoutBtn = sheets.locator('.status-bar .view-btn').nth(1)
      await pageLayoutBtn.click()
      await expect(pageLayoutBtn).toHaveAttribute('aria-checked', 'true')

      const plFrame = sheets.frameLocator('.workbook-area iframe')
      const firstCell = plFrame.locator('[data-rc="0:0"]').first()
      await expect(firstCell).toBeVisible({ timeout: 20_000 })

      // Select then click again (or dblclick) to open inline cell editor right on the paper
      await firstCell.click()
      await sheets.waitForTimeout(200)
      await firstCell.click()
      const inlineCellEditor = plFrame.locator('[data-testid="page-layout-cell-editor"]')
      await expect(inlineCellEditor).toBeVisible()
      // Verify we are STILL in Page Layout view (did NOT exit to Normal view)
      await expect(pageLayoutBtn).toHaveAttribute('aria-checked', 'true')

      await inlineCellEditor.fill('99')
      await inlineCellEditor.press('Enter')
      await expect(inlineCellEditor).toBeHidden()
      await expect(pageLayoutBtn).toHaveAttribute('aria-checked', 'true')

      // Click a header zone slot -> inline header/footer editor opens on paper
      const headerSlot = plFrame
        .locator('.pl-hf-slot[data-hf-zone="header"][data-hf-section="center"]')
        .first()
      await expect(headerSlot).toBeVisible()
      await headerSlot.click()
      const hfEditor = plFrame.locator('[data-testid="page-layout-hf-editor-header-center"]')
      await expect(hfEditor).toBeVisible()
      await hfEditor.fill('Q4 Executive Report')
      await hfEditor.press('Enter')
      await expect(hfEditor).toBeHidden()
      await expect(headerSlot).toContainText('Q4 Executive Report')
      await snap(launchedCalc.app, '04-page-layout-inline.png')
    } finally {
      await closeAndSaveVideo(launchedCalc, 'req008-sheets-t4-calc')
    }

    // Part B: chartEx Waterfall chart rendering + CF (<border>, <numFmt>) & Classic Chart (<c:trendline>, <c:errBars>) preservation on save
    const visualPath = join(scratch, 'chartex-waterfall-cf.xlsx')
    await writeFile(visualPath, await buildChartExAndCfXlsx())

    const launchedVisual = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      settings: { lang: 'en' },
      videoDir: 'req008-sheets-t4-visual',
      openFile: visualPath,
      env: { GENOFFICE_E2E_SILENT: '1', GENOFFICE_DEBUG_HOOKS: '1' },
    })
    try {
      const sheets = await waitForPageWithUrl(launchedVisual.app, '://sheets/')
      await waitForSheetsReady(sheets)

      // Verify Waterfall chartEx SVG renders on canvas
      const waterfallSvg = sheets.locator('svg[data-chart-kind="waterfall"]')
      await expect(waterfallSvg).toBeVisible({ timeout: 20_000 })
      expect(await waterfallSvg.locator('rect').count()).toBeGreaterThanOrEqual(3)
      await snap(launchedVisual.app, '04-chartex-waterfall.png')

      // Modify a cell and also edit the CF rule via Univer Facade so CF serialization runs
      await sheets.evaluate(async () => {
        const sheet = window.__genofficeDebug!.univerAPI.getActiveWorkbook().getActiveSheet()
        await sheet.getRange(1, 1).setValue(110)
        const rules = sheet.getConditionalFormattingRules?.() ?? []
        if (rules.length > 0 && sheet.setConditionalFormattingRule) {
          const first = rules[0]!
          const updated = {
            ...first,
            rule: {
              ...first.rule,
              style: {
                ...((first.rule.style as Record<string, unknown> | undefined) ?? {}),
                bg: { rgb: '#FFE699' },
              },
            },
          }
          sheet.setConditionalFormattingRule(first.cfId, updated)
        }
      })
      await sheets.waitForTimeout(600)

      // Save workbook back to disk
      await launchedVisual.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })

      await expect
        .poll(async () => {
          const bytes = await readFile(visualPath)
          const zip = await JSZip.loadAsync(bytes)
          const sheetXml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
          return sheetXml.includes('<v>110</v>')
        })
        .toBe(true)

      const savedZip = await JSZip.loadAsync(await readFile(visualPath))
      const stylesXml = (await savedZip.file('xl/styles.xml')?.async('string')) ?? ''
      const chart1Xml = (await savedZip.file('xl/charts/chart1.xml')?.async('string')) ?? ''
      const chartEx1Xml = (await savedZip.file('xl/charts/chartEx1.xml')?.async('string')) ?? ''

      expect(stylesXml, 'Saved xl/styles.xml must preserve CF <border>').toContain('<border')
      expect(stylesXml, 'Saved xl/styles.xml must preserve CF <numFmt>').toContain('<numFmt')
      expect(chart1Xml, 'Saved xl/charts/chart1.xml must preserve <c:trendline>').toContain(
        '<c:trendline',
      )
      expect(chart1Xml, 'Saved xl/charts/chart1.xml must preserve <c:errBars>').toContain(
        '<c:errBars',
      )
      expect(chartEx1Xml, 'Saved xl/charts/chartEx1.xml must remain intact').toContain('waterfall')
    } finally {
      await closeAndSaveVideo(launchedVisual, 'req008-sheets-t4-visual')
    }

    // Part C: Scratch .xltx template file opens cleanly in Sheets
    const xltxPath = join(scratch, 'starter-budget.xltx')
    await writeFile(
      xltxPath,
      await buildMinimalXlsx(
        '<row r="1"><c r="A1" t="inlineStr"><is><t>Template Ready</t></is></c></row>',
        { isTemplate: true },
      ),
    )

    const launchedXltx = await launchShell({
      onboardingSeen: true,
      lang: 'en',
      settings: { lang: 'en' },
      videoDir: 'req008-sheets-t4-xltx',
      openFile: xltxPath,
      env: { GENOFFICE_E2E_SILENT: '1', GENOFFICE_DEBUG_HOOKS: '1' },
    })
    try {
      const sheets = await waitForPageWithUrl(launchedXltx.app, '://sheets/')
      const consoleErrors: string[] = []
      sheets.on('pageerror', (err) => consoleErrors.push(String(err)))

      await waitForSheetsReady(sheets)
      await expect.poll(() => getCellValue(sheets, 'A1')).toBe('Template Ready')
      await expect(sheets.locator('.workbook-status')).not.toContainText('Error invoking')
      expect(consoleErrors).toEqual([])
      await snap(launchedXltx.app, '04-xltx-open.png')
    } finally {
      await closeAndSaveVideo(launchedXltx, 'req008-sheets-t4-xltx')
    }
  })
})
