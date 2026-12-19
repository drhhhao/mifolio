import { readdir, readFile, unlink, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, join } from 'node:path'

import JSZip from 'jszip'

export type BuiltinTemplateId =
  'blank' | 'monthly-budget' | 'project-tracker' | 'invoice' | 'kpi-dashboard'

export interface WorkbookTemplateInfo {
  readonly id: string
  readonly name: string
  readonly description: string
  readonly category: 'general' | 'finance' | 'project' | 'business' | 'analytics' | 'custom'
  readonly isBuiltin: boolean
  readonly filePath?: string | undefined
}

export const BUILTIN_TEMPLATES: readonly WorkbookTemplateInfo[] = [
  {
    id: 'blank',
    name: 'Blank Workbook',
    description: 'Empty spreadsheet ready for your data.',
    category: 'general',
    isBuiltin: true,
  },
  {
    id: 'monthly-budget',
    name: 'Monthly Budget',
    description: 'Track monthly income, expenses, budget vs. actual, and variance.',
    category: 'finance',
    isBuiltin: true,
  },
  {
    id: 'project-tracker',
    name: 'Project Tracker',
    description: 'Manage tasks, owners, status, dates, and completion progress.',
    category: 'project',
    isBuiltin: true,
  },
  {
    id: 'invoice',
    name: 'Invoice',
    description: 'Itemized billing invoice with subtotal, tax, and total due.',
    category: 'business',
    isBuiltin: true,
  },
  {
    id: 'kpi-dashboard',
    name: 'KPI Dashboard',
    description: 'Quarterly KPI summary with YTD totals, targets, and attainment.',
    category: 'analytics',
    isBuiltin: true,
  },
]

const SHEET_MAIN_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
const TEMPLATE_MAIN_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml'
const TEMPLATE_MACRO_CONTENT_TYPE = 'application/vnd.ms-excel.template.macroEnabled.main+xml'

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="$#,##0.00"/>
    <numFmt numFmtId="165" formatCode="0.0%"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="14"/><color rgb="FF1F4E78"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDF2F7"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left/><right/><top style="thin"><color rgb="FFD0D7DE"/></top><bottom style="medium"><color rgb="FF1F4E78"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="164" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1"/>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`

const STYLE_PLAIN = 0
const STYLE_HEADER = 1
const STYLE_TITLE = 2
const STYLE_CURRENCY = 3
const STYLE_PERCENT = 4
const STYLE_TOTAL_CURRENCY = 5

interface TemplateCell {
  readonly ref: string
  readonly value?: string | number | undefined
  readonly formula?: string | undefined
  readonly style?: number | undefined
}

interface TemplateSheetSpec {
  readonly name: string
  readonly dimension: string
  readonly cols?: readonly { readonly min: number; readonly max: number; readonly width: number }[]
  readonly rows: readonly { readonly row: number; readonly cells: readonly TemplateCell[] }[]
}

function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;')
}

function serializeTemplateCell(cell: TemplateCell): string {
  const s = cell.style && cell.style !== STYLE_PLAIN ? ` s="${cell.style}"` : ''
  if (cell.formula !== undefined) {
    const f = `<f>${escapeXml(cell.formula.replace(/^=/, ''))}</f>`
    const v =
      typeof cell.value === 'number'
        ? `<v>${cell.value}</v>`
        : typeof cell.value === 'string'
          ? `<v>${escapeXml(cell.value)}</v>`
          : ''
    const t = typeof cell.value === 'string' ? ' t="str"' : ''
    return `<c r="${cell.ref}"${s}${t}>${f}${v}</c>`
  }
  if (typeof cell.value === 'number') {
    return `<c r="${cell.ref}"${s}><v>${cell.value}</v></c>`
  }
  if (typeof cell.value === 'string') {
    return `<c r="${cell.ref}"${s} t="inlineStr"><is><t xml:space="preserve">${escapeXml(cell.value)}</t></is></c>`
  }
  return `<c r="${cell.ref}"${s}/>`
}

function buildWorksheetXml(spec: TemplateSheetSpec): string {
  const colsXml =
    spec.cols && spec.cols.length > 0
      ? `<cols>${spec.cols
          .map(
            (col) =>
              `<col min="${col.min}" max="${col.max}" width="${col.width}" customWidth="1"/>`,
          )
          .join('')}</cols>`
      : ''
  const rowsXml = spec.rows
    .map(
      (entry) => `<row r="${entry.row}">${entry.cells.map(serializeTemplateCell).join('')}</row>`,
    )
    .join('')
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<dimension ref="${spec.dimension}"/>` +
    colsXml +
    `<sheetData>${rowsXml}</sheetData>` +
    '</worksheet>'
  )
}

async function packTemplateXlsx(sheet: TemplateSheetSpec): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${SHEET_MAIN_CONTENT_TYPE}"/>` +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      `<sheets><sheet name="${escapeXml(sheet.name)}" sheetId="1" r:id="rId1"/></sheets>` +
      '<calcPr calcMode="auto" fullCalcOnLoad="1"/>' +
      '</workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>',
  )
  zip.file('xl/styles.xml', STYLES_XML)
  zip.file('xl/worksheets/sheet1.xml', buildWorksheetXml(sheet))
  return zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  })
}

function templateSpecFor(id: BuiltinTemplateId): TemplateSheetSpec {
  switch (id) {
    case 'blank':
      return { name: 'Sheet1', dimension: 'A1', rows: [] }

    case 'monthly-budget':
      return {
        name: 'Monthly Budget',
        dimension: 'A1:E12',
        cols: [
          { min: 1, max: 1, width: 24 },
          { min: 2, max: 5, width: 16 },
        ],
        rows: [
          { row: 1, cells: [{ ref: 'A1', value: 'Monthly Budget', style: STYLE_TITLE }] },
          {
            row: 3,
            cells: [
              { ref: 'A3', value: 'Category', style: STYLE_HEADER },
              { ref: 'B3', value: 'Type', style: STYLE_HEADER },
              { ref: 'C3', value: 'Budget', style: STYLE_HEADER },
              { ref: 'D3', value: 'Actual', style: STYLE_HEADER },
              { ref: 'E3', value: 'Variance', style: STYLE_HEADER },
            ],
          },
          {
            row: 4,
            cells: [
              { ref: 'A4', value: 'Salary & Consulting' },
              { ref: 'B4', value: 'Income' },
              { ref: 'C4', value: 6500, style: STYLE_CURRENCY },
              { ref: 'D4', value: 6500, style: STYLE_CURRENCY },
              { ref: 'E4', formula: 'D4-C4', value: 0, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 5,
            cells: [
              { ref: 'A5', value: 'Housing' },
              { ref: 'B5', value: 'Expense' },
              { ref: 'C5', value: 2100, style: STYLE_CURRENCY },
              { ref: 'D5', value: 2100, style: STYLE_CURRENCY },
              { ref: 'E5', formula: 'C5-D5', value: 0, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 6,
            cells: [
              { ref: 'A6', value: 'Groceries & Dining' },
              { ref: 'B6', value: 'Expense' },
              { ref: 'C6', value: 750, style: STYLE_CURRENCY },
              { ref: 'D6', value: 680, style: STYLE_CURRENCY },
              { ref: 'E6', formula: 'C6-D6', value: 70, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 7,
            cells: [
              { ref: 'A7', value: 'Utilities & Internet' },
              { ref: 'B7', value: 'Expense' },
              { ref: 'C7', value: 280, style: STYLE_CURRENCY },
              { ref: 'D7', value: 295, style: STYLE_CURRENCY },
              { ref: 'E7', formula: 'C7-D7', value: -15, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 8,
            cells: [
              { ref: 'A8', value: 'Transportation' },
              { ref: 'B8', value: 'Expense' },
              { ref: 'C8', value: 320, style: STYLE_CURRENCY },
              { ref: 'D8', value: 290, style: STYLE_CURRENCY },
              { ref: 'E8', formula: 'C8-D8', value: 30, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 9,
            cells: [
              { ref: 'A9', value: 'Savings & Investments' },
              { ref: 'B9', value: 'Expense' },
              { ref: 'C9', value: 1500, style: STYLE_CURRENCY },
              { ref: 'D9', value: 1500, style: STYLE_CURRENCY },
              { ref: 'E9', formula: 'C9-D9', value: 0, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 11,
            cells: [
              { ref: 'A11', value: 'Total Expenses', style: STYLE_HEADER },
              { ref: 'B11', value: '', style: STYLE_HEADER },
              { ref: 'C11', formula: 'SUM(C5:C9)', value: 4950, style: STYLE_TOTAL_CURRENCY },
              { ref: 'D11', formula: 'SUM(D5:D9)', value: 4865, style: STYLE_TOTAL_CURRENCY },
              { ref: 'E11', formula: 'SUM(E5:E9)', value: 85, style: STYLE_TOTAL_CURRENCY },
            ],
          },
          {
            row: 12,
            cells: [
              { ref: 'A12', value: 'Net Remaining', style: STYLE_HEADER },
              { ref: 'B12', value: '', style: STYLE_HEADER },
              { ref: 'C12', formula: 'C4-C11', value: 1550, style: STYLE_TOTAL_CURRENCY },
              { ref: 'D12', formula: 'D4-D11', value: 1635, style: STYLE_TOTAL_CURRENCY },
              { ref: 'E12', formula: 'D12-C12', value: 85, style: STYLE_TOTAL_CURRENCY },
            ],
          },
        ],
      }

    case 'project-tracker':
      return {
        name: 'Project Tracker',
        dimension: 'A1:G10',
        cols: [
          { min: 1, max: 1, width: 10 },
          { min: 2, max: 2, width: 28 },
          { min: 3, max: 4, width: 16 },
          { min: 5, max: 6, width: 14 },
          { min: 7, max: 7, width: 14 },
        ],
        rows: [
          { row: 1, cells: [{ ref: 'A1', value: 'Project Tracker', style: STYLE_TITLE }] },
          {
            row: 3,
            cells: [
              { ref: 'A3', value: 'ID', style: STYLE_HEADER },
              { ref: 'B3', value: 'Task', style: STYLE_HEADER },
              { ref: 'C3', value: 'Owner', style: STYLE_HEADER },
              { ref: 'D3', value: 'Status', style: STYLE_HEADER },
              { ref: 'E3', value: 'Start', style: STYLE_HEADER },
              { ref: 'F3', value: 'Due', style: STYLE_HEADER },
              { ref: 'G3', value: '% Complete', style: STYLE_HEADER },
            ],
          },
          {
            row: 4,
            cells: [
              { ref: 'A4', value: 'T-01' },
              { ref: 'B4', value: 'Requirements & Scope' },
              { ref: 'C4', value: 'Alex' },
              { ref: 'D4', value: 'Done' },
              { ref: 'E4', value: '2026-01-05' },
              { ref: 'F4', value: '2026-01-12' },
              { ref: 'G4', value: 1, style: STYLE_PERCENT },
            ],
          },
          {
            row: 5,
            cells: [
              { ref: 'A5', value: 'T-02' },
              { ref: 'B5', value: 'Design Review' },
              { ref: 'C5', value: 'Maya' },
              { ref: 'D5', value: 'In Progress' },
              { ref: 'E5', value: '2026-01-13' },
              { ref: 'F5', value: '2026-01-22' },
              { ref: 'G5', value: 0.6, style: STYLE_PERCENT },
            ],
          },
          {
            row: 6,
            cells: [
              { ref: 'A6', value: 'T-03' },
              { ref: 'B6', value: 'Core Implementation' },
              { ref: 'C6', value: 'Liam' },
              { ref: 'D6', value: 'In Progress' },
              { ref: 'E6', value: '2026-01-20' },
              { ref: 'F6', value: '2026-02-10' },
              { ref: 'G6', value: 0.35, style: STYLE_PERCENT },
            ],
          },
          {
            row: 7,
            cells: [
              { ref: 'A7', value: 'T-04' },
              { ref: 'B7', value: 'QA & Launch Sign-Off' },
              { ref: 'C7', value: 'Sofia' },
              { ref: 'D7', value: 'Planned' },
              { ref: 'E7', value: '2026-02-11' },
              { ref: 'F7', value: '2026-02-20' },
              { ref: 'G7', value: 0, style: STYLE_PERCENT },
            ],
          },
          {
            row: 9,
            cells: [
              { ref: 'A9', value: 'Completed Tasks', style: STYLE_HEADER },
              { ref: 'B9', formula: 'COUNTIF(D4:D7,"Done")', value: 1 },
              { ref: 'F9', value: 'Avg Progress', style: STYLE_HEADER },
              { ref: 'G9', formula: 'AVERAGE(G4:G7)', value: 0.4875, style: STYLE_PERCENT },
            ],
          },
        ],
      }

    case 'invoice':
      return {
        name: 'Invoice',
        dimension: 'A1:D13',
        cols: [
          { min: 1, max: 1, width: 34 },
          { min: 2, max: 2, width: 12 },
          { min: 3, max: 4, width: 16 },
        ],
        rows: [
          { row: 1, cells: [{ ref: 'A1', value: 'INVOICE', style: STYLE_TITLE }] },
          {
            row: 2,
            cells: [
              { ref: 'A2', value: 'Bill To: Acme Corporation' },
              { ref: 'C2', value: 'Invoice #:' },
              { ref: 'D2', value: 'INV-1001' },
            ],
          },
          {
            row: 3,
            cells: [
              { ref: 'A3', value: 'Date: 2026-01-15' },
              { ref: 'C3', value: 'Terms:' },
              { ref: 'D3', value: 'Net 30' },
            ],
          },
          {
            row: 5,
            cells: [
              { ref: 'A5', value: 'Description', style: STYLE_HEADER },
              { ref: 'B5', value: 'Qty', style: STYLE_HEADER },
              { ref: 'C5', value: 'Unit Price', style: STYLE_HEADER },
              { ref: 'D5', value: 'Line Total', style: STYLE_HEADER },
            ],
          },
          {
            row: 6,
            cells: [
              { ref: 'A6', value: 'Advisory Services' },
              { ref: 'B6', value: 10 },
              { ref: 'C6', value: 150, style: STYLE_CURRENCY },
              { ref: 'D6', formula: 'B6*C6', value: 1500, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 7,
            cells: [
              { ref: 'A7', value: 'Platform Setup & Integration' },
              { ref: 'B7', value: 1 },
              { ref: 'C7', value: 800, style: STYLE_CURRENCY },
              { ref: 'D7', formula: 'B7*C7', value: 800, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 8,
            cells: [
              { ref: 'A8', value: 'Training Workshop' },
              { ref: 'B8', value: 2 },
              { ref: 'C8', value: 350, style: STYLE_CURRENCY },
              { ref: 'D8', formula: 'B8*C8', value: 700, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 10,
            cells: [
              { ref: 'C10', value: 'Subtotal' },
              { ref: 'D10', formula: 'SUM(D6:D8)', value: 3000, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 11,
            cells: [
              { ref: 'C11', value: 'Tax (10%)' },
              { ref: 'D11', formula: 'D10*0.1', value: 300, style: STYLE_CURRENCY },
            ],
          },
          {
            row: 12,
            cells: [
              { ref: 'C12', value: 'Total Due', style: STYLE_HEADER },
              { ref: 'D12', formula: 'D10+D11', value: 3300, style: STYLE_TOTAL_CURRENCY },
            ],
          },
        ],
      }

    case 'kpi-dashboard':
      return {
        name: 'KPI Dashboard',
        dimension: 'A1:H10',
        cols: [
          { min: 1, max: 1, width: 26 },
          { min: 2, max: 8, width: 14 },
        ],
        rows: [
          { row: 1, cells: [{ ref: 'A1', value: 'Executive KPI Dashboard', style: STYLE_TITLE }] },
          {
            row: 3,
            cells: [
              { ref: 'A3', value: 'Metric', style: STYLE_HEADER },
              { ref: 'B3', value: 'Q1', style: STYLE_HEADER },
              { ref: 'C3', value: 'Q2', style: STYLE_HEADER },
              { ref: 'D3', value: 'Q3', style: STYLE_HEADER },
              { ref: 'E3', value: 'Q4', style: STYLE_HEADER },
              { ref: 'F3', value: 'YTD Total', style: STYLE_HEADER },
              { ref: 'G3', value: 'Target', style: STYLE_HEADER },
              { ref: 'H3', value: 'Attainment', style: STYLE_HEADER },
            ],
          },
          {
            row: 4,
            cells: [
              { ref: 'A4', value: 'Revenue ($)' },
              { ref: 'B4', value: 240000, style: STYLE_CURRENCY },
              { ref: 'C4', value: 275000, style: STYLE_CURRENCY },
              { ref: 'D4', value: 310000, style: STYLE_CURRENCY },
              { ref: 'E4', value: 345000, style: STYLE_CURRENCY },
              { ref: 'F4', formula: 'SUM(B4:E4)', value: 1170000, style: STYLE_CURRENCY },
              { ref: 'G4', value: 1200000, style: STYLE_CURRENCY },
              { ref: 'H4', formula: 'F4/G4', value: 0.975, style: STYLE_PERCENT },
            ],
          },
          {
            row: 5,
            cells: [
              { ref: 'A5', value: 'New Customers' },
              { ref: 'B5', value: 42 },
              { ref: 'C5', value: 55 },
              { ref: 'D5', value: 61 },
              { ref: 'E5', value: 74 },
              { ref: 'F5', formula: 'SUM(B5:E5)', value: 232 },
              { ref: 'G5', value: 220 },
              { ref: 'H5', formula: 'F5/G5', value: 232 / 220, style: STYLE_PERCENT },
            ],
          },
          {
            row: 6,
            cells: [
              { ref: 'A6', value: 'Gross Margin ($)' },
              { ref: 'B6', value: 168000, style: STYLE_CURRENCY },
              { ref: 'C6', value: 195000, style: STYLE_CURRENCY },
              { ref: 'D6', value: 223000, style: STYLE_CURRENCY },
              { ref: 'E6', value: 251000, style: STYLE_CURRENCY },
              { ref: 'F6', formula: 'SUM(B6:E6)', value: 837000, style: STYLE_CURRENCY },
              { ref: 'G6', value: 840000, style: STYLE_CURRENCY },
              { ref: 'H6', formula: 'F6/G6', value: 837000 / 840000, style: STYLE_PERCENT },
            ],
          },
          {
            row: 8,
            cells: [
              { ref: 'A8', value: 'Average Attainment', style: STYLE_HEADER },
              { ref: 'H8', formula: 'AVERAGE(H4:H6)', value: 1.0086, style: STYLE_PERCENT },
            ],
          },
        ],
      }
  }
}

export function isBuiltinTemplateId(id: string): id is BuiltinTemplateId {
  return BUILTIN_TEMPLATES.some((template) => template.id === id)
}

export async function buildBuiltinTemplateXlsx(templateId: string): Promise<Buffer> {
  if (!isBuiltinTemplateId(templateId)) {
    throw new Error(`Unknown built-in spreadsheet template: ${templateId}`)
  }
  return packTemplateXlsx(templateSpecFor(templateId))
}

/// Converts a standard `.xlsx` package buffer into an OOXML Excel template
/// (`.xltx`) by rewriting the workbook part's `[Content_Types].xml` override.
export async function convertXlsxBufferToXltx(xlsxBytes: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(xlsxBytes)
  const contentTypesEntry = zip.file('[Content_Types].xml')
  if (!contentTypesEntry) {
    throw new Error('Workbook archive is missing [Content_Types].xml.')
  }
  const xml = await contentTypesEntry.async('string')
  const updated = xml.replace(SHEET_MAIN_CONTENT_TYPE, TEMPLATE_MAIN_CONTENT_TYPE)
  zip.file('[Content_Types].xml', updated, { createFolders: false })
  return zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  })
}

/// Converts an OOXML Excel template (`.xltx`/`.xltm`) buffer into a regular
/// `.xlsx` package buffer by rewriting the workbook part's content type.
export async function convertXltxBufferToXlsx(xltxBytes: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(xltxBytes)
  const contentTypesEntry = zip.file('[Content_Types].xml')
  if (!contentTypesEntry) {
    throw new Error('Template archive is missing [Content_Types].xml.')
  }
  const xml = await contentTypesEntry.async('string')
  const updated = xml
    .replace(TEMPLATE_MAIN_CONTENT_TYPE, SHEET_MAIN_CONTENT_TYPE)
    .replace(TEMPLATE_MACRO_CONTENT_TYPE, SHEET_MAIN_CONTENT_TYPE)
  zip.file('[Content_Types].xml', updated, { createFolders: false })
  return zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  })
}

/// Lists the 5 built-in starter templates followed by any user `.xltx`/`.xltm`
/// templates stored in `userTemplatesDir`.
export async function listWorkbookTemplates(
  userTemplatesDir: string,
): Promise<readonly WorkbookTemplateInfo[]> {
  const custom: WorkbookTemplateInfo[] = []
  try {
    const names = await readdir(userTemplatesDir)
    for (const name of names.sort()) {
      if (name.startsWith('.') || name.startsWith('~$')) continue
      const ext = extname(name).toLowerCase()
      if (ext !== '.xltx' && ext !== '.xltm') continue
      const stem = basename(name, ext)
      custom.push({
        id: `user:${name}`,
        name: stem,
        description: `Custom template (${ext.slice(1)})`,
        category: 'custom',
        isBuiltin: false,
        filePath: join(userTemplatesDir, name),
      })
    }
  } catch {
    // Missing or unreadable user template directory simply yields built-ins.
  }
  return [...BUILTIN_TEMPLATES, ...custom]
}

// ── MS Office `~$` owner lockfile helpers ────────────────────────────────────

const LOCKABLE_EXTS = new Set(['.xlsx', '.xlsm', '.xlsb', '.xls'])

export interface OfficeLockStatus {
  readonly locked: boolean
  readonly lockPath: string | null
  readonly owner: string | null
}

export interface AcquireOfficeLockResult {
  readonly lockPath: string | null
  readonly externallyLocked: boolean
  readonly externalOwner: string | null
}

/// Computes the sibling MS Office owner lockfile path (`~$<basename>`) for a
/// workbook path, or null when the file should not use a lockfile.
export function officeLockfilePath(workbookPath: string): string | null {
  const name = basename(workbookPath)
  if (!name || name.startsWith('~$') || name.startsWith('.')) return null
  const ext = extname(name).toLowerCase()
  if (!LOCKABLE_EXTS.has(ext)) return null
  return join(dirname(workbookPath), `~$${name}`)
}

/// Decodes the owner display name stored inside a Microsoft Office `~$` owner
/// file (byte 0 = length-prefixed ASCII name, with UTF-8 fallback).
export function parseOfficeLockOwner(bytes: Buffer): string | null {
  if (bytes.length === 0) return null
  const firstLen = bytes[0] ?? 0
  if (firstLen > 0 && firstLen < 54 && 1 + firstLen <= bytes.length) {
    const candidate = bytes
      .subarray(1, 1 + firstLen)
      .toString('utf8')
      .replace(/\0+/g, '')
      .trim()
    if (candidate.length > 0 && /^[\x20-\x7e\u00a0-\uffff]+$/.test(candidate)) {
      return candidate
    }
  }
  const fallback = bytes.toString('utf8').replace(/\0+/g, '').trim()
  return fallback.length > 0 ? fallback.slice(0, 64) : null
}

function encodeOfficeLockRecord(ownerName: string): Buffer {
  const clean = (ownerName.trim() || 'GenOffice').slice(0, 52)
  const ascii = Buffer.from(clean, 'utf8')
  const len = Math.min(ascii.length, 52)
  const record = Buffer.alloc(165, 0)
  record[0] = len
  ascii.copy(record, 1, 0, len)
  // Standard Office owner record also stores a UTF-16LE copy starting at offset 55.
  const utf16 = Buffer.from(clean, 'utf16le')
  const chars = Math.min(clean.length, 52)
  record.writeUInt16LE(chars, 53)
  utf16.copy(record, 55, 0, Math.min(utf16.length, 104))
  return record
}

/// Checks whether a sibling MS Office `~$` lockfile currently exists on disk.
export async function checkOfficeLockfile(workbookPath: string): Promise<OfficeLockStatus> {
  const lockPath = officeLockfilePath(workbookPath)
  if (!lockPath) return { locked: false, lockPath: null, owner: null }
  try {
    const bytes = await readFile(lockPath)
    return {
      locked: true,
      lockPath,
      owner: parseOfficeLockOwner(bytes),
    }
  } catch {
    return { locked: false, lockPath, owner: null }
  }
}

/// Acquires an exclusive MS Office-compatible `~$` owner lockfile beside
/// `workbookPath`. If an external lockfile already exists, leaves it intact
/// and reports `externallyLocked: true` with the detected owner name.
/// Best-effort on read-only or network directories.
export async function acquireOfficeLockfile(
  workbookPath: string,
  ownerName: string,
): Promise<AcquireOfficeLockResult> {
  const lockPath = officeLockfilePath(workbookPath)
  if (!lockPath) {
    return { lockPath: null, externallyLocked: false, externalOwner: null }
  }
  const existing = await checkOfficeLockfile(workbookPath)
  if (existing.locked) {
    return {
      lockPath: null,
      externallyLocked: true,
      externalOwner: existing.owner,
    }
  }
  try {
    await writeFile(lockPath, encodeOfficeLockRecord(ownerName), { flag: 'wx' })
    return { lockPath, externallyLocked: false, externalOwner: null }
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code
    if (code === 'EEXIST') {
      const raced = await checkOfficeLockfile(workbookPath)
      return {
        lockPath: null,
        externallyLocked: raced.locked,
        externalOwner: raced.owner,
      }
    }
    // Read-only directory or permission-restricted mount: proceed without lockfile.
    return { lockPath: null, externallyLocked: false, externalOwner: null }
  }
}

/// Releases an app-owned `~$` lockfile created during workbook open.
export async function releaseOfficeLockfile(lockPath: string | null | undefined): Promise<void> {
  if (!lockPath) return
  await unlink(lockPath).catch(() => undefined)
}
