import { describe, expect, it } from 'vitest'

import type { MutablePackage } from '../src/gateway/xlsx-drawing-add'
import {
  applyTimelineState,
  parseTimelineState,
  TIMELINE_CACHE_CONTENT_TYPE,
  TIMELINE_CACHE_REL_TYPE,
  TIMELINE_CONTENT_TYPE,
  TIMELINE_REL_TYPE,
  WORKBOOK_TIMELINE_CACHE_REFS_URI,
  WORKSHEET_TIMELINE_REFS_URI,
} from '../src/gateway/xlsx-slicer'

const WORKSHEET = `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
</worksheet>`

const WORKBOOK = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sales" sheetId="1" r:id="rId1"/></sheets>
  <pivotCaches><pivotCache cacheId="5" r:id="rId2"/></pivotCaches>
  <calcPr fullCalcOnLoad="1"/>
</workbook>`

const WORKBOOK_RELS = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>
</Relationships>`

const PIVOT_TABLE = `<?xml version="1.0" encoding="UTF-8"?>
<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="SalesPivot" cacheId="5"/>`

const PIVOT_CACHE = `<?xml version="1.0" encoding="UTF-8"?>
<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
  <cacheSource type="worksheet"><worksheetSource ref="A1:C10" sheet="Sales"/></cacheSource>
  <cacheFields count="1"><cacheField name="OrderDate" numFmtId="14"><sharedItems count="2"><d v="2025-01-15T00:00:00"/><d v="2025-06-20T00:00:00"/></sharedItems></cacheField></cacheFields>
</pivotCacheDefinition>`

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>`

function createFixture(): { pkg: MutablePackage; files: Map<string, string> } {
  const files = new Map<string, string>(
    Object.entries({
      '[Content_Types].xml': CONTENT_TYPES,
      'xl/workbook.xml': WORKBOOK,
      'xl/_rels/workbook.xml.rels': WORKBOOK_RELS,
      'xl/worksheets/sheet1.xml': WORKSHEET,
      'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="pRel1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>
</Relationships>`,
      'xl/pivotTables/pivotTable1.xml': PIVOT_TABLE,
      'xl/pivotCache/pivotCacheDefinition1.xml': PIVOT_CACHE,
    }),
  )
  const pkg: MutablePackage = {
    paths: async () => [...files.keys()],
    has: async (path) => files.has(path),
    readText: async (path) => {
      const value = files.get(path)
      if (value === undefined) throw new Error(`Missing part: ${path}`)
      return value
    },
    write: (path, content) => {
      files.set(path, typeof content === 'string' ? content : Buffer.from(content).toString('utf8'))
    },
    add: (path, content) => {
      files.set(path, typeof content === 'string' ? content : Buffer.from(content).toString('utf8'))
    },
    addBinary: (path, bytes) => {
      files.set(path, Buffer.from(bytes).toString('utf8'))
    },
    remove: (path) => {
      files.delete(path)
    },
  }
  return { pkg, files }
}

describe('x15 Pivot Timeline OOXML round-trip', () => {
  it('writes timeline parts, extLst, rels, definedName, content types, and drawing frame and reads them back', async () => {
    const { pkg, files } = createFixture()
    const touched = new Set<string>()
    const nextWorkbook = await applyTimelineState(
      pkg,
      {
        timelines: [
          {
            worksheetPath: 'xl/worksheets/sheet1.xml',
            pivotPath: 'xl/pivotTables/pivotTable1.xml',
            sourceName: 'OrderDate',
            caption: 'Order Date',
            level: 2,
            selectionStartDate: '2025-01-01',
            selectionEndDate: '2025-03-31',
            startDate: '2025-01-01',
            endDate: '2025-12-31',
          },
        ],
        removals: [],
      },
      WORKBOOK,
      touched,
    )
    pkg.write('xl/workbook.xml', nextWorkbook)

    expect(files.has('xl/timelines/timeline1.xml')).toBe(true)
    expect(files.has('xl/timelineCaches/timelineCache1.xml')).toBe(true)
    expect(nextWorkbook).toContain(WORKBOOK_TIMELINE_CACHE_REFS_URI)
    expect(nextWorkbook).toContain('<x15:timelineCacheRefs>')
    expect(nextWorkbook).toContain('NativeTimeline_OrderDate')
    expect(files.get('xl/worksheets/sheet1.xml')).toContain(WORKSHEET_TIMELINE_REFS_URI)
    expect(files.get('xl/worksheets/sheet1.xml')).toContain('<x15:timelineRefs>')
    expect(files.get('xl/worksheets/_rels/sheet1.xml.rels')).toContain(TIMELINE_REL_TYPE)
    expect(files.get('xl/_rels/workbook.xml.rels')).toContain(TIMELINE_CACHE_REL_TYPE)
    expect(files.get('[Content_Types].xml')).toContain(TIMELINE_CONTENT_TYPE)
    expect(files.get('[Content_Types].xml')).toContain(TIMELINE_CACHE_CONTENT_TYPE)
    expect(files.get('xl/drawings/drawing1.xml')).toContain('<tle:timeslicer')

    const parsed = await parseTimelineState(pkg)
    expect(parsed).toHaveLength(1)
    expect(parsed[0]).toMatchObject({
      sheetId: 'sheet-1',
      worksheetPath: 'xl/worksheets/sheet1.xml',
      partPath: 'xl/timelines/timeline1.xml',
      cachePath: 'xl/timelineCaches/timelineCache1.xml',
      sourceName: 'OrderDate',
      caption: 'Order Date',
      pivotCacheDefinitionPath: 'xl/pivotCache/pivotCacheDefinition1.xml',
      level: 2,
      selectionStartDate: '2025-01-01',
      selectionEndDate: '2025-03-31',
      startDate: '2025-01-01',
      endDate: '2025-12-31',
    })

    // Update selection in-place and re-read.
    const updatedWorkbook = await applyTimelineState(
      pkg,
      {
        timelines: [
          {
            worksheetPath: 'xl/worksheets/sheet1.xml',
            pivotPath: 'xl/pivotTables/pivotTable1.xml',
            sourceName: 'OrderDate',
            caption: 'Order Date',
            name: parsed[0]!.name,
            partPath: parsed[0]!.partPath,
            cachePath: parsed[0]!.cachePath,
            cacheName: parsed[0]!.cacheName,
            level: 1,
            selectionStartDate: '2025-04-01',
            selectionEndDate: '2025-06-30',
            startDate: '2025-01-01',
            endDate: '2025-12-31',
          },
        ],
        removals: [],
      },
      nextWorkbook,
      touched,
    )
    pkg.write('xl/workbook.xml', updatedWorkbook)
    const afterUpdate = await parseTimelineState(pkg)
    expect(afterUpdate).toHaveLength(1)
    expect(afterUpdate[0]!.level).toBe(1)
    expect(afterUpdate[0]!.selectionStartDate).toBe('2025-04-01')
    expect(afterUpdate[0]!.selectionEndDate).toBe('2025-06-30')

    // Remove timeline and verify full cleanup.
    const cleanedWorkbook = await applyTimelineState(
      pkg,
      {
        timelines: [],
        removals: [
          {
            partPath: afterUpdate[0]!.partPath,
            cachePath: afterUpdate[0]!.cachePath,
          },
        ],
      },
      updatedWorkbook,
      touched,
    )
    pkg.write('xl/workbook.xml', cleanedWorkbook)
    expect(await parseTimelineState(pkg)).toEqual([])
    expect(files.has('xl/timelines/timeline1.xml')).toBe(false)
    expect(files.has('xl/timelineCaches/timelineCache1.xml')).toBe(false)
    expect(cleanedWorkbook).not.toContain('x15:timelineCacheRefs')
    expect(cleanedWorkbook).not.toContain('NativeTimeline_OrderDate')
    expect(files.get('xl/worksheets/sheet1.xml')).not.toContain('x15:timelineRefs')
  })
})
