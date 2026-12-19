import { createHash } from 'node:crypto'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import {
  applyCalcPrOptions,
  applyCellEditsToXlsx,
  buildCseArrayPatch,
  readBasicWorkbook,
  readWorkbookCalcOptions,
  type StreamPatchProgram,
} from '../src/gateway/xlsx-gateway'
import {
  saveWorkbookViaSidecar,
  type ArchiveClient,
  type ArchiveEntry,
} from '../src/gateway/xlsx-package-io'

async function makeTwoSheetXlsx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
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
      '<sheets>' +
      '<sheet name="BigSheet" sheetId="1" r:id="rId1"/>' +
      '<sheet name="Untouched" sheetId="2" r:id="rId2"/>' +
      '</sheets>' +
      '</workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
      '</Relationships>',
  )
  const fillerRows = Array.from(
    { length: 40 },
    (_, i) =>
      `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c><c r="B${i + 1}"><v>${(i + 1) * 10}</v></c></row>`,
  ).join('')
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B40"/><sheetData>${fillerRows}</sheetData></worksheet>`,
  )
  zip.file(
    'xl/worksheets/sheet2.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1"/><sheetData><row r="1"><c r="A1"><v>777</v></c></row></sheetData></worksheet>',
  )
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

function fakeCrc(bytes: Buffer): number {
  return createHash('sha256').update(bytes).digest().readUInt32BE(0)
}

async function manifestForBuffer(buf: Buffer): Promise<ArchiveEntry[]> {
  const zip = await JSZip.loadAsync(buf)
  const entries: ArchiveEntry[] = []
  for (const [name, file] of Object.entries(zip.files)) {
    if (file.dir) continue
    const data = await file.async('nodebuffer')
    entries.push({
      name,
      crc32: fakeCrc(data),
      compressedSize: data.length,
      uncompressedSize: data.length,
    })
  }
  return entries.sort((a, b) => a.name.localeCompare(b.name))
}

function applyStreamProgramInTest(xml: string, program: StreamPatchProgram): string {
  // Validate Rust stream_patch.rs ordering invariants strictly.
  let lastRow = 0
  for (const row of program.rows) {
    expect(row.row).toBeGreaterThan(lastRow)
    lastRow = row.row
    expect(row.cells.length).toBeGreaterThan(0)
    let lastCol = 0
    for (const cell of row.cells) {
      expect(cell.col).toBeGreaterThan(lastCol)
      lastCol = cell.col
      expect(cell.xml.length).toBeGreaterThan(0)
    }
  }
  let out = xml
  for (const row of program.rows) {
    const rowRe = new RegExp(`(<row\\b[^>]*\\br="${row.row}"[^>]*>)([\\s\\S]*?)(</row>)`)
    if (rowRe.test(out)) {
      out = out.replace(rowRe, (_m, open: string, body: string, close: string) => {
        let nextBody = body
        for (const cell of row.cells) {
          const addrMatch = /\br="([^"]+)"/.exec(cell.xml)
          const addr = addrMatch?.[1] ?? ''
          const cellRe = new RegExp(`<c\\b[^>]*\\br="${addr}"[^>]*(?:/>|>[\\s\\S]*?</c>)`)
          nextBody = cellRe.test(nextBody)
            ? nextBody.replace(cellRe, () => cell.xml)
            : `${nextBody}${cell.xml}`
        }
        return `${open}${nextBody}${close}`
      })
    } else {
      const cellsXml = row.cells.map((c) => c.xml).join('')
      out = out.replace('</sheetData>', `<row r="${row.row}">${cellsXml}</row></sheetData>`)
    }
  }
  return out
}

describe('P2-03a stream_patches routing for oversized worksheets', () => {
  it('routes pure cell edits on an oversized worksheet through streamPatches without reading it into memory', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-stream-patch-'))
    try {
      const sourcePath = join(dir, 'big.xlsx')
      const targetPath = join(dir, 'saved.xlsx')
      const sourceBuf = await makeTwoSheetXlsx()
      writeFileSync(sourcePath, sourceBuf)

      const readRequested: string[] = []
      const capturedPrograms: { name: string; program: StreamPatchProgram }[] = []

      const client: ArchiveClient = {
        archiveManifest: async (path) => ({
          entries: await manifestForBuffer(readFileSync(path)),
        }),
        readEntries: async ({ path, entries, outputDir }) => {
          readRequested.push(...entries)
          const zip = await JSZip.loadAsync(readFileSync(path))
          return {
            entries: await Promise.all(
              entries.map(async (name, i) => {
                const content = await zip.file(name)!.async('nodebuffer')
                const out = join(outputDir, `entry-${i}.bin`)
                writeFileSync(out, content)
                return { name, path: out }
              }),
            ),
          }
        },
        scanEntries: async () => ({ matches: [] }),
        saveArchive: async ({
          sourcePath: src,
          targetPath: dst,
          replacements,
          removals,
          additions,
          streamPatches,
        }) => {
          const beforeBuf = readFileSync(src)
          const beforeEntries = await manifestForBuffer(beforeBuf)
          const zip = await JSZip.loadAsync(beforeBuf)
          for (const rem of removals) zip.remove(rem)
          for (const rep of replacements) {
            zip.file(rep.name, readFileSync(rep.contentPath), { createFolders: false })
          }
          for (const add of additions) {
            zip.file(add.name, readFileSync(add.contentPath), { createFolders: false })
          }
          for (const sp of streamPatches ?? []) {
            const program = JSON.parse(readFileSync(sp.patchPath, 'utf8')) as StreamPatchProgram
            capturedPrograms.push({ name: sp.name, program })
            const existing = await zip.file(sp.name)!.async('string')
            zip.file(sp.name, applyStreamProgramInTest(existing, program), {
              createFolders: false,
            })
          }
          const outBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
          writeFileSync(dst, outBuf)
          return {
            beforeEntries,
            afterEntries: await manifestForBuffer(outBuf),
          }
        },
      }

      // Sheet1 is ~2KB uncompressed; set threshold to 500 bytes to force stream_patches.
      const result = await saveWorkbookViaSidecar({
        client,
        sourcePath,
        targetPath,
        maxPatchEntryBytes: 500,
        edits: [
          {
            sheetName: 'BigSheet',
            row: 0,
            column: 1,
            writeValue: true,
            cell: { value: 999 },
          },
          {
            sheetName: 'BigSheet',
            row: 45,
            column: 0,
            writeValue: true,
            cell: { value: null, formula: '=SUM(A1:A5)' },
          },
          {
            sheetName: 'BigSheet',
            row: 1,
            column: 0,
            writeValue: true,
            cell: { value: null },
          },
        ],
      })

      expect(readRequested).not.toContain('xl/worksheets/sheet1.xml')
      expect(result.touchedEntries).toContain('xl/worksheets/sheet1.xml')
      expect(capturedPrograms).toHaveLength(1)
      expect(capturedPrograms[0]!.name).toBe('xl/worksheets/sheet1.xml')
      expect(capturedPrograms[0]!.program.rows.map((r) => r.row)).toEqual([1, 2, 46])
      expect(capturedPrograms[0]!.program.rows[1]!.cells[0]!.xml).toBe('<c r="A2"/>')

      const reopened = await readBasicWorkbook(readFileSync(targetPath))
      const bigSheet = reopened.snapshot.sheets.find((s) => s.name === 'BigSheet')!
      expect(bigSheet.cells.B1?.value).toBe(999)
      expect(bigSheet.cells.A46?.formula).toBe('=SUM(A1:A5)')
      expect(bigSheet.cells.A2?.value ?? null).toBeNull()
      const untouched = reopened.snapshot.sheets.find((s) => s.name === 'Untouched')!
      expect(untouched.cells.A1?.value).toBe(777)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('fails closed for non-streamable structural ops on an oversized worksheet', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-stream-reject-'))
    try {
      const sourcePath = join(dir, 'big.xlsx')
      const targetPath = join(dir, 'saved.xlsx')
      writeFileSync(sourcePath, await makeTwoSheetXlsx())

      const client: ArchiveClient = {
        archiveManifest: async (path) => ({
          entries: await manifestForBuffer(readFileSync(path)),
        }),
        readEntries: async ({ path, entries, outputDir }) => {
          const zip = await JSZip.loadAsync(readFileSync(path))
          return {
            entries: await Promise.all(
              entries.map(async (name, i) => {
                const out = join(outputDir, `entry-${i}.bin`)
                writeFileSync(out, await zip.file(name)!.async('nodebuffer'))
                return { name, path: out }
              }),
            ),
          }
        },
        scanEntries: async () => ({ matches: [] }),
        saveArchive: async () => {
          throw new Error('should not be called')
        },
      }

      await expect(
        saveWorkbookViaSidecar({
          client,
          sourcePath,
          targetPath,
          maxPatchEntryBytes: 500,
          edits: [],
          structuralOps: [
            { sheetName: 'BigSheet', ops: [{ kind: 'insert-rows', index: 0, count: 1 }] },
          ],
        }),
      ).rejects.toThrow(/too large to edit/i)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})

describe('P2-03c <calcPr> persistence and CSE array helper', () => {
  it('reads and writes calcMode and iterative calculation attributes cleanly', async () => {
    const source = await makeTwoSheetXlsx()
    const saved = await applyCellEditsToXlsx(
      source,
      [],
      [],
      [],
      undefined,
      [],
      [],
      [],
      [],
      [],
      null,
      [],
      [],
      [],
      null,
      {
        calcMode: 'autoNoTable',
        iterate: true,
        iterateCount: 250,
        iterateDelta: 0.0005,
      },
    )

    const zip = await JSZip.loadAsync(saved.buffer)
    const wbXml = await zip.file('xl/workbook.xml')!.async('string')
    expect(wbXml).toContain('calcMode="autoNoTable"')
    expect(wbXml).toContain('iterate="1"')
    expect(wbXml).toContain('iterateCount="250"')
    expect(wbXml).toContain('iterateDelta="0.0005"')
    expect(wbXml).toContain('fullCalcOnLoad="1"')

    const parsed = readWorkbookCalcOptions(wbXml)
    expect(parsed).toEqual({
      calcMode: 'autoNoTable',
      iterate: true,
      iterateCount: 250,
      iterateDelta: 0.0005,
      fullCalcOnLoad: true,
    })

    // Disabling iteration removes iterate* attributes while updating calcMode.
    const disabledXml = applyCalcPrOptions(wbXml, { calcMode: 'manual', iterate: false })
    expect(disabledXml).toContain('calcMode="manual"')
    expect(disabledXml).not.toContain('iterate=')
    expect(disabledXml).not.toContain('iterateCount=')
    expect(disabledXml).not.toContain('iterateDelta=')
    expect(readWorkbookCalcOptions(disabledXml)).toEqual({
      calcMode: 'manual',
      iterate: false,
      iterateCount: 100,
      iterateDelta: 0.001,
      fullCalcOnLoad: true,
    })
  })

  it('buildCseArrayPatch emits t="array" ref="A1:B5" and clears follower cells', async () => {
    const patch = buildCseArrayPatch({
      sheetName: 'BigSheet',
      startRow: 0,
      startColumn: 0,
      endRow: 4,
      endColumn: 1,
      formula: '=A1:B5*2',
    })
    expect(patch.ref).toBe('A1:B5')
    expect(patch.anchorXml).toBe('<c r="A1"><f t="array" ref="A1:B5">A1:B5*2</f></c>')
    expect(patch.edits).toHaveLength(10)
    expect(patch.edits[0]?.arrayRef).toBe('A1:B5')

    const source = await makeTwoSheetXlsx()
    const saved = await applyCellEditsToXlsx(source, patch.edits)
    const zip = await JSZip.loadAsync(saved.buffer)
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(sheetXml).toContain('<f t="array" ref="A1:B5">A1:B5*2</f>')
  })
})
