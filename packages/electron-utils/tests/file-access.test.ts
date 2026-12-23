import { spawn, type ChildProcess } from 'node:child_process'
import { chmodSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { LANGS } from '../../i18n/src/index'
import { atomicCopyFile, atomicWriteFile, atomicWriteVia } from '../src/atomic-write'
import {
  askSaveElsewhere,
  documentAccessNotice,
  freeSiblingPath,
  onDocumentOpenFailed,
  openFailedMessage,
  probeReadable,
  probeWritable,
  reportDocumentOpenFailed,
} from '../src/file-access'
import { FILE_ACCESS_STRINGS } from '../src/file-access-strings'

let dir: string
let doc: string

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'file-access-'))
  doc = join(dir, 'QuarterlyReport.docx')
  writeFileSync(doc, 'original')
})

afterEach(() => {
  try {
    chmodSync(doc, 0o666)
  } catch {
    /* removed by the test */
  }
  rmSync(dir, { recursive: true, force: true })
})

/** Hold `path` with a Windows share mode: 'Read' is what Word, Excel and PowerPoint use. */
async function holdFile(path: string, share: 'Read' | 'None'): Promise<() => Promise<void>> {
  const script =
    `$f=[IO.File]::Open('${path.replace(/'/g, "''")}','Open','ReadWrite','${share}');` +
    `[Console]::Out.WriteLine('held');[Console]::In.ReadLine()|Out-Null;$f.Close()`
  const child: ChildProcess = spawn('powershell', ['-NoProfile', '-Command', script], {
    stdio: ['pipe', 'pipe', 'inherit'],
  })
  await new Promise<void>((resolve, reject) => {
    child.once('error', reject)
    child.stdout!.once('data', () => resolve())
  })
  return async () => {
    const exited = new Promise((resolve) => child.once('exit', resolve))
    child.stdin!.end('\n')
    await exited
  }
}

describe('probing a document', () => {
  it('reports nothing for an ordinary file and for one a save would create', () => {
    expect(probeReadable(doc)).toBeNull()
    expect(probeWritable(doc)).toBeNull()
    expect(probeWritable(join(dir, 'new.docx'))).toBeNull()
  })

  it('tells missing files and folders apart from writable ones', () => {
    expect(probeReadable(join(dir, 'gone.docx'))).toBe('missing')
    expect(probeWritable(join(dir, 'no-such-folder', 'a.docx'))).toBe('missing')
  })

  it('reports the read-only attribute without touching the file', () => {
    chmodSync(doc, 0o444)
    expect(probeReadable(doc)).toBeNull()
    expect(probeWritable(doc)).toBe('read-only')
    expect(readFileSync(doc, 'utf8')).toBe('original')
  })

  it.runIf(process.platform === 'win32')(
    'reads a file Office holds but knows it cannot write it',
    async () => {
      const release = await holdFile(doc, 'Read')
      try {
        expect(probeReadable(doc)).toBeNull()
        expect(probeWritable(doc)).toBe('in-use')
        expect(await documentAccessNotice(doc)).toEqual({ problem: 'in-use', owner: '' })
      } finally {
        await release()
      }
      expect(probeWritable(doc)).toBeNull()
    },
    30_000,
  )

  it.runIf(process.platform === 'win32')(
    'fails the read, not the content, of an exclusively locked file',
    async () => {
      const release = await holdFile(doc, 'None')
      try {
        expect(probeReadable(doc)).toBe('in-use')
      } finally {
        await release()
      }
    },
    30_000,
  )

  it('ignores a leftover ~$ file on Windows and trusts it elsewhere', async () => {
    // Word's owner record: length-prefixed name, UTF-16LE copy at offset 54
    const record = Buffer.alloc(162)
    record[0] = 3
    record.write('Ann', 1)
    record.writeUInt16LE(3, 54)
    record.write('Ann', 56, 'utf16le')
    writeFileSync(join(dir, '~$arterlyReport.docx'), record)
    expect(await documentAccessNotice(doc, 'win32')).toBeNull()
    expect(await documentAccessNotice(doc, 'darwin')).toEqual({ problem: 'in-use', owner: 'Ann' })
    // never ours to delete
    expect(readdirSync(dir)).toContain('~$arterlyReport.docx')
  })
})

describe('writing over a read-only document', () => {
  it('is refused before anything is staged, so no temp or rescue copy stays behind', async () => {
    const source = join(dir, 'source.bin')
    writeFileSync(source, 'new')
    chmodSync(doc, 0o444)
    const before = readdirSync(dir).sort()

    await expect(atomicWriteFile(doc, Buffer.from('new'))).rejects.toMatchObject({ code: 'EPERM' })
    await expect(atomicCopyFile(source, doc)).rejects.toMatchObject({ code: 'EPERM' })
    await expect(
      atomicWriteVia(doc, async (tmp) => writeFileSync(tmp, 'new')),
    ).rejects.toMatchObject({ code: 'EPERM' })

    expect(readdirSync(dir).sort()).toEqual(before)
    expect(readFileSync(doc, 'utf8')).toBe('original')
  })
})

describe('messages and reporting', () => {
  it('has every UI language, each with every string', () => {
    expect(Object.keys(FILE_ACCESS_STRINGS).sort()).toEqual([...LANGS].sort())
    const keys = Object.keys(FILE_ACCESS_STRINGS.en).sort()
    for (const table of Object.values(FILE_ACCESS_STRINGS)) {
      expect(Object.keys(table).sort()).toEqual(keys)
    }
  })

  it('names the file, the reason and the path', () => {
    const { message, detail } = openFailedMessage('en', doc, 'in-use')
    expect(message).toContain('QuarterlyReport.docx')
    expect(detail).toContain('Another program')
    expect(detail).toContain(doc)
  })

  it('answers true only for the Save As button', async () => {
    const answer = (response: number) =>
      askSaveElsewhere('en', doc, 'read-only', async () => ({ response }))
    expect(await answer(0)).toBe(true)
    expect(await answer(1)).toBe(false)
  })

  it('suggests a sibling name that is not taken', () => {
    writeFileSync(join(dir, 'QuarterlyReport (1).docx'), 'x')
    expect(freeSiblingPath(doc)).toBe(join(dir, 'QuarterlyReport (2).docx'))
  })

  it('says whether a host took an open failure', () => {
    const failure = { wcId: 1, filePath: doc, problem: null, emptyView: true }
    expect(reportDocumentOpenFailed(failure)).toBe(false)
    const seen: unknown[] = []
    const off = onDocumentOpenFailed((f) => seen.push(f))
    expect(reportDocumentOpenFailed(failure)).toBe(true)
    off()
    expect(seen).toEqual([failure])
  })
})
