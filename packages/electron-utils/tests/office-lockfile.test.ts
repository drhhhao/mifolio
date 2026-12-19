import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'

import {
  acquireOfficeLock,
  officeLockCandidates,
  officeLockPathFor,
  parseOfficeLockBuffer,
  readOfficeLock,
  releaseOfficeLock,
} from '../src/office-lockfile'

const tempDirs: string[] = []

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'office-lockfile-'))
  tempDirs.push(dir)
  return dir
}

/** Build a realistic 162-byte MS Word `~$` binary lockfile buffer. */
function buildWordLockBuffer(ansiOwner: string, unicodeOwner = ansiOwner): Buffer {
  const buf = Buffer.alloc(162, 0)
  const ansiBytes = Buffer.from(ansiOwner, 'latin1')
  buf[0] = ansiBytes.length
  ansiBytes.copy(buf, 1)
  buf.writeUInt16LE(unicodeOwner.length, 54)
  Buffer.from(unicodeOwner, 'utf16le').copy(buf, 56)
  return buf
}

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

describe('officeLockPathFor & officeLockCandidates', () => {
  it('strips the first two characters for Word/PowerPoint stems longer than 6 characters', () => {
    expect(officeLockPathFor('/docs/QuarterlyReport.docx')).toBe(
      join('/docs', '~$arterlyReport.docx'),
    )
    expect(officeLockPathFor('/decks/Keynote2026.pptx')).toBe(join('/decks', '~$ynote2026.pptx'))
    expect(officeLockPathFor('/docs/Short.docx')).toBe(join('/docs', '~$Short.docx'))
    expect(officeLockPathFor('/docs/SixChr.docx')).toBe(join('/docs', '~$SixChr.docx'))
  })

  it('keeps the full stem for Excel workbooks regardless of stem length', () => {
    expect(officeLockPathFor('/sheets/AnnualBudget2026.xlsx')).toBe(
      join('/sheets', '~$AnnualBudget2026.xlsx'),
    )
    expect(officeLockPathFor('/sheets/MacroSheet.xlsb')).toBe(join('/sheets', '~$MacroSheet.xlsb'))
  })

  it('probes both trimmed and full ~$ candidates for long stems', () => {
    const candidates = officeLockCandidates('/docs/QuarterlyReport.docx')
    expect(candidates).toContain(join('/docs', '~$arterlyReport.docx'))
    expect(candidates).toContain(join('/docs', '~$QuarterlyReport.docx'))

    // 7-char stems also probe the 1-char-trimmed Word variant
    const seven = officeLockCandidates('/docs/1234567.docx')
    expect(seven).toContain(join('/docs', '~$34567.docx'))
    expect(seven).toContain(join('/docs', '~$1234567.docx'))
    expect(seven).toContain(join('/docs', '~$234567.docx'))
  })
})

describe('parseOfficeLockBuffer', () => {
  it('parses UTF-16LE owner names from MS Word 162-byte binary lockfiles', () => {
    const buf = buildWordLockBuffer('Alice', 'Alice Chen')
    expect(parseOfficeLockBuffer(buf)).toEqual({
      owner: 'Alice Chen',
      source: 'ms-office',
    })
  })

  it('parses single-byte length-prefixed owner names from compact Office lockfiles', () => {
    const owner = 'Bob Smith'
    const buf = Buffer.concat([Buffer.from([owner.length]), Buffer.from(owner, 'utf8')])
    expect(parseOfficeLockBuffer(buf)).toEqual({
      owner: 'Bob Smith',
      source: 'ms-office',
    })
  })

  it('parses GenOffice JSON lockfile metadata', () => {
    const payload = Buffer.from(
      JSON.stringify({
        app: 'genoffice',
        owner: 'Ada Lovelace',
        pid: 4242,
        host: 'workstation',
        createdAt: 1_700_000_000_000,
      }),
      'utf8',
    )
    expect(parseOfficeLockBuffer(payload)).toEqual({
      owner: 'Ada Lovelace',
      source: 'genoffice',
      pid: 4242,
      host: 'workstation',
      createdAt: 1_700_000_000_000,
    })
  })
})

describe('acquireOfficeLock, readOfficeLock, and releaseOfficeLock', () => {
  it('acquires, reads, and releases a GenOffice advisory lockfile', () => {
    const dir = makeTempDir()
    const docPath = join(dir, 'QuarterlyReport.docx')
    writeFileSync(docPath, 'dummy')

    const acq = acquireOfficeLock(docPath, 'Jane Doe', {
      pid: 1234,
      host: 'dev-box',
      now: 1000,
    })
    expect(acq.acquired).toBe(true)
    expect(acq.lockPath).toBe(join(dir, '~$arterlyReport.docx'))
    expect(existsSync(acq.lockPath)).toBe(true)

    const read = readOfficeLock(docPath)
    expect(read).toMatchObject({
      lockPath: acq.lockPath,
      owner: 'Jane Doe',
      source: 'genoffice',
      pid: 1234,
      host: 'dev-box',
      createdAt: 1000,
    })

    // Re-acquiring from the same pid + host succeeds idempotently
    expect(acquireOfficeLock(docPath, 'Jane Doe', { pid: 1234, host: 'dev-box' }).acquired).toBe(
      true,
    )

    // A different process detects the concurrent lock and cannot clobber it
    const conflict = acquireOfficeLock(docPath, 'Other User', { pid: 9999, host: 'other-box' })
    expect(conflict.acquired).toBe(false)
    expect(conflict.existing?.owner).toBe('Jane Doe')

    // Wrong PID cannot release another process's lock
    expect(releaseOfficeLock(docPath, { pid: 9999 })).toBe(false)
    expect(existsSync(acq.lockPath)).toBe(true)

    // Owning PID releases cleanly
    expect(releaseOfficeLock(docPath, { pid: 1234 })).toBe(true)
    expect(existsSync(acq.lockPath)).toBe(false)
    expect(readOfficeLock(docPath)).toBeNull()
  })

  it('detects MS Office binary lockfiles at either trimmed or full ~$ paths and never deletes them by default', () => {
    const dir = makeTempDir()
    const docPath = join(dir, 'QuarterlyReport.docx')
    writeFileSync(docPath, 'dummy')

    // Simulate a tool creating a full-name `~$QuarterlyReport.docx` binary lockfile
    const fullLockPath = join(dir, '~$QuarterlyReport.docx')
    writeFileSync(fullLockPath, buildWordLockBuffer('MSWord', 'MS Word User'))

    const info = readOfficeLock(docPath)
    expect(info).toMatchObject({
      lockPath: fullLockPath,
      owner: 'MS Word User',
      source: 'ms-office',
    })

    // Acquiring must report the MS Office lock instead of overwriting it
    const acq = acquireOfficeLock(docPath, 'GenOffice User', { pid: 555 })
    expect(acq.acquired).toBe(false)
    expect(acq.existing?.owner).toBe('MS Word User')

    // Release without force must not delete a Microsoft Office lockfile
    expect(releaseOfficeLock(docPath)).toBe(false)
    expect(existsSync(fullLockPath)).toBe(true)
  })

  it('fails softly without throwing when the parent directory does not exist', () => {
    const missingDoc = join(tmpdir(), 'genoffice-nonexistent-lock-dir-xyz', 'report.docx')
    const acq = acquireOfficeLock(missingDoc, 'Jane Doe')
    expect(acq.acquired).toBe(false)
    expect(acq.readOnly).toBe(true)
    expect(releaseOfficeLock(missingDoc)).toBe(false)
  })
})
