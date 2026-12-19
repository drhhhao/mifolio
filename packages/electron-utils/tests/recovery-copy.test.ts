import { describe, expect, it } from 'vitest'

import {
  parseRecoveryManifest,
  recoveryCopyDiskNewer,
  serializeRecoveryManifest,
} from '../src/recovery-copy'

describe('recoveryCopyDiskNewer', () => {
  it('is false when the recovery copy postdates the original (plain crash)', () => {
    expect(recoveryCopyDiskNewer(2_000, 1_000)).toBe(false)
  })

  it('is true when the original was modified after the copy was written', () => {
    expect(recoveryCopyDiskNewer(1_000, 2_000)).toBe(true)
  })

  it('treats equal timestamps as disk-newer so the user still sees the warning', () => {
    expect(recoveryCopyDiskNewer(1_000, 1_000)).toBe(true)
  })
})

describe('parseRecoveryManifest & serializeRecoveryManifest', () => {
  it('round-trips saved and untitled entries sorted newest first', () => {
    const serialized = serializeRecoveryManifest([
      {
        id: 'untitled-1',
        kind: 'docs',
        title: 'Untitled Document',
        recoveryPath: '/userData/recovery/untitled-1.docx',
        originalPath: null,
        updatedAt: 1_000,
      },
      {
        id: '/vault/report.docx',
        kind: 'docs',
        title: 'report.docx',
        recoveryPath: '/userData/recovery/report.recovery.docx',
        originalPath: '/vault/report.docx',
        updatedAt: 2_000,
      },
    ])
    const parsed = parseRecoveryManifest(serialized)
    expect(parsed.version).toBe(1)
    expect(parsed.entries.map((e) => e.id)).toEqual(['/vault/report.docx', 'untitled-1'])
    expect(parsed.entries[1]?.originalPath).toBeNull()
  })

  it('ignores malformed JSON and invalid entries safely', () => {
    expect(parseRecoveryManifest('{not json')).toEqual({ version: 1, entries: [] })
    const parsed = parseRecoveryManifest(
      JSON.stringify({
        version: 1,
        entries: [
          { id: '', kind: 'docs', title: 'bad', recoveryPath: '/a' },
          { id: 'x', kind: 'unknown', title: 'bad', recoveryPath: '/a' },
          {
            id: 'ok',
            kind: 'sheets',
            title: 'budget.xlsx',
            recoveryPath: '/r/b.xlsx',
            updatedAt: 5,
          },
          { id: 'ok', kind: 'sheets', title: 'dup', recoveryPath: '/r/dup.xlsx', updatedAt: 6 },
        ],
      }),
    )
    expect(parsed.entries).toHaveLength(1)
    expect(parsed.entries[0]?.id).toBe('ok')
  })
})
