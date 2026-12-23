import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { describe, expect, it } from 'vitest'
import { pickVaultRoot, readFolderRootsSetting } from '../src/vault-root'

const base = resolve(tmpdir(), 'vault-root-cases')
const docs = join(base, 'Documents', 'Mifolio')
const work = join(base, 'E', 'thesis')
const nested = join(work, 'payload')

describe('pickVaultRoot', () => {
  it('uses the workspace folder that holds the note', () => {
    expect(pickVaultRoot(join(work, 'notes', 'a.md'), [docs, work], docs)).toBe(work)
  })

  it('prefers the innermost workspace when they nest', () => {
    expect(pickVaultRoot(join(nested, 'b.md'), [docs, work, nested], docs)).toBe(nested)
  })

  it('keeps notes in the default folder on the default folder', () => {
    expect(pickVaultRoot(join(docs, 'c.md'), [docs, work], docs)).toBe(docs)
  })

  it("falls back to the note's own folder outside every workspace", () => {
    const loose = join(base, 'Downloads', 'd.md')
    expect(pickVaultRoot(loose, [docs, work], docs)).toBe(join(base, 'Downloads'))
  })

  it('does not treat a sibling with a shared prefix as inside', () => {
    const sibling = join(base, 'E', 'thesis-old', 'e.md')
    expect(pickVaultRoot(sibling, [work], docs)).toBe(join(base, 'E', 'thesis-old'))
  })

  it('uses the fallback for an untitled document', () => {
    expect(pickVaultRoot(undefined, [docs, work], docs)).toBe(docs)
    expect(pickVaultRoot('', [docs, work], docs)).toBe(docs)
  })
})

describe('readFolderRootsSetting', () => {
  it('reads absolute folder roots and skips anything else', () => {
    const dir = mkdtempSync(join(tmpdir(), 'vault-root-settings-'))
    const file = join(dir, 'app-settings.json')
    writeFileSync(file, JSON.stringify({ folderRoots: [work, 'relative/path', 3, nested] }))
    expect(readFolderRootsSetting(file)).toEqual([work, nested])
  })

  it('answers [] for a missing or malformed file', () => {
    const dir = mkdtempSync(join(tmpdir(), 'vault-root-settings-'))
    expect(readFolderRootsSetting(join(dir, 'missing.json'))).toEqual([])
    const bad = join(dir, 'bad.json')
    writeFileSync(bad, '{not json')
    expect(readFolderRootsSetting(bad)).toEqual([])
  })
})
