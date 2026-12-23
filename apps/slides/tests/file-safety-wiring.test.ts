import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

/** slides-main is an Electron module; assert the save and open guards are wired */
describe('slides file safety wiring', () => {
  const source = readFileSync(join(import.meta.dirname, '../src/main/slides-main.ts'), 'utf8')

  it('probes the deck before saving and keeps autosave from prompting', () => {
    const save = source.slice(
      source.indexOf("'slides:save', async"),
      source.indexOf('async function saveSessionAs('),
    )
    expect(save.indexOf('probeWritableSettled(session.path)')).toBeGreaterThan(-1)
    expect(save.indexOf('probeWritableSettled(session.path)')).toBeLessThan(
      save.indexOf('writeDeckFile('),
    )
    expect(save).toContain('if (auto === true) return refused')
  })

  it('reports a deck that could not be opened instead of leaving a blank one', () => {
    expect(source).toContain('reportDeckOpenFailure(e.sender.id, queued, error)')
  })

  it('does not hard-lock editing on ~$ owner files (handled by unified notice + save-time Save As)', () => {
    const openBlock = source.slice(
      source.indexOf('const { lockedByOther } = acquireSessionOfficeLock('),
      source.indexOf('rememberDeckPassword(newSession'),
    )
    expect(openBlock).not.toContain('newSession.readOnly = true')
  })
})
