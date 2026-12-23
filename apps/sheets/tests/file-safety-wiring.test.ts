import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

/** sheets-main is an Electron module; assert the save and open guards are wired */
describe('sheets file safety wiring', () => {
  const source = readFileSync(join(import.meta.dirname, '../src/main/sheets-main.ts'), 'utf8')

  it('probes the save target, offers a copy and never writes a blocked one', () => {
    const save = source.slice(
      source.indexOf('IPC_CHANNELS.saveWorkbook, async'),
      source.indexOf('IPC_CHANNELS.saveEditsBegin'),
    )
    const probe = save.indexOf('probeWritableSettled(writeTarget)')
    expect(probe).toBeGreaterThan(-1)
    expect(probe).toBeLessThan(save.indexOf('writeWorkbookTo('))
    expect(probe).toBeLessThan(save.indexOf('const nextWatchedPath'))
    expect(save).toContain('askSaveElsewhere(')
  })

  it('reports an open that failed (both queued and in-editor) so the user sees an error dialog', () => {
    expect(source).toContain('reportDocumentOpenFailed({')
    expect(source).toContain('reportFailure(err)')
    expect(source).toContain('onPathPicked?.(path)')
    expect(source).toContain('emptyView,')
  })

  it('bundles @mifolio/xlsx-gateway into the sandboxed preload', () => {
    const viteCfg = readFileSync(join(import.meta.dirname, '../electron.vite.config.ts'), 'utf8')
    const preloadBlock = viteCfg.slice(viteCfg.indexOf('preload:'), viteCfg.indexOf('renderer:'))
    expect(preloadBlock).toContain("'@mifolio/xlsx-gateway'")
  })

  it('never creates ~$ owner files', () => {
    expect(source).not.toContain('acquireOfficeLockfile(')
  })
})
