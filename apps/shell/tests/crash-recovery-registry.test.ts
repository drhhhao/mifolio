import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const ipcHandlers = new Map<string, (...args: unknown[]) => unknown>()

vi.mock('electron', () => ({
  ipcMain: {
    handle: vi.fn((channel: string, handler: (...args: unknown[]) => unknown) => {
      ipcHandlers.set(channel, handler)
    }),
    removeHandler: vi.fn((channel: string) => {
      ipcHandlers.delete(channel)
    }),
  },
}))

import {
  CRASH_RECOVERY_CHANNELS,
  CRASH_RECOVERY_MANIFEST_FILE,
  clearRecoveryEntry,
  discardAllRecoveries,
  discardRecoveryEntry,
  installCrashRecoveryRegistry,
  listPendingRecoveries,
  registerRecoveryEntry,
} from '../src/main/crash-recovery-registry'

const tempDirs: string[] = []

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'crash-recovery-'))
  tempDirs.push(dir)
  return dir
}

describe('crash-recovery-registry', () => {
  beforeEach(() => {
    ipcHandlers.clear()
  })

  afterEach(() => {
    vi.clearAllMocks()
    while (tempDirs.length > 0) {
      rmSync(tempDirs.pop()!, { recursive: true, force: true })
    }
  })

  it('tracks saved and never-saved untitled recovery entries and prunes missing snapshots', () => {
    const dir = makeTempDir()
    const manifestPath = join(dir, CRASH_RECOVERY_MANIFEST_FILE)
    const savedCopy = join(dir, 'report.recovery.docx')
    const untitledCopy = join(dir, 'untitled-1.recovery.docx')
    const goneCopy = join(dir, 'gone.recovery.xlsx')
    writeFileSync(savedCopy, 'saved-snapshot')
    writeFileSync(untitledCopy, 'untitled-snapshot')

    registerRecoveryEntry(manifestPath, {
      id: '/vault/report.docx',
      kind: 'docs',
      title: 'report.docx',
      recoveryPath: savedCopy,
      originalPath: '/vault/report.docx',
      updatedAt: 2_000,
    })
    registerRecoveryEntry(manifestPath, {
      id: 'untitled-doc-1',
      kind: 'docs',
      title: 'Untitled Document',
      recoveryPath: untitledCopy,
      originalPath: null,
      updatedAt: 3_000,
    })
    registerRecoveryEntry(manifestPath, {
      id: 'missing-sheet',
      kind: 'sheets',
      title: 'budget.xlsx',
      recoveryPath: goneCopy,
      originalPath: '/vault/budget.xlsx',
      updatedAt: 4_000,
    })

    // Pending list excludes missing snapshot and sorts newest first
    const pending = listPendingRecoveries(manifestPath)
    expect(pending.map((e) => e.id)).toEqual(['untitled-doc-1', '/vault/report.docx'])
    expect(pending[0]?.originalPath).toBeNull()
    expect(pending[1]?.originalPath).toBe('/vault/report.docx')

    // Clearing by originalPath removes the saved document entry
    expect(clearRecoveryEntry(manifestPath, '/vault/report.docx')).toBe(true)
    expect(listPendingRecoveries(manifestPath).map((e) => e.id)).toEqual(['untitled-doc-1'])

    // Discarding deletes the on-disk snapshot too
    expect(discardRecoveryEntry(manifestPath, 'untitled-doc-1')).toBe(true)
    expect(existsSync(untitledCopy)).toBe(false)
    expect(listPendingRecoveries(manifestPath)).toEqual([])
  })

  it('supports restore and discardAll via shell IPC handlers and pushes updates to the renderer', async () => {
    const dir = makeTempDir()
    const manifestPath = join(dir, CRASH_RECOVERY_MANIFEST_FILE)
    const copyA = join(dir, 'a.recovery.docx')
    const copyB = join(dir, 'b.recovery.pptx')
    writeFileSync(copyA, 'doc-a')
    writeFileSync(copyB, 'deck-b')

    const send = vi.fn()
    const executeJavaScript = vi.fn(() => Promise.resolve())
    const fakeShellWindow = {
      isDestroyed: () => false,
      webContents: { send, executeJavaScript },
    }
    const restored: string[] = []

    const controller = installCrashRecoveryRegistry({
      manifestPath: () => manifestPath,
      shellWindow: () => fakeShellWindow as never,
      restoreEntry: (entry) => {
        restored.push(entry.id)
        return true
      },
    })

    controller.register({
      id: 'a',
      kind: 'docs',
      title: 'Proposal.docx',
      recoveryPath: copyA,
      originalPath: '/vault/Proposal.docx',
      updatedAt: 1000,
    })
    controller.register({
      id: 'b',
      kind: 'slides',
      title: 'Untitled Presentation',
      recoveryPath: copyB,
      originalPath: null,
      updatedAt: 2000,
    })

    // IPC list returns both entries
    const listed = (await ipcHandlers.get(CRASH_RECOVERY_CHANNELS.list)!({})) as Array<{
      id: string
    }>
    expect(listed.map((e) => e.id)).toEqual(['b', 'a'])

    // IPC restore restores entry 'b' and removes it from manifest
    const ok = await ipcHandlers.get(CRASH_RECOVERY_CHANNELS.restore)!({}, 'b')
    expect(ok).toBe(true)
    expect(restored).toEqual(['b'])
    expect(controller.list().map((e) => e.id)).toEqual(['a'])

    // IPC discardAll removes remaining files and clears manifest
    const discardedCount = await ipcHandlers.get(CRASH_RECOVERY_CHANNELS.discardAll)!({})
    expect(discardedCount).toBe(1)
    expect(existsSync(copyA)).toBe(false)
    expect(controller.list()).toEqual([])
    expect(send).toHaveBeenCalledWith(CRASH_RECOVERY_CHANNELS.changed, [])

    // Direct discardAllRecoveries on empty manifest returns 0
    expect(discardAllRecoveries(manifestPath)).toBe(0)

    controller.dispose()
    expect(ipcHandlers.size).toBe(0)
  })
})
