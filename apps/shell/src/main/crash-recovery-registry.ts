import { existsSync, mkdirSync, readFileSync, rmSync } from 'node:fs'
import { dirname } from 'node:path'
import { ipcMain } from 'electron'
import type { BrowserWindow } from 'electron'
import {
  parseRecoveryManifest,
  serializeRecoveryManifest,
  writeJsonAtomic,
  type RecoveryDocumentKind,
  type RecoveryManifestEntry,
} from '@genoffice/electron-utils'

/**
 * Central crash-recovery manifest registry (`userData/recovery-manifest.json`).
 *
 * Tracks active recovery snapshots for both saved documents and never-saved
 * untitled documents so the shell can present one startup recovery banner
 * listing every recoverable document with 1-click Restore or Discard All.
 */

export const CRASH_RECOVERY_MANIFEST_FILE = 'recovery-manifest.json'

export const CRASH_RECOVERY_CHANNELS = {
  list: 'shell:crash-recovery-list',
  restore: 'shell:crash-recovery-restore',
  discard: 'shell:crash-recovery-discard',
  discardAll: 'shell:crash-recovery-discard-all',
  changed: 'shell:crash-recovery-changed',
} as const

export interface RegisterRecoveryInput {
  id: string
  kind: RecoveryDocumentKind
  title: string
  recoveryPath: string
  originalPath: string | null
  updatedAt?: number
}

function readManifestEntries(manifestPath: string): RecoveryManifestEntry[] {
  if (!existsSync(manifestPath)) return []
  try {
    return parseRecoveryManifest(readFileSync(manifestPath, 'utf8')).entries
  } catch {
    return []
  }
}

function writeManifestEntries(
  manifestPath: string,
  entries: readonly RecoveryManifestEntry[],
): void {
  mkdirSync(dirname(manifestPath), { recursive: true })
  const parsed = JSON.parse(serializeRecoveryManifest(entries)) as unknown
  writeJsonAtomic(manifestPath, parsed)
}

/**
 * Record or update an active recovery copy in `manifestPath` (supports both
 * saved files with a non-null `originalPath` and never-saved untitled docs).
 */
export function registerRecoveryEntry(
  manifestPath: string,
  input: RegisterRecoveryInput,
): RecoveryManifestEntry {
  const entry: RecoveryManifestEntry = {
    id: input.id,
    kind: input.kind,
    title: input.title,
    recoveryPath: input.recoveryPath,
    originalPath: input.originalPath && input.originalPath.length > 0 ? input.originalPath : null,
    updatedAt:
      typeof input.updatedAt === 'number' && Number.isFinite(input.updatedAt)
        ? input.updatedAt
        : Date.now(),
  }
  const existing = readManifestEntries(manifestPath).filter(
    (item) => item.id !== entry.id && item.recoveryPath !== entry.recoveryPath,
  )
  existing.push(entry)
  writeManifestEntries(manifestPath, existing)
  return entry
}

/**
 * Remove a recovery entry from `manifestPath` by its id, recoveryPath, or
 * originalPath (called after a clean save or clean document close).
 */
export function clearRecoveryEntry(manifestPath: string, idOrPath: string): boolean {
  if (!idOrPath) return false
  const existing = readManifestEntries(manifestPath)
  const next = existing.filter(
    (item) =>
      item.id !== idOrPath && item.recoveryPath !== idOrPath && item.originalPath !== idOrPath,
  )
  if (next.length === existing.length) return false
  writeManifestEntries(manifestPath, next)
  return true
}

/**
 * Return all pending recovery entries whose snapshot files still exist on disk,
 * sorted newest first. Stale entries whose snapshot vanished are pruned by
 * default so startup never offers dead files.
 */
export function listPendingRecoveries(
  manifestPath: string,
  options?: { pruneMissing?: boolean },
): RecoveryManifestEntry[] {
  const pruneMissing = options?.pruneMissing !== false
  const existing = readManifestEntries(manifestPath)
  const live = existing.filter((entry) => existsSync(entry.recoveryPath))
  if (pruneMissing && live.length !== existing.length) {
    writeManifestEntries(manifestPath, live)
  }
  return live.sort((a, b) => b.updatedAt - a.updatedAt)
}

/** Delete one recovery snapshot from disk and clear it from the manifest. */
export function discardRecoveryEntry(manifestPath: string, id: string): boolean {
  const existing = readManifestEntries(manifestPath)
  const target = existing.find((item) => item.id === id)
  if (!target) return false
  try {
    rmSync(target.recoveryPath, { force: true })
  } catch {
    // Best-effort cleanup of the snapshot file.
  }
  const next = existing.filter((item) => item.id !== id)
  writeManifestEntries(manifestPath, next)
  return true
}

/** Delete every pending recovery snapshot from disk and empty the manifest. */
export function discardAllRecoveries(manifestPath: string): number {
  const existing = readManifestEntries(manifestPath)
  for (const entry of existing) {
    try {
      rmSync(entry.recoveryPath, { force: true })
    } catch {
      // Best-effort cleanup of snapshot files.
    }
  }
  if (existing.length > 0) {
    writeManifestEntries(manifestPath, [])
  }
  return existing.length
}

export interface CrashRecoveryDeps {
  manifestPath: () => string
  shellWindow: () => BrowserWindow | null
  restoreEntry: (entry: RecoveryManifestEntry) => Promise<boolean> | boolean
}

export interface CrashRecoveryController {
  list: () => RecoveryManifestEntry[]
  register: (input: RegisterRecoveryInput) => RecoveryManifestEntry
  clear: (idOrPath: string) => boolean
  restore: (id: string) => Promise<boolean>
  discard: (id: string) => boolean
  discardAll: () => number
  pushToRenderer: () => void
  dispose: () => void
}

/**
 * Wire the central crash-recovery manifest to shell IPC and push any pending
 * startup recoveries to the shell renderer.
 */
export function installCrashRecoveryRegistry(deps: CrashRecoveryDeps): CrashRecoveryController {
  const { manifestPath, shellWindow, restoreEntry } = deps
  let disposed = false

  const pushToRenderer = (): void => {
    if (disposed) return
    const win = shellWindow()
    if (!win || win.isDestroyed()) return
    const entries = listPendingRecoveries(manifestPath())
    const wc = win.webContents as Electron.WebContents & {
      send?: (channel: string, ...args: unknown[]) => void
      executeJavaScript?: (code: string) => Promise<unknown>
    }
    if (typeof wc.send === 'function') {
      wc.send(CRASH_RECOVERY_CHANNELS.changed, entries)
    }
    if (typeof wc.executeJavaScript === 'function') {
      const payload = JSON.stringify(entries)
      void wc
        .executeJavaScript(
          `window.dispatchEvent(new CustomEvent('genoffice:crash-recovery', { detail: ${payload} }))`,
        )
        .catch(() => {
          // Renderer may still be booting or torn down.
        })
    }
  }

  const list = (): RecoveryManifestEntry[] => listPendingRecoveries(manifestPath())

  const register = (input: RegisterRecoveryInput): RecoveryManifestEntry => {
    const entry = registerRecoveryEntry(manifestPath(), input)
    pushToRenderer()
    return entry
  }

  const clear = (idOrPath: string): boolean => {
    const removed = clearRecoveryEntry(manifestPath(), idOrPath)
    if (removed) pushToRenderer()
    return removed
  }

  const restore = async (id: string): Promise<boolean> => {
    if (!id) return false
    const pending = listPendingRecoveries(manifestPath())
    const target = pending.find((entry) => entry.id === id)
    if (!target) return false
    const ok = await restoreEntry(target)
    if (ok) {
      clearRecoveryEntry(manifestPath(), target.id)
      pushToRenderer()
    }
    return ok
  }

  const discard = (id: string): boolean => {
    const ok = discardRecoveryEntry(manifestPath(), id)
    if (ok) pushToRenderer()
    return ok
  }

  const discardAll = (): number => {
    const count = discardAllRecoveries(manifestPath())
    pushToRenderer()
    return count
  }

  const channels = [
    CRASH_RECOVERY_CHANNELS.list,
    CRASH_RECOVERY_CHANNELS.restore,
    CRASH_RECOVERY_CHANNELS.discard,
    CRASH_RECOVERY_CHANNELS.discardAll,
  ] as const

  for (const ch of channels) ipcMain.removeHandler(ch)

  ipcMain.handle(CRASH_RECOVERY_CHANNELS.list, () => list())
  ipcMain.handle(CRASH_RECOVERY_CHANNELS.restore, (_event, id: unknown) =>
    typeof id === 'string' ? restore(id) : false,
  )
  ipcMain.handle(CRASH_RECOVERY_CHANNELS.discard, (_event, id: unknown) =>
    typeof id === 'string' ? discard(id) : false,
  )
  ipcMain.handle(CRASH_RECOVERY_CHANNELS.discardAll, () => discardAll())

  const dispose = (): void => {
    if (disposed) return
    disposed = true
    for (const ch of channels) ipcMain.removeHandler(ch)
  }

  return {
    list,
    register,
    clear,
    restore,
    discard,
    discardAll,
    pushToRenderer,
    dispose,
  }
}
