/**
 * A crash-recovery copy is offered whenever it still exists on open: a newer
 * original is not proof the copy is obsolete (the file may have been edited
 * elsewhere after the crash), it only changes the prompt wording.
 */
export function recoveryCopyDiskNewer(copyMtimeMs: number, originalMtimeMs: number): boolean {
  return originalMtimeMs >= copyMtimeMs
}

export type RecoveryDocumentKind =
  'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown' | 'html' | 'whiteboard'

export const RECOVERY_DOCUMENT_KINDS: readonly RecoveryDocumentKind[] = [
  'docs',
  'sheets',
  'slides',
  'pdf',
  'markdown',
  'html',
  'whiteboard',
]

export interface RecoveryManifestEntry {
  /** Stable identifier for this recovery snapshot (saved path or untitled session id). */
  id: string
  /** Document family that owns the recovery copy. */
  kind: RecoveryDocumentKind
  /** Human-readable document title shown in the startup recovery banner. */
  title: string
  /** Absolute path to the on-disk recovery snapshot file. */
  recoveryPath: string
  /** Original saved file path, or null for never-saved untitled documents. */
  originalPath: string | null
  /** Last write timestamp (ms since epoch). */
  updatedAt: number
}

export interface RecoveryManifest {
  version: 1
  entries: RecoveryManifestEntry[]
}

function isRecoveryKind(value: unknown): value is RecoveryDocumentKind {
  return typeof value === 'string' && (RECOVERY_DOCUMENT_KINDS as readonly string[]).includes(value)
}

/**
 * Parse a persisted `recovery-manifest.json` string safely. Malformed JSON or
 * invalid entries are dropped rather than crashing startup recovery.
 */
export function parseRecoveryManifest(raw: string): RecoveryManifest {
  try {
    const parsed = JSON.parse(raw) as unknown
    if (!parsed || typeof parsed !== 'object') return { version: 1, entries: [] }
    const list = (parsed as { entries?: unknown }).entries
    if (!Array.isArray(list)) return { version: 1, entries: [] }

    const entries: RecoveryManifestEntry[] = []
    const seenIds = new Set<string>()
    for (const item of list) {
      if (!item || typeof item !== 'object') continue
      const r = item as Record<string, unknown>
      if (
        typeof r.id !== 'string' ||
        !r.id ||
        !isRecoveryKind(r.kind) ||
        typeof r.title !== 'string' ||
        !r.title ||
        typeof r.recoveryPath !== 'string' ||
        !r.recoveryPath
      ) {
        continue
      }
      if (seenIds.has(r.id)) continue
      seenIds.add(r.id)
      const originalPath =
        typeof r.originalPath === 'string' && r.originalPath.length > 0 ? r.originalPath : null
      const updatedAt =
        typeof r.updatedAt === 'number' && Number.isFinite(r.updatedAt) && r.updatedAt >= 0
          ? r.updatedAt
          : 0
      entries.push({
        id: r.id,
        kind: r.kind,
        title: r.title,
        recoveryPath: r.recoveryPath,
        originalPath,
        updatedAt,
      })
    }
    return { version: 1, entries }
  } catch {
    return { version: 1, entries: [] }
  }
}

export function serializeRecoveryManifest(entries: readonly RecoveryManifestEntry[]): string {
  const manifest: RecoveryManifest = {
    version: 1,
    entries: [...entries].sort((a, b) => b.updatedAt - a.updatedAt),
  }
  return JSON.stringify(manifest, null, 2)
}
