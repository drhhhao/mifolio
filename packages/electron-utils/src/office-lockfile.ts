import { hostname } from 'node:os'
import { basename, dirname, extname, join } from 'node:path'
import { openSync, readSync, closeSync, statSync, unlinkSync, writeFileSync } from 'node:fs'

/**
 * MS Office-compatible `~$` advisory lockfile detection and lifecycle.
 *
 * Word and PowerPoint create a `~$` lockfile beside an open document whose stem
 * drops the first two characters when the stem exceeds 6 characters (for 7-char
 * stems Word may drop only the first character), whereas Excel prepends `~$` to
 * the full filename. Reading inspects all candidate lock paths so locks created
 * by Word, Excel, PowerPoint, LibreOffice-style full-name `~$` tools, or
 * Mifolio itself are reliably detected.
 */

const EXCEL_LOCK_EXTENSIONS = new Set([
  '.xlsx',
  '.xlsm',
  '.xlsb',
  '.xls',
  '.xltx',
  '.xltm',
  '.ods',
  '.ots',
  '.csv',
  '.tsv',
])

const MAX_LOCKFILE_READ_BYTES = 8192

export type OfficeLockSource = 'ms-office' | 'mifolio'

export interface OfficeLockInfo {
  /** Absolute path to the lockfile that was found. */
  lockPath: string
  /** Display name of the user holding the lock (empty string if unreadable). */
  owner: string
  /** Whether the lockfile carries Mifolio JSON metadata or MS Office binary bytes. */
  source: OfficeLockSource
  /** Process id recorded in a Mifolio lockfile. */
  pid?: number
  /** Hostname recorded in a Mifolio lockfile. */
  host?: string
  /** Creation timestamp (ms) recorded in a Mifolio lockfile. */
  createdAt?: number
  /** Lockfile modification timestamp on disk (ms). */
  mtimeMs?: number
}

export interface AcquireOfficeLockOptions {
  /** Process id recorded in the lockfile (defaults to `process.pid`). */
  pid?: number
  /** Hostname recorded in the lockfile (defaults to `os.hostname()`). */
  host?: string
  /** Timestamp override for deterministic tests (defaults to `Date.now()`). */
  now?: number
}

export interface AcquireOfficeLockResult {
  acquired: boolean
  lockPath: string
  /** Populated when another owner or process already holds the lock. */
  existing?: OfficeLockInfo
  /** True when the directory is read-only or inaccessible so locking was skipped cleanly. */
  readOnly?: boolean
}

export interface ReleaseOfficeLockOptions {
  /** Only release a Mifolio lock whose stored pid matches this pid (unless `force` is true). */
  pid?: number
  /** Remove any matching lockfile regardless of source or pid. */
  force?: boolean
}

/**
 * Compute the primary MS Office `~$` lockfile path for a document.
 *
 * - Excel formats always prepend `~$` to the full basename (`~$budget.xlsx`).
 * - Word/PowerPoint/other formats prepend `~$` directly when the stem has 6 or
 *   fewer characters (`~$notes.docx`), and drop the first 2 characters when the
 *   stem exceeds 6 characters (`~$port2026.docx` for `report2026.docx`).
 */
export function officeLockPathFor(filePath: string): string {
  const dir = dirname(filePath)
  const ext = extname(filePath)
  const stem = basename(filePath, ext)
  const lowerExt = ext.toLowerCase()

  if (EXCEL_LOCK_EXTENSIONS.has(lowerExt) || stem.length <= 6) {
    return join(dir, `~$${stem}${ext}`)
  }
  return join(dir, `~$${stem.slice(2)}${ext}`)
}

/**
 * All candidate `~$` lockfile paths to probe for `filePath`, in priority order.
 * Checks both the canonical `officeLockPathFor` path and the full/trimmed
 * variants (`~$<name>` and `~$<trimmed>`) so locks from any Office version are
 * detected regardless of exact stem-trimming rules.
 */
export function officeLockCandidates(filePath: string): string[] {
  const dir = dirname(filePath)
  const ext = extname(filePath)
  const stem = basename(filePath, ext)
  const candidates: string[] = []
  const add = (p: string) => {
    if (!candidates.includes(p)) candidates.push(p)
  }

  add(officeLockPathFor(filePath))
  add(join(dir, `~$${stem}${ext}`))
  if (stem.length > 6) {
    add(join(dir, `~$${stem.slice(2)}${ext}`))
  }
  if (stem.length === 7) {
    add(join(dir, `~$${stem.slice(1)}${ext}`))
  }
  return candidates
}

function cleanOwnerText(raw: string): string {
  // Strip NUL bytes and control characters while keeping Unicode letters/spaces/punctuation.
  let out = ''
  for (let i = 0; i < raw.length; i++) {
    const code = raw.charCodeAt(i)
    if (code >= 0x20 && code !== 0x7f) out += raw[i]
  }
  return out.trim()
}

function readUtf16LengthPrefixed(buf: Buffer, offset: number): string {
  if (offset + 2 > buf.length) return ''
  const charCount = buf.readUInt16LE(offset)
  if (charCount < 1 || charCount > 52) return ''
  const byteEnd = offset + 2 + charCount * 2
  if (byteEnd > buf.length) return ''
  const decoded = cleanOwnerText(buf.subarray(offset + 2, byteEnd).toString('utf16le'))
  // Reject garbage decodes containing replacement characters or surrogates alone.
  if (!decoded || decoded.includes('\uFFFD')) return ''
  return decoded
}

function readSingleByteLengthPrefixed(buf: Buffer, offset: number): string {
  if (offset + 1 >= buf.length) return ''
  const byteCount = buf[offset]!
  if (byteCount < 1 || byteCount > 52) return ''
  const end = offset + 1 + byteCount
  if (end > buf.length) return ''
  return cleanOwnerText(buf.subarray(offset + 1, end).toString('utf8'))
}

/**
 * Parse the raw bytes of a `~$` lockfile (either Mifolio JSON metadata or an
 * MS Office binary owner file) into a structured owner record.
 */
export function parseOfficeLockBuffer(buf: Buffer): {
  owner: string
  source: OfficeLockSource
  pid?: number
  host?: string
  createdAt?: number
} {
  if (buf.length === 0) {
    return { owner: '', source: 'ms-office' }
  }

  // Check for Mifolio JSON lockfile first.
  const trimmedUtf8 = buf.toString('utf8').trim()
  if (trimmedUtf8.startsWith('{')) {
    try {
      const parsed = JSON.parse(trimmedUtf8) as Record<string, unknown>
      if (parsed && typeof parsed === 'object' && typeof parsed.owner === 'string') {
        const pid =
          typeof parsed.pid === 'number' && Number.isInteger(parsed.pid) && parsed.pid > 0
            ? parsed.pid
            : undefined
        const host = typeof parsed.host === 'string' && parsed.host ? parsed.host : undefined
        const createdAt =
          typeof parsed.createdAt === 'number' && Number.isFinite(parsed.createdAt)
            ? parsed.createdAt
            : undefined
        return {
          owner: cleanOwnerText(parsed.owner),
          source: 'mifolio',
          ...(pid !== undefined ? { pid } : {}),
          ...(host !== undefined ? { host } : {}),
          ...(createdAt !== undefined ? { createdAt } : {}),
        }
      }
    } catch {
      // Not valid JSON; fall through to MS Office binary parsing.
    }
  }

  // Word 162-byte lockfiles store a UTF-16LE owner name at offset 54 (0x36).
  // Excel 165-byte lockfiles often place the UTF-16LE block at offset 55 or 56.
  for (const utf16Offset of [54, 55, 56]) {
    const unicodeOwner = readUtf16LengthPrefixed(buf, utf16Offset)
    if (unicodeOwner) {
      return { owner: unicodeOwner, source: 'ms-office' }
    }
  }

  // Single-byte length-prefixed owner name at offset 0 (Word, Excel, PowerPoint).
  const ansiOwner = readSingleByteLengthPrefixed(buf, 0)
  if (ansiOwner) {
    return { owner: ansiOwner, source: 'ms-office' }
  }

  // Fallback for plain-text owner files.
  return {
    owner: cleanOwnerText(trimmedUtf8),
    source: 'ms-office',
  }
}

function readCappedFile(filePath: string): { buf: Buffer; mtimeMs: number } | null {
  let fd: number | null = null
  try {
    const st = statSync(filePath)
    if (!st.isFile()) return null
    const toRead = Math.min(st.size, MAX_LOCKFILE_READ_BYTES)
    const buf = Buffer.alloc(toRead)
    if (toRead > 0) {
      fd = openSync(filePath, 'r')
      const bytesRead = readSync(fd, buf, 0, toRead, 0)
      return { buf: buf.subarray(0, bytesRead), mtimeMs: st.mtimeMs }
    }
    return { buf, mtimeMs: st.mtimeMs }
  } catch {
    return null
  } finally {
    if (fd !== null) {
      try {
        closeSync(fd)
      } catch {
        // Ignore close errors.
      }
    }
  }
}

function isProcessAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return false
  try {
    process.kill(pid, 0)
    return true
  } catch (err) {
    const code = (err as NodeJS.ErrnoException | undefined)?.code
    return code === 'EPERM'
  }
}

/**
 * Inspect disk for an active `~$` advisory lockfile beside `filePath`.
 * Automatically cleans up stale Mifolio lockfiles left behind by dead local PIDs.
 * Returns null if no active lockfile exists.
 */
export function readOfficeLock(filePath: string): OfficeLockInfo | null {
  const localHost = hostname()
  for (const candidate of officeLockCandidates(filePath)) {
    const read = readCappedFile(candidate)
    if (!read) continue
    const parsed = parseOfficeLockBuffer(read.buf)
    if (
      parsed.source === 'mifolio' &&
      parsed.host === localHost &&
      parsed.pid !== undefined &&
      parsed.pid !== process.pid &&
      !isProcessAlive(parsed.pid)
    ) {
      try {
        unlinkSync(candidate)
      } catch {
        // Ignore stale lock cleanup errors.
      }
      continue
    }
    return {
      lockPath: candidate,
      owner: parsed.owner,
      source: parsed.source,
      ...(parsed.pid !== undefined ? { pid: parsed.pid } : {}),
      ...(parsed.host !== undefined ? { host: parsed.host } : {}),
      ...(parsed.createdAt !== undefined ? { createdAt: parsed.createdAt } : {}),
      mtimeMs: read.mtimeMs,
    }
  }
  return null
}

function isReadOnlyFsError(err: unknown): boolean {
  const code = (err as NodeJS.ErrnoException | undefined)?.code
  return (
    code === 'EACCES' ||
    code === 'EPERM' ||
    code === 'EROFS' ||
    code === 'ENOENT' ||
    code === 'EISDIR'
  )
}

/**
 * Create a Mifolio `~$` advisory lockfile beside `filePath`.
 *
 * - Never overwrites an existing lock held by MS Office or another process.
 * - Fails softly (returns `acquired: false, readOnly: true`) on read-only or
 *   inaccessible directories rather than throwing.
 */
export function acquireOfficeLock(
  filePath: string,
  owner: string,
  options?: AcquireOfficeLockOptions,
): AcquireOfficeLockResult {
  const pid = options?.pid ?? process.pid
  const host = options?.host ?? hostname()
  const createdAt = options?.now ?? Date.now()
  const lockPath = officeLockPathFor(filePath)

  const existing = readOfficeLock(filePath)
  if (existing) {
    if (existing.source === 'mifolio' && existing.pid === pid && existing.host === host) {
      return { acquired: true, lockPath: existing.lockPath }
    }
    return { acquired: false, lockPath: existing.lockPath, existing }
  }

  const payload = JSON.stringify({
    app: 'mifolio',
    owner: cleanOwnerText(owner) || 'Mifolio User',
    pid,
    host,
    createdAt,
  })

  try {
    // Exclusive creation prevents races between concurrent opens.
    writeFileSync(lockPath, payload, { flag: 'wx', encoding: 'utf8', mode: 0o600 })
    return { acquired: true, lockPath }
  } catch (err) {
    const code = (err as NodeJS.ErrnoException | undefined)?.code
    if (code === 'EEXIST') {
      const raced = readOfficeLock(filePath)
      return {
        acquired: false,
        lockPath: raced?.lockPath ?? lockPath,
        ...(raced ? { existing: raced } : {}),
      }
    }
    if (isReadOnlyFsError(err)) {
      return { acquired: false, lockPath, readOnly: true }
    }
    return { acquired: false, lockPath }
  }
}

/**
 * Remove a Mifolio `~$` advisory lockfile beside `filePath`.
 *
 * By default refuses to delete MS Office lockfiles or locks belonging to a
 * different PID so Mifolio never clobbers another application's lock.
 */
export function releaseOfficeLock(filePath: string, options?: ReleaseOfficeLockOptions): boolean {
  const force = options?.force === true
  const existing = readOfficeLock(filePath)
  if (!existing) return false

  if (!force) {
    if (existing.source !== 'mifolio') return false
    if (options?.pid !== undefined && existing.pid !== undefined && existing.pid !== options.pid) {
      return false
    }
  }

  try {
    unlinkSync(existing.lockPath)
    return true
  } catch {
    return false
  }
}
