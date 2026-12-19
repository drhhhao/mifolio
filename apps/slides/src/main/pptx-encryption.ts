/**
 * Password-protected (ECMA-376 encrypted) pptx support for GenOffice Slides.
 *
 * Mirrors `apps/docs/src/main/docx-encryption.ts` and uses the shared
 * `@genoffice/electron-utils` MS-OFFCRYPTO helpers (`officecrypto-tool`):
 * decrypts both Standard (AES-128/SHA-1) and Agile (AES-256/SHA-512) CFB
 * containers and re-encrypts saved files with Agile AES-256.
 *
 * Passwords live strictly in memory for the lifetime of a session and are
 * never written to disk; closing the last view attached to a session clears
 * its cached password.
 */
import { resolve } from 'node:path'
import {
  decryptOoxml as decryptPptx,
  encryptOoxml as encryptPptx,
  isEncryptedOoxml as isEncryptedPptx,
  OoxmlDecryptError as PptxDecryptError,
  type OoxmlDecryptFailReason as PptxDecryptFailReason,
} from '@genoffice/electron-utils'
import { atomicWriteFile, atomicWriteVia } from '@genoffice/electron-utils/atomic-write'
import { savePptx, savePptxToFile, type OpenedPptx } from '@genoffice/pptx-engine'
import type { DeckEncryptionState } from '../shared/ipc'

export { decryptPptx, encryptPptx, isEncryptedPptx, PptxDecryptError, type PptxDecryptFailReason }

// ── Per-session in-memory password state ──────────────────────────────────

interface PasswordIntent {
  password: string | null
  revision: number
}

interface SessionPasswordState {
  /** Password that decrypts the bytes currently on disk (null when plain). */
  diskPassword: string | null
  /** Whether the file currently on disk is encrypted. */
  diskEncrypted: boolean
  /** Pending password change staged via slides:set-password for the next save. */
  desired?: PasswordIntent
}

const sessionPasswords = new WeakMap<object, SessionPasswordState>()
let nextIntentRevision = 1

function stateOf(session: object): SessionPasswordState {
  let state = sessionPasswords.get(session)
  if (!state) {
    state = { diskPassword: null, diskEncrypted: false }
    sessionPasswords.set(session, state)
  }
  return state
}

/** Record the on-disk password for a freshly opened deck (null for plain decks). */
export function rememberDeckPassword(session: object, password: string | null): void {
  const state = stateOf(session)
  state.diskPassword = password
  state.diskEncrypted = password !== null
  state.desired = undefined
}

/** Password for the bytes currently on disk, or null for plain decks. */
export function deckDiskPassword(session: object): string | null {
  return sessionPasswords.get(session)?.diskPassword ?? null
}

/** Whether the file's bytes currently on disk are encrypted. */
export function isDeckDiskEncrypted(session: object): boolean {
  return sessionPasswords.get(session)?.diskEncrypted ?? false
}

/** Effective password that will be used on the next save (staged change or disk password). */
export function effectiveDeckPassword(session: object): string | null {
  const state = sessionPasswords.get(session)
  if (!state) return null
  return state.desired ? state.desired.password : state.diskPassword
}

/** Non-sensitive encryption status safe to send to the renderer. */
export function getDeckEncryptionState(session: object | null | undefined): DeckEncryptionState {
  if (!session) {
    return { encrypted: false, diskEncrypted: false, pendingChange: false }
  }
  const state = sessionPasswords.get(session)
  if (!state) {
    return { encrypted: false, diskEncrypted: false, pendingChange: false }
  }
  const effective = state.desired ? state.desired.password : state.diskPassword
  return {
    encrypted: effective !== null,
    diskEncrypted: state.diskEncrypted,
    pendingChange: state.desired !== undefined,
  }
}

/**
 * Stage the user's desired open password for the next save (`null` removes
 * encryption). Does not alter `diskPassword`, so recovery copies and external
 * reloads continue matching the on-disk file until a save actually lands.
 */
export function setDeckPassword(session: object, password: string | null): void {
  const state = stateOf(session)
  state.desired = { password, revision: nextIntentRevision++ }
}

export interface DeckPasswordSaveSnapshot {
  readonly password: string | null
  readonly intentRevision: number | null
}

/**
 * Snapshot the effective desired password before an async save write begins.
 * A failed write leaves the snapshot uncommitted; a successful write commits
 * these bytes without dropping a newer intent staged during the await.
 */
export function snapshotDeckPassword(session: object): DeckPasswordSaveSnapshot {
  const state = sessionPasswords.get(session)
  if (!state) return { password: null, intentRevision: null }
  if (state.desired) {
    return { password: state.desired.password, intentRevision: state.desired.revision }
  }
  return { password: state.diskPassword, intentRevision: null }
}

/** Commit password state only after the atomic file write succeeds. */
export function commitDeckPasswordSave(session: object, snapshot: DeckPasswordSaveSnapshot): void {
  const state = stateOf(session)
  state.diskPassword = snapshot.password
  state.diskEncrypted = snapshot.password !== null
  if (state.desired && state.desired.revision === snapshot.intentRevision) {
    state.desired = undefined
  }
}

/** Drop all in-memory password state when a session is torn down. */
export function forgetDeckPassword(session: object): void {
  sessionPasswords.delete(session)
}

/**
 * Prepare crash-recovery bytes using only the password for the current on-disk
 * file. Returning `null` is deliberate:
 * - For a disk-encrypted deck whose password is missing, skipping recovery is
 *   safer than ever writing plaintext.
 * - For a deck with a newly staged password that has not yet been saved to disk,
 *   skipping plaintext recovery prevents leaking content the user asked to protect.
 */
export function prepareRecoveryPptx(session: object, plainBytes: Buffer): Buffer | null {
  const state = sessionPasswords.get(session)
  if (!state) return plainBytes
  if (state.diskEncrypted) {
    return state.diskPassword ? encryptPptx(plainBytes, state.diskPassword) : null
  }
  // Plain/untitled deck with a staged password not yet saved to disk: never write plaintext
  if (state.desired && state.desired.password !== null) return null
  return plainBytes
}

/** Decrypt an encrypted crash-recovery copy using the current on-disk password. */
export async function decryptRecoveryPptx(session: object, bytes: Buffer): Promise<Buffer> {
  if (!isEncryptedPptx(bytes)) return bytes
  const password = deckDiskPassword(session)
  if (!password) {
    throw new PptxDecryptError('unsupported', 'missing password for encrypted recovery copy')
  }
  return decryptPptx(bytes, password)
}

/**
 * Write a deck atomically to `filePath`. Plain decks stream through
 * `atomicWriteVia` + `savePptxToFile`; password-protected decks serialize,
 * encrypt with Office Agile AES-256, and land via `atomicWriteFile`.
 */
export async function writeDeckFileWithPassword(
  opened: OpenedPptx,
  filePath: string,
  password: string | null,
): Promise<void> {
  if (password === null) {
    await atomicWriteVia(filePath, (tmp) => savePptxToFile(opened, tmp))
    return
  }
  const plain = Buffer.from(await savePptx(opened))
  const encrypted = encryptPptx(plain, password)
  await atomicWriteFile(filePath, encrypted)
}

// ── Pending encrypted-open authorization per renderer webContents ─────────

const pendingDecryptByWc = new Map<number, string>()

/** Remember an encrypted file path this renderer was just prompted to unlock. */
export function rememberPendingDecrypt(wcId: number, filePath: string): void {
  pendingDecryptByWc.set(wcId, resolve(filePath))
}

/** True when `filePath` matches the encrypted file awaiting a password for `wcId`. */
export function isPendingDecrypt(wcId: number, filePath: string): boolean {
  const pending = pendingDecryptByWc.get(wcId)
  return pending !== undefined && pending === resolve(filePath)
}

/** Clear any pending encrypted-open authorization for `wcId`. */
export function clearPendingDecrypt(wcId: number): void {
  pendingDecryptByWc.delete(wcId)
}
