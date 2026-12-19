/**
 * Password-protected `.pptx` encryption lifecycle tests:
 * encrypt -> reject wrong password -> decrypt -> edit -> re-save encrypted ->
 * decrypt & verify edited content -> remove password, plus session state and
 * encrypted crash-recovery copy checks.
 */
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import {
  addElement,
  createBlankPptx,
  openPptx,
  savePptx,
  type TextElement,
} from '@genoffice/pptx-engine'
import { cfbKind } from '../src/main/cfb-sniff'
import {
  clearPendingDecrypt,
  commitDeckPasswordSave,
  deckDiskPassword,
  decryptPptx,
  decryptRecoveryPptx,
  effectiveDeckPassword,
  encryptPptx,
  forgetDeckPassword,
  getDeckEncryptionState,
  isDeckDiskEncrypted,
  isEncryptedPptx,
  isPendingDecrypt,
  PptxDecryptError,
  prepareRecoveryPptx,
  rememberDeckPassword,
  rememberPendingDecrypt,
  setDeckPassword,
  snapshotDeckPassword,
  writeDeckFileWithPassword,
} from '../src/main/pptx-encryption'

const tempDirs: string[] = []

async function makeTempDir(): Promise<string> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-slides-enc-'))
  tempDirs.push(dir)
  return dir
}

afterEach(async () => {
  while (tempDirs.length > 0) {
    const dir = tempDirs.pop()!
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

describe('pptx-encryption end-to-end crypto roundtrip', () => {
  it('encrypts a .pptx, rejects wrong password, decrypts, edits & re-saves encrypted, and verifies content', async () => {
    const dir = await makeTempDir()
    const filePath = join(dir, 'confidential.pptx')

    // 1. Build a real .pptx with initial slide content
    const initial = await openPptx(await createBlankPptx())
    addElement(initial.deck.slides[0]!, {
      kind: 'textbox',
      offset: { x: 914400, y: 914400, cx: 4572000, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'Secret Roadmap', fontSize: 24 }] }],
    })
    const plainBytes = Buffer.from(await savePptx(initial))
    expect(isEncryptedPptx(plainBytes)).toBe(false)

    // 2. Encrypt with Office Agile encryption
    const encryptedBytes = encryptPptx(plainBytes, 'alpha-pass-123')
    expect(isEncryptedPptx(encryptedBytes)).toBe(true)
    expect(cfbKind(encryptedBytes)).toBe('encrypted')

    // 3. Reject wrong password with structured PptxDecryptError
    await expect(decryptPptx(encryptedBytes, 'wrong-password')).rejects.toMatchObject({
      name: 'OoxmlDecryptError',
      reason: 'wrong-password',
    })
    try {
      await decryptPptx(encryptedBytes, 'wrong-password')
      expect.unreachable('should have thrown PptxDecryptError')
    } catch (err) {
      expect(err).toBeInstanceOf(PptxDecryptError)
      expect((err as PptxDecryptError).reason).toBe('wrong-password')
    }

    // 4. Decrypt with correct password and verify initial content
    const decryptedBytes = await decryptPptx(encryptedBytes, 'alpha-pass-123')
    expect(isEncryptedPptx(decryptedBytes)).toBe(false)
    const opened = await openPptx(decryptedBytes)
    const firstText = (opened.deck.slides[0]!.elements[0] as TextElement).text?.paragraphs[0]
      ?.runs[0]?.text
    expect(firstText).toBe('Secret Roadmap')

    // 5. Edit the deck and re-save atomically with a new password
    addElement(opened.deck.slides[0]!, {
      kind: 'textbox',
      offset: { x: 914400, y: 2286000, cx: 4572000, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'Updated Q4 Forecast', fontSize: 18 }] }],
    })
    await writeDeckFileWithPassword(opened, filePath, 'beta-pass-456')

    const onDiskEncrypted = await readFile(filePath)
    expect(isEncryptedPptx(onDiskEncrypted)).toBe(true)

    // Old password must no longer unlock the re-encrypted file
    await expect(decryptPptx(onDiskEncrypted, 'alpha-pass-123')).rejects.toMatchObject({
      reason: 'wrong-password',
    })

    // New password unlocks and preserves both original and edited content
    const reopened = await openPptx(await decryptPptx(onDiskEncrypted, 'beta-pass-456'))
    const texts = reopened.deck.slides[0]!.elements.map(
      (el) => (el as TextElement).text?.paragraphs[0]?.runs[0]?.text,
    )
    expect(texts).toContain('Secret Roadmap')
    expect(texts).toContain('Updated Q4 Forecast')

    // 6. Removing the password writes a plain ZIP back to disk
    await writeDeckFileWithPassword(reopened, filePath, null)
    const onDiskPlain = await readFile(filePath)
    expect(isEncryptedPptx(onDiskPlain)).toBe(false)
    const reopenedPlain = await openPptx(onDiskPlain)
    expect(reopenedPlain.deck.slides[0]!.elements.length).toBe(2)
  })
})

describe('pptx-encryption session password state & recovery safety', () => {
  it('tracks disk vs staged passwords, handles concurrent intents, and wipes on teardown', () => {
    const session = { id: 'session-1' }

    expect(getDeckEncryptionState(session)).toEqual({
      encrypted: false,
      diskEncrypted: false,
      pendingChange: false,
    })

    // Opening an encrypted file records its on-disk password
    rememberDeckPassword(session, 'open-secret')
    expect(deckDiskPassword(session)).toBe('open-secret')
    expect(isDeckDiskEncrypted(session)).toBe(true)
    expect(effectiveDeckPassword(session)).toBe('open-secret')
    expect(getDeckEncryptionState(session)).toEqual({
      encrypted: true,
      diskEncrypted: true,
      pendingChange: false,
    })

    // Staging a new password keeps diskPassword intact until save commits
    setDeckPassword(session, 'next-secret')
    expect(deckDiskPassword(session)).toBe('open-secret')
    expect(effectiveDeckPassword(session)).toBe('next-secret')
    expect(getDeckEncryptionState(session)).toEqual({
      encrypted: true,
      diskEncrypted: true,
      pendingChange: true,
    })

    // Snapshot before save; simulate another password change arriving mid-save
    const snap = snapshotDeckPassword(session)
    expect(snap.password).toBe('next-secret')
    setDeckPassword(session, null)

    // Committing the earlier snapshot commits 'next-secret' on disk while
    // preserving the newer pending removal intent for the following save
    commitDeckPasswordSave(session, snap)
    expect(deckDiskPassword(session)).toBe('next-secret')
    expect(isDeckDiskEncrypted(session)).toBe(true)
    expect(effectiveDeckPassword(session)).toBeNull()
    expect(getDeckEncryptionState(session)).toEqual({
      encrypted: false,
      diskEncrypted: true,
      pendingChange: true,
    })

    // Second save commits removal
    const snap2 = snapshotDeckPassword(session)
    commitDeckPasswordSave(session, snap2)
    expect(deckDiskPassword(session)).toBeNull()
    expect(isDeckDiskEncrypted(session)).toBe(false)
    expect(getDeckEncryptionState(session)).toEqual({
      encrypted: false,
      diskEncrypted: false,
      pendingChange: false,
    })

    // Teardown wipes cached state completely
    rememberDeckPassword(session, 'ephemeral')
    forgetDeckPassword(session)
    expect(deckDiskPassword(session)).toBeNull()
    expect(isDeckDiskEncrypted(session)).toBe(false)
  })

  it('encrypts crash-recovery copies for encrypted sessions and never leaks staged-password plaintext', async () => {
    const plain = Buffer.from(await createBlankPptx())

    // Plain session -> plain recovery bytes
    const plainSession = { id: 'plain' }
    rememberDeckPassword(plainSession, null)
    expect(prepareRecoveryPptx(plainSession, plain)).toBe(plain)

    // Plain session with a staged (unsaved) password -> skips recovery (null) rather than writing plaintext
    setDeckPassword(plainSession, 'future-secret')
    expect(prepareRecoveryPptx(plainSession, plain)).toBeNull()

    // Disk-encrypted session -> recovery copy is encrypted with disk password and decrypts cleanly
    const encSession = { id: 'enc' }
    rememberDeckPassword(encSession, 'disk-secret')
    const recovery = prepareRecoveryPptx(encSession, plain)
    expect(recovery).not.toBeNull()
    expect(isEncryptedPptx(recovery!)).toBe(true)
    const decrypted = await decryptRecoveryPptx(encSession, recovery!)
    expect(decrypted.equals(plain)).toBe(true)
  })

  it('authorizes pending decrypt paths per webContents id', () => {
    const p = join(tmpdir(), 'locked.pptx')
    expect(isPendingDecrypt(42, p)).toBe(false)
    rememberPendingDecrypt(42, p)
    expect(isPendingDecrypt(42, p)).toBe(true)
    expect(isPendingDecrypt(99, p)).toBe(false)
    clearPendingDecrypt(42)
    expect(isPendingDecrypt(42, p)).toBe(false)
  })
})
