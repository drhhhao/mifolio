/**
 * The documents the Docs app opens. `.odt`/`.ott`, legacy Word `.doc`/`.dot`,
 * `.rtf` and `.hwp`/`.hwpx` arrive through the import filter, which converts a
 * copy — the same route the shell takes — while `.docx`, `.docm` and `.dotm`
 * open directly as OOXML (without executing macros). The standalone argv route,
 * the external-open guard and the open dialog's picker filter all read this one
 * list instead of drifting apart.
 */

export const OPENABLE_DOC_EXTENSIONS = [
  'docx',
  'docm',
  'dotm',
  'odt',
  'ott',
  'doc',
  'dot',
  'rtf',
  'hwpx',
  'hwp',
] as const

const OPENABLE_DOC_PATTERN = new RegExp(`\\.(${OPENABLE_DOC_EXTENSIONS.join('|')})$`, 'i')
const NATIVE_OOXML_DOC_PATTERN = /\.(docx|docm|dotm)$/i
const MACRO_ENABLED_DOC_PATTERN = /\.(docm|dotm)$/i

export function isOpenableDocPath(path: string): boolean {
  return OPENABLE_DOC_PATTERN.test(path.trim())
}

/** True for native OOXML Word packages opened directly without format conversion. */
export function isNativeOoxmlDocPath(path: string): boolean {
  return NATIVE_OOXML_DOC_PATTERN.test(path.trim())
}

/** True for macro-enabled Word OOXML packages (.docm / .dotm). Macros are never executed. */
export function isMacroEnabledDocPath(path: string): boolean {
  return MACRO_ENABLED_DOC_PATTERN.test(path.trim())
}

/** Which import filter converts a non-native openable document. */
export type DocImportKind = 'odf' | 'word97' | 'hwp' | 'rtf'

/**
 * The import filter an openable document needs: legacy Word 97-2003
 * `.doc`/`.dot` through doc2docx, ODF text through odf2ooxml, RTF through
 * rtfToDocxBuffer, HWP/HWPX through hwp2docx; native OOXML `.docx`/`.docm`/`.dotm`
 * returns null (no conversion on open).
 */
export function docImportKindForPath(path: string): DocImportKind | null {
  const extension = path
    .trim()
    .toLowerCase()
    .match(/\.([a-z0-9]+)$/)?.[1]
  if (extension === 'odt' || extension === 'ott') return 'odf'
  if (extension === 'doc' || extension === 'dot') return 'word97'
  if (extension === 'hwp' || extension === 'hwpx') return 'hwp'
  if (extension === 'rtf') return 'rtf'
  return null
}

export function findOpenableDocPath(argv: readonly string[]): string | null {
  return (
    argv.find((arg) => {
      const value = arg.trim()
      return value.length > 0 && !value.startsWith('-') && isOpenableDocPath(value)
    }) ?? null
  )
}

/**
 * Microsoft Word owner/lock file naming rule (`~$...`):
 * - stem length >= 8: replaces the first 2 characters with `~$`
 * - stem length === 7: replaces the first 1 character with `~$`
 * - stem length <= 6: prepends `~$`
 */
export function primaryOfficeLockFileName(fileName: string): string {
  const dot = fileName.lastIndexOf('.')
  const stem = dot > 0 ? fileName.slice(0, dot) : fileName
  const ext = dot > 0 ? fileName.slice(dot) : ''
  if (stem.length >= 8) return `~$${stem.slice(2)}${ext}`
  if (stem.length === 7) return `~$${stem.slice(1)}${ext}`
  return `~$${fileName}`
}

/**
 * Candidate `~$` lock filenames to check beside a document (both MS Word's
 * truncated naming rule and the straightforward `~$<filename>` form).
 */
export function officeLockCandidateNames(fileName: string): string[] {
  const primary = primaryOfficeLockFileName(fileName)
  const simple = `~$${fileName}`
  return primary === simple ? [primary] : [primary, simple]
}

/**
 * Encode an Office-compatible 162-byte `~$` owner lockfile payload containing
 * the length-prefixed ASCII owner name (bytes 0..53) and UTF-16LE owner name (bytes 54..161).
 */
export function encodeOfficeLockContent(ownerName: string): Uint8Array {
  const clean = ownerName.trim().slice(0, 52) || 'GenOffice'
  const buf = new Uint8Array(162)
  // ASCII section: byte 0 = length, followed by ASCII bytes
  const asciiBytes: number[] = []
  for (let i = 0; i < clean.length && asciiBytes.length < 52; i++) {
    const code = clean.charCodeAt(i)
    asciiBytes.push(code >= 0x20 && code <= 0x7e ? code : 0x3f)
  }
  buf[0] = asciiBytes.length
  for (let i = 0; i < asciiBytes.length; i++) buf[1 + i] = asciiBytes[i]!
  // UTF-16LE section starting at byte 54: byte 54 = char count, bytes 55..56 = 0, then UTF-16LE
  const u16Len = Math.min(clean.length, 52)
  buf[54] = u16Len
  for (let i = 0; i < u16Len; i++) {
    const code = clean.charCodeAt(i)
    buf[56 + i * 2] = code & 0xff
    buf[56 + i * 2 + 1] = (code >> 8) & 0xff
  }
  return buf
}

/**
 * Extract the owner username from an MS Office `~$` lockfile buffer.
 * Returns null if the buffer cannot be decoded into a non-empty name.
 */
export function parseOfficeLockOwner(bytes: Uint8Array): string | null {
  if (!bytes || bytes.length < 2) return null
  // Prefer UTF-16LE section when present and well-formed (supports Unicode usernames)
  if (bytes.length >= 58) {
    const u16Count = bytes[54] ?? 0
    if (u16Count > 0 && u16Count <= 52 && 56 + u16Count * 2 <= bytes.length) {
      let decoded = ''
      let valid = true
      for (let i = 0; i < u16Count; i++) {
        const unit = (bytes[56 + i * 2] ?? 0) | ((bytes[56 + i * 2 + 1] ?? 0) << 8)
        if (unit === 0 || unit < 0x20) {
          valid = false
          break
        }
        decoded += String.fromCharCode(unit)
      }
      if (valid && decoded.trim()) return decoded.trim()
    }
  }
  // Fallback to length-prefixed ASCII section at offset 0
  const asciiLen = bytes[0] ?? 0
  if (asciiLen > 0 && asciiLen <= 52 && 1 + asciiLen <= bytes.length) {
    let out = ''
    for (let i = 0; i < asciiLen; i++) {
      const b = bytes[1 + i] ?? 0
      if (b === 0) break
      if (b >= 0x20 && b <= 0x7e) out += String.fromCharCode(b)
    }
    if (out.trim()) return out.trim()
  }
  return null
}
