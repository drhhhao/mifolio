import type { TabKind } from '../shared/tabs-api'

/**
 * Document kinds that receive Office-style incrementing untitled names per
 * session (e.g. Document1, Book1, Presentation1).
 */
export type UntitledDocumentKind =
  | 'docs'
  | 'sheets'
  | 'slides'
  | 'markdown'
  | 'html'
  | 'whiteboard'
  | 'pdf'

const UNTITLED_KINDS: ReadonlySet<string> = new Set<UntitledDocumentKind>([
  'docs',
  'sheets',
  'slides',
  'markdown',
  'html',
  'whiteboard',
  'pdf',
])

export function isUntitledDocumentKind(kind: TabKind): kind is UntitledDocumentKind {
  return UNTITLED_KINDS.has(kind)
}

export interface UntitledNameCounter {
  /** Allocate the next numbered name for `kind` (starting at 1 per session). */
  next(kind: UntitledDocumentKind, baseName: string): string
  /**
   * Allocate the next numbered name for `kind` that is not marked taken by
   * `isTaken` (for example, an existing file in the default save folder or an
   * active unsaved workbook suggestion).
   */
  nextAvailable(
    kind: UntitledDocumentKind,
    baseName: string,
    isTaken: (candidate: string) => boolean,
  ): string
  /** Reset all per-kind counters (tests). */
  reset(): void
}

const MAX_ATTEMPTS = 10_000

export function createUntitledNameCounter(): UntitledNameCounter {
  const counters = new Map<UntitledDocumentKind, number>()

  return {
    next(kind, baseName) {
      const n = (counters.get(kind) ?? 0) + 1
      counters.set(kind, n)
      return `${baseName}${n}`
    },
    nextAvailable(kind, baseName, isTaken) {
      let n = (counters.get(kind) ?? 0) + 1
      for (let attempt = 0; attempt < MAX_ATTEMPTS; attempt++, n++) {
        const candidate = `${baseName}${n}`
        if (!isTaken(candidate)) {
          counters.set(kind, n)
          return candidate
        }
      }
      counters.set(kind, n)
      return `${baseName}${n}`
    },
    reset() {
      counters.clear()
    },
  }
}

/** Strip a trailing spreadsheet extension for displaying an unsaved recovered workbook tab. */
export function stripSheetExtension(fileName: string): string {
  return fileName.replace(/\.(xlsx|xlsm)$/i, '')
}
