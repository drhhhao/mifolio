import { useSyncExternalStore } from 'react'

/**
 * Word's "Show white space between pages in Print Layout view" (Preferences,
 * View, and double-clicking the gap between pages or the top edge of page 1).
 * A view preference of this machine, never saved into the document.
 */
export const HIDE_WHITESPACE_KEY = 'aidocs.hideWhitespace'

const listeners = new Set<() => void>()

export function isWhitespaceHidden(): boolean {
  try {
    return localStorage.getItem(HIDE_WHITESPACE_KEY) === '1'
  } catch {
    return false
  }
}

export function setWhitespaceHidden(hidden: boolean): void {
  try {
    if (hidden) localStorage.setItem(HIDE_WHITESPACE_KEY, '1')
    else localStorage.removeItem(HIDE_WHITESPACE_KEY)
  } catch {
    /* ignore storage failures in private/restricted modes */
  }
  for (const listener of listeners) listener()
}

export function subscribeWhitespacePref(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function useWhitespaceHidden(): boolean {
  return useSyncExternalStore(subscribeWhitespacePref, isWhitespaceHidden, () => false)
}
