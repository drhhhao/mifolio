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

/**
 * Every docs tab (and the preloaded spare view) is its own document sharing
 * this localStorage, and setWhitespaceHidden only notifies its own tab. The
 * `storage` event carries another tab's write: without it a tab kept drawing
 * the old state until some unrelated re-render (a window resize) re-read the
 * key and the gaps between pages appeared or vanished out of nowhere.
 */
const onStorage = (e: StorageEvent): void => {
  if (e.key !== HIDE_WHITESPACE_KEY && e.key !== null) return
  for (const listener of listeners) listener()
}

export function subscribeWhitespacePref(listener: () => void): () => void {
  if (listeners.size === 0 && typeof window !== 'undefined')
    window.addEventListener('storage', onStorage)
  listeners.add(listener)
  return () => {
    listeners.delete(listener)
    if (listeners.size === 0 && typeof window !== 'undefined')
      window.removeEventListener('storage', onStorage)
  }
}

export function useWhitespaceHidden(): boolean {
  return useSyncExternalStore(subscribeWhitespacePref, isWhitespaceHidden, () => false)
}
