/**
 * Hide / Show White Space is one preference for every docs tab: a change made
 * in another tab arrives as a `storage` event and must re-render this one at
 * once, not at its next unrelated re-render (a window resize).
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  HIDE_WHITESPACE_KEY,
  isWhitespaceHidden,
  subscribeWhitespacePref,
} from '../src/renderer/whitespace-pref'

/** what another tab's localStorage write looks like from here */
const otherTabWrites = (key: string | null, value: string | null) => {
  if (key === HIDE_WHITESPACE_KEY) {
    if (value === null) localStorage.removeItem(key)
    else localStorage.setItem(key, value)
  }
  window.dispatchEvent(new StorageEvent('storage', { key, newValue: value }))
}

describe('whitespace preference across tabs', () => {
  afterEach(() => localStorage.removeItem(HIDE_WHITESPACE_KEY))

  it('notifies subscribers when another tab changes the key', () => {
    const listener = vi.fn()
    const off = subscribeWhitespacePref(listener)
    otherTabWrites(HIDE_WHITESPACE_KEY, '1')
    expect(listener).toHaveBeenCalledTimes(1)
    expect(isWhitespaceHidden()).toBe(true)
    otherTabWrites(HIDE_WHITESPACE_KEY, null)
    expect(listener).toHaveBeenCalledTimes(2)
    expect(isWhitespaceHidden()).toBe(false)
    off()
  })

  it('ignores other keys, follows a storage clear, stops after unsubscribe', () => {
    const listener = vi.fn()
    const off = subscribeWhitespacePref(listener)
    otherTabWrites('aidocs.somethingElse', 'x')
    expect(listener).not.toHaveBeenCalled()
    otherTabWrites(null, null)
    expect(listener).toHaveBeenCalledTimes(1)
    off()
    otherTabWrites(HIDE_WHITESPACE_KEY, '1')
    expect(listener).toHaveBeenCalledTimes(1)
  })
})
