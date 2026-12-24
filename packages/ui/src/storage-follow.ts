import { useEffect, useRef } from 'react'

/**
 * Every open document of an app is its own window sharing one localStorage.
 * A preference kept in React state there is read once, so a change made in
 * another window never reaches the ones already open. This calls `onChange`
 * when another window writes one of `keys` (or clears the storage), so the
 * caller can re-read the stored value into its state. Writes made in this
 * window do not fire it: the `storage` event only reaches the other windows.
 */
export function useStorageFollow(keys: string | readonly string[], onChange: () => void): void {
  const onChangeRef = useRef(onChange)
  onChangeRef.current = onChange
  const sig = typeof keys === 'string' ? keys : keys.join('\n')
  useEffect(() => {
    const watched = new Set(sig.split('\n'))
    const onStorage = (e: StorageEvent): void => {
      if (e.key === null || watched.has(e.key)) onChangeRef.current()
    }
    window.addEventListener('storage', onStorage)
    return () => window.removeEventListener('storage', onStorage)
  }, [sig])
}
