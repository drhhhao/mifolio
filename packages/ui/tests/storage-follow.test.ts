/** @vitest-environment jsdom */
/**
 * A preference another window of the app changes must reach the windows that
 * are already open: useStorageFollow fires on that window's storage write.
 */
import { act, createElement, useState } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { useStorageFollow } from '../src/storage-follow'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  localStorage.clear()
  vi.unstubAllGlobals()
})

/** what another window's localStorage write looks like from here */
const otherWindowWrites = (key: string | null, value: string | null): void => {
  if (key !== null) {
    if (value === null) localStorage.removeItem(key)
    else localStorage.setItem(key, value)
  }
  window.dispatchEvent(new StorageEvent('storage', { key, newValue: value }))
}

function Probe({ keys }: { keys: string | readonly string[] }) {
  const read = () => localStorage.getItem('pref.a') ?? '-'
  const [value, setValue] = useState(read)
  useStorageFollow(keys, () => setValue(read()))
  return createElement('span', null, value)
}

it('re-reads the value when another window writes a watched key', () => {
  act(() => root.render(createElement(Probe, { keys: 'pref.a' })))
  expect(host.textContent).toBe('-')
  act(() => otherWindowWrites('pref.a', 'on'))
  expect(host.textContent).toBe('on')
  act(() => otherWindowWrites('pref.a', null))
  expect(host.textContent).toBe('-')
})

it('ignores other keys, follows a storage clear, accepts a key list', () => {
  const onChange = vi.fn()
  function Counter() {
    useStorageFollow(['pref.a', 'pref.b'], onChange)
    return null
  }
  act(() => root.render(createElement(Counter)))
  act(() => otherWindowWrites('pref.other', 'x'))
  expect(onChange).not.toHaveBeenCalled()
  act(() => otherWindowWrites('pref.b', '1'))
  act(() => otherWindowWrites(null, null))
  expect(onChange).toHaveBeenCalledTimes(2)
})

it('stops listening once unmounted', () => {
  const onChange = vi.fn()
  function Counter() {
    useStorageFollow('pref.a', onChange)
    return null
  }
  act(() => root.render(createElement(Counter)))
  act(() => root.render(null))
  act(() => otherWindowWrites('pref.a', '1'))
  expect(onChange).not.toHaveBeenCalled()
})
