import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

interface Published {
  capture: () => unknown
  restore: (state: unknown, last: boolean) => boolean
}

let listeners: Map<string, (event: unknown) => void>
let page: { __mifolioViewState?: Published; addEventListener: unknown }
let publishViewState: typeof import('../src/view-state').publishViewState

/** an input event as the page would deliver it */
function input(type: string, detail: { key?: string; inDialog?: boolean } = {}): void {
  listeners.get(type)!({
    key: detail.key,
    target: { closest: () => (detail.inDialog ? {} : null) },
  })
}

beforeEach(async () => {
  vi.resetModules()
  listeners = new Map()
  page = {
    addEventListener: (type: string, listener: (event: unknown) => void) =>
      listeners.set(type, listener),
  }
  vi.stubGlobal('window', page)
  ;({ publishViewState } = await import('../src/view-state'))
})

afterEach(() => vi.unstubAllGlobals())

function publish(apply: (state: unknown) => string | null): Published {
  publishViewState({ capture: () => ({ top: 7 }), apply })
  return page.__mifolioViewState!
}

describe('publishViewState', () => {
  it('captures through the editor', () => {
    expect(publish(() => null).capture()).toEqual({ top: 7 })
  })

  it('counts as restored once the layout it was applied to holds still', () => {
    const layouts = [null, null, 'short', 'tall', 'tall', 'tall']
    const hook = publish(() => layouts.shift()!)
    const replies = [1, 2, 3, 4, 5, 6].map(() => hook.restore({}, false))
    expect(replies).toEqual([false, false, false, false, false, true])
  })

  it('gives up waiting on the last call, after one more try', () => {
    const apply = vi.fn(() => null)
    expect(publish(apply).restore({ top: 1 }, true)).toBe(true)
    expect(apply).toHaveBeenCalledWith({ top: 1 })
  })

  it.each(['wheel', 'pointerdown', 'keydown'])('leaves the reader alone after %s', (type) => {
    const apply = vi.fn(() => 'layout')
    const hook = publish(apply)
    input(type, { key: 'ArrowDown' })
    expect(hook.restore({}, false)).toBe(true)
    expect(apply).not.toHaveBeenCalled()
  })

  it('does not take a password prompt or a lone modifier for reading', () => {
    const apply = vi.fn(() => 'layout')
    const hook = publish(apply)
    input('pointerdown', { inDialog: true })
    input('keydown', { key: 'a', inDialog: true })
    input('keydown', { key: 'Control' })
    expect(hook.restore({}, false)).toBe(false)
    expect(apply).toHaveBeenCalledTimes(1)
  })

  it('keeps watching across re-publishing', () => {
    publish(() => 'layout')
    input('wheel')
    const apply = vi.fn(() => 'layout')
    expect(publish(apply).restore({}, false)).toBe(true)
    expect(apply).not.toHaveBeenCalled()
  })
})
