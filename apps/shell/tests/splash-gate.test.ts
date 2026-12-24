import { describe, expect, it, vi } from 'vitest'
import { createSplashGate } from '../src/main/splash-gate'

function harness() {
  const timers: Array<{ fn: () => void; ms: number; cleared: boolean }> = []
  const onRelease = vi.fn()
  const gate = createSplashGate({
    onRelease,
    claimTimeoutMs: 100,
    playTimeoutMs: 200,
    setTimer: (fn, ms) => {
      const t = { fn, ms, cleared: false }
      timers.push(t)
      return t
    },
    clearTimer: (h) => {
      ;(h as { cleared: boolean }).cleared = true
    },
  })
  const fire = () => timers.filter((t) => !t.cleared).forEach((t) => t.fn())
  return { gate, onRelease, timers, fire }
}

describe('splash gate', () => {
  it('plays once: the first claim after arm wins, every later one does not', () => {
    const { gate, onRelease } = harness()
    gate.arm()
    expect(gate.covering()).toBe(true)
    expect(gate.claim()).toBe(true)
    expect(gate.covering()).toBe(true)
    gate.done()
    expect(gate.covering()).toBe(false)
    expect(onRelease).toHaveBeenCalledTimes(1)
    // a reload, a re-created window
    expect(gate.claim()).toBe(false)
    gate.arm()
    expect(gate.claim()).toBe(false)
    expect(onRelease).toHaveBeenCalledTimes(1)
  })

  it('never plays when it was not armed (tray start, E2E)', () => {
    const { gate, onRelease } = harness()
    expect(gate.covering()).toBe(false)
    expect(gate.claim()).toBe(false)
    expect(onRelease).not.toHaveBeenCalled()
  })

  it('lifts the cover when the renderer never claims', () => {
    const { gate, onRelease, fire } = harness()
    gate.arm()
    fire()
    expect(gate.covering()).toBe(false)
    expect(onRelease).toHaveBeenCalledTimes(1)
    expect(gate.claim()).toBe(false)
  })

  it('lifts the cover when a claimed splash never reports done', () => {
    const { gate, onRelease, timers, fire } = harness()
    gate.arm()
    gate.claim()
    expect(timers[0]!.cleared).toBe(true)
    expect(timers[1]!.ms).toBe(200)
    fire()
    expect(gate.covering()).toBe(false)
    expect(onRelease).toHaveBeenCalledTimes(1)
    gate.done()
    expect(onRelease).toHaveBeenCalledTimes(1)
  })
})
