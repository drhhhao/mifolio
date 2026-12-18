// Office progressive zoom stepping: menu/keyboard shortcuts, Ctrl+wheel notches,
// and status-bar +/- buttons all step cleanly by 10 percentage points within 10-400%.
import { describe, expect, it } from 'vitest'
import {
  ZOOM_MAX,
  ZOOM_MIN,
  clampZoom,
  nextPreset,
  notchStep,
  prevPreset,
} from '../src/renderer/zoom-steps'

describe('office progressive zoom steps', () => {
  it('uses the 10% to 400% bounds', () => {
    expect(ZOOM_MIN).toBe(0.1)
    expect(ZOOM_MAX).toBe(4)
  })

  it('steps smoothly by 10 percentage points from clean multiples', () => {
    expect(nextPreset(1)).toBe(1.1)
    expect(prevPreset(1)).toBe(0.9)
    expect(nextPreset(0.5)).toBe(0.6)
    expect(prevPreset(0.6)).toBe(0.5)
    expect(nextPreset(1.5)).toBe(1.6)
    expect(prevPreset(2)).toBe(1.9)
  })

  it('snaps intermediate 1% slider values cleanly to the next/previous 10% boundary', () => {
    expect(nextPreset(1.03)).toBe(1.1)
    expect(prevPreset(1.03)).toBe(1)
    expect(nextPreset(0.66)).toBe(0.7)
    expect(prevPreset(0.66)).toBe(0.6)
    expect(nextPreset(1.234)).toBe(1.3)
    expect(prevPreset(1.234)).toBe(1.2)
  })

  it('treats float noise around a 10% multiple as that multiple', () => {
    expect(nextPreset(0.6 + 1e-9)).toBe(0.7)
    expect(prevPreset(0.6 - 1e-9)).toBe(0.5)
  })

  it('clamps at the ends of the range', () => {
    expect(nextPreset(4)).toBe(4)
    expect(nextPreset(3.95)).toBe(4)
    expect(prevPreset(0.1)).toBe(0.1)
    expect(prevPreset(0.12)).toBe(0.1)
  })
})

describe('notchStep', () => {
  it('moves cleanly to the next/previous 10% step: 50% + one notch is 60%, not 300%', () => {
    expect(notchStep(0.5, 1)).toBeCloseTo(0.6, 10)
    expect(notchStep(0.6, 1)).toBeCloseTo(0.7, 10)
    expect(notchStep(0.5, -1)).toBeCloseTo(0.4, 10)
  })

  it('snaps to whole 10% steps so repeated notches never drift', () => {
    let z = 0.6437
    for (let i = 0; i < 5; i++) z = notchStep(z, 1)
    expect(z).toBe(1.1)
  })

  it('clamps to the 10-400% range', () => {
    expect(notchStep(0.15, -1)).toBe(0.1)
    expect(notchStep(3.95, 1)).toBe(4)
    expect(clampZoom(0)).toBe(0.1)
    expect(clampZoom(9)).toBe(4)
  })
})
