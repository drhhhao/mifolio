import { describe, expect, it } from 'vitest'
import {
  SPRING_PRESETS,
  createAccentBarState,
  createEdgeState,
  edgeStateToRect,
  retargetEdgeState,
  stepAsymmetricEdges,
  stepSpring1D,
} from '../src/spring-indicator'

describe('spring-indicator Plan A magnetic detent physics', () => {
  it('converges accurately to target with and without magnetic detent', () => {
    const configs = [
      { params: SPRING_PRESETS.tab.lead, magnet: SPRING_PRESETS.tab.magnet },
      { params: { stiffness: 320, damping: 28.5 }, magnet: 0 },
      { params: { stiffness: 250, damping: 42 }, magnet: 0.3 },
    ]
    for (const cfg of configs) {
      let pos = 0
      let vel = 0
      for (let i = 0; i < 120; i++) {
        const next = stepSpring1D(pos, vel, 200, cfg.params, 1 / 60, cfg.magnet)
        pos = next.pos
        vel = next.vel
      }
      expect(Math.abs(pos - 200)).toBeLessThan(0.15)
      expect(Math.abs(vel)).toBeLessThan(0.8)
    }
  })

  it('stays consistent across 60Hz and 120Hz frame intervals', () => {
    const cfg = SPRING_PRESETS.tab.lead
    const magnet = SPRING_PRESETS.tab.magnet
    let p60 = 0
    let v60 = 0
    for (let i = 0; i < 12; i++) {
      ;({ pos: p60, vel: v60 } = stepSpring1D(p60, v60, 180, cfg, 1 / 60, magnet))
    }

    let p120 = 0
    let v120 = 0
    for (let i = 0; i < 24; i++) {
      ;({ pos: p120, vel: v120 } = stepSpring1D(p120, v120, 180, cfg, 1 / 120, magnet))
    }

    expect(Math.abs(p60 - p120)).toBeLessThan(0.6)
    expect(Math.abs(v60 - v120)).toBeLessThan(4.0)
  })

  it('stretches leading edge ahead of trailing edge and magnetically snaps with bounded overshoot', () => {
    const state = createEdgeState({ left: 0, top: 5, width: 140, height: 29 }, 'x')
    retargetEdgeState(state, { left: 300, top: 5, width: 140, height: 29 }, 'x')

    expect(state.travelDir).toBe(1)

    let maxWidth = 140
    let maxRight = 0
    let settledAt = -1

    for (let frame = 1; frame <= 80; frame++) {
      const settled = stepAsymmetricEdges(state, SPRING_PRESETS.tab, 1 / 60)
      const rect = edgeStateToRect(state, 'x')
      maxWidth = Math.max(maxWidth, rect.width)
      maxRight = Math.max(maxRight, rect.left + rect.width)
      if (settled) {
        settledAt = frame
        break
      }
    }

    // Dynamic viscous elongation during fast flight
    expect(maxWidth).toBeGreaterThan(155)
    // Magnetic overshoot is felt yet strictly capped
    expect(maxRight).toBeGreaterThan(440)
    expect(maxRight).toBeLessThanOrEqual(440 + SPRING_PRESETS.tab.maxOvershootPx + 0.01)
    // Settles smoothly with Plan A paper-and-ink weight
    expect(settledAt).toBeGreaterThan(12)
    expect(settledAt).toBeLessThanOrEqual(65)
    expect(edgeStateToRect(state, 'x')).toEqual({ left: 300, top: 5, width: 140, height: 29 })
  })

  it('handles mid-flight direction reversal smoothly with preserved momentum', () => {
    const state = createEdgeState({ left: 0, top: 0, width: 120, height: 29 }, 'x')
    retargetEdgeState(state, { left: 400, top: 0, width: 120, height: 29 }, 'x')

    for (let i = 0; i < 6; i++) {
      stepAsymmetricEdges(state, SPRING_PRESETS.tab, 1 / 60)
    }
    expect(state.vEnd).toBeGreaterThan(0)

    retargetEdgeState(state, { left: 0, top: 0, width: 120, height: 29 }, 'x')
    expect(state.travelDir).toBe(-1)

    let settled = false
    for (let i = 0; i < 80; i++) {
      settled = stepAsymmetricEdges(state, SPRING_PRESETS.tab, 1 / 60)
      if (settled) break
    }
    expect(settled).toBe(true)
    expect(edgeStateToRect(state, 'x')).toEqual({ left: 0, top: 0, width: 120, height: 29 })
  })

  it('drives lagged secondary accent bar behind vertical file tree card and locks cleanly', () => {
    const origin = { left: 8, top: 34, width: 244, height: 29 }
    const target = { left: 8, top: 184, width: 244, height: 29 }
    const state = createEdgeState(origin, 'y')
    const accent = createAccentBarState(origin, 5)
    retargetEdgeState(state, target, 'y')
    accent.targetStart = target.top + 5
    accent.targetEnd = target.top + target.height - 5

    let sawAccentLag = false
    let settled = false
    for (let i = 0; i < 80; i++) {
      settled = stepAsymmetricEdges(state, SPRING_PRESETS.treeActive, 1 / 60, accent)
      if (i === 5) {
        // Accent bar lags slightly behind main card's vertical center during flight
        const cardCenter = (state.start + state.end) * 0.5
        const accentCenter = (accent.start + accent.end) * 0.5
        if (accentCenter < cardCenter - 1) sawAccentLag = true
      }
      if (settled) break
    }

    expect(sawAccentLag).toBe(true)
    expect(settled).toBe(true)
    expect(edgeStateToRect(state, 'y')).toEqual(target)
    expect(accent.start).toBe(target.top + 5)
    expect(accent.end).toBe(target.top + target.height - 5)
  })
})
