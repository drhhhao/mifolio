import { describe, expect, it } from 'vitest'
import {
  DEFAULT_IDLE_MS,
  DEFAULT_MAX_LIVE_TABS,
  pickTabsToSleep,
} from '../src/main/tab-hibernation'

const policy = { maxLiveTabs: 2, idleMs: 10_000 }

describe('the default policy', () => {
  it('leaves only the three most recent tabs awake once the others are five minutes idle', () => {
    const now = 3_600_000
    const ago = (id: string, minutes: number) => ({ id, lastActiveAt: now - minutes * 60_000 })
    const defaults = { maxLiveTabs: DEFAULT_MAX_LIVE_TABS, idleMs: DEFAULT_IDLE_MS }
    // five background tabs beside the one on screen
    const background = [ago('a', 30), ago('b', 20), ago('c', 6), ago('d', 4), ago('e', 1)]
    expect(pickTabsToSleep(background, 6, defaults, now)).toEqual(['a', 'b', 'c'])
  })
})

describe('pickTabsToSleep', () => {
  const now = 100_000
  const idle = (id: string, ago: number) => ({ id, lastActiveAt: now - ago })

  it('returns nothing while the live count is within the cap', () => {
    expect(pickTabsToSleep([idle('a', 60_000)], 2, policy, now)).toEqual([])
  })

  it('sleeps only as many idle tabs as exceed the cap, oldest first', () => {
    const picked = pickTabsToSleep(
      [idle('fresh', 1_000), idle('old', 60_000), idle('older', 90_000)],
      4,
      policy,
      now,
    )
    expect(picked).toEqual(['older', 'old'])
  })

  it('a tab idle for less than idleMs is never picked even when the cap is exceeded', () => {
    expect(pickTabsToSleep([idle('a', 5_000), idle('b', 2_000)], 5, policy, now)).toEqual([])
  })

  it('over budget the single oldest candidate goes regardless of cap and idleness', () => {
    expect(pickTabsToSleep([idle('a', 1_000), idle('b', 3_000)], 1, policy, now, true)).toEqual([
      'b',
    ])
    expect(pickTabsToSleep([], 1, policy, now, true)).toEqual([])
  })
})
