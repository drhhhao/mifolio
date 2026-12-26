// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  SIDEBAR_MOTION_KEY,
  registerSidebarMotionTarget,
  type SidebarMotionRuntime,
} from '../src/sidebar-motion'

function getRuntime(): SidebarMotionRuntime | undefined {
  return (window as unknown as Record<symbol, SidebarMotionRuntime | undefined>)[SIDEBAR_MOTION_KEY]
}

describe('registerSidebarMotionTarget', () => {
  afterEach(() => {
    document.body.innerHTML = ''
    delete (window as unknown as Record<symbol, unknown>)[SIDEBAR_MOTION_KEY]
  })

  it('registers under non-enumerable Symbol key with zero globalThis.__ exposure', () => {
    const el = document.createElement('div')
    document.body.appendChild(el)
    const onTransitionActive = vi.fn()

    const unregister = registerSidebarMotionTarget({
      getElements: () => [el],
      onTransitionActive,
    })

    expect(getRuntime()).toBeDefined()
    expect(Object.keys(window).some((k) => k.includes('sidebarMotion'))).toBe(false)
    expect(getRuntime()!.hasTarget()).toBe(true)

    getRuntime()!.setTransitionActive(true)
    getRuntime()!.setTransitionActive(true) // idempotent
    expect(onTransitionActive).toHaveBeenCalledTimes(1)
    expect(onTransitionActive).toHaveBeenCalledWith(true)

    unregister()
    expect(onTransitionActive).toHaveBeenCalledWith(false)
    expect(getRuntime()).toBeUndefined()
  })

  it('pre-promotes GPU layer on prepareExpand and runs WAAPI cleanly without fill:forwards', async () => {
    const scroller = document.createElement('div')
    const page = document.createElement('div')
    scroller.appendChild(page)
    document.body.appendChild(scroller)

    vi.spyOn(scroller, 'getBoundingClientRect').mockReturnValue({
      left: 0,
      top: 0,
      right: 1316,
      bottom: 760,
      width: 1316,
      height: 760,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    })
    vi.spyOn(page, 'getBoundingClientRect').mockReturnValue({
      left: 258,
      top: 0,
      right: 1058,
      bottom: 760,
      width: 800,
      height: 760,
      x: 258,
      y: 0,
      toJSON: () => ({}),
    })

    const animateCalls: Array<{ keyframes: unknown; options: unknown }> = []
    page.animate = vi.fn((keyframes, options) => {
      animateCalls.push({ keyframes, options })
      return {
        cancel: vi.fn(),
        finished: Promise.resolve(),
      } as unknown as Animation
    })

    const unregister = registerSidebarMotionTarget({ getElements: () => [page] })
    const rt = getRuntime()!

    await rt.prepareExpand(260)
    expect(page.style.willChange).toBe('transform')
    expect(page.style.transform).toBe('translate3d(0px, 0, 0)')

    expect(rt.startPreparedExpand(100, 'cubic-bezier(0.25, 0.46, 0.45, 0.94)', 0)).toBe(true)
    expect(animateCalls).toHaveLength(1)
    expect(animateCalls[0]!.keyframes).toEqual([
      { transform: 'translate3d(0px, 0, 0)' },
      { transform: 'translate3d(-130px, 0, 0)' },
    ])
    expect(animateCalls[0]!.options).toMatchObject({ duration: 100, delay: 0, fill: 'backwards' })
    expect(page.style.transform).toBe('translate3d(-130px, 0, 0)')

    rt.clear()
    expect(page.style.transform).toBe('')
    expect(page.style.willChange).toBe('')
    unregister()
  })

  it('routes calls cleanly through getDelegate when provided', async () => {
    const delegate = {
      hasTarget: vi.fn(() => true),
      setTransitionActive: vi.fn(() => true),
      armCollapseLock: vi.fn(async () => true),
      waitCollapseLock: vi.fn(async () => true),
      startCollapseGlide: vi.fn(() => true),
      armCollapseCommitClear: vi.fn(() => false),
      prepareExpand: vi.fn(async () => true),
      startPreparedExpand: vi.fn(() => true),
      reverseToClosed: vi.fn(() => true),
      armExpandCommitClear: vi.fn(() => true),
      clear: vi.fn(() => true),
    }
    const unregister = registerSidebarMotionTarget({
      getElements: () => [],
      getDelegate: () => delegate,
    })
    const rt = getRuntime()!
    expect(rt.hasTarget()).toBe(true)
    expect(await rt.prepareExpand(260, true)).toBe(true)
    expect(delegate.prepareExpand).toHaveBeenCalledWith(260, true)
    unregister()
    expect(delegate.clear).toHaveBeenCalled()
  })
})
