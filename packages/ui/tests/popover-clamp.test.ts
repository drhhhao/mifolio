/** @vitest-environment jsdom */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import {
  clampAbsolutePopoverX,
  clampFixedPopover,
  computePopoverClampX,
  computePopoverClampY,
} from '../src/popover-clamp'

function mockBox(
  el: HTMLElement,
  opts: {
    position: 'fixed' | 'absolute'
    baseLeft: number
    baseTop: number
    width: number
    height: number
    rightAnchored?: boolean
    bottomAnchored?: boolean
  },
): void {
  el.style.position = opts.position
  Object.defineProperty(el, 'offsetWidth', { configurable: true, get: () => opts.width })
  Object.defineProperty(el, 'offsetHeight', { configurable: true, get: () => opts.height })
  el.getBoundingClientRect = () => {
    const ml = parseFloat(el.style.marginLeft) || 0
    const mr = parseFloat(el.style.marginRight) || 0
    const mt = parseFloat(el.style.marginTop) || 0
    const mb = parseFloat(el.style.marginBottom) || 0
    const left = opts.baseLeft + (opts.rightAnchored ? -mr : ml)
    const top = opts.baseTop + (opts.bottomAnchored ? -mb : mt)
    return {
      left,
      top,
      right: left + opts.width,
      bottom: top + opts.height,
      width: opts.width,
      height: opts.height,
      x: left,
      y: top,
      toJSON: () => ({}),
    } as DOMRect
  }
}

describe('popover-clamp', () => {
  let el: HTMLDivElement

  beforeEach(() => {
    Object.defineProperty(document.documentElement, 'clientWidth', {
      configurable: true,
      value: 1000,
    })
    Object.defineProperty(document.documentElement, 'clientHeight', {
      configurable: true,
      value: 700,
    })
    el = document.createElement('div')
    document.body.appendChild(el)
  })

  afterEach(() => {
    el.remove()
  })

  it('computes X and Y clamp deltas against viewport edges', () => {
    expect(computePopoverClampX(100, 200, 1000)).toBe(0)
    expect(computePopoverClampX(-30, 200, 1000)).toBe(38)
    expect(computePopoverClampX(860, 200, 1000)).toBe(-68)

    expect(computePopoverClampY(100, 300, 700)).toBe(0)
    expect(computePopoverClampY(-20, 300, 700)).toBe(28)
    expect(computePopoverClampY(480, 300, 700)).toBe(-88)
  })

  it('clamps left/top anchored fixed popovers via marginLeft/marginTop', () => {
    mockBox(el, { position: 'fixed', baseLeft: -25, baseTop: 500, width: 220, height: 260 })
    clampFixedPopover(el)
    expect(el.style.marginLeft).toBe('33px')
    expect(el.style.marginTop).toBe('-68px')
    expect(el.getBoundingClientRect().left).toBe(8)
    expect(el.getBoundingClientRect().bottom).toBe(692)
  })

  it('falls back to marginRight/marginBottom when popover is right/bottom anchored (flip-inline/flip-block)', () => {
    mockBox(el, {
      position: 'fixed',
      baseLeft: -40,
      baseTop: -24,
      width: 240,
      height: 220,
      rightAnchored: true,
      bottomAnchored: true,
    })
    clampFixedPopover(el)
    expect(el.style.marginLeft).toBe('')
    expect(el.style.marginRight).toBe('-48px')
    expect(el.style.marginTop).toBe('')
    expect(el.style.marginBottom).toBe('-32px')
    expect(el.getBoundingClientRect().left).toBe(8)
    expect(el.getBoundingClientRect().top).toBe(8)
  })

  it('clamps position: absolute popovers horizontally inside the viewport', () => {
    mockBox(el, { position: 'absolute', baseLeft: 820, baseTop: 40, width: 280, height: 200 })
    clampAbsolutePopoverX(el)
    expect(el.style.marginLeft).toBe('-108px')
    expect(el.getBoundingClientRect().right).toBe(992)
  })
})
