/**
 * Viewport boundary clamping for fixed/CSS-anchored and absolute popovers.
 *
 * Chromium evaluates `position-anchor` in unscrolled layout space and applies
 * `-scrollLeft` / `-scrollTop` after `position-try-fallbacks`, so a trigger
 * scrolled partially past a scrollport edge can push its fixed popover outside
 * the viewport (`x < 0` or `y < 0` or past the right/bottom edge).
 *
 * Clamping via `marginLeft`/`marginRight` and `marginTop`/`marginBottom` keeps
 * popovers fully inside the viewport without touching `transform` (owned by
 * entrance/exit keyframes) and without creating a containing block.
 */
import { useEffect, useLayoutEffect, type RefObject } from 'react'

export const POPOVER_VIEWPORT_MARGIN = 8

export function computePopoverClampX(
  baseLeft: number,
  width: number,
  viewportWidth: number,
  margin = POPOVER_VIEWPORT_MARGIN,
): number {
  if (width <= 0 || viewportWidth <= 0) return 0
  let dx = 0
  const baseRight = baseLeft + width
  if (baseRight > viewportWidth - margin) {
    dx = viewportWidth - margin - baseRight
  }
  if (baseLeft + dx < margin) {
    dx = margin - baseLeft
  }
  return Math.round(dx)
}

export function computePopoverClampY(
  baseTop: number,
  height: number,
  viewportHeight: number,
  margin = POPOVER_VIEWPORT_MARGIN,
): number {
  if (height <= 0 || viewportHeight <= 0) return 0
  let dy = 0
  const baseBottom = baseTop + height
  if (baseBottom > viewportHeight - margin) {
    dy = viewportHeight - margin - baseBottom
  }
  if (baseTop + dy < margin) {
    dy = margin - baseTop
  }
  return Math.round(dy)
}

function unscaledRectOrigin(
  el: HTMLElement,
  cs: CSSStyleDeclaration,
  rect: DOMRect,
  layoutW: number,
  layoutH: number,
): { left: number; top: number } {
  let left = rect.left
  let top = rect.top
  const parts = cs.transformOrigin.split(/\s+/)
  if (Math.abs(layoutW - rect.width) > 0.5) {
    const scaleX = rect.width / layoutW
    const oxRaw = parseFloat(parts[0] ?? '')
    const ox = Number.isFinite(oxRaw) ? oxRaw : layoutW / 2
    left = rect.left - ox * (1 - scaleX)
  }
  if (Math.abs(layoutH - rect.height) > 0.5) {
    const scaleY = rect.height / layoutH
    const oyRaw = parseFloat(parts[1] ?? '')
    const oy = Number.isFinite(oyRaw) ? oyRaw : layoutH / 2
    top = rect.top - oy * (1 - scaleY)
  }
  return { left, top }
}

function applyAxisMargin(
  el: HTMLElement,
  axis: 'x' | 'y',
  delta: number,
  prevDelta: number,
  beforeEdge: number,
): void {
  const startProp = axis === 'x' ? 'marginLeft' : 'marginTop'
  const endProp = axis === 'x' ? 'marginRight' : 'marginBottom'
  const edgeKey = axis === 'x' ? 'left' : 'top'
  const dataValKey = axis === 'x' ? 'mifolioClampX' : 'mifolioClampY'
  const dataPropKey = axis === 'x' ? 'mifolioClampXProp' : 'mifolioClampYProp'

  if (delta === 0) {
    delete el.dataset[dataValKey]
    delete el.dataset[dataPropKey]
    el.style[startProp] = ''
    el.style[endProp] = ''
    return
  }

  const preferred = el.dataset[dataPropKey] === 'end' ? 'end' : 'start'
  const expectedMove = delta - prevDelta

  const setStart = () => {
    el.style[endProp] = ''
    el.style[startProp] = `${delta}px`
  }
  const setEnd = () => {
    el.style[startProp] = ''
    el.style[endProp] = `${-delta}px`
  }

  if (preferred === 'end') setEnd()
  else setStart()

  // Verify the chosen margin edge actually moved the box; right-aligned or
  // `flip-inline` / `flip-block` popovers resolve against `right` / `bottom`
  // where `marginLeft` / `marginTop` has no effect.
  if (Math.abs(expectedMove) >= 1) {
    const afterFirst = el.getBoundingClientRect()[edgeKey]
    if (Math.abs(afterFirst - beforeEdge) < 0.5) {
      if (preferred === 'end') setStart()
      else setEnd()
      const afterSecond = el.getBoundingClientRect()[edgeKey]
      if (Math.abs(afterSecond - beforeEdge) >= 0.5) {
        el.dataset[dataPropKey] = preferred === 'end' ? 'start' : 'end'
      } else {
        // Non-layout environment (e.g. jsdom): keep start margin deterministic.
        setStart()
        el.dataset[dataPropKey] = 'start'
      }
    } else {
      el.dataset[dataPropKey] = preferred
    }
  } else {
    el.dataset[dataPropKey] = preferred
  }

  el.dataset[dataValKey] = String(delta)
}

export function resetPopoverClamp(el: HTMLElement): void {
  if (el.dataset.mifolioClampX !== undefined || el.dataset.mifolioClampXProp !== undefined) {
    delete el.dataset.mifolioClampX
    delete el.dataset.mifolioClampXProp
    el.style.marginLeft = ''
    el.style.marginRight = ''
  }
  if (el.dataset.mifolioClampY !== undefined || el.dataset.mifolioClampYProp !== undefined) {
    delete el.dataset.mifolioClampY
    delete el.dataset.mifolioClampYProp
    el.style.marginTop = ''
    el.style.marginBottom = ''
  }
}

/**
 * Clamps a `position: fixed` popover inside the viewport along both X and Y axes.
 * Supports both `left`/`top`-anchored and `right`/`bottom`-anchored (including
 * `flip-inline` / `flip-block`) popovers without touching `transform`.
 */
export function clampFixedPopover(
  el: HTMLElement,
  options: { readonly margin?: number; readonly clampY?: boolean } = {},
): void {
  const margin = options.margin ?? POPOVER_VIEWPORT_MARGIN
  const clampY = options.clampY ?? true
  const cs = getComputedStyle(el)
  if (cs.position !== 'fixed' || cs.display === 'none' || cs.visibility === 'hidden') return

  const layoutW = el.offsetWidth
  const layoutH = el.offsetHeight
  if (layoutW <= 0 || layoutH <= 0) return

  const rect = el.getBoundingClientRect()
  if (rect.width <= 0 || rect.height <= 0) return

  const { left: unscaledLeft, top: unscaledTop } = unscaledRectOrigin(
    el,
    cs,
    rect,
    layoutW,
    layoutH,
  )

  const prevDx = Number(el.dataset.mifolioClampX || 0) || 0
  const vw = document.documentElement.clientWidth || window.innerWidth
  const dx = computePopoverClampX(unscaledLeft - prevDx, layoutW, vw, margin)
  if (dx !== prevDx) {
    applyAxisMargin(el, 'x', dx, prevDx, rect.left)
  }

  if (clampY) {
    const prevDy = Number(el.dataset.mifolioClampY || 0) || 0
    const vh = document.documentElement.clientHeight || window.innerHeight
    const dy = computePopoverClampY(unscaledTop - prevDy, layoutH, vh, margin)
    if (dy !== prevDy) {
      applyAxisMargin(el, 'y', dy, prevDy, rect.top)
    }
  }
}

/**
 * Clamps a `position: absolute` popover horizontally inside the viewport.
 */
export function clampAbsolutePopoverX(el: HTMLElement, margin = POPOVER_VIEWPORT_MARGIN): void {
  const cs = getComputedStyle(el)
  if (cs.position !== 'absolute' || cs.display === 'none' || cs.visibility === 'hidden') return

  const layoutW = el.offsetWidth
  const layoutH = el.offsetHeight
  if (layoutW <= 0) return

  const rect = el.getBoundingClientRect()
  if (rect.width <= 0) return

  const { left: unscaledLeft } = unscaledRectOrigin(el, cs, rect, layoutW, layoutH || rect.height)
  const prevDx = Number(el.dataset.mifolioClampX || 0) || 0
  const vw = document.documentElement.clientWidth || window.innerWidth
  const dx = computePopoverClampX(unscaledLeft - prevDx, layoutW, vw, margin)
  if (dx !== prevDx) {
    applyAxisMargin(el, 'x', dx, prevDx, rect.left)
  }
}

const useIsomorphicLayoutEffect = typeof window !== 'undefined' ? useLayoutEffect : useEffect

/**
 * React hook that keeps a `position: fixed` popover element clamped within the
 * viewport whenever it opens, scrolls, resizes, or settles after entrance animation.
 */
export function useFixedPopoverClamp(
  ref: RefObject<HTMLElement | null>,
  active: boolean,
  options: { readonly margin?: number; readonly clampY?: boolean } = {},
): void {
  const margin = options.margin ?? POPOVER_VIEWPORT_MARGIN
  const clampY = options.clampY ?? true

  useIsomorphicLayoutEffect(() => {
    if (!active) return
    const el = ref.current
    if (!el) return

    const run = (): void => {
      if (ref.current) clampFixedPopover(ref.current, { margin, clampY })
    }

    run()
    let raf = 0
    const schedule = (): void => {
      if (!raf) {
        raf = requestAnimationFrame(() => {
          raf = 0
          run()
        })
      }
    }

    window.addEventListener('resize', schedule, { passive: true })
    window.addEventListener('scroll', schedule, { capture: true, passive: true })
    el.addEventListener('animationend', run)

    return () => {
      if (raf) cancelAnimationFrame(raf)
      window.removeEventListener('resize', schedule)
      window.removeEventListener('scroll', schedule, true)
      el.removeEventListener('animationend', run)
    }
  }, [ref, active, margin, clampY])
}

/**
 * React hook that keeps a `position: absolute` popover horizontally inside the viewport.
 */
export function useAbsolutePopoverClampX(
  ref: RefObject<HTMLElement | null>,
  active: boolean,
  margin = POPOVER_VIEWPORT_MARGIN,
): void {
  useIsomorphicLayoutEffect(() => {
    if (!active) return
    const el = ref.current
    if (!el) return

    const run = (): void => {
      if (ref.current) clampAbsolutePopoverX(ref.current, margin)
    }

    run()
    let raf = 0
    const schedule = (): void => {
      if (!raf) {
        raf = requestAnimationFrame(() => {
          raf = 0
          run()
        })
      }
    }

    window.addEventListener('resize', schedule, { passive: true })
    el.addEventListener('animationend', run)

    return () => {
      if (raf) cancelAnimationFrame(raf)
      window.removeEventListener('resize', schedule)
      el.removeEventListener('animationend', run)
    }
  }, [ref, active, margin])
}
