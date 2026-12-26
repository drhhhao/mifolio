/**
 * Frame-rate-independent 2nd-order damped spring + near-target magnetic detent
 * engine for sliding selection and hover indicators (tabs, file-tree rows,
 * ribbon rail, segmented pills).
 *
 * Calibrated to Mifolio Plan A ("Paper & Ink Damped"):
 * - Asymmetric leading/trailing edges: the leading edge reaches smoothly toward
 *   the destination while the trailing edge follows with heavier viscous drag,
 *   preserving razor-sharp rounded corners at every frame (no scaleX distortion).
 * - Near-target magnetic detent: inside the capture radius, a gentle bell-shaped
 *   pull accelerates the leading edge into the slot with a subtle, strictly
 *   bounded micro-overshoot and clean magnetic lock.
 * - Optional secondary lagged accent bar (`accentRef`): for vertical trees and
 *   navigation rails, the 2px accent bar trails half a beat behind the main
 *   card and stretches subtly along the rail before locking in.
 *
 * All animation updates write directly to DOM styles inside rAF with zero
 * React re-renders per frame and full `prefers-reduced-motion: reduce` support.
 */

import { useEffect, useLayoutEffect, useRef } from 'react'
import type { RefObject } from 'react'

export interface SpringParams {
  /** Spring stiffness k (s^-2, mass = 1). Higher = snappier pull. */
  stiffness: number
  /** Viscous damping c (s^-1, mass = 1). Higher = heavier resistance. */
  damping: number
}

export interface SpringPreset {
  /** Leading edge (direction of travel): smooth reach + magnetic catch. */
  lead: SpringParams
  /** Trailing edge: heavier viscous drag that glides behind and locks shut. */
  trail: SpringParams
  /** Near-target magnetic detent strength (0 = pure spring, ~0.48 = Plan A). */
  magnet: number
  /** Maximum magnetic overshoot past the target edge in CSS pixels. */
  maxOvershootPx: number
}

export type SpringPresetName =
  'tab' | 'tabHover' | 'treeActive' | 'treeHover' | 'segmented' | 'ribbon'

export const SPRING_PRESETS: Readonly<Record<SpringPresetName, SpringPreset>> = {
  /** Plan A · Paper & Ink Damped: weighty horizontal glide + crisp magnetic lock. */
  tab: {
    lead: { stiffness: 320, damping: 28.5 },
    trail: { stiffness: 224, damping: 25.6 },
    magnet: 0.48,
    maxOvershootPx: 3.6,
  },
  /** Subtle pointer-tracking hover pill across inactive tabs. */
  tabHover: {
    lead: { stiffness: 460, damping: 35.5 },
    trail: { stiffness: 350, damping: 32.5 },
    magnet: 0.32,
    maxOvershootPx: 2.0,
  },
  /** Left file-tree active card: Plan A vertical damped glide + magnetic detent. */
  treeActive: {
    lead: { stiffness: 320, damping: 28.5 },
    trail: { stiffness: 224, damping: 25.6 },
    magnet: 0.48,
    maxOvershootPx: 3.2,
  },
  /** Left file-tree pointer-tracking hover capsule: nimble magnetic row snap. */
  treeHover: {
    lead: { stiffness: 460, damping: 35.5 },
    trail: { stiffness: 350, damping: 32.5 },
    magnet: 0.36,
    maxOvershootPx: 2.2,
  },
  /** Compact segmented capsule (Rich / Source / Graph): crisp Plan A detent snap. */
  segmented: {
    lead: { stiffness: 385, damping: 31.2 },
    trail: { stiffness: 275, damping: 28.0 },
    magnet: 0.52,
    maxOvershootPx: 2.8,
  },
  /** Vertical 44px ribbon rail: Plan A icon-tile glide + lagged accent lock. */
  ribbon: {
    lead: { stiffness: 350, damping: 29.8 },
    trail: { stiffness: 248, damping: 26.8 },
    magnet: 0.48,
    maxOvershootPx: 3.0,
  },
}

export interface IndicatorRect {
  left: number
  top: number
  width: number
  height: number
}

export interface Spring1DState {
  pos: number
  vel: number
}

const MAX_DT_SEC = 0.032
const MAGNET_RADIUS_PX = 26
const MAX_SUBSTEP_SEC = 0.0025
const POS_EPSILON = 0.2
const VEL_EPSILON = 2.0
const ACCENT_POS_EPSILON = 0.22
const ACCENT_VEL_EPSILON = 2.2
const MIN_EXTENT_PX = 8
const MOVING_SPEED_PX_SEC = 65

/**
 * Steps a 1D damped harmonic oscillator with an optional near-target magnetic
 * detent potential well (`magnet > 0`).
 *
 * Sub-stepped semi-implicit integration keeps trajectories stable and
 * consistent across 60Hz, 120Hz, 144Hz, and 240Hz displays.
 */
export function stepSpring1D(
  pos: number,
  vel: number,
  target: number,
  params: SpringParams,
  dtSec: number,
  magnet = 0,
): Spring1DState {
  const clampedDt = Math.min(Math.max(dtSec, 0), MAX_DT_SEC)
  if (clampedDt === 0) return { pos, vel }

  const k = Math.max(1, params.stiffness)
  const c = Math.max(0, params.damping)
  const steps = Math.max(1, Math.ceil(clampedDt / MAX_SUBSTEP_SEC))
  const h = clampedDt / steps
  let x = pos
  let v = vel

  for (let i = 0; i < steps; i++) {
    const diff = target - x
    const absD = Math.abs(diff)
    let acc = k * diff - c * v
    if (magnet > 0.001 && absD < MAGNET_RADIUS_PX && absD > 0.05) {
      // Smooth bell-shaped magnetic snap acceleration as the edge enters the slot
      const u = 1 - absD / MAGNET_RADIUS_PX
      const pullStrength = magnet * k * 0.72 * u * (1 - 0.35 * u)
      acc += Math.sign(diff) * pullStrength * (absD / MAGNET_RADIUS_PX + 0.22) * 14
    }
    v += acc * h
    x += v * h
  }

  return { pos: x, vel: v }
}

export interface AsymmetricEdgeState {
  start: number
  end: number
  vStart: number
  vEnd: number
  crossStart: number
  crossSize: number
  targetStart: number
  targetEnd: number
  targetCrossStart: number
  targetCrossSize: number
  travelDir: -1 | 0 | 1
}

export interface AccentBarState {
  start: number
  end: number
  vStart: number
  vEnd: number
  targetStart: number
  targetEnd: number
}

export function createEdgeState(rect: IndicatorRect, axis: 'x' | 'y'): AsymmetricEdgeState {
  const start = axis === 'x' ? rect.left : rect.top
  const end = start + (axis === 'x' ? rect.width : rect.height)
  const crossStart = axis === 'x' ? rect.top : rect.left
  const crossSize = axis === 'x' ? rect.height : rect.width
  return {
    start,
    end,
    vStart: 0,
    vEnd: 0,
    crossStart,
    crossSize,
    targetStart: start,
    targetEnd: end,
    targetCrossStart: crossStart,
    targetCrossSize: crossSize,
    travelDir: 0,
  }
}

export function createAccentBarState(rect: IndicatorRect, insetPx: number): AccentBarState {
  const start = rect.top + insetPx
  const end = Math.max(start + 8, rect.top + rect.height - insetPx)
  return {
    start,
    end,
    vStart: 0,
    vEnd: 0,
    targetStart: start,
    targetEnd: end,
  }
}

export function retargetEdgeState(
  state: AsymmetricEdgeState,
  targetRect: IndicatorRect,
  axis: 'x' | 'y',
): void {
  const nextStart = axis === 'x' ? targetRect.left : targetRect.top
  const nextEnd = nextStart + (axis === 'x' ? targetRect.width : targetRect.height)
  const curCenter = (state.start + state.end) * 0.5
  const nextCenter = (nextStart + nextEnd) * 0.5
  const delta = nextCenter - curCenter
  state.travelDir = Math.abs(delta) < 0.25 ? 0 : delta > 0 ? 1 : -1
  state.targetStart = nextStart
  state.targetEnd = nextEnd
  state.targetCrossStart = axis === 'x' ? targetRect.top : targetRect.left
  state.targetCrossSize = axis === 'x' ? targetRect.height : targetRect.width
}

export function stepAsymmetricEdges(
  state: AsymmetricEdgeState,
  preset: SpringPreset,
  dtSec: number,
  accent?: AccentBarState | null,
): boolean {
  const startParams =
    state.travelDir < 0 ? preset.lead : state.travelDir > 0 ? preset.trail : preset.lead
  const endParams =
    state.travelDir > 0 ? preset.lead : state.travelDir < 0 ? preset.trail : preset.lead

  const nextStart = stepSpring1D(
    state.start,
    state.vStart,
    state.targetStart,
    startParams,
    dtSec,
    preset.magnet,
  )
  const nextEnd = stepSpring1D(
    state.end,
    state.vEnd,
    state.targetEnd,
    endParams,
    dtSec,
    preset.magnet,
  )

  let s = nextStart.pos
  let vs = nextStart.vel
  let e = nextEnd.pos
  let ve = nextEnd.vel

  // Cap magnetic overshoot so long multi-tab jumps stay crisp without poking
  // awkwardly into neighbouring items across the narrow inter-item gap.
  const cap = preset.maxOvershootPx
  if (state.travelDir > 0 && e > state.targetEnd + cap) {
    e = state.targetEnd + cap
    if (ve > 0) ve *= 0.28
  } else if (state.travelDir < 0 && s < state.targetStart - cap) {
    s = state.targetStart - cap
    if (vs < 0) vs *= 0.28
  }

  if (e - s < MIN_EXTENT_PX) {
    const mid = (s + e) * 0.5
    s = mid - MIN_EXTENT_PX * 0.5
    e = mid + MIN_EXTENT_PX * 0.5
  }

  state.start = s
  state.vStart = vs
  state.end = e
  state.vEnd = ve

  // Cross-axis tracks smoothly in sync (handles padding/density changes)
  const crossBlend = 1 - Math.exp(-24 * Math.min(Math.max(dtSec, 0), MAX_DT_SEC))
  state.crossStart += (state.targetCrossStart - state.crossStart) * crossBlend
  state.crossSize += (state.targetCrossSize - state.crossSize) * crossBlend

  let accentSettled = true
  if (accent) {
    // Secondary lagged motion: vertical accent bar trails slightly behind the
    // main card, stretches subtly during travel, then snaps flush on arrival.
    const aLead: SpringParams = {
      stiffness: preset.lead.stiffness * 0.8,
      damping: preset.lead.damping * 0.84,
    }
    const aTrail: SpringParams = {
      stiffness: preset.trail.stiffness * 0.68,
      damping: preset.trail.damping * 0.84,
    }
    const aStartParams = state.travelDir < 0 ? aLead : state.travelDir > 0 ? aTrail : aLead
    const aEndParams = state.travelDir > 0 ? aLead : state.travelDir < 0 ? aTrail : aLead
    const nextAS = stepSpring1D(
      accent.start,
      accent.vStart,
      accent.targetStart,
      aStartParams,
      dtSec,
      preset.magnet * 0.9,
    )
    const nextAE = stepSpring1D(
      accent.end,
      accent.vEnd,
      accent.targetEnd,
      aEndParams,
      dtSec,
      preset.magnet * 0.9,
    )
    accent.start = nextAS.pos
    accent.vStart = nextAS.vel
    accent.end = Math.max(nextAS.pos + MIN_EXTENT_PX, nextAE.pos)
    accent.vEnd = nextAE.vel

    accentSettled =
      Math.abs(accent.start - accent.targetStart) < ACCENT_POS_EPSILON &&
      Math.abs(accent.end - accent.targetEnd) < ACCENT_POS_EPSILON &&
      Math.abs(accent.vStart) < ACCENT_VEL_EPSILON &&
      Math.abs(accent.vEnd) < ACCENT_VEL_EPSILON
    if (accentSettled) {
      accent.start = accent.targetStart
      accent.end = accent.targetEnd
      accent.vStart = 0
      accent.vEnd = 0
    }
  }

  const mainSettled =
    Math.abs(state.start - state.targetStart) < POS_EPSILON &&
    Math.abs(state.end - state.targetEnd) < POS_EPSILON &&
    Math.abs(state.vStart) < VEL_EPSILON &&
    Math.abs(state.vEnd) < VEL_EPSILON &&
    Math.abs(state.crossStart - state.targetCrossStart) < POS_EPSILON &&
    Math.abs(state.crossSize - state.targetCrossSize) < POS_EPSILON

  if (mainSettled) {
    state.start = state.targetStart
    state.end = state.targetEnd
    state.vStart = 0
    state.vEnd = 0
    state.crossStart = state.targetCrossStart
    state.crossSize = state.targetCrossSize
  }
  return mainSettled && accentSettled
}

export function edgeStateToRect(state: AsymmetricEdgeState, axis: 'x' | 'y'): IndicatorRect {
  const span = Math.max(MIN_EXTENT_PX, state.end - state.start)
  return axis === 'x'
    ? { left: state.start, top: state.crossStart, width: span, height: state.crossSize }
    : { left: state.crossStart, top: state.start, width: state.crossSize, height: span }
}

/**
 * Measures `el` in `container`'s absolute-positioning coordinate space
 * (padding-box origin + scroll offset), subtracting container border width so
 * bordered tracks (such as `.md-seg-track`) stay sub-pixel exact.
 */
export function measureElementInContainer(container: HTMLElement, el: HTMLElement): IndicatorRect {
  const cRect = container.getBoundingClientRect()
  const eRect = el.getBoundingClientRect()
  return {
    left: eRect.left - cRect.left - container.clientLeft + container.scrollLeft,
    top: eRect.top - cRect.top - container.clientTop + container.scrollTop,
    width: eRect.width,
    height: eRect.height,
  }
}

export function prefersReducedMotion(): boolean {
  if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return false
  return window.matchMedia('(prefers-reduced-motion: reduce)').matches
}

function applyIndicatorRect(el: HTMLElement, rect: IndicatorRect, speed = 0): void {
  el.style.transform = `translate3d(${rect.left.toFixed(2)}px, ${rect.top.toFixed(2)}px, 0)`
  el.style.width = `${rect.width.toFixed(2)}px`
  el.style.height = `${rect.height.toFixed(2)}px`
  el.classList.toggle('is-moving', speed > MOVING_SPEED_PX_SEC)
}

function applyAccentBar(el: HTMLElement, accent: AccentBarState): void {
  el.style.transform = `translate3d(0, ${accent.start.toFixed(2)}px, 0)`
  el.style.height = `${Math.max(MIN_EXTENT_PX, accent.end - accent.start).toFixed(2)}px`
}

function rectsNearlyEqual(a: IndicatorRect, b: IndicatorRect): boolean {
  return (
    Math.abs(a.left - b.left) < 0.5 &&
    Math.abs(a.top - b.top) < 0.5 &&
    Math.abs(a.width - b.width) < 0.5 &&
    Math.abs(a.height - b.height) < 0.5
  )
}

export interface UseSpringActiveGlideOptions {
  containerRef: RefObject<HTMLElement | null>
  indicatorRef: RefObject<HTMLElement | null>
  /** Optional vertical accent bar that runs independent lagged secondary motion. */
  accentRef?: RefObject<HTMLElement | null>
  /** Top/bottom inset of the accent bar inside the active row/button (default 5px). */
  accentInsetPx?: number
  /** Identifier of the currently active item, or null/undefined when none is active. */
  activeKey: string | null | undefined
  /** Finds the DOM node for any item key inside `container`. */
  findElement: (container: HTMLElement, key: string) => HTMLElement | null
  axis: 'x' | 'y'
  preset?: SpringPresetName | SpringPreset
  /** When true (e.g. during tab drag-to-reorder), cancels glide immediately. */
  disabled?: boolean
  /** CSS class toggled on `container` while the indicator is actively gliding. */
  glidingClass?: string
}

/**
 * Glide-and-Lock spring controller for active selection pills.
 *
 * While resting, the active item owns its native styling (so sticky tabs,
 * drag-to-reorder, folder accordions, resize, and scrolling remain glitch-free).
 * The moment `activeKey` changes, the floating indicator (and optional lagged
 * accent bar) takes over seamlessly at the previous item's live rect, glides
 * to the new item with Plan A damped spring + magnetic detent physics, and
 * hands back atomically on settle. Mid-flight switches preserve velocity.
 */
export function useSpringActiveGlide({
  containerRef,
  indicatorRef,
  accentRef,
  accentInsetPx = 5,
  activeKey,
  findElement,
  axis,
  preset = 'tab',
  disabled = false,
  glidingClass = 'is-indicator-gliding',
}: UseSpringActiveGlideOptions): void {
  const findElementRef = useRef(findElement)
  findElementRef.current = findElement

  const resolvedPreset = typeof preset === 'string' ? SPRING_PRESETS[preset] : preset
  const presetRef = useRef(resolvedPreset)
  presetRef.current = resolvedPreset

  const runtimeRef = useRef<{
    rafId: number
    lastTs: number
    gliding: boolean
    prevKey: string | null
    lastRect: IndicatorRect | null
    edges: AsymmetricEdgeState | null
    accent: AccentBarState | null
  }>({
    rafId: 0,
    lastTs: 0,
    gliding: false,
    prevKey: null,
    lastRect: null,
    edges: null,
    accent: null,
  })

  const stopGlide = (hide = true): void => {
    const rt = runtimeRef.current
    if (rt.rafId) {
      cancelAnimationFrame(rt.rafId)
      rt.rafId = 0
    }
    rt.gliding = false
    rt.lastTs = 0
    const container = containerRef.current
    const indicator = indicatorRef.current
    const accentEl = accentRef?.current ?? null
    container?.classList.remove(glidingClass)
    if (hide && indicator) {
      indicator.style.opacity = '0'
      indicator.classList.remove('is-moving')
    }
    if (hide && accentEl) {
      accentEl.style.opacity = '0'
    }
  }

  // Cancel immediately if disabled (e.g. pointer drag starts mid-glide)
  useLayoutEffect(() => {
    if (disabled && runtimeRef.current.gliding) {
      stopGlide(true)
    }
  }, [disabled])

  useLayoutEffect(() => {
    const rt = runtimeRef.current
    const key = activeKey ?? null
    const container = containerRef.current
    const indicator = indicatorRef.current
    const accentEl = accentRef?.current ?? null

    if (!container || !indicator || !key || disabled) {
      if (rt.gliding) stopGlide(true)
      rt.prevKey = key
      rt.lastRect = null
      rt.edges = null
      rt.accent = null
      return
    }

    const nextEl = findElementRef.current(container, key)
    if (!nextEl) {
      if (rt.gliding) stopGlide(true)
      rt.prevKey = key
      rt.lastRect = null
      rt.edges = null
      rt.accent = null
      return
    }

    const nextRect = measureElementInContainer(container, nextEl)
    if (nextRect.width <= 0 || nextRect.height <= 0) {
      if (rt.gliding) stopGlide(true)
      rt.prevKey = key
      rt.lastRect = null
      rt.edges = null
      rt.accent = null
      return
    }

    const prevKey = rt.prevKey
    rt.prevKey = key

    // First mount or same key: record live rect without animating
    if (!prevKey || prevKey === key || prefersReducedMotion()) {
      if (rt.gliding) stopGlide(true)
      rt.lastRect = nextRect
      rt.edges = createEdgeState(nextRect, axis)
      rt.accent = accentEl ? createAccentBarState(nextRect, accentInsetPx) : null
      return
    }

    // Resolve origin:
    // 1. Mid-flight interruption: keep live animated edges, accent & velocity
    // 2. Idle switch: re-measure previous item live in DOM (survives resize/scroll)
    // 3. Unmounted previous item (e.g. closed tab): fall back to lastRect
    let originEdges: AsymmetricEdgeState
    let originAccent: AccentBarState | null
    if (rt.gliding && rt.edges) {
      originEdges = rt.edges
      originAccent = accentEl ? (rt.accent ?? createAccentBarState(nextRect, accentInsetPx)) : null
    } else {
      const prevEl = findElementRef.current(container, prevKey)
      const prevRect = prevEl ? measureElementInContainer(container, prevEl) : rt.lastRect
      if (
        !prevRect ||
        prevRect.width <= 0 ||
        prevRect.height <= 0 ||
        rectsNearlyEqual(prevRect, nextRect)
      ) {
        rt.lastRect = nextRect
        rt.edges = createEdgeState(nextRect, axis)
        rt.accent = accentEl ? createAccentBarState(nextRect, accentInsetPx) : null
        return
      }
      originEdges = createEdgeState(prevRect, axis)
      originAccent = accentEl ? createAccentBarState(prevRect, accentInsetPx) : null
    }

    retargetEdgeState(originEdges, nextRect, axis)
    if (originAccent) {
      originAccent.targetStart = nextRect.top + accentInsetPx
      originAccent.targetEnd = Math.max(
        originAccent.targetStart + MIN_EXTENT_PX,
        nextRect.top + nextRect.height - accentInsetPx,
      )
    }
    rt.edges = originEdges
    rt.accent = originAccent
    rt.lastRect = nextRect

    // Engage glide mode synchronously before paint so native active card hides
    // on Frame 0 while the gliding indicator starts at the exact origin rect.
    rt.gliding = true
    container.classList.add(glidingClass)
    applyIndicatorRect(indicator, edgeStateToRect(originEdges, axis), 0)
    indicator.style.opacity = '1'
    if (accentEl && originAccent) {
      applyAccentBar(accentEl, originAccent)
      accentEl.style.opacity = '1'
    }

    if (rt.rafId) {
      cancelAnimationFrame(rt.rafId)
      rt.rafId = 0
    }
    rt.lastTs = performance.now()

    const tick = (now: number): void => {
      if (!rt.gliding || !rt.edges) return
      const curContainer = containerRef.current
      const curIndicator = indicatorRef.current
      const curAccentEl = accentRef?.current ?? null
      if (!curContainer || !curIndicator) {
        stopGlide(true)
        return
      }
      const dtSec = (now - rt.lastTs) / 1000
      rt.lastTs = now

      // Re-sample destination if layout shifted mid-flight (scrollIntoView / accordion)
      const liveTarget = findElementRef.current(curContainer, key)
      if (liveTarget) {
        const liveRect = measureElementInContainer(curContainer, liveTarget)
        if (liveRect.width > 0 && liveRect.height > 0) {
          rt.edges.targetStart = axis === 'x' ? liveRect.left : liveRect.top
          rt.edges.targetEnd =
            rt.edges.targetStart + (axis === 'x' ? liveRect.width : liveRect.height)
          rt.edges.targetCrossStart = axis === 'x' ? liveRect.top : liveRect.left
          rt.edges.targetCrossSize = axis === 'x' ? liveRect.height : liveRect.width
          if (rt.accent) {
            rt.accent.targetStart = liveRect.top + accentInsetPx
            rt.accent.targetEnd = Math.max(
              rt.accent.targetStart + MIN_EXTENT_PX,
              liveRect.top + liveRect.height - accentInsetPx,
            )
          }
          rt.lastRect = liveRect
        }
      }

      const settled = stepAsymmetricEdges(rt.edges, presetRef.current, dtSec, rt.accent)
      const speed = Math.max(Math.abs(rt.edges.vStart), Math.abs(rt.edges.vEnd))
      applyIndicatorRect(curIndicator, edgeStateToRect(rt.edges, axis), speed)
      if (curAccentEl && rt.accent) {
        applyAccentBar(curAccentEl, rt.accent)
      }

      if (settled) {
        stopGlide(true)
        return
      }
      rt.rafId = requestAnimationFrame(tick)
    }

    rt.rafId = requestAnimationFrame(tick)
  }, [activeKey, axis, disabled, glidingClass, accentInsetPx])

  // Clean up any in-flight rAF on unmount
  useEffect(() => {
    return () => {
      const rt = runtimeRef.current
      if (rt.rafId) {
        cancelAnimationFrame(rt.rafId)
        rt.rafId = 0
      }
      rt.gliding = false
    }
  }, [])
}

export interface UseSpringHoverTrackOptions {
  containerRef: RefObject<HTMLElement | null>
  indicatorRef: RefObject<HTMLElement | null>
  /** Selector matching hoverable rows/items inside `container`. */
  itemSelector: string
  /** Optional selector for items where the hover pill should stay hidden (e.g. `.is-active`). */
  skipSelector?: string
  axis: 'x' | 'y'
  preset?: SpringPresetName | SpringPreset
  /** Optional disable flag (e.g. during tab drag-to-reorder). */
  disabled?: boolean
  /** Class added on `container` while the hover pill is actively tracking. */
  activeClass?: string
}

/**
 * Pointer-tracking damped hover indicator for lists, trees, and tab strips.
 *
 * First entry snaps directly to the hovered item and fades in cleanly; moving
 * across sibling items glides the hover capsule with magnetic damping; leaving
 * the container or hovering an excluded item fades the capsule out smoothly.
 */
export function useSpringHoverTrack({
  containerRef,
  indicatorRef,
  itemSelector,
  skipSelector,
  axis,
  preset = 'treeHover',
  disabled = false,
  activeClass = 'has-hover-indicator',
}: UseSpringHoverTrackOptions): void {
  const resolvedPreset = typeof preset === 'string' ? SPRING_PRESETS[preset] : preset
  const presetRef = useRef(resolvedPreset)
  presetRef.current = resolvedPreset

  useEffect(() => {
    const container = containerRef.current
    const indicator = indicatorRef.current
    if (!container || !indicator) return

    if (disabled) {
      indicator.style.opacity = '0'
      container.classList.remove(activeClass)
      return
    }

    let rafId = 0
    let lastTs = 0
    let visible = false
    let hoveredEl: HTMLElement | null = null
    let edges: AsymmetricEdgeState | null = null

    container.classList.add(activeClass)

    const cancelLoop = (): void => {
      if (rafId) {
        cancelAnimationFrame(rafId)
        rafId = 0
      }
    }

    const hide = (): void => {
      hoveredEl = null
      if (!visible) return
      visible = false
      indicator.style.opacity = '0'
      cancelLoop()
    }

    const startLoop = (): void => {
      if (rafId) return
      lastTs = performance.now()
      const tick = (now: number): void => {
        if (!edges || !visible) {
          rafId = 0
          return
        }
        const dtSec = (now - lastTs) / 1000
        lastTs = now

        if (hoveredEl && container.contains(hoveredEl)) {
          const liveRect = measureElementInContainer(container, hoveredEl)
          if (liveRect.width > 0 && liveRect.height > 0) {
            edges.targetStart = axis === 'x' ? liveRect.left : liveRect.top
            edges.targetEnd = edges.targetStart + (axis === 'x' ? liveRect.width : liveRect.height)
            edges.targetCrossStart = axis === 'x' ? liveRect.top : liveRect.left
            edges.targetCrossSize = axis === 'x' ? liveRect.height : liveRect.width
          }
        }

        const settled = stepAsymmetricEdges(edges, presetRef.current, dtSec)
        applyIndicatorRect(indicator, edgeStateToRect(edges, axis), 0)

        if (settled) {
          rafId = 0
          return
        }
        rafId = requestAnimationFrame(tick)
      }
      rafId = requestAnimationFrame(tick)
    }

    const focusItem = (el: HTMLElement | null): void => {
      if (!el || (skipSelector && el.matches(skipSelector))) {
        hide()
        return
      }
      if (el === hoveredEl && visible) return
      hoveredEl = el
      const rect = measureElementInContainer(container, el)
      if (rect.width <= 0 || rect.height <= 0) {
        hide()
        return
      }

      if (!visible || !edges || prefersReducedMotion()) {
        edges = createEdgeState(rect, axis)
        applyIndicatorRect(indicator, rect, 0)
        visible = true
        indicator.style.opacity = '1'
        cancelLoop()
        return
      }

      retargetEdgeState(edges, rect, axis)
      visible = true
      indicator.style.opacity = '1'
      startLoop()
    }

    const handlePointerMove = (event: PointerEvent): void => {
      if (event.pointerType === 'touch') return
      const target = event.target as HTMLElement | null
      const row = target?.closest<HTMLElement>(itemSelector) ?? null
      focusItem(row && container.contains(row) ? row : null)
    }

    const handlePointerDown = (event: PointerEvent): void => {
      const target = event.target as HTMLElement | null
      const row = target?.closest<HTMLElement>(itemSelector) ?? null
      if (row) {
        hide()
      }
    }

    const handlePointerLeave = (): void => {
      hide()
    }

    const handleScroll = (): void => {
      if (!visible || !hoveredEl || !container.contains(hoveredEl)) return
      if (skipSelector && hoveredEl.matches(skipSelector)) {
        hide()
        return
      }
      const rect = measureElementInContainer(container, hoveredEl)
      if (edges && !rafId) {
        edges = createEdgeState(rect, axis)
        applyIndicatorRect(indicator, rect, 0)
      }
    }

    container.addEventListener('pointermove', handlePointerMove, { passive: true })
    container.addEventListener('pointerdown', handlePointerDown, { passive: true })
    container.addEventListener('pointerleave', handlePointerLeave)
    container.addEventListener('scroll', handleScroll, { passive: true })

    return () => {
      cancelLoop()
      container.classList.remove(activeClass)
      container.removeEventListener('pointermove', handlePointerMove)
      container.removeEventListener('pointerdown', handlePointerDown)
      container.removeEventListener('pointerleave', handlePointerLeave)
      container.removeEventListener('scroll', handleScroll)
    }
  }, [containerRef, indicatorRef, itemSelector, skipSelector, axis, disabled, activeClass])
}
