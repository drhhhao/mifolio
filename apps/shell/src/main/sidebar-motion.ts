/**
 * Native VSync-driven WebContentsView motion controller for workspace sidebar
 * expand/collapse transitions on document tabs.
 *
 * Zero extra BrowserWindow/BaseWindow, zero extra renderer process, zero
 * capturePage bitmaps:
 *  - In LTR, document views glide at constant `closedWidth` throughout the
 *    transition so ribbon/toolbar and viewport layout NEVER reflow mid-glide.
 *  - Editors with centered or auto-fit content (Docs, Slides, Markdown, PDF,
 *    HTML desktop & device frames) register themselves via `@mifolio/ui`'s
 *    `registerSidebarMotionTarget` (zero hardcoded selectors or duplicated math
 *    in shell). Synchronous ResizeObserver FLIP + GPU scale compensation and
 *    pre-promoted GPU layers yield strictly monotonic screen-space motion.
 *  - Left/camera-anchored canvas views (Sheets, Whiteboard, left-aligned HTML)
 *    glide cleanly with 0 DIP layout shift on width commit.
 *  - In RTL (`side === 'right'`), `x` stays pinned at 0 while width tracks
 *    `winWidth - curInset` with fit-zoom observers frozen during the glide
 *    and refitted once at settle.
 *  - Live Shell DOM `.ws-panel-stage` fades/drifts natively underneath from Frame 1.
 */
import { screen } from 'electron'
import type { BrowserWindow, WebContents } from 'electron'
import {
  RIBBON_WIDTH_PX,
  SIDEBAR_CHANNELS,
  computeSidebarInsetPx,
  sidebarTransitionDurationMs,
} from '../shared/sidebar-api'
import type { TabKind } from '../shared/tabs-api'
import {
  armCollapseCommitClear,
  armCollapsePageLock,
  armExpandCommitClear,
  clearPageFlip,
  prepareExpandPageFlip,
  reverseToClosedPageFlip,
  setPageFlipTransitionActive,
  startCollapsePageGlide,
  startPreparedExpandPageFlip,
  waitCollapsePageLock,
} from './sidebar-page-flip'

const MIN_RETARGET_MS = 100
const FIRST_TICK_TIMEOUT_MS = 35
const FALLBACK_WATCHDOG_MS = 10
const RIBBON_UNSUPPRESS_DELAY_MS = 48
const INITIAL_FRAME_ELAPSED_MS = 4
const COLLAPSE_FLIP_RATIO = 0.86
const EXPAND_FLIP_RATIO = 0.86
const MIN_PAGE_FLIP_MS = 65
const COLLAPSE_FLIP_DELAY_MS = 0
const EXPAND_FLIP_DELAY_MS = 0
const COLLAPSE_LOCK_TIMEOUT_MS = 45
const UNFREEZE_AFTER_EXPAND_COMMIT_MS = 24

/**
 * Exact CSS cubic-bezier(x1, y1, x2, y2) solver (Newton-Raphson with bisection
 * fallback) so the native WebContentsView bounds glide stays 100% locked to
 * CSS `--ease-damped`.
 */
export function evaluateCubicBezier(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  u: number,
): number {
  if (u <= 0) return 0
  if (u >= 1) return 1

  const cx = 3 * x1
  const bx = 3 * (x2 - x1) - cx
  const ax = 1 - cx - bx

  const cy = 3 * y1
  const by = 3 * (y2 - y1) - cy
  const ay = 1 - cy - by

  const sampleX = (t: number): number => ((ax * t + bx) * t + cx) * t
  const sampleY = (t: number): number => ((ay * t + by) * t + cy) * t
  const sampleDerivX = (t: number): number => (3 * ax * t + 2 * bx) * t + cx

  let lo = 0
  let hi = 1
  let t = u

  for (let i = 0; i < 8; i++) {
    const err = sampleX(t) - u
    if (Math.abs(err) < 1e-6) return sampleY(t)
    if (err < 0) lo = t
    else hi = t
    const d = sampleDerivX(t)
    if (Math.abs(d) > 1e-6) {
      const next = t - err / d
      if (next > lo && next < hi) {
        t = next
        continue
      }
    }
    t = (lo + hi) * 0.5
  }

  for (let i = 0; i < 12; i++) {
    const err = sampleX(t) - u
    if (Math.abs(err) < 1e-6) break
    if (err < 0) lo = t
    else hi = t
    t = (lo + hi) * 0.5
  }

  return sampleY(t)
}

/** Smooth damped easing matching CSS `--ease-damped: cubic-bezier(0.22, 1, 0.36, 1)`. */
export function easeDamped(u: number): number {
  return evaluateCubicBezier(0.22, 1, 0.36, 1, u)
}

export interface SidebarMotionFrame {
  insetPx: number
  constantWidthPx: number | undefined
  done: boolean
}

export function computeMotionFrame(options: {
  fromInset: number
  toInset: number
  elapsedMs: number
  durationMs: number
  constantWidthPx?: number
}): SidebarMotionFrame {
  const { fromInset, toInset, elapsedMs, durationMs, constantWidthPx } = options
  const u = durationMs <= 0 ? 1 : Math.max(0, Math.min(1, elapsedMs / durationMs))
  const eased = easeDamped(u)
  const insetPx = u >= 1 ? toInset : Math.round(fromInset + (toInset - fromInset) * eased)
  return { insetPx, constantWidthPx, done: u >= 1 }
}

export interface SidebarMotionDeps {
  shellWindow: BrowserWindow
  uiScale: () => number
  sidebarSide: () => 'left' | 'right'
  hasVisibleDocumentView: () => boolean
  getActiveDocumentKind: () => TabKind | null
  getActiveDocumentWebContents: () => WebContents | null
  applyMotionFrame: (insetPx: number, constantWidthPx?: number) => void
  commitLayout: () => void
}

export interface SidebarMotionController {
  isActive(): boolean
  getAnimatedInsetPx(): number | null
  transition(targetOpen: boolean, panelWidthCss: number, reducedMotion: boolean): void
  handleTick(token: number): void
  cancel(): void
  dispose(): void
}

interface ActiveMotion {
  token: number
  targetOpen: boolean
  fromInset: number
  toInset: number
  currentInset: number
  lastAppliedInset: number | null
  constantWidthPx: number | undefined
  docWc: WebContents | null
  hasPageFlip: boolean
  awaitingFirstTick: boolean
  prepareDone: boolean
  firstTickReceived: boolean
  started: boolean
  committingEnd: boolean
  startMs: number
  durationMs: number
  onGlideStart?: () => void
}

export function createSidebarMotion(deps: SidebarMotionDeps): SidebarMotionController {
  const {
    shellWindow,
    uiScale,
    sidebarSide,
    hasVisibleDocumentView,
    getActiveDocumentWebContents,
    applyMotionFrame,
    commitLayout,
  } = deps

  let disposed = false
  let tokenSeq = 0
  let active: ActiveMotion | null = null
  let fallbackTimer: ReturnType<typeof setTimeout> | null = null
  let unsuppressTimer: ReturnType<typeof setTimeout> | null = null
  let unfreezeTimer: ReturnType<typeof setTimeout> | null = null
  let suppressedDocWc: WebContents | null = null

  const clearFallbackTimer = (): void => {
    if (fallbackTimer) {
      clearTimeout(fallbackTimer)
      fallbackTimer = null
    }
  }

  const clearUnsuppressTimer = (): void => {
    if (unsuppressTimer) {
      clearTimeout(unsuppressTimer)
      unsuppressTimer = null
    }
  }

  const clearUnfreezeTimer = (): void => {
    if (unfreezeTimer) {
      clearTimeout(unfreezeTimer)
      unfreezeTimer = null
    }
  }

  const setDocRibbonSuppression = (wc: WebContents | null, on: boolean): void => {
    if (!wc || wc.isDestroyed() || typeof wc.executeJavaScript !== 'function') {
      if (!on && suppressedDocWc === wc) suppressedDocWc = null
      return
    }
    if (on) {
      clearUnsuppressTimer()
      if (suppressedDocWc && suppressedDocWc !== wc) {
        setDocRibbonSuppression(suppressedDocWc, false)
      }
      suppressedDocWc = wc
      void wc
        .executeJavaScript(
          "document.documentElement&&document.documentElement.setAttribute('data-mifolio-curtain-resize','')",
        )
        .catch(() => {})
    } else {
      if (suppressedDocWc === wc) suppressedDocWc = null
      void wc
        .executeJavaScript(
          "document.documentElement&&document.documentElement.removeAttribute('data-mifolio-curtain-resize')",
        )
        .catch(() => {})
    }
  }

  const releaseDocRibbonSuppression = (immediate: boolean): void => {
    clearUnsuppressTimer()
    const wc = suppressedDocWc
    if (!wc) return
    if (immediate) {
      setDocRibbonSuppression(wc, false)
      return
    }
    unsuppressTimer = setTimeout(() => {
      unsuppressTimer = null
      if (!active) setDocRibbonSuppression(wc, false)
    }, RIBBON_UNSUPPRESS_DELAY_MS)
  }

  const releasePageFlipFreeze = (wc: WebContents | null, delayMs: number): void => {
    clearUnfreezeTimer()
    if (!wc || wc.isDestroyed()) return
    if (delayMs <= 0) {
      void setPageFlipTransitionActive(wc, false)
      return
    }
    unfreezeTimer = setTimeout(() => {
      unfreezeTimer = null
      if (!active && !wc.isDestroyed()) {
        void setPageFlipTransitionActive(wc, false)
      }
    }, delayMs)
  }

  const sendMotionStop = (token: number): void => {
    if (token > 0 && !shellWindow.isDestroyed()) {
      shellWindow.webContents.send(SIDEBAR_CHANNELS.motionStop, { token })
    }
  }

  const finalizeMotion = (
    token: number,
    commit: boolean,
    alreadyUnfroze: boolean = false,
  ): void => {
    const prev = active
    if (!prev || prev.token !== token) return
    active = null
    clearFallbackTimer()
    if (commit && !disposed && !shellWindow.isDestroyed()) {
      commitLayout()
    }
    if (!alreadyUnfroze) {
      const unfreezeDelay =
        commit && prev.targetOpen && prev.hasPageFlip ? UNFREEZE_AFTER_EXPAND_COMMIT_MS : 0
      releasePageFlipFreeze(prev.docWc, unfreezeDelay)
    }
    releaseDocRibbonSuppression(!commit)
    sendMotionStop(token)
  }

  const finishMotion = (token: number): void => {
    const cur = active
    if (!cur || cur.token !== token || cur.committingEnd) return
    // On LTR Expand for views with registered page FLIP targets, arm the
    // synchronous ResizeObserver clear hook BEFORE shrinking closedW -> openW
    // so layout narrowing (and any fit-to-width refit) clears transform atomically.
    if (
      cur.targetOpen &&
      cur.hasPageFlip &&
      cur.constantWidthPx &&
      cur.docWc &&
      !cur.docWc.isDestroyed()
    ) {
      cur.committingEnd = true
      clearFallbackTimer()
      if (cur.lastAppliedInset !== cur.toInset) {
        cur.currentInset = cur.toInset
        cur.lastAppliedInset = cur.toInset
        applyMotionFrame(cur.toInset, cur.constantWidthPx)
      }
      void armExpandCommitClear(cur.docWc).finally(() => {
        finalizeMotion(token, true)
      })
      return
    }
    // On LTR Collapse with GPU scale (e.g. PDF fit-to-width 68% -> 89%), hand
    // off GPU scale to real recomputeFit() atomically before paint.
    if (
      !cur.targetOpen &&
      cur.hasPageFlip &&
      cur.constantWidthPx &&
      cur.docWc &&
      !cur.docWc.isDestroyed()
    ) {
      cur.committingEnd = true
      clearFallbackTimer()
      if (cur.lastAppliedInset !== cur.toInset) {
        cur.currentInset = cur.toInset
        cur.lastAppliedInset = cur.toInset
        applyMotionFrame(cur.toInset, cur.constantWidthPx)
      }
      void armCollapseCommitClear(cur.docWc).then(
        (handledScale) => finalizeMotion(token, true, handledScale),
        () => finalizeMotion(token, true, false),
      )
      return
    }
    finalizeMotion(token, true)
  }

  const scheduleFallback = (token: number): void => {
    clearFallbackTimer()
    fallbackTimer = setTimeout(() => {
      fallbackTimer = null
      if (active && active.token === token && active.started && !active.committingEnd) {
        step(token)
      }
    }, FALLBACK_WATCHDOG_MS)
  }

  const step = (token: number): void => {
    const cur = active
    if (
      !cur ||
      cur.token !== token ||
      !cur.started ||
      cur.committingEnd ||
      disposed ||
      shellWindow.isDestroyed()
    ) {
      return
    }
    const frame = computeMotionFrame({
      fromInset: cur.fromInset,
      toInset: cur.toInset,
      elapsedMs: performance.now() - cur.startMs,
      durationMs: cur.durationMs,
      constantWidthPx: cur.constantWidthPx,
    })
    cur.currentInset = frame.insetPx
    if (frame.done) {
      finishMotion(token)
      return
    }
    if (cur.lastAppliedInset !== frame.insetPx) {
      cur.lastAppliedInset = frame.insetPx
      applyMotionFrame(frame.insetPx, frame.constantWidthPx)
    }
    scheduleFallback(token)
  }

  const cancel = (): void => {
    const prev = active
    active = null
    clearFallbackTimer()
    clearUnfreezeTimer()
    if (prev?.docWc) clearPageFlip(prev.docWc)
    releaseDocRibbonSuppression(true)
    if (prev) {
      sendMotionStop(prev.token)
      if (!disposed && !shellWindow.isDestroyed()) {
        commitLayout()
      }
    }
  }

  const beginGlideNow = (motion: ActiveMotion): void => {
    if (
      !active ||
      active.token !== motion.token ||
      motion.started ||
      disposed ||
      shellWindow.isDestroyed()
    ) {
      return
    }
    clearFallbackTimer()
    motion.awaitingFirstTick = false
    motion.started = true
    motion.startMs = performance.now() - INITIAL_FRAME_ELAPSED_MS
    const firstFrame = computeMotionFrame({
      fromInset: motion.fromInset,
      toInset: motion.toInset,
      elapsedMs: INITIAL_FRAME_ELAPSED_MS,
      durationMs: motion.durationMs,
      constantWidthPx: motion.constantWidthPx,
    })
    motion.currentInset = firstFrame.insetPx
    motion.lastAppliedInset = firstFrame.insetPx
    const onStart = motion.onGlideStart
    motion.onGlideStart = undefined
    // Launch pre-promoted WAAPI compensation right alongside Frame 1 bounds so
    // Aura x-movement and GPU transform begin on the exact same compositor beat.
    onStart?.()
    applyMotionFrame(firstFrame.insetPx, motion.constantWidthPx)
    scheduleFallback(motion.token)
  }

  /**
   * Arm the shell's VSync rAF pump BEFORE stepping Frame 1 so React's sidebar
   * state commit (and any parallel lock / GPU layer pre-promotion) completes
   * first and Frame 1 -> Frame 2 runs at uninterrupted VSync cadence.
   */
  const armGlideLoop = (
    motion: ActiveMotion,
    onGlideStart?: () => void,
    waitForPrepare: boolean = false,
  ): void => {
    if (!active || active.token !== motion.token || disposed || shellWindow.isDestroyed()) return
    motion.awaitingFirstTick = true
    motion.prepareDone = !waitForPrepare
    motion.firstTickReceived = false
    motion.onGlideStart = onGlideStart
    shellWindow.webContents.send(SIDEBAR_CHANNELS.motionStart, { token: motion.token })
    clearFallbackTimer()
    fallbackTimer = setTimeout(() => {
      fallbackTimer = null
      if (active && active.token === motion.token && active.awaitingFirstTick) {
        beginGlideNow(active)
      }
    }, FIRST_TICK_TIMEOUT_MS)
  }

  const transition = (targetOpen: boolean, panelWidthCss: number, reducedMotion: boolean): void => {
    if (disposed || shellWindow.isDestroyed()) return

    if (reducedMotion || !hasVisibleDocumentView()) {
      cancel()
      commitLayout()
      return
    }

    const { width: winWidth } = shellWindow.getContentBounds()
    const scale = uiScale()
    const safeScale = Number.isFinite(scale) && scale > 0 ? scale : 1
    const closedInset = Math.round(RIBBON_WIDTH_PX * safeScale)
    const openInset = computeSidebarInsetPx(
      { open: true, width: panelWidthCss },
      safeScale,
      winWidth,
    )
    const fullSpan = Math.max(1, openInset - closedInset)
    const toInset = targetOpen ? openInset : closedInset

    const wasMidFlight = active !== null
    const prevHasPageFlip = active?.hasPageFlip ?? false
    const fromInset = active ? active.currentInset : targetOpen ? closedInset : openInset
    if (fromInset === toInset) {
      cancel()
      commitLayout()
      return
    }

    const prevToken = active?.token ?? 0
    clearFallbackTimer()
    clearUnfreezeTimer()
    if (prevToken > 0) sendMotionStop(prevToken)

    const token = ++tokenSeq
    const baseDurationMs = sidebarTransitionDurationMs(targetOpen)
    const ratio = Math.min(1, Math.abs(toInset - fromInset) / fullSpan)
    const durationMs =
      ratio >= 0.99 ? baseDurationMs : Math.max(MIN_RETARGET_MS, Math.round(baseDurationMs * ratio))

    const useConstWidth = sidebarSide() === 'left'
    const constantWidthPx = useConstWidth ? Math.max(240, winWidth - closedInset) : undefined
    const docWc = getActiveDocumentWebContents()
    const collapseFlipMs = Math.max(MIN_PAGE_FLIP_MS, Math.round(durationMs * COLLAPSE_FLIP_RATIO))
    const expandFlipMs = Math.max(MIN_PAGE_FLIP_MS, Math.round(durationMs * EXPAND_FLIP_RATIO))

    setDocRibbonSuppression(docWc, true)

    const motion: ActiveMotion = {
      token,
      targetOpen,
      fromInset,
      toInset,
      currentInset: fromInset,
      lastAppliedInset: null,
      constantWidthPx,
      docWc,
      hasPageFlip: prevHasPageFlip,
      awaitingFirstTick: false,
      prepareDone: true,
      firstTickReceived: false,
      started: false,
      committingEnd: false,
      startMs: performance.now(),
      durationMs,
    }
    active = motion

    if (useConstWidth && docWc && !docWc.isDestroyed()) {
      if (targetOpen) {
        // Expand (or mid-flight reverse to Expand):
        // Overlap shell's first post-commit rAF tick with GPU layer promotion
        // inside the editor (`prepareExpandPageFlip`). On mid-flight reverse
        // the GPU layer is already promoted, so skip the extra rAF wait.
        const panelW = fullSpan
        armGlideLoop(
          motion,
          () => {
            if (motion.hasPageFlip) {
              void startPreparedExpandPageFlip(docWc, expandFlipMs, EXPAND_FLIP_DELAY_MS)
            }
          },
          true,
        )
        void prepareExpandPageFlip(docWc, panelW, wasMidFlight).then((hasTarget) => {
          if (!active || active.token !== token || disposed || shellWindow.isDestroyed()) return
          motion.hasPageFlip = hasTarget
          motion.prepareDone = true
          if (motion.awaitingFirstTick && motion.firstTickReceived) {
            beginGlideNow(motion)
          }
        })
        return
      }

      if (wasMidFlight) {
        // Mid-flight reverse to Collapse: width is ALREADY closedW!
        armGlideLoop(motion, () => {
          if (motion.hasPageFlip) {
            void reverseToClosedPageFlip(docWc, collapseFlipMs, 0)
          }
        })
        return
      }

      // Fresh Collapse from Open:
      // Start shell's VSync rAF pump IMMEDIATELY in parallel with the collapse
      // ResizeObserver lock so there is zero secondary wait after lock resolves
      // (eliminating the ~35ms startup stall on heavy views like Slides Dark).
      armGlideLoop(
        motion,
        () => {
          if (motion.hasPageFlip) {
            void startCollapsePageGlide(docWc, collapseFlipMs, COLLAPSE_FLIP_DELAY_MS)
          }
        },
        true,
      )
      void (async () => {
        const hasTarget = await armCollapsePageLock(docWc, fullSpan)
        if (!active || active.token !== token || disposed || shellWindow.isDestroyed()) return
        motion.hasPageFlip = hasTarget
        if (hasTarget) {
          motion.lastAppliedInset = fromInset
          applyMotionFrame(fromInset, constantWidthPx)
          await waitCollapsePageLock(docWc, COLLAPSE_LOCK_TIMEOUT_MS)
          if (!active || active.token !== token || disposed || shellWindow.isDestroyed()) return
        }
        motion.prepareDone = true
        if (motion.awaitingFirstTick && motion.firstTickReceived) {
          beginGlideNow(motion)
        }
      })()
      return
    }

    // RTL (`side === 'right'`): freeze fit-zoom observers during the width glide
    // so centered pages track (width(t) - pageW) / 2 monotonically with zero
    // per-frame Konva/PDF re-renders, then refit once on settle.
    if (docWc && !docWc.isDestroyed()) {
      void setPageFlipTransitionActive(docWc, true)
    }
    armGlideLoop(motion)
  }

  const handleTick = (token: number): void => {
    if (!active || active.token !== token || active.committingEnd) return
    if (active.awaitingFirstTick) {
      active.firstTickReceived = true
      if (active.prepareDone) {
        beginGlideNow(active)
      }
      return
    }
    if (!active.started) return
    step(token)
  }

  const onWindowInterrupt = (): void => {
    if (active) cancel()
  }

  if (!shellWindow.isDestroyed() && typeof shellWindow.on === 'function') {
    shellWindow.on('minimize', onWindowInterrupt)
    shellWindow.on('hide', onWindowInterrupt)
  }
  if (typeof screen?.on === 'function') {
    screen.on('display-metrics-changed', onWindowInterrupt)
  }

  const dispose = (): void => {
    if (disposed) return
    disposed = true
    const prev = active
    active = null
    clearFallbackTimer()
    clearUnfreezeTimer()
    if (prev?.docWc) clearPageFlip(prev.docWc)
    releaseDocRibbonSuppression(true)
    if (prev) sendMotionStop(prev.token)
    if (typeof screen?.removeListener === 'function') {
      screen.removeListener('display-metrics-changed', onWindowInterrupt)
    }
    if (!shellWindow.isDestroyed() && typeof shellWindow.removeListener === 'function') {
      shellWindow.removeListener('minimize', onWindowInterrupt)
      shellWindow.removeListener('hide', onWindowInterrupt)
    }
  }

  return {
    isActive: () => active !== null,
    getAnimatedInsetPx: () => (active ? active.currentInset : null),
    transition,
    handleTick,
    cancel,
    dispose,
  }
}
