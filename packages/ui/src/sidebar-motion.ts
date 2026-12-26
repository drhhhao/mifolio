/**
 * App-owned page/canvas FLIP registration for native WebContentsView sidebar
 * transitions (`apps/shell/src/main/sidebar-motion.ts`).
 *
 * Mirrors `publishViewState` so the shell never hardcodes app DOM selectors or
 * duplicates app layout math: each editor registers its own centered content
 * element(s) and optional transition lifecycle hook (e.g., to freeze fit-to-width
 * zoom observers during a sidebar glide and refit once at settle).
 *
 * Stored under a non-enumerable `Symbol.for('mifolio.sidebarMotion')` key on
 * `window` so zero `globalThis.__` properties are exposed.
 */

export const SIDEBAR_MOTION_KEY = Symbol.for('mifolio.sidebarMotion')

export interface SidebarMotionTarget {
  /** Horizontally-centered element(s) to FLIP-translate during constant-width glides. */
  getElements: () => HTMLElement[]
  /**
   * Optional element whose bounding rect tracks the horizontal layout shift
   * (defaults to `getElements()[0]`; e.g. PDF translates visible `.pdf-row`s
   * while measuring the first visible `.pdf-page` inside `.pdf-row`).
   */
  getMeasureElement?: () => HTMLElement | null
  /**
   * Optional custom predictor for the horizontal layout shift (in DIP) when
   * the viewport narrows by `panelWidthPx`. Return `null` to use the standard
   * centered-element prediction (`Math.max(padLeft, rawLeft - panelWidthPx / 2) - rawLeft`).
   */
  predictNarrowShift?: (panelWidthPx: number) => number | null
  /**
   * Optional predictor for the uniform scale ratio (`nextScale / currentScale`)
   * when an auto-fit view narrows by `panelWidthPx` (Expand, e.g. PDF fit-to-width).
   */
  predictNarrowScale?: (panelWidthPx: number) => number | null
  /**
   * Optional predictor for the uniform scale ratio (`nextScale / currentScale`)
   * when an auto-fit view widens by `panelWidthPx` (Collapse, e.g. PDF fit-to-width).
   */
  predictWideScale?: (panelWidthPx: number) => number | null
  /**
   * Called when a sidebar transition begins (`true`) and settles (`false`),
   * allowing fit-to-width/page observers to freeze mid-glide and refit once at settle.
   */
  onTransitionActive?: (active: boolean) => void
  /**
   * Optional delegate runtime (e.g. HTML desktop mode forwarding FLIP commands
   * to its sandboxed preview iframe via `postMessage`). When non-null, calls
   * route to the delegate instead of local DOM elements.
   */
  getDelegate?: () => SidebarMotionRuntime | null
}

export interface SidebarMotionRuntime {
  hasTarget: () => boolean
  setTransitionActive: (active: boolean) => boolean | Promise<boolean>
  armCollapseLock: (panelWidthPx?: number) => boolean | Promise<boolean>
  waitCollapseLock: (timeoutMs: number) => Promise<boolean>
  startCollapseGlide: (
    durationMs: number,
    easing: string,
    delayMs?: number,
  ) => boolean | Promise<boolean>
  armCollapseCommitClear: () => boolean | Promise<boolean>
  prepareExpand: (panelWidthPx: number, skipRaf?: boolean) => Promise<boolean>
  startPreparedExpand: (
    durationMs: number,
    easing: string,
    delayMs?: number,
  ) => boolean | Promise<boolean>
  reverseToClosed: (
    durationMs: number,
    easing: string,
    delayMs?: number,
  ) => boolean | Promise<boolean>
  armExpandCommitClear: () => boolean | Promise<boolean>
  clear: () => boolean | Promise<boolean>
}

interface ActiveState {
  ro: ResizeObserver | null
  anims: Animation[]
  timer: ReturnType<typeof setTimeout> | null
  els: HTMLElement[]
  lockedShift: number
  collapseEndDip: number
  collapseEndScale: number
  lockResolve: ((ok: boolean) => void) | null
  prepared: {
    els: HTMLElement[]
    fromDip: number
    toDip: number
    fromScale: number
    toScale: number
  } | null
  activeScale: number
  transitionActive: boolean
}

function readZoom(el: HTMLElement): number {
  const z = parseFloat(getComputedStyle(el).zoom)
  return Number.isFinite(z) && z > 0 ? z : 1
}

function readTxDip(el: HTMLElement, z: number): number {
  const tr = getComputedStyle(el).transform
  if (!tr || tr === 'none') return 0
  const m = tr.match(/matrix\(([^)]+)\)/)
  if (m) {
    const tx = parseFloat(m[1]!.split(',')[4] ?? '')
    return Number.isFinite(tx) ? tx * z : 0
  }
  const m3 = tr.match(/matrix3d\(([^)]+)\)/)
  if (m3) {
    const tx = parseFloat(m3[1]!.split(',')[12] ?? '')
    return Number.isFinite(tx) ? tx * z : 0
  }
  return 0
}

function readScale(el: HTMLElement): number {
  const tr = getComputedStyle(el).transform
  if (!tr || tr === 'none') return 1
  const m = tr.match(/matrix\(([^)]+)\)/)
  if (m) {
    const sx = parseFloat(m[1]!.split(',')[0] ?? '')
    return Number.isFinite(sx) && sx > 0 ? sx : 1
  }
  const m3 = tr.match(/matrix3d\(([^)]+)\)/)
  if (m3) {
    const sx = parseFloat(m3[1]!.split(',')[0] ?? '')
    return Number.isFinite(sx) && sx > 0 ? sx : 1
  }
  return 1
}

function formatTransform(txDip: number, z: number, scale: number): string {
  const tx = `translate3d(${txDip / z}px, 0, 0)`
  return Math.abs(scale - 1) > 0.002 ? `${tx} scale(${scale.toFixed(5)})` : tx
}

function computeDefaultNarrowShift(
  el: HTMLElement,
  measureEl: HTMLElement,
  panelW: number,
  curTx: number,
): number {
  const scroller = el.parentElement
  if (!scroller) return -panelW / 2
  const curRect = measureEl.getBoundingClientRect()
  const scrRect = scroller.getBoundingClientRect()
  const rawLeft = curRect.left - scrRect.left - curTx
  const padLeft = parseFloat(getComputedStyle(scroller).paddingLeft) || 0
  const expectedOpenLeft = Math.max(padLeft, rawLeft - panelW / 2)
  return expectedOpenLeft - rawLeft
}

function createRuntime(target: SidebarMotionTarget): SidebarMotionRuntime {
  const state: ActiveState = {
    ro: null,
    anims: [],
    timer: null,
    els: [],
    lockedShift: 0,
    collapseEndDip: 0,
    collapseEndScale: 1,
    lockResolve: null,
    prepared: null,
    activeScale: 1,
    transitionActive: false,
  }

  let activeDelegate: SidebarMotionRuntime | null = null

  const resolveDelegate = (): SidebarMotionRuntime | null => {
    const d = target.getDelegate?.() ?? null
    if (d !== activeDelegate && activeDelegate) {
      void activeDelegate.clear()
    }
    activeDelegate = d
    return d
  }

  const resolveLock = (): void => {
    if (state.lockResolve) {
      const r = state.lockResolve
      state.lockResolve = null
      r(true)
    }
  }

  const cancelAnims = (): void => {
    for (const anim of state.anims) {
      try {
        anim.cancel()
      } catch {
        // Ignore already-cancelled animation
      }
    }
    state.anims = []
  }

  const cleanup = (clearTransform: boolean): void => {
    if (state.ro) {
      try {
        state.ro.disconnect()
      } catch {
        // Ignore
      }
      state.ro = null
    }
    if (state.timer !== null) {
      clearTimeout(state.timer)
      state.timer = null
    }
    resolveLock()
    cancelAnims()
    state.prepared = null
    if (clearTransform) {
      for (const el of state.els) {
        if (el.isConnected) {
          el.style.transition = ''
          el.style.transform = ''
          el.style.transformOrigin = ''
          el.style.willChange = ''
        }
      }
      state.els = []
      state.lockedShift = 0
      state.collapseEndDip = 0
      state.collapseEndScale = 1
      state.activeScale = 1
    }
  }

  const liveElements = (): HTMLElement[] =>
    target.getElements().filter((el) => el && el.isConnected)

  const measureElement = (els: HTMLElement[]): HTMLElement | null => {
    const custom = target.getMeasureElement?.()
    if (custom && custom.isConnected) return custom
    return els[0] ?? null
  }

  // Never use fill:'forwards' — inline style.transform holds the end pose so
  // cleanup(true) always clears transform deterministically without orphaned WAAPI.
  const runAnim = (
    els: HTMLElement[],
    fromDip: number,
    toDip: number,
    durationMs: number,
    easing: string,
    clearOnEnd: boolean,
    delayMs: number,
    fromScale: number = 1,
    toScale: number = 1,
  ): void => {
    const delay = Math.max(0, delayMs || 0)
    const hasScale = Math.abs(fromScale - 1) > 0.002 || Math.abs(toScale - 1) > 0.002
    state.els = els
    state.activeScale = clearOnEnd ? 1 : toScale
    cancelAnims()
    for (const el of els) {
      const z = readZoom(el)
      el.style.transition = 'none'
      el.style.willChange = 'transform'
      if (hasScale) el.style.transformOrigin = '0 0'
      el.style.transform = clearOnEnd ? '' : formatTransform(toDip, z, toScale)
      const noopMove = Math.abs(toDip - fromDip) < 0.25 && Math.abs(toScale - fromScale) < 0.002
      if (durationMs <= 0 || noopMove || typeof el.animate !== 'function') {
        if (clearOnEnd) {
          el.style.transition = ''
          el.style.transform = ''
          el.style.transformOrigin = ''
          el.style.willChange = ''
        }
        continue
      }
      const anim = el.animate(
        [
          { transform: formatTransform(fromDip, z, fromScale) },
          { transform: formatTransform(toDip, z, toScale) },
        ],
        { duration: durationMs, delay, easing, fill: 'backwards' },
      )
      state.anims.push(anim)
      void anim.finished
        .then(() => {
          const idx = state.anims.indexOf(anim)
          if (idx === -1) return
          state.anims.splice(idx, 1)
          if (clearOnEnd && el.isConnected) {
            el.style.transition = ''
            el.style.transform = ''
            el.style.transformOrigin = ''
            el.style.willChange = ''
          }
        })
        .catch(() => {})
    }
  }

  const setTransitionActive = (active: boolean): boolean => {
    if (state.transitionActive === active) return true
    state.transitionActive = active
    try {
      target.onTransitionActive?.(active)
    } catch {
      // Ignore app hook errors
    }
    return true
  }

  const armScaleRefitClear = (activeEls: HTMLElement[]): boolean => {
    const measureEl = measureElement(activeEls)
    const startMeasureW = measureEl ? measureEl.offsetWidth : 0
    if (state.ro) {
      try {
        state.ro.disconnect()
      } catch {
        // Ignore
      }
      state.ro = null
    }
    if (state.timer !== null) {
      clearTimeout(state.timer)
      state.timer = null
    }
    const clearNow = (): void => {
      cleanup(true)
    }
    if (typeof ResizeObserver === 'undefined' || !measureEl) {
      setTransitionActive(false)
      clearNow()
      return true
    }
    // Unfreeze fit-to-width observer so React commits the new page dimensions;
    // ResizeObserver on measureEl fires synchronously BEFORE paint on the exact
    // frame the new page size renders and clears GPU scale() atomically.
    const ro = new ResizeObserver(() => {
      if (Math.abs(measureEl.offsetWidth - startMeasureW) >= 2) {
        clearNow()
      }
    })
    ro.observe(measureEl)
    state.ro = ro
    state.timer = setTimeout(clearNow, 150)
    setTransitionActive(false)
    return true
  }

  return {
    hasTarget() {
      const d = resolveDelegate()
      if (d) return d.hasTarget()
      return liveElements().length > 0
    },
    setTransitionActive(active: boolean) {
      const d = resolveDelegate()
      if (d) return d.setTransitionActive(active)
      return setTransitionActive(active)
    },
    armCollapseLock(panelWidthPx: number = 0) {
      const d = resolveDelegate()
      if (d) return d.armCollapseLock(panelWidthPx)
      const els = liveElements()
      const measureEl = measureElement(els)
      if (!els.length || !measureEl) return false
      const oldLeft = measureEl.getBoundingClientRect().left
      const startW = document.documentElement.clientWidth
      const rawWideScale = panelWidthPx > 0 ? target.predictWideScale?.(panelWidthPx) : null
      const wideScale =
        typeof rawWideScale === 'number' &&
        Number.isFinite(rawWideScale) &&
        rawWideScale > 0.2 &&
        rawWideScale < 3
          ? rawWideScale
          : 1
      cleanup(false)
      state.els = els
      state.lockedShift = 0
      state.collapseEndDip = 0
      state.collapseEndScale = wideScale
      for (const el of els) {
        el.style.willChange = 'transform'
        if (Math.abs(wideScale - 1) > 0.002) el.style.transformOrigin = '0 0'
      }
      const onResized = (): void => {
        if (state.ro) {
          state.ro.disconnect()
          state.ro = null
        }
        if (state.timer !== null) {
          clearTimeout(state.timer)
          state.timer = null
        }
        for (const el of els) {
          if (el.isConnected) {
            el.style.transition = 'none'
            el.style.transform = ''
          }
        }
        const primary = els[0]!
        const mRect = measureEl.isConnected ? measureEl.getBoundingClientRect() : null
        const newLeft = mRect ? mRect.left : oldLeft
        const shiftDip = oldLeft - newLeft
        state.lockedShift = shiftDip
        if (Math.abs(wideScale - 1) > 0.002 && mRect && primary.isConnected) {
          const elRect = primary.getBoundingClientRect()
          const lNarrow = Math.max(0, mRect.left - elRect.left)
          const pageWWide = mRect.width * wideScale
          const lWide = Math.max(0, (elRect.width - pageWWide) / 2)
          state.collapseEndDip = lWide - lNarrow * wideScale
        } else {
          state.collapseEndDip = 0
        }
        if (Math.abs(shiftDip) >= 0.25) {
          for (const el of els) {
            if (!el.isConnected) continue
            const z = readZoom(el)
            el.style.transform = `translate3d(${shiftDip / z}px, 0, 0)`
          }
        }
        resolveLock()
      }
      if (typeof ResizeObserver === 'undefined') {
        resolveLock()
        return true
      }
      const ro = new ResizeObserver(() => {
        if (Math.abs(document.documentElement.clientWidth - startW) >= 2) {
          onResized()
        }
      })
      ro.observe(document.documentElement)
      state.ro = ro
      return true
    },
    waitCollapseLock(timeoutMs: number) {
      const d = activeDelegate ?? resolveDelegate()
      if (d) return d.waitCollapseLock(timeoutMs)
      if (!state.ro) return Promise.resolve(true)
      return new Promise<boolean>((resolve) => {
        state.lockResolve = resolve
        state.timer = setTimeout(() => {
          if (state.ro) {
            try {
              state.ro.disconnect()
            } catch {
              // Ignore
            }
            state.ro = null
          }
          state.timer = null
          resolveLock()
        }, timeoutMs)
      })
    },
    startCollapseGlide(durationMs: number, easing: string, delayMs: number = 0) {
      const d = activeDelegate ?? resolveDelegate()
      if (d) return d.startCollapseGlide(durationMs, easing, delayMs)
      const els = state.els.filter((el) => el.isConnected)
      const activeEls = els.length ? els : liveElements()
      if (!activeEls.length) return false
      const primary = activeEls[0]!
      const z = readZoom(primary)
      const fromDip = state.lockedShift || readTxDip(primary, z)
      const toDip = state.collapseEndDip
      const toScale = state.collapseEndScale
      const hasScale = Math.abs(toScale - 1) > 0.002
      state.lockedShift = 0
      runAnim(activeEls, fromDip, toDip, durationMs, easing, !hasScale, delayMs, 1, toScale)
      return true
    },
    armCollapseCommitClear() {
      const d = activeDelegate ?? resolveDelegate()
      if (d) return d.armCollapseCommitClear()
      if (Math.abs(state.activeScale - 1) <= 0.002) return false
      const els = state.els.filter((el) => el.isConnected)
      const activeEls = els.length ? els : liveElements()
      if (!activeEls.length) {
        cleanup(true)
        setTransitionActive(false)
        return false
      }
      state.els = activeEls
      return armScaleRefitClear(activeEls)
    },
    prepareExpand(panelWidthPx: number, skipRaf: boolean = false) {
      const d = resolveDelegate()
      if (d) return d.prepareExpand(panelWidthPx, skipRaf)
      const els = liveElements()
      const measureEl = measureElement(els)
      if (!els.length || !measureEl) return Promise.resolve(false)
      const primary = els[0]!
      const z = readZoom(primary)
      const curTx = readTxDip(primary, z)
      const curScale = readScale(primary)
      const rawScale = target.predictNarrowScale?.(panelWidthPx)
      const targetScale =
        typeof rawScale === 'number' && Number.isFinite(rawScale) && rawScale > 0.2 && rawScale < 2
          ? rawScale
          : 1
      const customShift = target.predictNarrowShift?.(panelWidthPx)
      let targetTx: number
      if (typeof customShift === 'number' && Number.isFinite(customShift)) {
        targetTx = customShift
      } else if (Math.abs(targetScale - 1) > 0.002) {
        // With transform-origin: 0 0 on el, measureEl at local offset L_closed
        // lands at tx + L_closed * targetScale; match expected centered L_open.
        const elRect = primary.getBoundingClientRect()
        const mRect = measureEl.getBoundingClientRect()
        const lClosed = Math.max(0, (mRect.left - elRect.left) / curScale)
        const pageWClosed = mRect.width / curScale
        const rowWClosed = elRect.width / curScale
        const rowWOpen = Math.max(40, rowWClosed - panelWidthPx)
        const pageWOpen = pageWClosed * targetScale
        const lOpen = Math.max(0, (rowWOpen - pageWOpen) / 2)
        targetTx = lOpen - lClosed * targetScale
      } else {
        targetTx = computeDefaultNarrowShift(primary, measureEl, panelWidthPx, curTx)
      }
      cleanup(false)
      state.els = els
      const hasScale = Math.abs(curScale - 1) > 0.002 || Math.abs(targetScale - 1) > 0.002
      for (const el of els) {
        const ez = readZoom(el)
        el.style.willChange = 'transform'
        el.style.transition = 'none'
        if (hasScale) el.style.transformOrigin = '0 0'
        el.style.transform = formatTransform(curTx, ez, curScale)
      }
      state.prepared = {
        els,
        fromDip: curTx,
        toDip: targetTx,
        fromScale: curScale,
        toScale: targetScale,
      }
      if (skipRaf || typeof requestAnimationFrame !== 'function') return Promise.resolve(true)
      return new Promise<boolean>((resolve) => {
        let done = false
        const finish = (): void => {
          if (done) return
          done = true
          resolve(true)
        }
        const guard = setTimeout(finish, 20)
        requestAnimationFrame(() => {
          clearTimeout(guard)
          finish()
        })
      })
    },
    startPreparedExpand(durationMs: number, easing: string, delayMs: number = 0) {
      const d = activeDelegate ?? resolveDelegate()
      if (d) return d.startPreparedExpand(durationMs, easing, delayMs)
      const prep = state.prepared
      state.prepared = null
      if (prep && prep.els.some((el) => el.isConnected)) {
        const els = prep.els.filter((el) => el.isConnected)
        runAnim(
          els,
          prep.fromDip,
          prep.toDip,
          durationMs,
          easing,
          false,
          delayMs,
          prep.fromScale,
          prep.toScale,
        )
        return true
      }
      return false
    },
    reverseToClosed(durationMs: number, easing: string, delayMs: number = 0) {
      const d = activeDelegate ?? resolveDelegate()
      if (d) return d.reverseToClosed(durationMs, easing, delayMs)
      const els = state.els.filter((el) => el.isConnected)
      const activeEls = els.length ? els : liveElements()
      if (!activeEls.length) return false
      const primary = activeEls[0]!
      const z = readZoom(primary)
      const curTx = readTxDip(primary, z)
      const curScale = readScale(primary)
      cleanup(false)
      runAnim(activeEls, curTx, 0, durationMs, easing, true, delayMs, curScale, 1)
      return true
    },
    armExpandCommitClear() {
      const d = activeDelegate ?? resolveDelegate()
      if (d) return d.armExpandCommitClear()
      const els = state.els.filter((el) => el.isConnected)
      const activeEls = els.length ? els : liveElements()
      if (!activeEls.length) return false
      state.els = activeEls
      const hasScale = Math.abs(state.activeScale - 1) > 0.002
      if (hasScale) {
        return armScaleRefitClear(activeEls)
      }
      const startDocW = document.documentElement.clientWidth
      if (state.ro) {
        try {
          state.ro.disconnect()
        } catch {
          // Ignore
        }
        state.ro = null
      }
      if (state.timer !== null) {
        clearTimeout(state.timer)
        state.timer = null
      }
      const clearNow = (): void => {
        cleanup(true)
      }
      if (typeof ResizeObserver === 'undefined') {
        clearNow()
        return true
      }
      const ro = new ResizeObserver(() => {
        if (Math.abs(document.documentElement.clientWidth - startDocW) >= 2) {
          clearNow()
        }
      })
      ro.observe(document.documentElement)
      state.ro = ro
      state.timer = setTimeout(clearNow, 120)
      return true
    },
    clear() {
      if (activeDelegate) {
        void activeDelegate.clear()
        activeDelegate = null
      }
      cleanup(true)
      setTransitionActive(false)
      return true
    },
  }
}

/**
 * Register an editor's centered content container(s) and transition lifecycle
 * hook for native sidebar motion. Returns a cleanup function suitable for use
 * in a React `useEffect`.
 */
export function registerSidebarMotionTarget(target: SidebarMotionTarget): () => void {
  if (typeof window === 'undefined') return () => {}
  const runtime = createRuntime(target)
  const host = window as unknown as Record<symbol, SidebarMotionRuntime | undefined>
  Object.defineProperty(host, SIDEBAR_MOTION_KEY, {
    value: runtime,
    configurable: true,
    writable: true,
  })
  return () => {
    void runtime.clear()
    if (host[SIDEBAR_MOTION_KEY] === runtime) {
      delete host[SIDEBAR_MOTION_KEY]
    }
  }
}
