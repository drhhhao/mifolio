/**
 * Main-process bridge to each editor's app-owned `registerSidebarMotionTarget`
 * runtime (`packages/ui/src/sidebar-motion.ts`, stored under non-enumerable
 * `Symbol.for('mifolio.sidebarMotion')`).
 *
 * Shell never hardcodes app DOM selectors or duplicates app fit-zoom math —
 * every editor owns its own centering/zoom contract in `@mifolio/ui`.
 */
import type { WebContents } from 'electron'
import { SIDEBAR_EASING } from '../shared/sidebar-api'

const PAGE_FLIP_EASING = SIDEBAR_EASING
const RT_EXPR = "window[Symbol.for('mifolio.sidebarMotion')]"

async function execMotion(wc: WebContents | null, expr: string): Promise<boolean> {
  if (!wc || wc.isDestroyed() || typeof wc.executeJavaScript !== 'function') return false
  try {
    const res = await wc.executeJavaScript(
      `(async () => { const rt = ${RT_EXPR}; if (!rt) return false; ${expr} })()`,
    )
    return Boolean(res)
  } catch {
    return false
  }
}

export function setPageFlipTransitionActive(
  wc: WebContents | null,
  active: boolean,
): Promise<boolean> {
  return execMotion(wc, `return await rt.setTransitionActive(${active ? 'true' : 'false'});`)
}

/** Freeze fit-zoom observers and arm synchronous ResizeObserver lock in one IPC hop. */
export function armCollapsePageLock(wc: WebContents | null, panelW: number = 0): Promise<boolean> {
  return execMotion(
    wc,
    `await rt.setTransitionActive(true); return await rt.armCollapseLock(${Number(panelW.toFixed(2))});`,
  )
}

export function waitCollapsePageLock(wc: WebContents | null, timeoutMs: number): Promise<boolean> {
  return execMotion(wc, `return await rt.waitCollapseLock(${Math.round(timeoutMs)});`)
}

export function startCollapsePageGlide(
  wc: WebContents | null,
  durationMs: number,
  delayMs: number = 0,
): Promise<boolean> {
  return execMotion(
    wc,
    `return await rt.startCollapseGlide(${Math.round(durationMs)}, ${JSON.stringify(PAGE_FLIP_EASING)}, ${Math.round(delayMs)});`,
  )
}

export function armCollapseCommitClear(wc: WebContents | null): Promise<boolean> {
  return execMotion(wc, 'return await rt.armCollapseCommitClear();')
}

/**
 * Freeze fit-zoom observers, compute expected narrow shift, and pre-promote
 * GPU compositor layer(s) before Frame 1 so Expand glides with 0 start kickback.
 */
export function prepareExpandPageFlip(
  wc: WebContents | null,
  panelW: number,
  skipRaf: boolean = false,
): Promise<boolean> {
  return execMotion(
    wc,
    `await rt.setTransitionActive(true); return await rt.prepareExpand(${Number(panelW.toFixed(2))}, ${skipRaf ? 'true' : 'false'});`,
  )
}

export function startPreparedExpandPageFlip(
  wc: WebContents | null,
  durationMs: number,
  delayMs: number = 0,
): Promise<boolean> {
  return execMotion(
    wc,
    `return await rt.startPreparedExpand(${Math.round(durationMs)}, ${JSON.stringify(PAGE_FLIP_EASING)}, ${Math.round(delayMs)});`,
  )
}

export function reverseToClosedPageFlip(
  wc: WebContents | null,
  durationMs: number,
  delayMs: number = 0,
): Promise<boolean> {
  return execMotion(
    wc,
    `return await rt.reverseToClosed(${Math.round(durationMs)}, ${JSON.stringify(PAGE_FLIP_EASING)}, ${Math.round(delayMs)});`,
  )
}

export function armExpandCommitClear(wc: WebContents | null): Promise<boolean> {
  return execMotion(wc, 'return await rt.armExpandCommitClear();')
}

export function clearPageFlip(wc: WebContents | null): void {
  void execMotion(wc, 'return await rt.clear();')
}
