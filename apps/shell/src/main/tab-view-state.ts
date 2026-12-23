/**
 * Keeps a tab's reading position across sleep. Editors publish
 * `window.__mifolioViewState` (@mifolio/ui publishViewState); the shell reads
 * it before releasing a renderer and plays it back into the rebuilt one.
 */
import type { WebContents } from 'electron'

/** each editor defines its own shape; the shell only carries it */
export type ViewState = object

export interface RestoreTiming {
  intervalMs: number
  timeoutMs: number
}

const RESTORE_TIMING: RestoreTiming = { intervalMs: 200, timeoutMs: 60_000 }
/** a renderer that cannot answer must not stall the sleep sweep */
const CAPTURE_TIMEOUT_MS = 2000

interface Held {
  state: ViewState
  restoring: boolean
}

/** positions waiting for a rebuilt renderer to take them */
const held = new WeakMap<WebContents, Held>()

/** the position to keep; one still waiting to be restored outranks the page's own */
export async function captureViewState(wc: WebContents): Promise<ViewState | undefined> {
  const waiting = held.get(wc)
  if (waiting) return waiting.state
  const reply = await withTimeout(evaluate(wc, 'hook.capture()'), CAPTURE_TIMEOUT_MS)
  return reply && typeof reply === 'object' ? reply : undefined
}

/** remember a position for a rebuilt renderer until it is shown */
export function holdViewState(wc: WebContents, state: ViewState): void {
  held.set(wc, { state, restoring: false })
}

/** an explicit jump (to a page, slide, block or range) outranks the remembered position */
export function dropViewState(wc: WebContents): void {
  held.delete(wc)
}

/** play a held position into the renderer as it loads; no-op when there is none */
export async function restoreViewState(
  wc: WebContents,
  timing: RestoreTiming = RESTORE_TIMING,
): Promise<void> {
  const entry = held.get(wc)
  if (!entry || entry.restoring) return
  entry.restoring = true
  const deadline = Date.now() + timing.timeoutMs
  while (held.get(wc) === entry && !wc.isDestroyed()) {
    const last = Date.now() >= deadline
    if (!wc.isLoading()) {
      const done = await evaluate(wc, `hook.restore(${JSON.stringify(entry.state)}, ${last})`)
      if (done === true) break
    }
    if (last) break
    await new Promise((resolve) => setTimeout(resolve, timing.intervalMs))
  }
  if (held.get(wc) === entry) held.delete(wc)
}

/** run `call` against the editor's hook; undefined when there is no one to ask */
async function evaluate(wc: WebContents, call: string): Promise<unknown> {
  try {
    if (wc.isDestroyed() || wc.isCrashed()) return undefined
    return await wc.executeJavaScript(
      `(() => { const hook = window.__mifolioViewState; return hook ? ${call} : null })()`,
    )
  } catch {
    return undefined
  }
}

function withTimeout(work: Promise<unknown>, ms: number): Promise<unknown> {
  return new Promise((resolve) => {
    const timer = setTimeout(() => resolve(undefined), ms)
    void work.then((value) => {
      clearTimeout(timer)
      resolve(value)
    })
  })
}
