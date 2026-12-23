/**
 * Reading position across tab sleep. The shell releases a background tab's
 * renderer to free memory and rebuilds it from the file later
 * (apps/shell/src/main/tab-view-state.ts); each editor publishes here what it
 * takes to put the reader back: scroll, zoom, current slide, selected cell.
 * The shell evaluates the hook, so no preload surface grows.
 */
export interface ViewStateHook<S> {
  /** the position now, or null while there is none to keep */
  capture: () => S | null
  /**
   * Move to a saved position. Called repeatedly on a freshly woken tab: return
   * null while the document cannot take it yet, else a signature of the layout
   * it was applied to. The shell stops once that signature holds still.
   */
  apply: (state: S) => string | null
}

/** identical signatures in a row before the position counts as restored */
const SETTLED_REPEATS = 2
const MODIFIER_KEYS = new Set(['Alt', 'Control', 'Meta', 'Shift'])

let watched: unknown
/** the reader has scrolled, clicked or typed here: their position wins */
let touched = false
let lastSignature: string | null = null
let repeats = 0

export function publishViewState<S>(hook: ViewStateHook<S>): void {
  watchReader()
  ;(window as unknown as { __mifolioViewState?: unknown }).__mifolioViewState = {
    capture: () => hook.capture(),
    restore: (state: S, last: boolean): boolean => {
      if (touched) return true
      const signature = hook.apply(state)
      repeats = signature !== null && signature === lastSignature ? repeats + 1 : 0
      lastSignature = signature
      return last || repeats >= SETTLED_REPEATS
    },
  }
}

function watchReader(): void {
  if (watched === window) return
  watched = window
  for (const type of ['wheel', 'pointerdown', 'keydown']) {
    window.addEventListener(type, noteInput, { capture: true, passive: true })
  }
}

function noteInput(event: Event): void {
  const target = event.target as { closest?: (selector: string) => unknown } | null
  // answering a password or confirm prompt is not moving through the document
  if (target?.closest?.('[role="dialog"]')) return
  if (MODIFIER_KEYS.has((event as KeyboardEvent).key)) return
  touched = true
}
