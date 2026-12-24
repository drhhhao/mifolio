/**
 * The launch splash plays once per process: on the shell window a real launch
 * opens, never on a reload, a re-created window (macOS ⌘W then dock click), a
 * second-instance hand-off or a tray reveal.
 *
 * While it plays the renderer's overlay must be the topmost thing in the
 * window, but restored documents are WebContentsViews stacked above the shell
 * page — so the gate also tells the tab manager to keep them hidden until the
 * renderer reports the splash done. Watchdogs release that cover if the
 * renderer never claims the splash or never finishes it, so a failed renderer
 * can never leave the documents hidden.
 */
export interface SplashGate {
  /** a real launch is about to open the shell window: the splash will play */
  arm(): void
  /** true while views must stay hidden (armed or playing) */
  covering(): boolean
  /** the renderer asks whether to play; true only for the first ask after arm() */
  claim(): boolean
  /** the renderer finished (or skipped) the splash */
  done(): void
}

export interface SplashGateOptions {
  /** called once when the cover lifts, for whatever reason */
  onRelease: () => void
  /** release if the renderer has not claimed by then (ms) */
  claimTimeoutMs?: number
  /** release if a claimed splash has not finished by then (ms) */
  playTimeoutMs?: number
  setTimer?: (fn: () => void, ms: number) => unknown
  clearTimer?: (handle: unknown) => void
}

export function createSplashGate(options: SplashGateOptions): SplashGate {
  const setTimer = options.setTimer ?? ((fn, ms) => setTimeout(fn, ms))
  const clearTimer = options.clearTimer ?? ((h) => clearTimeout(h as ReturnType<typeof setTimeout>))
  let state: 'idle' | 'armed' | 'playing' | 'spent' = 'idle'
  let timer: unknown = null

  const stopTimer = (): void => {
    if (timer !== null) clearTimer(timer)
    timer = null
  }
  const release = (): void => {
    const wasCovering = state === 'armed' || state === 'playing'
    stopTimer()
    state = 'spent'
    if (wasCovering) options.onRelease()
  }

  return {
    arm() {
      if (state !== 'idle') return
      state = 'armed'
      timer = setTimer(release, options.claimTimeoutMs ?? 10_000)
    },
    covering: () => state === 'armed' || state === 'playing',
    claim() {
      if (state !== 'armed') {
        // a reload or a second window: nothing to play, and nothing may stay hidden
        release()
        return false
      }
      stopTimer()
      state = 'playing'
      timer = setTimer(release, options.playTimeoutMs ?? 8_000)
      return true
    },
    done: release,
  }
}
