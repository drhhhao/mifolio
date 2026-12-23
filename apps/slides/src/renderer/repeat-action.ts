/**
 * PowerPoint-style Repeat Last Action (F4, or Ctrl+Y when redo stack is empty).
 * Repeatable commands register a replay callback; invoking repeat replays the
 * most recent action without overwriting the recorded slot.
 */
import type { ActionCtx } from './action-context'

export type RepeatableAction = (ctx: ActionCtx) => void | Promise<void>

let lastAction: RepeatableAction | null = null
let replaying = false

/** Record a user action as repeatable via F4 / Ctrl+Y. Ignored while replaying. */
export function recordRepeatableAction(action: RepeatableAction): void {
  if (replaying) return
  lastAction = action
}

/** Whether a repeatable action is currently recorded. */
export function hasRepeatableAction(): boolean {
  return lastAction !== null
}

/** Clear the recorded repeatable action (e.g. when switching documents or in tests). */
export function clearRepeatableAction(): void {
  lastAction = null
}

/** Execute the last recorded repeatable action. Returns true if an action ran. */
export function repeatLastAction(ctx: ActionCtx): boolean {
  if (!lastAction) return false
  const fn = lastAction
  replaying = true
  try {
    const res = fn(ctx)
    if (res && typeof (res as Promise<void>).finally === 'function') {
      void (res as Promise<void>).finally(() => {
        replaying = false
      })
    } else {
      replaying = false
    }
  } catch (err) {
    replaying = false
    throw err
  }
  return true
}
