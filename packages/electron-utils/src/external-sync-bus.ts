/**
 * Process-wide in-memory bridge between the 7 editor main-process modules and
 * the shell's external-sync coordinator. Living in @mifolio/electron-utils
 * keeps all editor apps decoupled from apps/shell with zero circular imports.
 */

export type ExternalSyncEventKind = 'reloaded' | 'conflict' | 'resolved' | 'deleted'

export interface ExternalSyncEvent {
  wcId: number
  filePath: string
  kind: ExternalSyncEventKind
  timestamp: number
}

export interface ExternalSyncHostHandlers {
  /** Reload the document from disk. When force=true, discard unsaved local edits. */
  reloadFromDisk: (opts?: { force?: boolean }) => Promise<boolean>
  /** Dismiss the external-change conflict and keep the user's current edits. */
  keepMine: () => Promise<void>
}

const handlersByWc = new Map<number, ExternalSyncHostHandlers>()
const syncListeners = new Set<(event: ExternalSyncEvent) => void>()
const dirtyListeners = new Set<(wcId: number, dirty: boolean) => void>()
const reviewListeners = new Set<(wcId: number, active: boolean) => void>()
const activeReviewWcIds = new Set<number>()

export function registerExternalSyncHandlers(
  wcId: number,
  handlers: ExternalSyncHostHandlers,
): () => void {
  handlersByWc.set(wcId, handlers)
  return () => {
    if (handlersByWc.get(wcId) === handlers) handlersByWc.delete(wcId)
  }
}

export function emitExternalSyncEvent(event: ExternalSyncEvent): void {
  for (const listener of syncListeners) {
    try {
      listener(event)
    } catch {
      // Isolate individual listener errors from the emitting editor.
    }
  }
}

export function onExternalSyncEvent(listener: (event: ExternalSyncEvent) => void): () => void {
  syncListeners.add(listener)
  return () => {
    syncListeners.delete(listener)
  }
}

export function emitDocumentDirtyChanged(wcId: number, dirty: boolean): void {
  for (const listener of dirtyListeners) {
    try {
      listener(wcId, dirty)
    } catch {
      // Isolate individual listener errors from the emitting editor.
    }
  }
}

export function onDocumentDirtyChanged(
  listener: (wcId: number, dirty: boolean) => void,
): () => void {
  dirtyListeners.add(listener)
  return () => {
    dirtyListeners.delete(listener)
  }
}

export function emitExternalReviewChanged(wcId: number, active: boolean): void {
  if (active) activeReviewWcIds.add(wcId)
  else activeReviewWcIds.delete(wcId)
  for (const listener of reviewListeners) {
    try {
      listener(wcId, active)
    } catch {
      // Isolate individual listener errors from the emitting editor.
    }
  }
}

export function hasActiveExternalReview(wcId: number): boolean {
  return activeReviewWcIds.has(wcId)
}

export function onExternalReviewChanged(
  listener: (wcId: number, active: boolean) => void,
): () => void {
  reviewListeners.add(listener)
  return () => {
    reviewListeners.delete(listener)
  }
}

export async function invokeExternalSyncReload(
  wcId: number,
  opts?: { force?: boolean },
): Promise<boolean> {
  const handlers = handlersByWc.get(wcId)
  if (!handlers) return false
  return handlers.reloadFromDisk(opts)
}

export async function invokeExternalSyncKeepMine(wcId: number): Promise<void> {
  const handlers = handlersByWc.get(wcId)
  if (!handlers) return
  await handlers.keepMine()
}

export function hasExternalSyncHandlers(wcId: number): boolean {
  return handlersByWc.has(wcId)
}

export function hasExternalSyncHost(): boolean {
  return syncListeners.size > 0
}
