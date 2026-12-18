/**
 * Shared contract for shell-level external AI hot-reload state, the 36px
 * conflict protection banner above WebContentsView, and sidebar file update
 * pulse badges.
 */

export const CONFLICT_BANNER_HEIGHT_PX = 36

/** Duration (ms) a file row shows the pulsing "AI updated" pill before decaying to a quiet dot. */
export const AI_PULSE_DURATION_MS = 15_000

export type ExternalSyncBannerStatus = 'conflict' | 'deleted'

export interface ActiveExternalSyncBanner {
  tabId: string
  filePath: string
  status: ExternalSyncBannerStatus
  updatedAt: number
}

export interface ExternalFilePulse {
  /** Normalized file path reported by watcher or editor reload. */
  filePath: string
  /** Timestamp (ms) of the external modification. */
  updatedAt: number
  /** 'conflict' if the open tab has unsaved local edits; otherwise 'updated'. */
  state: 'updated' | 'conflict'
}

export interface ExternalSyncSnapshot {
  /** Banner to render above the currently active document tab, or null if none. */
  activeBanner: ActiveExternalSyncBanner | null
  /** Recent external AI file updates for sidebar tree badges and ribbon dot. */
  pulses: ExternalFilePulse[]
  /** Tab IDs that currently have an unresolved external conflict. */
  conflictTabIds: string[]
  /** Tab IDs that were recently silently hot-reloaded. */
  recentlyReloadedTabIds: string[]
}

export function computeTopBannerHeightPx(
  banner: ActiveExternalSyncBanner | null,
  uiScale: number,
): number {
  if (!banner) return 0
  const safeScale = Number.isFinite(uiScale) && uiScale > 0 ? uiScale : 1
  return Math.round(CONFLICT_BANNER_HEIGHT_PX * safeScale)
}

export interface ExternalSyncApi {
  getSnapshot(): Promise<ExternalSyncSnapshot>
  onSnapshotChanged(handler: (snapshot: ExternalSyncSnapshot) => void): () => void
  reloadTabFromDisk(tabId: string): Promise<boolean>
  keepTabMine(tabId: string): Promise<void>
  acknowledgeFilePulse(filePath: string): Promise<void>
}

export const EXTERNAL_SYNC_CHANNELS = {
  getSnapshot: 'external-sync:get-snapshot',
  snapshotChanged: 'external-sync:snapshot-changed',
  reloadTab: 'external-sync:reload-tab',
  keepMine: 'external-sync:keep-mine',
  ackPulse: 'external-sync:ack-pulse',
} as const
