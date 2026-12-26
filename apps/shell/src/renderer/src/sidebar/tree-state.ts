import type { FolderListing, FolderRoot } from '../../../shared/home-api'

export interface ToggleDirTransition {
  next: Set<string> | null
  changed: boolean
  shouldLoad: boolean
}

/**
 * Parse persisted expanded-folder keys from localStorage and normalize every
 * entry so case/separator differences on Windows never leave stale duplicates.
 */
export function parsePersistedExpandedDirs(
  raw: string | null,
  normalizeKey: (path: string) => string,
): Set<string> {
  if (!raw) return new Set()
  try {
    const parsed: unknown = JSON.parse(raw)
    if (!Array.isArray(parsed)) return new Set()
    const result = new Set<string>()
    for (const value of parsed) {
      if (typeof value !== 'string' || value.length === 0) continue
      const key = normalizeKey(value)
      if (key) result.add(key)
    }
    return result
  } catch {
    return new Set()
  }
}

/**
 * Walk the currently visible folder tree (starting from the active root, or
 * from each expanded root in "All Workspaces" view) and return every visible
 * expanded directory whose listing is not yet cached in `listings`.
 *
 * Walking top-down from visible roots ensures:
 * 1. Persisted nested expanded folders cascade-load immediately as each parent
 *    listing arrives, instead of staying unloaded until an unrelated click.
 * 2. Expanded descendants inside a collapsed ancestor or an inactive workspace
 *    are not fetched until that ancestor becomes visible again.
 */
export function collectVisibleDirsToLoad(
  roots: readonly FolderRoot[],
  activeRootPath: string | null,
  expandedDirs: ReadonlySet<string>,
  listings: Readonly<Record<string, FolderListing>>,
  normalizeKey: (path: string) => string,
): string[] {
  const dirsToLoad: string[] = []
  const queued = new Set<string>()
  const visited = new Set<string>()

  const queue = (dir: string) => {
    const key = normalizeKey(dir)
    if (!key || queued.has(key)) return
    queued.add(key)
    dirsToLoad.push(dir)
  }

  const walkOpenDir = (dir: string) => {
    const key = normalizeKey(dir)
    if (!key || visited.has(key)) return
    visited.add(key)
    const listing = listings[key]
    if (!listing) {
      queue(dir)
      return
    }
    for (const folder of listing.folders) {
      const fKey = normalizeKey(folder.path)
      if (expandedDirs.has(fKey)) {
        walkOpenDir(folder.path)
      }
    }
  }

  const activeRoot = activeRootPath
    ? (roots.find((r) => normalizeKey(r.path) === normalizeKey(activeRootPath)) ?? null)
    : roots.length === 1
      ? roots[0]
      : null

  if (activeRoot) {
    walkOpenDir(activeRoot.path)
  } else {
    for (const root of roots) {
      if (expandedDirs.has(normalizeKey(root.path))) {
        walkOpenDir(root.path)
      }
    }
  }

  return dirsToLoad
}

/**
 * Compute the next expanded-dir transition for a folder row click.
 * If a folder is marked expanded but has neither a loaded listing nor an
 * in-flight load (nothing is visually expanded beneath it), clicking loads
 * and reveals it instead of silently toggling it shut.
 */
export function resolveToggleDirTransition(
  prev: ReadonlySet<string>,
  key: string,
  hasListing: boolean,
  isLoading: boolean,
): ToggleDirTransition {
  const isCurrentlyExpanded = prev.has(key)
  if (isCurrentlyExpanded && !hasListing && !isLoading) {
    return { next: null, changed: false, shouldLoad: true }
  }
  const next = new Set(prev)
  if (isCurrentlyExpanded) {
    next.delete(key)
    return { next, changed: true, shouldLoad: false }
  }
  next.add(key)
  return { next, changed: true, shouldLoad: true }
}
