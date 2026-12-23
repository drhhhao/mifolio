/// The folder a note's wiki features (link resolution, backlinks, tags, the
/// link graph) search: the workspace that holds the note — the default save
/// folder or one of the folders added to the sidebar — and, for a note outside
/// every workspace, the note's own folder. A fixed default-folder vault left
/// every note kept elsewhere with an empty graph and no backlinks.
import { readFileSync } from 'node:fs'
import { dirname, isAbsolute, join, relative, resolve } from 'node:path'
import { configuredDefaultSaveDir, type PathProvider } from './default-save-dir'

/** app-settings.json key of the folders added to the sidebar beside the default save folder */
export const FOLDER_ROOTS_KEY = 'folderRoots'

/** the added workspace folders from app-settings.json; [] when unset or unreadable */
export function readFolderRootsSetting(settingsPath: string): string[] {
  try {
    const raw: unknown = JSON.parse(readFileSync(settingsPath, 'utf8'))
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return []
    const value = (raw as Record<string, unknown>)[FOLDER_ROOTS_KEY]
    if (!Array.isArray(value)) return []
    return value.filter((entry): entry is string => typeof entry === 'string' && isAbsolute(entry))
  } catch {
    return []
  }
}

function contains(root: string, path: string): boolean {
  const rel = relative(root, path)
  return rel === '' || (!rel.startsWith('..') && !isAbsolute(rel))
}

/**
 * The innermost of `roots` holding `notePath`, else the note's own folder;
 * `fallback` when there is no note yet (an untitled document).
 */
export function pickVaultRoot(
  notePath: string | null | undefined,
  roots: readonly string[],
  fallback: string,
): string {
  if (!notePath) return fallback
  const note = resolve(notePath)
  let best: string | null = null
  for (const root of roots) {
    const dir = resolve(root)
    if (contains(dir, note) && (best === null || dir.length > best.length)) best = dir
  }
  return best ?? dirname(note)
}

/** convenience for the Electron mains: reads the workspaces, then picks */
export function configuredVaultRoot(
  app: PathProvider,
  notePath: string | null | undefined,
): string {
  const defaultDir = configuredDefaultSaveDir(app)
  const settingsPath = join(app.getPath('userData'), 'app-settings.json')
  return pickVaultRoot(notePath, [defaultDir, ...readFolderRootsSetting(settingsPath)], defaultDir)
}
