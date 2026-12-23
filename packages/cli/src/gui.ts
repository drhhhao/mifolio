import { existsSync, readFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'
import { realizedPath } from './fs'
import { CliError, EXIT } from './result'

/** The shell's Electron userData directory, located without Electron (MIFOLIO_USER_DATA overrides). */
export function mifolioUserDataDir(env: NodeJS.ProcessEnv): string {
  if (env.MIFOLIO_USER_DATA) return env.MIFOLIO_USER_DATA
  // Resolve the home from the env we were given (as os.homedir() does with process.env.HOME), so
  // an in-process caller with a substituted HOME never lands in the real user directories.
  const home = env.HOME || homedir()
  const base =
    process.platform === 'darwin'
      ? join(home, 'Library', 'Application Support')
      : process.platform === 'win32'
        ? env.APPDATA || join(home, 'AppData', 'Roaming')
        : env.XDG_CONFIG_HOME || join(home, '.config')
  return join(base, 'Mifolio')
}

/**
 * Every directory a live Mifolio may have published its registries under: the
 * packaged profile, then the dev profiles.
 *
 * The dev profile has been spelled two ways. It was `<name> Dev` until
 * mifolio#1879 moved the shell to `<name>-Dev` — a space breaks XDG config
 * entries, which are meant to be one token (mifolio#1817) — and the shell renames the
 * old directory on first run after that. Both spellings are scanned here, new
 * first, because a profile that was never migrated still has to be reachable:
 * a custom `MIFOLIO_USER_DATA`, a checkout whose shell has not run since the
 * rename, or a migration that could not move a busy directory.
 *
 * Both readers used to spell this list out on their own, and mifolio#1879
 * changed the shell without either of them, so the CLI went on looking for a
 * directory nothing wrote to any more.
 */
export function mifolioUserDataDirs(env: NodeJS.ProcessEnv): string[] {
  if (env.MIFOLIO_USER_DATA) return [env.MIFOLIO_USER_DATA]
  const packaged = mifolioUserDataDir(env)
  return [packaged, `${packaged}-Dev`, `${packaged} Dev`]
}

export interface GuiOpenDocuments {
  pid: number
  paths: string[]
  hotReloadSupported?: boolean
  dirtyPaths?: string[]
}

/**
 * Files the running Mifolio shell has open, from the registries it publishes
 * on every tab change (apps/shell/src/main/open-documents.ts). Empty when no
 * shell is running: a registry whose pid is gone is a crash leftover.
 */
export function guiOpenDocuments(
  env: NodeJS.ProcessEnv,
  dirs = mifolioUserDataDirs(env),
): GuiOpenDocuments[] {
  const live: GuiOpenDocuments[] = []
  for (const dir of dirs) {
    const path = join(dir, 'open-documents.json')
    if (!existsSync(path)) continue
    try {
      const raw = JSON.parse(readFileSync(path, 'utf8')) as Partial<GuiOpenDocuments>
      if (typeof raw.pid !== 'number' || !Array.isArray(raw.paths)) continue
      if (!processAlive(raw.pid)) continue
      const entry: GuiOpenDocuments = {
        pid: raw.pid,
        paths: raw.paths.filter((p): p is string => typeof p === 'string'),
      }
      if (raw.hotReloadSupported === true) {
        entry.hotReloadSupported = true
      }
      if (Array.isArray(raw.dirtyPaths)) {
        entry.dirtyPaths = raw.dirtyPaths.filter((p): p is string => typeof p === 'string')
      }
      live.push(entry)
    } catch {
      continue
    }
  }
  return live
}

function processAlive(pid: number): boolean {
  try {
    process.kill(pid, 0)
    return true
  } catch (err) {
    return (err as NodeJS.ErrnoException).code === 'EPERM'
  }
}

function normalizeGuiPath(abs: string): string {
  const real = realizedPath(abs)
  return process.platform === 'win32' ? real.toLowerCase() : real
}

/** Refuses to write a document the editor is showing; `--force` skips this. */
export function assertNotOpenInGui(abs: string, env: NodeJS.ProcessEnv): void {
  const target = normalizeGuiPath(abs)
  for (const open of guiOpenDocuments(env)) {
    const supportsHotReload = open.hotReloadSupported === true && Array.isArray(open.dirtyPaths)
    const blockingPaths = supportsHotReload ? open.dirtyPaths! : open.paths
    if (!blockingPaths.some((p) => normalizeGuiPath(p) === target)) continue
    const message = supportsHotReload
      ? `Mifolio has unsaved edits in this file: ${abs}`
      : `Mifolio has this file open: ${abs}`
    const suggestion = supportsHotReload
      ? 'save or close the tab in Mifolio first, or pass --force to write anyway (Mifolio will show a conflict banner so you can reload or keep local edits)'
      : 'close the tab in Mifolio first, or pass --force to write anyway (the editor may overwrite your change on its next save)'
    throw new CliError(
      EXIT.file,
      message,
      { gui_pid: open.pid },
      {
        reason: 'file_open_in_gui',
        suggestion,
      },
    )
  }
}
