/**
 * "Can this document be read / written right now?", shared by the shell and the
 * editor main processes so a locked, read-only or vanished file is reported
 * instead of turning into a blank document or a silent failed save.
 *
 * On Windows, Word, Excel and PowerPoint hold an open document with a
 * deny-write share mode: everyone else can still read it, but opening it for
 * writing fails with EBUSY. That handle is the authoritative "in use" signal.
 * A `~$` owner file on its own is not: Office itself ignores a leftover one.
 * Other platforms have no mandatory locks, so there the owner file is all
 * there is.
 */
import { accessSync, closeSync, constants, existsSync, openSync, readSync, statSync } from 'node:fs'
import { basename, dirname, extname, join } from 'node:path'
import { FILE_ACCESS_STRINGS, type FileAccessStrings } from './file-access-strings'
import { readOfficeLock } from './office-lockfile'

export type FileProblem = 'in-use' | 'read-only' | 'no-permission' | 'missing' | 'unreadable'

export function fileProblemOfError(error: unknown): FileProblem {
  switch ((error as NodeJS.ErrnoException | null)?.code) {
    case 'EBUSY':
      return 'in-use'
    case 'ENOENT':
    case 'ENOTDIR':
      return 'missing'
    case 'EACCES':
    case 'EPERM':
      return 'no-permission'
    case 'EROFS':
      return 'read-only'
    default:
      return 'unreadable'
  }
}

/** null when the file's bytes can be read now */
export function probeReadable(filePath: string): FileProblem | null {
  let fd: number | null = null
  try {
    fd = openSync(filePath, 'r')
    readSync(fd, Buffer.alloc(1), 0, 1, 0)
    return null
  } catch (error) {
    return fileProblemOfError(error)
  } finally {
    if (fd !== null) closeSync(fd)
  }
}

/** The Windows read-only attribute (or a POSIX file nobody may write). */
export function isReadOnlyFile(filePath: string): boolean {
  try {
    const s = statSync(filePath)
    return s.isFile() && (s.mode & 0o222) === 0
  } catch {
    return false
  }
}

/**
 * null when a save to `filePath` can be expected to land. A file that does not
 * exist yet is fine as long as its folder does: the save creates it.
 */
export function probeWritable(filePath: string): FileProblem | null {
  try {
    statSync(filePath)
  } catch (error) {
    const problem = fileProblemOfError(error)
    if (problem !== 'missing') return problem
    try {
      accessSync(dirname(filePath), constants.W_OK)
      return null
    } catch (dirError) {
      return fileProblemOfError(dirError)
    }
  }
  if (isReadOnlyFile(filePath)) return 'read-only'
  try {
    // opening for update changes neither the bytes nor the mtime
    closeSync(openSync(filePath, 'r+'))
    return null
  } catch (error) {
    return fileProblemOfError(error)
  }
}

/** `report (1).docx` beside `report.docx`: where a redirected save is suggested */
export function freeSiblingPath(filePath: string): string {
  const ext = extname(filePath)
  const stem = join(dirname(filePath), basename(filePath, ext))
  for (let n = 1; ; n += 1) {
    const candidate = `${stem} (${n})${ext}`
    if (!existsSync(candidate)) return candidate
  }
}

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

/** probeWritable that rides out the brief locks of virus scanners and indexers */
export async function probeWritableSettled(
  filePath: string,
  delaysMs: readonly number[] = [100, 250, 500],
): Promise<FileProblem | null> {
  let problem = probeWritable(filePath)
  for (const delay of delaysMs) {
    if (problem !== 'in-use') break
    await sleep(delay)
    problem = probeWritable(filePath)
  }
  return problem
}

/**
 * What the user should be told when a document has just opened: whether saving
 * over it is going to fail, and who holds it if an owner file says so.
 */
export async function documentAccessNotice(
  filePath: string,
  platform: NodeJS.Platform = process.platform,
): Promise<{ problem: FileProblem; owner: string } | null> {
  const writeProblem = await probeWritableSettled(filePath)
  const lock =
    writeProblem === 'in-use' || (writeProblem === null && platform !== 'win32')
      ? readOfficeLock(filePath)
      : null
  const owner = lock?.owner ?? ''
  if (writeProblem) return { problem: writeProblem, owner }
  if (lock && !(lock.source === 'mifolio' && lock.pid === process.pid)) {
    return { problem: 'in-use', owner }
  }
  return null
}

// ---- messages ----

export function fileAccessStrings(lang: string): FileAccessStrings {
  const table = FILE_ACCESS_STRINGS as Record<string, FileAccessStrings>
  return table[lang] ?? table.en!
}

const fill = (template: string, value: string) => template.replace(/\{(name|owner)\}/, () => value)

function reason(s: FileAccessStrings, problem: FileProblem, owner: string): string {
  switch (problem) {
    case 'in-use':
      return owner ? `${s.inUse}\n${fill(s.usedBy, owner)}` : s.inUse
    case 'read-only':
      return s.readOnly
    case 'no-permission':
      return s.noPermission
    case 'missing':
      return s.missing
    case 'unreadable':
      return s.unreadable
  }
}

export interface FileMessage {
  message: string
  detail: string
}

export function openFailedMessage(
  lang: string,
  filePath: string,
  problem: FileProblem,
): FileMessage {
  const s = fileAccessStrings(lang)
  return {
    message: fill(s.openFailed, basename(filePath)),
    detail: `${reason(s, problem, '')}\n\n${filePath}`,
  }
}

export function openedRestrictedMessage(
  lang: string,
  filePath: string,
  problem: FileProblem,
  owner: string,
): FileMessage {
  const s = fileAccessStrings(lang)
  return {
    message: fill(s.restricted, basename(filePath)),
    detail: `${reason(s, problem, owner)}\n\n${s.viewHint}`,
  }
}

/** one line for a status bar or a tool error */
export function saveBlockedLine(lang: string, filePath: string, problem: FileProblem): string {
  const { message, detail } = saveBlockedMessage(lang, filePath, problem)
  return `${message}: ${detail.split('\n')[0]}`
}

export function saveBlockedMessage(
  lang: string,
  filePath: string,
  problem: FileProblem,
): FileMessage & { buttons: [saveAs: string, cancel: string] } {
  const s = fileAccessStrings(lang)
  return {
    message: fill(s.saveFailed, basename(filePath)),
    detail: `${reason(s, problem, '')}\n\n${s.keepHint}`,
    buttons: [s.saveAs, s.cancel],
  }
}

/**
 * The one "this file cannot be written" prompt: true when the user wants to save
 * a copy elsewhere. `show` is the caller's dialog.showMessageBox.
 */
export async function askSaveElsewhere(
  lang: string,
  filePath: string,
  problem: FileProblem,
  show: (options: {
    type: 'warning'
    message: string
    detail: string
    buttons: string[]
    defaultId: number
    cancelId: number
    noLink: boolean
  }) => Promise<{ response: number }>,
): Promise<boolean> {
  const { message, detail, buttons } = saveBlockedMessage(lang, filePath, problem)
  const { response } = await show({
    type: 'warning',
    message,
    detail,
    buttons,
    defaultId: 0,
    cancelId: 1,
    noLink: true,
  })
  return response === 0
}

// ---- open failures: editor main processes report, the shell presents ----

export interface DocumentOpenFailure {
  wcId: number
  filePath: string
  /** null: nothing to tell (the user declined, or a dialog was already shown) */
  problem: FileProblem | null
  /** the view holds no document, so the host closes it rather than leave a blank one */
  emptyView: boolean
  /** what the parser or converter said, when the file system was not the problem */
  note?: string
}

const openFailureListeners = new Set<(failure: DocumentOpenFailure) => void>()

export function onDocumentOpenFailed(listener: (failure: DocumentOpenFailure) => void): () => void {
  openFailureListeners.add(listener)
  return () => {
    openFailureListeners.delete(listener)
  }
}

/** false when no host is listening */
export function reportDocumentOpenFailed(failure: DocumentOpenFailure): boolean {
  for (const listener of openFailureListeners) listener(failure)
  return openFailureListeners.size > 0
}
