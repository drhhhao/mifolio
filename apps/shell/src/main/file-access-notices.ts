/**
 * What the user is told about a document that cannot be read or written, for
 * every editor in one place: the open router asks before it creates a tab, the
 * editors' opened hooks ask whether saving will work, and the editor main
 * processes report opens that failed after the tab already existed.
 */
import { existsSync, statSync } from 'node:fs'
import {
  documentAccessNotice,
  onDocumentOpenFailed,
  openFailedMessage,
  openedRestrictedMessage,
  probeReadable,
  type DocumentOpenFailure,
} from '@mifolio/electron-utils/file-access'

export interface FileAccessNoticeDeps {
  lang: () => string
  show: (options: {
    type: 'info' | 'error'
    message: string
    detail: string
  }) => void | Promise<unknown>
  /** drop the tab or detached window of a view that has no document */
  closeView: (wcId: number) => void
}

export interface FileAccessNotices {
  /** false, after saying why, when the file cannot be read: no tab is created */
  checkOpenable(filePath: string): boolean
  /** a document just opened (or landed on a new path) in this view */
  documentOpened(wcId: number, filePath: string): Promise<void>
  openFailed(failure: DocumentOpenFailure): void
  dispose(): void
}

const pause = (ms: number) => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms)

export function createFileAccessNotices(deps: FileAccessNoticeDeps): FileAccessNotices {
  const noticed = new Set<string>()

  const openFailed = (failure: DocumentOpenFailure): void => {
    if (failure.problem) {
      const { message, detail } = openFailedMessage(deps.lang(), failure.filePath, failure.problem)
      void deps.show({
        type: 'error',
        message,
        detail: failure.note ? `${detail}\n\n${failure.note.slice(0, 300)}` : detail,
      })
    }
    // the report arrives from inside the view's own IPC handler: let it unwind first
    if (failure.emptyView) setImmediate(() => deps.closeView(failure.wcId))
  }

  const dispose = onDocumentOpenFailed(openFailed)

  return {
    checkOpenable(filePath) {
      // folders are routed (and refused) by extension like before
      if (existsSync(filePath) && statSync(filePath).isDirectory()) return true
      let problem = existsSync(filePath) ? probeReadable(filePath) : ('missing' as const)
      // a virus scanner can hold a just-written file for a moment
      for (const delay of [50, 150]) {
        if (problem !== 'in-use') break
        pause(delay)
        problem = probeReadable(filePath)
      }
      if (!problem) return true
      void deps.show({ type: 'error', ...openFailedMessage(deps.lang(), filePath, problem) })
      return false
    },
    async documentOpened(wcId, filePath) {
      const key = `${wcId}|${filePath}`
      if (noticed.has(key)) return
      noticed.add(key)
      const notice = await documentAccessNotice(filePath)
      if (!notice) return
      await deps.show({
        type: 'info',
        ...openedRestrictedMessage(deps.lang(), filePath, notice.problem, notice.owner),
      })
    },
    openFailed,
    dispose,
  }
}
