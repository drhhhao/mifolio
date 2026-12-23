import { chmodSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { readFileSync } from 'node:fs'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { reportDocumentOpenFailed } from '@mifolio/electron-utils/file-access'
import { createFileAccessNotices, type FileAccessNotices } from '../src/main/file-access-notices'

let dir: string
let doc: string
const show = vi.fn()
const closeView = vi.fn()
let notices: FileAccessNotices

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'notices-'))
  doc = join(dir, 'book.xlsx')
  writeFileSync(doc, 'bytes')
  show.mockReset()
  closeView.mockReset()
  notices = createFileAccessNotices({ lang: () => 'en', show, closeView })
})

afterEach(() => {
  notices.dispose()
  chmodSync(doc, 0o666)
  rmSync(dir, { recursive: true, force: true })
})

describe('the open router pre-check', () => {
  it('lets a readable file through without a word', () => {
    expect(notices.checkOpenable(doc)).toBe(true)
    expect(show).not.toHaveBeenCalled()
  })

  it('says why a missing file does not open', () => {
    expect(notices.checkOpenable(join(dir, 'gone.xlsx'))).toBe(false)
    expect(show).toHaveBeenCalledWith(expect.objectContaining({ type: 'error' }))
  })
})

describe('a document that opened', () => {
  it('announces a read-only file once per view', async () => {
    chmodSync(doc, 0o444)
    await notices.documentOpened(3, doc)
    await notices.documentOpened(3, doc)
    expect(show).toHaveBeenCalledTimes(1)
    expect(show.mock.calls[0]![0]).toMatchObject({ type: 'info' })
    expect(show.mock.calls[0]![0].message).toContain('read-only')
  })

  it('stays quiet when saving will work', async () => {
    await notices.documentOpened(3, doc)
    expect(show).not.toHaveBeenCalled()
  })
})

describe('an open that failed after the tab existed', () => {
  const settle = () => new Promise((resolve) => setImmediate(resolve))

  it('shows the reason and closes the empty view', async () => {
    reportDocumentOpenFailed({ wcId: 7, filePath: doc, problem: 'in-use', emptyView: true })
    await settle()
    expect(show).toHaveBeenCalledWith(expect.objectContaining({ type: 'error' }))
    expect(closeView).toHaveBeenCalledWith(7)
  })

  it('keeps a view that still holds another document', async () => {
    reportDocumentOpenFailed({ wcId: 7, filePath: doc, problem: 'unreadable', emptyView: false })
    await settle()
    expect(closeView).not.toHaveBeenCalled()
  })

  it('closes without a dialog when the user declined the open', async () => {
    reportDocumentOpenFailed({ wcId: 7, filePath: doc, problem: null, emptyView: true })
    await settle()
    expect(show).not.toHaveBeenCalled()
    expect(closeView).toHaveBeenCalledWith(7)
  })
})

/** index.ts is the Electron entry and cannot be imported; assert the wiring */
describe('shell wiring', () => {
  const source = readFileSync(join(import.meta.dirname, '../src/main/index.ts'), 'utf8')

  it('checks the file before creating a tab and notifies from every opened hook', () => {
    expect(source).toContain('fileAccessNotices.checkOpenable(filePath)')
    expect(source.match(/fileAccessNotices\.documentOpened\(/g)).toHaveLength(3)
  })
})
