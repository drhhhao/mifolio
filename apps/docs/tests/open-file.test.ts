import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it, vi } from 'vitest'
import { runGuardedCandidate, runGuardedDocumentAction } from '../src/renderer/doc-dirty'
import {
  OPENABLE_DOC_EXTENSIONS,
  docImportKindForPath,
  encodeOfficeLockContent,
  findOpenableDocPath,
  isMacroEnabledDocPath,
  isNativeOoxmlDocPath,
  isOpenableDocPath,
  officeLockCandidateNames,
  parseOfficeLockOwner,
  primaryOfficeLockFileName,
} from '../src/shared/open-file'

describe('findOpenableDocPath', () => {
  it('finds Finder and Explorer document arguments case-insensitively', () => {
    expect(
      findOpenableDocPath(['/Applications/Mifolio Docs.app', '/tmp/Quarterly Plan.docx']),
    ).toBe('/tmp/Quarterly Plan.docx')
    expect(findOpenableDocPath(['Mifolio Docs.exe', 'C:\\Users\\Me\\REPORT.DOCX'])).toBe(
      'C:\\Users\\Me\\REPORT.DOCX',
    )
    // macro-enabled OOXML packages open directly without executing macros
    expect(findOpenableDocPath(['Mifolio Docs', '/tmp/budget.docm'])).toBe('/tmp/budget.docm')
    expect(findOpenableDocPath(['Mifolio Docs', '/tmp/MACRO.DOTM'])).toBe('/tmp/MACRO.DOTM')
    // .rtf routes through the RTF -> DOCX importer
    expect(findOpenableDocPath(['Mifolio Docs', '/tmp/memo.RTF'])).toBe('/tmp/memo.RTF')
    // an .odt argument routes through the import filter like the shell open
    expect(findOpenableDocPath(['Mifolio Docs', '/tmp/notes.odt'])).toBe('/tmp/notes.odt')
    // and so do the .ott template and legacy Word .doc/.dot, in either case
    expect(findOpenableDocPath(['Mifolio Docs', '/tmp/letter.ott'])).toBe('/tmp/letter.ott')
    // .hwpx (Hancom) joins too, as a converted .docx copy
    expect(findOpenableDocPath(['Mifolio Docs', '/tmp/report.HWPX'])).toBe('/tmp/report.HWPX')
    expect(findOpenableDocPath(['Mifolio Docs', '/tmp/LETTER.OTT'])).toBe('/tmp/LETTER.OTT')
    expect(findOpenableDocPath(['Mifolio Docs', '/tmp/legacy.doc'])).toBe('/tmp/legacy.doc')
    expect(findOpenableDocPath(['Mifolio Docs', '/tmp/TEMPLATE.DOT'])).toBe('/tmp/TEMPLATE.DOT')
  })

  it('ignores Electron switches and unrelated files', () => {
    expect(
      findOpenableDocPath(['Mifolio Docs', '--inspect=document.docx', '/tmp/notes.txt']),
    ).toBeNull()
  })
})

/**
 * The argv route, the external-open guard and the open dialog's picker filter
 * all read this one list. A template left out of it is unreachable from the
 * standalone app while the shell still offers it in its own dialog.
 */
describe('OPENABLE_DOC_EXTENSIONS', () => {
  it('covers every extension the argv route and the guard accept', () => {
    expect(OPENABLE_DOC_EXTENSIONS).toEqual([
      'docx',
      'docm',
      'dotm',
      'odt',
      'ott',
      'doc',
      'dot',
      'rtf',
      'hwpx',
      'hwp',
    ])
    for (const extension of OPENABLE_DOC_EXTENSIONS) {
      expect(isOpenableDocPath(`/tmp/Quarterly Plan.${extension.toUpperCase()}`)).toBe(true)
    }
  })

  it('rejects the neighbouring formats Docs does not open', () => {
    for (const path of ['/tmp/notes.txt', '/tmp/deck.odp', '/tmp/book.ods', '/tmp/slide.pptx']) {
      expect(isOpenableDocPath(path)).toBe(false)
    }
  })
})

describe('docImportKindForPath and OOXML predicates', () => {
  it('separates import filters from native OOXML and foreign formats', () => {
    expect(docImportKindForPath('/tmp/notes.odt')).toBe('odf')
    expect(docImportKindForPath('/tmp/LETTER.OTT')).toBe('odf')
    expect(docImportKindForPath('/tmp/legacy.doc')).toBe('word97')
    expect(docImportKindForPath('/tmp/TEMPLATE.DOT')).toBe('word97')
    expect(docImportKindForPath('/tmp/memo.rtf')).toBe('rtf')
    expect(docImportKindForPath('/tmp/REPORT.RTF')).toBe('rtf')
    expect(docImportKindForPath('/tmp/doc.hwp')).toBe('hwp')
    expect(docImportKindForPath('/tmp/report.docx')).toBeNull()
    expect(docImportKindForPath('/tmp/macros.docm')).toBeNull()
    expect(docImportKindForPath('/tmp/template.dotm')).toBeNull()
    expect(docImportKindForPath('/tmp/notes.txt')).toBeNull()
    expect(docImportKindForPath('/tmp/noextension')).toBeNull()

    expect(isNativeOoxmlDocPath('/tmp/report.docx')).toBe(true)
    expect(isNativeOoxmlDocPath('/tmp/macros.docm')).toBe(true)
    expect(isNativeOoxmlDocPath('/tmp/template.dotm')).toBe(true)
    expect(isNativeOoxmlDocPath('/tmp/memo.rtf')).toBe(false)

    expect(isMacroEnabledDocPath('/tmp/macros.docm')).toBe(true)
    expect(isMacroEnabledDocPath('/tmp/template.dotm')).toBe(true)
    expect(isMacroEnabledDocPath('/tmp/report.docx')).toBe(false)
  })
})

describe('MS Office ~$ lockfile helpers', () => {
  it('computes Word-compatible ~$ candidate lock filenames', () => {
    expect(primaryOfficeLockFileName('Notes.docx')).toBe('~$Notes.docx')
    expect(primaryOfficeLockFileName('Reports.docx')).toBe('~$eports.docx')
    expect(primaryOfficeLockFileName('QuarterlyReport.docx')).toBe('~$arterlyReport.docx')
    expect(officeLockCandidateNames('QuarterlyReport.docx')).toEqual([
      '~$arterlyReport.docx',
      '~$QuarterlyReport.docx',
    ])
    expect(officeLockCandidateNames('Notes.docx')).toEqual(['~$Notes.docx'])
  })

  it('round-trips ASCII and Unicode owner names in ~$ lockfile payloads', () => {
    const ascii = encodeOfficeLockContent('Alice')
    expect(ascii.length).toBe(162)
    expect(parseOfficeLockOwner(ascii)).toBe('Alice')

    const unicode = encodeOfficeLockContent('Alex Chen')
    expect(parseOfficeLockOwner(unicode)).toBe('Alex Chen')

    // Word 54-byte ASCII-only lockfile format
    const shortLock = new Uint8Array(54)
    shortLock[0] = 3
    shortLock[1] = 'B'.charCodeAt(0)
    shortLock[2] = 'o'.charCodeAt(0)
    shortLock[3] = 'b'.charCodeAt(0)
    expect(parseOfficeLockOwner(shortLock)).toBe('Bob')
  })
})

/**
 * The external-open guard and the picker filter live in the Electron main
 * module, which no unit test can import. Asserting both sites reference the one
 * shared list is what keeps the dialog and the guard from drifting apart.
 */
describe('the open dialog, same-doc New Window, lockfile check and templates in docs-main', () => {
  const source = readFileSync(join(import.meta.dirname, '../src/main/docs-main.ts'), 'utf8')

  it('offers exactly the extensions the guard accepts', () => {
    expect(source).toContain('extensions: [...OPENABLE_DOC_EXTENSIONS]')
    expect(source).not.toMatch(/extensions: \[[^\]]*'odt'[^\]]*\]/)
  })

  it('guards the external-open route with the same helper', () => {
    expect(source).toContain('if (!isOpenableDocPath(filePath)) return')
  })

  it('routes .rtf through rtfToDocxBuffer and opens .docx/.docm/.dotm directly', () => {
    const prepare = source.slice(
      source.indexOf('async function prepareDocumentForOpen('),
      source.indexOf('async function loadDocx('),
    )
    expect(prepare).toContain("const isHwp = importKind === 'hwp'")
    expect(prepare).toContain("const isRtf = importKind === 'rtf'")
    expect(prepare).toContain('await rtfToDocxBuffer(source)')
    expect(prepare).toContain(".replace(/\\.(odt|ott|hwpx?|doc|dot|rtf)$/i, '.docx')")
    expect(source).toContain('!isNativeOoxmlDocPath(filePath)')
  })

  it('opens the active saved document in a second window on View > New Window and syncs on save', () => {
    const newWindowBlock = source.slice(
      source.indexOf("'new-window': ["),
      source.indexOf("'open-recent': ["),
    )
    expect(newWindowBlock).toContain('activeDocsWebContents()')
    expect(newWindowBlock).toContain('openDocByWc.get(activeWc.id)')
    expect(newWindowBlock).toContain('shellHooks.openTab(activePath)')
    expect(newWindowBlock).toContain('createDocsWindow(activePath)')
    expect(source).toContain('notifySameDocWindowsOnSave(event.sender.id, filePath)')
  })

  it('never creates ~$ lockfiles and never leaves a new tab blank when its file cannot open', () => {
    // Office ignores a foreign owner file, so writing one would protect nothing
    expect(source).not.toContain('acquireOfficeLock(')
    expect(source).toContain('openForView(wcId, openPath, hostWindowFor(wc), true)')
    expect(source).toContain('openForView(event.sender.id, queued, dialogParent(event), true)')
    expect(source).toContain('reportDocumentOpenFailed({ wcId, filePath, problem, emptyView })')
  })

  it('offers a copy instead of attempting a save that cannot land', () => {
    const save = source.slice(
      source.indexOf("'docs:save',"),
      source.indexOf("'docs:write-recovery'"),
    )
    expect(save.indexOf('probeWritableSettled(filePath)')).toBeGreaterThan(-1)
    expect(save.indexOf('probeWritableSettled(filePath)')).toBeLessThan(
      save.indexOf('atomicWriteFile('),
    )
    expect(save).toContain('saveDocAs(event')
  })

  it('serves built-in starter templates in docs:list-templates and docs:open-template', () => {
    expect(source).toContain('listBuiltinTemplateEntries()')
    expect(source).toContain('buildBuiltinTemplateDocx(name)')
  })

  it('routes legacy Word files through doc2docx with its own dialog keys', () => {
    expect(source).toContain('convertLegacyDocToDocx')
    expect(source).toContain('docImportKindForPath(filePath)')
    for (const key of ['docImportMsg', 'docImportDetail', 'docImportConvertBtn']) {
      expect(source).toContain(key)
    }
  })
})

describe('runGuardedCandidate', () => {
  it('chooses first and guards only once a candidate exists', async () => {
    const calls: string[] = []

    await expect(
      runGuardedCandidate(
        async () => {
          calls.push('guard')
          return true
        },
        async () => {
          calls.push('choose')
          return { path: '/tmp/candidate.docx' }
        },
        async (candidate) => {
          calls.push(`commit:${candidate.path}`)
        },
      ),
    ).resolves.toBe(true)

    expect(calls).toEqual(['choose', 'guard', 'commit:/tmp/candidate.docx'])
  })

  it('never runs the guard when the picker is cancelled', async () => {
    const confirm = vi.fn(async () => true)
    const commit = vi.fn()

    await expect(runGuardedCandidate(confirm, async () => null, commit)).resolves.toBe(false)
    expect(confirm).not.toHaveBeenCalled()
    expect(commit).not.toHaveBeenCalled()
  })

  it('does not commit a candidate when the replacement is rejected', async () => {
    const choose = vi.fn(async () => ({ path: '/tmp/candidate.docx' }))
    const commit = vi.fn()

    await expect(runGuardedCandidate(async () => false, choose, commit)).resolves.toBe(false)
    expect(choose).toHaveBeenCalledTimes(1)
    expect(commit).not.toHaveBeenCalled()
  })

  it('defers the guard for a candidate the caller marks as not a document yet', async () => {
    const confirm = vi.fn(async () => true)
    const commit = vi.fn()
    const encrypted = { needsPassword: true as const, path: '/tmp/locked.docx' }

    await expect(
      runGuardedCandidate(
        confirm,
        async () => encrypted,
        commit,
        (candidate) => !('needsPassword' in candidate),
      ),
    ).resolves.toBe(true)
    expect(confirm).not.toHaveBeenCalled()
    expect(commit).toHaveBeenCalledWith(encrypted)
  })
})

describe('runGuardedDocumentAction', () => {
  it('keeps the current document when the replacement guard is canceled', async () => {
    const replace = vi.fn()

    await expect(runGuardedDocumentAction(async () => false, replace)).resolves.toBe(false)
    expect(replace).not.toHaveBeenCalled()
  })

  it('runs the replacement only after the guard accepts', async () => {
    const calls: string[] = []

    await expect(
      runGuardedDocumentAction(
        async () => {
          calls.push('guard')
          return true
        },
        async () => {
          calls.push('replace')
        },
      ),
    ).resolves.toBe(true)
    expect(calls).toEqual(['guard', 'replace'])
  })
})
