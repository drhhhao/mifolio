import { describe, expect, it } from 'vitest'

import { collectLaunchPaths } from '../src/main/launch-paths'

describe('collectLaunchPaths', () => {
  it('collects supported argv files in order and removes duplicates', () => {
    expect(
      collectLaunchPaths(
        ['Mifolio.exe', 'first.docx', 'notes.pages', 'second.xlsx', 'first.docx'],
        undefined,
        () => true,
      ),
    ).toEqual(['first.docx', 'second.xlsx'])
  })

  it('accepts a .tsv from argv or the second-instance payload', () => {
    expect(
      collectLaunchPaths(['Mifolio.app', '/data/variants.tsv'], undefined, () => true),
    ).toEqual(['/data/variants.tsv'])
  })

  it('accepts the legacy Word .doc/.dot documents in either case', () => {
    expect(
      collectLaunchPaths(
        ['Mifolio.app', '/tmp/legacy.doc', '/tmp/TEMPLATE.DOT'],
        undefined,
        () => true,
      ),
    ).toEqual(['/tmp/legacy.doc', '/tmp/TEMPLATE.DOT'])
    expect(
      collectLaunchPaths(['Mifolio.exe'], { launchPaths: ['/tmp/letter.Doc'] }, () => true),
    ).toEqual(['/tmp/letter.Doc'])
  })

  /**
   * A `.txt` or `.json` is now a document the text app opens, so dropping one
   * from argv (or from a second-instance payload, or from a Finder open-file)
   * left the shell at Home with no explanation — the file had been accepted as
   * a path and then thrown away before it ever reached the open route.
   */
  it('accepts the text app extensions from argv', () => {
    expect(collectLaunchPaths(['Mifolio.app', '/notes.txt'], undefined, () => true)).toEqual([
      '/notes.txt',
    ])
    expect(collectLaunchPaths(['Mifolio.app', '/data.json'], undefined, () => true)).toEqual([
      '/data.json',
    ])
    expect(collectLaunchPaths(['Mifolio.app', '/NOTES.TXT'], undefined, () => true)).toEqual([
      '/NOTES.TXT',
    ])
    expect(collectLaunchPaths(['Mifolio.app', '/data.json.md'], undefined, () => true)).toEqual([
      '/data.json.md',
    ])
  })

  it('accepts the text app extensions from the second-instance payload', () => {
    expect(
      collectLaunchPaths(['Mifolio.exe'], { launchPaths: ['/notes.txt'] }, () => true),
    ).toEqual(['/notes.txt'])
  })

  it('accepts Visio drawings and passes a legacy .vsd on to be explained', () => {
    expect(
      collectLaunchPaths(
        ['Mifolio.app', '/tmp/flow.vsdx', '/tmp/MACROS.VSDM'],
        undefined,
        () => true,
      ),
    ).toEqual(['/tmp/flow.vsdx', '/tmp/MACROS.VSDM'])
    expect(collectLaunchPaths(['Mifolio.app', '/tmp/old.vsd'], undefined, () => true)).toEqual([
      '/tmp/old.vsd',
    ])
  })

  it('still drops a path nothing opens', () => {
    // a file that exists but is not a document the shell can route
    expect(collectLaunchPaths(['Mifolio.app', '/photo.png'], undefined, () => true)).toEqual([])
    expect(collectLaunchPaths(['Mifolio.app', '/notes.txt'], undefined, () => false)).toEqual([])
  })

  it('collects argv and second-instance payload files without duplicates', () => {
    expect(
      collectLaunchPaths(
        ['Mifolio.exe', 'first.docx', 'second.pptx'],
        {
          launchPaths: ['first.docx', 'third.pdf', 42, ''],
          launchPath: 'legacy.md',
        },
        () => true,
      ),
    ).toEqual(['first.docx', 'second.pptx', 'third.pdf', 'legacy.md'])
  })

  it('accepts a legacy launchPath payload', () => {
    expect(
      collectLaunchPaths(['Mifolio.exe'], { launchPath: 'legacy.docx' }, () => true),
    ).toEqual(['legacy.docx'])
  })

  it('falls back to the first existing unsupported argv file', () => {
    expect(
      collectLaunchPaths(
        ['Mifolio.exe', 'missing.doc', 'legacy.pages'],
        undefined,
        (path) => path === 'legacy.pages',
      ),
    ).toEqual(['legacy.pages'])
    // .doc is no longer unsupported: an existing one is collected through the
    // docs route instead of the fallback
    expect(
      collectLaunchPaths(
        ['Mifolio.exe', 'legacy.doc', 'unsupported.pages'],
        undefined,
        (path) => path === 'legacy.doc' || path === 'unsupported.pages',
      ),
    ).toEqual(['legacy.doc'])
    // .ppt converts through the slides route since the legacy importer landed
    expect(
      collectLaunchPaths(
        ['Mifolio.exe', 'legacy.ppt', 'unsupported.pages'],
        undefined,
        (path) => path === 'legacy.ppt' || path === 'unsupported.pages',
      ),
    ).toEqual(['legacy.ppt'])
  })
})
