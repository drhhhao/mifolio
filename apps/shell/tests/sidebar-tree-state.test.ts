import { describe, expect, it } from 'vitest'
import type { FolderListing, FolderRoot } from '../src/shared/home-api'
import {
  collectVisibleDirsToLoad,
  parsePersistedExpandedDirs,
  resolveToggleDirTransition,
} from '../src/renderer/src/sidebar/tree-state'

const normWin = (p: string) => p.replace(/\\/g, '/').replace(/\/+$/, '').toLowerCase()

function makeRoot(path: string, name: string): FolderRoot {
  return { path, name, usable: true, readable: true, removable: true }
}

function makeListing(dir: string, folderPaths: string[]): FolderListing {
  return {
    dir,
    folders: folderPaths.map((path) => ({
      path,
      name: path.split(/[\\/]/).pop() ?? path,
      mtimeMs: 1,
      hasSubfolders: true,
    })),
    files: [],
  }
}

describe('sidebar tree-state helpers', () => {
  it('cascade-loads persisted nested expanded dirs as each parent listing arrives', () => {
    const rootPath = 'C:\\Vault'
    const workPath = 'C:\\Vault\\03_工作区'
    const groundPath = 'C:\\Vault\\03_工作区\\地面实验'
    const teamPath = 'C:\\Vault\\03_工作区\\四终端编队'

    const roots = [makeRoot(rootPath, 'Vault')]
    const expandedDirs = new Set([normWin(workPath), normWin(teamPath)])

    // Pass 1: nothing loaded yet -> loads root
    const listings: Record<string, FolderListing> = {}
    expect(collectVisibleDirsToLoad(roots, rootPath, expandedDirs, listings, normWin)).toEqual([
      rootPath,
    ])

    // Pass 2: root loaded -> immediately discovers persisted expanded child (`workPath`)
    listings[normWin(rootPath)] = makeListing(rootPath, [workPath])
    expect(collectVisibleDirsToLoad(roots, rootPath, expandedDirs, listings, normWin)).toEqual([
      workPath,
    ])

    // Pass 3: `workPath` loaded -> immediately discovers persisted expanded grandchild (`teamPath`)
    // without waiting for the user to click an unrelated sibling like `groundPath`
    listings[normWin(workPath)] = makeListing(workPath, [groundPath, teamPath])
    expect(collectVisibleDirsToLoad(roots, rootPath, expandedDirs, listings, normWin)).toEqual([
      teamPath,
    ])

    // Pass 4: `teamPath` loaded -> nothing left to load
    listings[normWin(teamPath)] = makeListing(teamPath, [])
    expect(collectVisibleDirsToLoad(roots, rootPath, expandedDirs, listings, normWin)).toEqual([])
  })

  it('does not load expanded descendants hidden inside a collapsed ancestor or inactive workspace', () => {
    const rootA = 'C:\\VaultA'
    const rootB = 'C:\\VaultB'
    const dirA1 = 'C:\\VaultA\\Parent'
    const dirA2 = 'C:\\VaultA\\Parent\\Child'
    const dirB1 = 'C:\\VaultB\\Other'

    const roots = [makeRoot(rootA, 'VaultA'), makeRoot(rootB, 'VaultB')]
    // `dirA2` and `dirB1` are marked expanded, but `dirA1` is collapsed and `rootB` is inactive
    const expandedDirs = new Set([normWin(dirA2), normWin(dirB1)])
    const listings: Record<string, FolderListing> = {
      [normWin(rootA)]: makeListing(rootA, [dirA1]),
      [normWin(dirA1)]: makeListing(dirA1, [dirA2]),
      [normWin(rootB)]: makeListing(rootB, [dirB1]),
    }

    expect(collectVisibleDirsToLoad(roots, rootA, expandedDirs, listings, normWin)).toEqual([])

    // Expanding `dirA1` immediately surfaces `dirA2` for loading
    expandedDirs.add(normWin(dirA1))
    expect(collectVisibleDirsToLoad(roots, rootA, expandedDirs, listings, normWin)).toEqual([dirA2])
  })

  it('only loads expanded roots in "All Workspaces" multi-root mode', () => {
    const rootA = 'C:\\VaultA'
    const rootB = 'C:\\VaultB'
    const subA = 'C:\\VaultA\\SubA'
    const roots = [makeRoot(rootA, 'VaultA'), makeRoot(rootB, 'VaultB')]
    const expandedDirs = new Set([normWin(rootA), normWin(subA)])
    const listings: Record<string, FolderListing> = {}

    expect(collectVisibleDirsToLoad(roots, null, expandedDirs, listings, normWin)).toEqual([rootA])

    listings[normWin(rootA)] = makeListing(rootA, [subA])
    expect(collectVisibleDirsToLoad(roots, null, expandedDirs, listings, normWin)).toEqual([subA])
  })

  it('terminates safely if folder listings contain a cycle', () => {
    const root = 'C:\\Vault'
    const loop = 'C:\\Vault\\Loop'
    const roots = [makeRoot(root, 'Vault')]
    const expandedDirs = new Set([normWin(root), normWin(loop)])
    const listings: Record<string, FolderListing> = {
      [normWin(root)]: makeListing(root, [loop]),
      [normWin(loop)]: makeListing(loop, [root]),
    }
    expect(collectVisibleDirsToLoad(roots, root, expandedDirs, listings, normWin)).toEqual([])
  })

  it('recovers instead of collapsing when clicking an expanded folder whose listing is missing', () => {
    const key = normWin('C:\\Vault\\03_工作区\\地面实验')
    const expanded = new Set([key])

    // Visually empty because listing is missing & nothing is in flight -> load instead of collapsing
    const recover = resolveToggleDirTransition(expanded, key, false, false)
    expect(recover.changed).toBe(false)
    expect(recover.shouldLoad).toBe(true)

    // If a load is already in flight, a second click cancels/collapses cleanly
    const cancelInFlight = resolveToggleDirTransition(expanded, key, false, true)
    expect(cancelInFlight.changed).toBe(true)
    expect(cancelInFlight.next?.has(key)).toBe(false)
    expect(cancelInFlight.shouldLoad).toBe(false)

    // Normal collapse when listing is present
    const collapse = resolveToggleDirTransition(expanded, key, true, false)
    expect(collapse.changed).toBe(true)
    expect(collapse.next?.has(key)).toBe(false)
    expect(collapse.shouldLoad).toBe(false)

    // Normal expand when closed
    const open = resolveToggleDirTransition(new Set(), key, false, false)
    expect(open.changed).toBe(true)
    expect(open.next?.has(key)).toBe(true)
    expect(open.shouldLoad).toBe(true)
  })

  it('normalizes persisted expanded dir keys and ignores malformed localStorage data', () => {
    expect(parsePersistedExpandedDirs(null, normWin).size).toBe(0)
    expect(parsePersistedExpandedDirs('{bad json', normWin).size).toBe(0)
    expect(parsePersistedExpandedDirs('"not-an-array"', normWin).size).toBe(0)

    const parsed = parsePersistedExpandedDirs(
      JSON.stringify(['C:\\Vault\\03_工作区\\', 'c:/vault/03_工作区', '', 42, null]),
      normWin,
    )
    expect([...parsed]).toEqual(['c:/vault/03_工作区'])
  })
})
