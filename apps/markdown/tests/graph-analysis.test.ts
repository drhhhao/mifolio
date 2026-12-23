/**
 * Unit tests for the link graph analysis pipeline: hub/orphan filtering,
 * deterministic Louvain clustering, folder/hub community naming, and
 * Connected-Papers relatedness scoring.
 */
import { describe, expect, it } from 'vitest'
import type { WikiGraph } from '../src/shared/ipc'
import {
  analyzeGraph,
  classifyDocTier,
  computeRelatedness,
  extractDateKey,
} from '../src/renderer/components/graph-analysis'

function makeVault(
  nodes: Array<{ path: string; name?: string; relPath?: string }>,
  edges: Array<[string, string]>,
): WikiGraph {
  return {
    nodes: nodes.map((n) => ({
      path: n.path,
      name: n.name ?? n.path.replace(/\.md$/, '').split('/').pop()!,
      relPath: n.relPath ?? n.path,
    })),
    edges: edges.map(([from, to]) => ({ from, to })),
    truncated: false,
    totalNotes: nodes.length,
  }
}

describe('analyzeGraph', () => {
  it('handles an empty vault cleanly', () => {
    const model = analyzeGraph({ nodes: [], edges: [], truncated: false, totalNotes: 0 })
    expect(model.n).toBe(0)
    expect(model.m).toBe(0)
    expect(model.communities).toEqual([])
    expect(model.hiddenHubs).toBe(0)
    expect(model.hiddenOrphans).toBe(0)
  })

  it('falls back to showing all nodes when the vault has only orphans', () => {
    const model = analyzeGraph(
      makeVault([{ path: 'a.md' }, { path: 'b.md' }, { path: 'c.md' }], []),
    )
    expect(model.n).toBe(3)
    expect(model.hiddenHubs).toBe(0)
    expect(model.hiddenOrphans).toBe(0)
    expect(model.communities.length).toBe(1)
  })

  it('hides root index/log hub pages and orphans on a multi-cluster vault', () => {
    const nodes: Array<{ path: string }> = [{ path: 'index.md' }, { path: 'orphan.md' }]
    const edges: Array<[string, string]> = []
    // Cluster A: 6 tightly linked notes under alpha/
    for (let i = 0; i < 6; i++) {
      const p = `alpha/a${i}.md`
      nodes.push({ path: p })
      edges.push(['index.md', p])
      for (let j = i + 1; j < 6; j++) {
        edges.push([p, `alpha/a${j}.md`])
      }
    }
    // Cluster B: 6 tightly linked notes under beta/
    for (let i = 0; i < 6; i++) {
      const p = `beta/b${i}.md`
      nodes.push({ path: p })
      edges.push(['index.md', p])
      for (let j = i + 1; j < 6; j++) {
        edges.push([p, `beta/b${j}.md`])
      }
    }
    // One bridge edge between clusters
    edges.push(['alpha/a0.md', 'beta/b0.md'])

    const model = analyzeGraph(makeVault(nodes, edges))
    expect(model.hiddenHubs).toBe(1)
    expect(model.hiddenOrphans).toBe(1)
    expect(model.n).toBe(12)
    expect(model.indexByPath.has('index.md')).toBe(false)
    expect(model.indexByPath.has('orphan.md')).toBe(false)

    // Louvain separates alpha and beta cleanly into 2 communities named by folder (>= 40%)
    expect(model.communities.length).toBe(2)
    const commNames = model.communities.map((c) => c.name).sort()
    expect(commNames).toEqual(['alpha', 'beta'])

    // Every alpha note shares one community, every beta note shares the other
    const aComm = model.comm[model.indexByPath.get('alpha/a0.md')!]
    const bComm = model.comm[model.indexByPath.get('beta/b0.md')!]
    expect(aComm).not.toBe(bComm)
    for (let i = 0; i < 6; i++) {
      expect(model.comm[model.indexByPath.get(`alpha/a${i}.md`)!]).toBe(aComm)
      expect(model.comm[model.indexByPath.get(`beta/b${i}.md`)!]).toBe(bComm)
    }

    // Intra-cluster depth: bridge node a0 has lower core depth than a purely internal node
    const coreBridge = model.core[model.indexByPath.get('alpha/a0.md')!]!
    const coreInternal = model.core[model.indexByPath.get('alpha/a1.md')!]!
    expect(coreBridge).toBeLessThan(coreInternal)
  })

  it('uses parent folder name for README notes and falls back to top hub title when folders are scattered', () => {
    const nodes = [
      { path: 'topic/README.md', name: 'README', relPath: 'topic/README.md' },
      { path: 'misc1/n1.md' },
      { path: 'misc2/n2.md' },
      { path: 'misc3/n3.md' },
    ]
    const edges: Array<[string, string]> = [
      ['misc1/n1.md', 'topic/README.md'],
      ['misc2/n2.md', 'topic/README.md'],
      ['misc3/n3.md', 'topic/README.md'],
    ]
    const model = analyzeGraph(makeVault(nodes, edges))
    const readmeIdx = model.indexByPath.get('topic/README.md')!
    expect(model.names[readmeIdx]).toBe('topic')
    // No folder reaches 40% (each is 25%), so community falls back to top in-degree note title
    expect(model.communities[0]?.name).toBe('topic')
  })

  it('is deterministic across repeated runs on the same input', () => {
    const graph = makeVault(
      [{ path: 'a.md' }, { path: 'b.md' }, { path: 'c.md' }, { path: 'd.md' }],
      [
        ['a.md', 'b.md'],
        ['b.md', 'c.md'],
        ['c.md', 'd.md'],
        ['d.md', 'a.md'],
      ],
    )
    const first = analyzeGraph(graph)
    const second = analyzeGraph(graph)
    expect(Array.from(first.comm)).toEqual(Array.from(second.comm))
    expect(first.communities).toEqual(second.communities)
  })
})

describe('computeRelatedness', () => {
  it('ranks mutual > one-way > co-linked indirect > unrelated and sets direction bits', () => {
    const graph = makeVault(
      [
        { path: 'focus.md' },
        { path: 'mutual.md' },
        { path: 'out.md' },
        { path: 'in.md' },
        { path: 'indirect.md' },
        { path: 'far.md' },
      ],
      [
        ['focus.md', 'mutual.md'],
        ['mutual.md', 'focus.md'],
        ['focus.md', 'out.md'],
        ['in.md', 'focus.md'],
        // indirect shares out-link to `out.md` and in-link from `in.md`
        ['indirect.md', 'out.md'],
        ['in.md', 'indirect.md'],
        // far is connected only to mutual, sharing no direct link with focus
        ['far.md', 'mutual.md'],
      ],
    )
    const model = analyzeGraph(graph)
    const score = new Float32Array(model.n)
    const dir = new Uint8Array(model.n)
    const idx = (p: string): number => model.indexByPath.get(p)!

    computeRelatedness(model, idx('focus.md'), score, dir)

    expect(score[idx('focus.md')]).toBe(1)
    expect(dir[idx('mutual.md')]).toBe(3)
    expect(dir[idx('out.md')]).toBe(1)
    expect(dir[idx('in.md')]).toBe(2)
    expect(dir[idx('indirect.md')]).toBe(0)

    expect(score[idx('mutual.md')]!).toBeGreaterThan(score[idx('out.md')]!)
    expect(score[idx('out.md')]!).toBeGreaterThan(score[idx('indirect.md')]!)
    expect(score[idx('indirect.md')]!).toBeGreaterThan(0)
  })
})

describe('universal tier classification and scope sorting', () => {
  it('classifies formal, process/draft, and archive/old paths across English and Chinese conventions', () => {
    expect(classifyDocTier('work/design/spec.md')).toBe(0)
    expect(classifyDocTier('work/design/drafts/2026-10-01_wip.md')).toBe(1)
    expect(classifyDocTier('work/design/_过程/note.md')).toBe(1)
    expect(classifyDocTier('04_工作总结/2026/2026-W47.md')).toBe(1)
    expect(classifyDocTier('work/design/archive/v1.md')).toBe(2)
    expect(classifyDocTier('work/design/_旧版/20261223_old.md')).toBe(2)
  })

  it('extracts sortable dates from common filename formats', () => {
    expect(extractDateKey('a/20261223_plan.md')).toBeGreaterThan(
      extractDateKey('a/20261101_plan.md'),
    )
    expect(extractDateKey('a/2026-12-23_note.md')).toBeGreaterThan(
      extractDateKey('a/2026-10-01.md'),
    )
    expect(extractDateKey('a/2026-W48.md')).toBeGreaterThan(extractDateKey('a/2026-W40.md'))
    expect(extractDateKey('a/undated.md')).toBe(0)
  })

  it('orders direct-root formal notes before process notes and archives, and excludes archives from coreDocs', () => {
    const graph = makeVault(
      [
        { path: 'proj/topic/overview.md' },
        { path: 'proj/topic/sub/detail.md' },
        { path: 'proj/topic/drafts/20261101_wip.md' },
        { path: 'proj/topic/drafts/20261201_wip.md' },
        { path: 'proj/topic/archive/20261220_old.md' },
        { path: 'proj/topic/archive/20261010_older.md' },
      ],
      [
        // Give the archived note the highest link count to verify it still sinks to the bottom
        ['proj/topic/overview.md', 'proj/topic/archive/20261220_old.md'],
        ['proj/topic/sub/detail.md', 'proj/topic/archive/20261220_old.md'],
        ['proj/topic/drafts/20261101_wip.md', 'proj/topic/archive/20261220_old.md'],
        ['proj/topic/drafts/20261201_wip.md', 'proj/topic/archive/20261220_old.md'],
        ['proj/topic/archive/20261010_older.md', 'proj/topic/archive/20261220_old.md'],
        ['proj/topic/overview.md', 'proj/topic/sub/detail.md'],
      ],
    )
    const model = analyzeGraph(graph)
    const topicFolder = model.folderSections[0]!.items[0]!
    expect(topicFolder.nodes.map((i) => model.paths[i])).toEqual([
      'proj/topic/overview.md',
      'proj/topic/sub/detail.md',
      'proj/topic/drafts/20261201_wip.md',
      'proj/topic/drafts/20261101_wip.md',
      'proj/topic/archive/20261220_old.md',
      'proj/topic/archive/20261010_older.md',
    ])
    // coreDocs strictly excludes archive and draft notes when formal notes exist
    // (tie-break by inDeg puts detail ahead of overview since overview -> detail)
    expect(model.coreDocs.map((i) => model.paths[i])).toEqual([
      'proj/topic/sub/detail.md',
      'proj/topic/overview.md',
    ])
  })
})
