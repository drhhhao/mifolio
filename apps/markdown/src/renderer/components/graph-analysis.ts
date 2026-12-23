/**
 * Pure graph analysis for the wiki link graph: hub/orphan filtering,
 * deterministic Louvain community detection, universal folder/topic naming,
 * generic tier classification (formal / process / archive), folder tree
 * indexing, CSR adjacency, and Connected-Papers relatedness scoring.
 *
 * Zero DOM or Canvas dependencies so the full pipeline runs directly in Vitest.
 */
import type { WikiGraph, WikiGraphNode } from '../../shared/ipc'

/** Maximum number of colored topic clusters kept distinct before merging. */
export const MAX_COMMUNITIES = 6

/** Common vault-root directory/log stems that act as artificial star hubs. */
const ROOT_HUB_STEMS = new Set([
  'index',
  'log',
  'moc',
  'toc',
  'home',
  'catalog',
  'contents',
  '\u76ee\u5f55',
  '\u7d22\u5f15',
  '\u65e5\u5fd7',
])

/** Leading numeric ordering prefix stripped before checking universal folder keywords (e.g. `04_`, `01-`). */
const LEADING_NUM_PREFIX_RE = /^(?:\d+|[a-zA-Z])?[_.\-\s]+/

/** Universal cross-language archive/old directory keywords (tier 2). */
const ARCHIVE_SEG_RE =
  /^(?:old|archive|archived|archives|deprecated|backup|bak|obsolete|history|legacy|trash|\u65e7\u7248|\u5f52\u6863|\u5386\u53f2|\u5907\u4efd|\u5e9f\u5f03|\u5df2\u5e9f\u5f03)$/i

/** Universal cross-language process/draft/log directory keywords (tier 1). */
const PROCESS_SEG_RE =
  /^(?:draft|drafts|wip|scratch|process|tmp|temp|journal|journals|daily|weekly|monthly|logs?|summaries|summary|\u8fc7\u7a0b|\u5e95\u7a3f|\u8c03\u7814\u5e95\u7a3f|\u8349\u7a3f|\u65e5\u5fd7|\u5468\u62a5|\u6708\u62a5|\u5de5\u4f5c\u603b\u7ed3|\u603b\u7ed3)$/i

/** Pure year/month/date folder leaves that should not serve as topic headings. */
const DATE_FOLDER_RE = /^\d{4}(?:[-_]\d{1,2}(?:[-_]\d{1,2})?)?$/

/** Generic reference/collection folder names that are weaker topic names than specific workspaces. */
const GENERIC_TOPIC_LEAF_RE =
  /^(?:notes|docs|misc|other|general|inbox|clippings|sources?|references?|templates?|\u6765\u6e90\u6458\u8981|\u6982\u5ff5\u9875|\u4e3b\u9898\u9875|\u5bf9\u6bd4\u5206\u6790|\u6536\u4ef6\u7bb1|\u901a\u7528|\u5176\u4ed6)$/i

/** Leading YYYYMMDD_ or YYYY-MM-DD_ date prefix stripped when falling back to a note title. */
const LEADING_DATE_RE = /^\d{4}[-_]?\d{2}[-_]?\d{2}[_\-\s]+/

/** Universal document lifecycle tier: 0 = formal/main, 1 = process/draft/log, 2 = archive/old. */
export type DocTier = 0 | 1 | 2

export interface GraphCommunity {
  readonly id: number
  readonly name: string
  readonly size: number
  /** dominant folder prefix (with trailing '/') if one exists, else '' */
  readonly rootPrefix: string
  /** member indices sorted by universal shallow-root + 3-tier priority */
  readonly nodes: readonly number[]
}

export interface GraphFolderItem {
  /** normalized bucket key (e.g. `work/design`, `notes`, or `''` for vault root) */
  readonly key: string
  readonly top: string
  /** leaf display label */
  readonly label: string
  /** member indices sorted by universal shallow-root + 3-tier priority */
  readonly nodes: readonly number[]
  /** up to 2 most-represented community ids in this folder */
  readonly topComms: readonly number[]
}

export interface GraphFolderSection {
  /** top-level directory label ('' for vault root) */
  readonly top: string
  readonly totalDocs: number
  readonly items: readonly GraphFolderItem[]
}

export interface AnalyzedGraph {
  readonly n: number
  readonly m: number
  readonly totalNotes: number
  readonly hiddenHubs: number
  readonly hiddenOrphans: number
  /** absolute path per kept node */
  readonly paths: readonly string[]
  /** normalized relative path per kept node */
  readonly relPaths: readonly string[]
  /** display title per kept node (parent folder used for README) */
  readonly names: readonly string[]
  /** full normalized folder breadcrumb per kept node ('' for vault root) */
  readonly folders: readonly string[]
  /** compact 1-2 segment folder breadcrumb for hover cards */
  readonly shortFolders: readonly string[]
  /** single semantic subfolder label for sidebar rows */
  readonly cleanFolders: readonly string[]
  /** normalized folder bucket key matching GraphFolderItem.key */
  readonly folderKeys: readonly string[]
  /** document tier per kept node: 0 = formal, 1 = process/draft, 2 = archive/old */
  readonly tier: Uint8Array
  /** extracted numeric date key (YYYYMMDDHHMM) or 0 when undated */
  readonly dateKey: Float64Array
  /** folder nesting depth per kept node (0 = vault root) */
  readonly folderDepth: Uint8Array
  /** fast lookup from absolute path to kept-node index */
  readonly indexByPath: ReadonlyMap<string, number>
  /** community index [0..communities.length-1] per kept node */
  readonly comm: Uint8Array
  readonly communities: readonly GraphCommunity[]
  /** real folder tree grouped by top-level directory */
  readonly folderSections: readonly GraphFolderSection[]
  readonly totalFolders: number
  /** top formal hub documents (up to 10) for quick access when groups are collapsed */
  readonly coreDocs: readonly number[]
  /** directed edge endpoints (kept-node indices) */
  readonly ls: Uint32Array
  readonly lt: Uint32Array
  /** CSR outbound adjacency */
  readonly ost: Int32Array
  readonly ol: Uint32Array
  /** CSR inbound adjacency */
  readonly ist: Int32Array
  readonly il: Uint32Array
  /** total directed degree, in-degree, undirected degree, and intra-cluster degree */
  readonly deg: Uint16Array
  readonly inDeg: Uint16Array
  readonly hdeg: Uint16Array
  readonly intraDeg: Uint16Array
  /** node radius in world px */
  readonly radius: Float32Array
  /** unselected color depth: intra-cluster centrality in [0.22, 1.0] */
  readonly core: Float32Array
}

function normalizeRelPath(relPath: string): string {
  return relPath.replace(/\\/g, '/').replace(/^\/+/, '')
}

function stripSegmentPrefix(seg: string): string {
  const stripped = seg.replace(LEADING_NUM_PREFIX_RE, '').trim()
  return stripped || seg
}

/**
 * Universal, vault-agnostic document tier heuristic:
 * - Archive/old folders (e.g. `old/`, `archive/`, or CJK archive equivalents) -> 2
 * - Process/draft/log folders (e.g. `drafts/`, `wip/`, `daily/`, or CJK equivalents) -> 1
 * - Everything else -> 0 (formal/main document)
 */
export function classifyDocTier(normRel: string): DocTier {
  const parts = normRel.split('/')
  const fileName = parts[parts.length - 1] ?? ''
  const dirParts = parts.slice(0, -1)

  for (const rawSeg of dirParts) {
    const clean = stripSegmentPrefix(rawSeg)
    if (ARCHIVE_SEG_RE.test(rawSeg) || ARCHIVE_SEG_RE.test(clean)) return 2
  }
  if (/^(?:archive_|old_|\u5f52\u6863_|\u65e7\u7248_)/i.test(fileName)) return 2

  for (const rawSeg of dirParts) {
    const clean = stripSegmentPrefix(rawSeg)
    if (PROCESS_SEG_RE.test(rawSeg) || PROCESS_SEG_RE.test(clean)) return 1
  }
  return 0
}

/** Extract a sortable numeric date key from common filename date conventions, or 0 if undated. */
export function extractDateKey(normRel: string): number {
  const fn = normRel.split('/').pop() ?? normRel
  let m = /(20\d{2})(\d{2})(\d{2})(?:[_-](\d{4}))?/.exec(fn)
  if (m) return Number(`${m[1]}${m[2]}${m[3]}${m[4] ?? '0000'}`)
  m = /(20\d{2})-(\d{2})-(\d{2})/.exec(fn)
  if (m) return Number(`${m[1]}${m[2]}${m[3]}0000`)
  m = /(20\d{2})-W(\d{2})/i.exec(fn)
  if (m) {
    const approx = Math.min(1228, Math.round(((Number(m[2]) * 7) / 30) * 100) + 100)
    return Number(m[1]) * 1e8 + approx * 1e4
  }
  m = /(20\d{2})-(\d{2})/.exec(fn)
  if (m) return Number(`${m[1]}${m[2]}310000`)
  return 0
}

function displayNameOf(node: WikiGraphNode, normRel: string): string {
  if (node.name.toLowerCase() === 'readme') {
    const parts = normRel.split('/')
    if (parts.length >= 2) {
      const parent = parts[parts.length - 2]
      if (parent) return parent
    }
  }
  return node.name
}

function folderLabelOf(normRel: string): string {
  const parts = normRel.split('/')
  if (parts.length <= 1) return ''
  return parts.slice(0, -1).join(' / ')
}

function shortFolderOf(normRel: string): string {
  const parts = normRel.split('/').slice(0, -1)
  if (parts.length === 0) return ''
  return parts.length >= 2 ? `${parts[0]} / ${parts[1]}` : parts[0]!
}

function cleanFolderOf(normRel: string): string {
  const parts = normRel.split('/').slice(0, -1)
  if (parts.length === 0) return ''
  return parts.length >= 2 ? parts[1]! : parts[0]!
}

function folderBucketOf(normRel: string): string {
  const parts = normRel.split('/').slice(0, -1)
  if (parts.length === 0) return ''
  const depth = Math.min(2, parts.length)
  return parts.slice(0, depth).join('/')
}

function cleanHubTitle(raw: string): string {
  const stripped = raw.replace(LEADING_DATE_RE, '').trim()
  return stripped || raw
}

function truncateName(s: string, maxLen: number): string {
  return s.length > maxLen ? `${s.slice(0, maxLen - 1)}\u2026` : s
}

/** Deterministic PRNG (Mulberry32) so Louvain tie-breaking is reproducible. */
function makeRng(seed: number): () => number {
  let s = seed | 0
  return () => {
    s = (s + 0x6d2b79f5) | 0
    let t = Math.imul(s ^ (s >>> 15), 1 | s)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

function buildCsr(n: number, from: Uint32Array, to: Uint32Array): [Int32Array, Uint32Array] {
  const m = from.length
  const st = new Int32Array(n + 1)
  for (let k = 0; k < m; k++) st[from[k]! + 1]!++
  for (let i = 0; i < n; i++) st[i + 1]! += st[i]!
  const fill = st.slice(0, n)
  const list = new Uint32Array(m)
  for (let k = 0; k < m; k++) {
    const u = from[k]!
    list[fill[u]!] = to[k]!
    fill[u]!++
  }
  return [st, list]
}

interface WeightedGraph {
  readonly n: number
  readonly adj: Map<number, number>[]
  readonly deg: Float64Array
  readonly totalWeight2: number
}

/**
 * Standard two-phase Louvain modularity optimization (Blondel et al., 2008)
 * on an undirected weighted graph. Deterministic via seeded Fisher-Yates order.
 */
function runLouvain(n: number, undirectedPairs: readonly [number, number][]): Uint32Array {
  const result = new Uint32Array(n)
  if (n === 0) return result
  if (undirectedPairs.length === 0) {
    result.fill(0)
    return result
  }

  let adj: Map<number, number>[] = Array.from({ length: n }, () => new Map<number, number>())
  for (const [u, v] of undirectedPairs) {
    if (u === v) continue
    adj[u]!.set(v, (adj[u]!.get(v) ?? 0) + 1)
    adj[v]!.set(u, (adj[v]!.get(u) ?? 0) + 1)
  }

  const rng = makeRng(7)
  const nodeToSuper = new Uint32Array(n)
  for (let i = 0; i < n; i++) nodeToSuper[i] = i

  const buildLevel = (levelAdj: Map<number, number>[]): WeightedGraph => {
    const ln = levelAdj.length
    const deg = new Float64Array(ln)
    let twoM = 0
    for (let u = 0; u < ln; u++) {
      let s = 0
      for (const [v, w] of levelAdj[u]!) {
        s += v === u ? w * 2 : w
      }
      deg[u] = s
      twoM += s
    }
    return { n: ln, adj: levelAdj, deg, totalWeight2: twoM }
  }

  let level = buildLevel(adj)
  if (level.totalWeight2 === 0) {
    result.fill(0)
    return result
  }

  const MAX_LEVELS = 16
  for (let pass = 0; pass < MAX_LEVELS; pass++) {
    const ln = level.n
    const twoM = level.totalWeight2
    const comm = new Int32Array(ln)
    const sigmaTot = new Float64Array(ln)
    const order = new Int32Array(ln)
    for (let i = 0; i < ln; i++) {
      comm[i] = i
      sigmaTot[i] = level.deg[i]!
      order[i] = i
    }
    for (let i = ln - 1; i > 0; i--) {
      const j = Math.floor(rng() * (i + 1))
      const tmp = order[i]!
      order[i] = order[j]!
      order[j] = tmp
    }

    const neighborWeights = new Map<number, number>()
    let anyMovedThisLevel = false
    let moved = true
    let iter = 0
    while (moved && iter < 40) {
      moved = false
      iter++
      for (let oi = 0; oi < ln; oi++) {
        const u = order[oi]!
        const ku = level.deg[u]!
        if (ku === 0) continue
        const oldComm = comm[u]!

        neighborWeights.clear()
        for (const [v, w] of level.adj[u]!) {
          if (v === u) continue
          const cv = comm[v]!
          neighborWeights.set(cv, (neighborWeights.get(cv) ?? 0) + w)
        }

        sigmaTot[oldComm]! -= ku
        const kiOld = neighborWeights.get(oldComm) ?? 0
        const removeLoss = kiOld - (sigmaTot[oldComm]! * ku) / twoM

        let bestComm = oldComm
        let bestGain = 1e-12

        for (const [candComm, kiCand] of neighborWeights) {
          if (candComm === oldComm) continue
          const gain = kiCand - (sigmaTot[candComm]! * ku) / twoM - removeLoss
          if (gain > bestGain || (gain === bestGain && candComm < bestComm)) {
            bestGain = gain
            bestComm = candComm
          }
        }

        comm[u] = bestComm
        sigmaTot[bestComm]! += ku
        if (bestComm !== oldComm) {
          moved = true
          anyMovedThisLevel = true
        }
      }
    }

    if (!anyMovedThisLevel) break

    const remap = new Map<number, number>()
    let nextId = 0
    for (let u = 0; u < ln; u++) {
      const c = comm[u]!
      if (!remap.has(c)) remap.set(c, nextId++)
      comm[u] = remap.get(c)!
    }

    for (let i = 0; i < n; i++) {
      nodeToSuper[i] = comm[nodeToSuper[i]!]!
    }

    if (nextId === ln) break

    const nextAdj: Map<number, number>[] = Array.from(
      { length: nextId },
      () => new Map<number, number>(),
    )
    for (let u = 0; u < ln; u++) {
      const cu = comm[u]!
      for (const [v, w] of level.adj[u]!) {
        const cv = comm[v]!
        if (u === v) {
          nextAdj[cu]!.set(cu, (nextAdj[cu]!.get(cu) ?? 0) + w)
        } else if (u < v) {
          if (cu === cv) {
            nextAdj[cu]!.set(cu, (nextAdj[cu]!.get(cu) ?? 0) + w)
          } else {
            nextAdj[cu]!.set(cv, (nextAdj[cu]!.get(cv) ?? 0) + w)
            nextAdj[cv]!.set(cu, (nextAdj[cv]!.get(cu) ?? 0) + w)
          }
        }
      }
    }
    adj = nextAdj
    level = buildLevel(adj)
  }

  for (let i = 0; i < n; i++) result[i] = nodeToSuper[i]!
  return result
}

function finalizeCommunities(
  n: number,
  rawComm: Uint32Array,
  undirectedPairs: readonly [number, number][],
): { comm: Uint8Array; count: number } {
  const sizes = new Map<number, number>()
  for (let i = 0; i < n; i++) {
    const c = rawComm[i]!
    sizes.set(c, (sizes.get(c) ?? 0) + 1)
  }
  const sortedIds = [...sizes.entries()]
    .sort((a, b) => b[1] - a[1] || a[0] - b[0])
    .map(([id]) => id)

  const rankOf = new Map<number, number>()
  sortedIds.forEach((id, rank) => rankOf.set(id, rank))

  const mapped = new Int32Array(n)
  for (let i = 0; i < n; i++) mapped[i] = rankOf.get(rawComm[i]!)!

  let count = sortedIds.length
  if (count > MAX_COMMUNITIES) {
    const cross = Array.from(
      { length: count - MAX_COMMUNITIES },
      () => new Int32Array(MAX_COMMUNITIES),
    )
    for (const [u, v] of undirectedPairs) {
      const cu = mapped[u]!
      const cv = mapped[v]!
      if (cu >= MAX_COMMUNITIES && cv < MAX_COMMUNITIES) {
        cross[cu - MAX_COMMUNITIES]![cv]!++
      } else if (cv >= MAX_COMMUNITIES && cu < MAX_COMMUNITIES) {
        cross[cv - MAX_COMMUNITIES]![cu]!++
      }
    }
    const targetFor = new Int32Array(count)
    for (let c = 0; c < MAX_COMMUNITIES; c++) targetFor[c] = c
    for (let c = MAX_COMMUNITIES; c < count; c++) {
      const row = cross[c - MAX_COMMUNITIES]!
      let best = MAX_COMMUNITIES - 1
      let bestW = 0
      for (let t = 0; t < MAX_COMMUNITIES; t++) {
        if (row[t]! > bestW) {
          bestW = row[t]!
          best = t
        }
      }
      targetFor[c] = best
    }
    for (let i = 0; i < n; i++) mapped[i] = targetFor[mapped[i]!]!

    const mergedSizes = new Int32Array(MAX_COMMUNITIES)
    for (let i = 0; i < n; i++) mergedSizes[mapped[i]!]!++
    const finalOrder = Array.from({ length: MAX_COMMUNITIES }, (_, i) => i)
      .filter((i) => mergedSizes[i]! > 0)
      .sort((a, b) => mergedSizes[b]! - mergedSizes[a]! || a - b)
    const reindex = new Int32Array(MAX_COMMUNITIES)
    finalOrder.forEach((oldIdx, newIdx) => {
      reindex[oldIdx] = newIdx
    })
    for (let i = 0; i < n; i++) mapped[i] = reindex[mapped[i]!]!
    count = finalOrder.length
  }

  const comm = new Uint8Array(n)
  for (let i = 0; i < n; i++) comm[i] = mapped[i]!
  return { comm, count }
}

/**
 * Universal sorting inside any community or folder scope:
 * - Tier 0 (formal): direct-root of `directPrefix` first (or shallowest relative depth),
 *   then highest link degree, then highest in-degree.
 * - Tier 1 (process/draft) & Tier 2 (archive/old): newest extracted date first,
 *   then highest link degree.
 */
function sortScopeNodes(
  indices: readonly number[],
  relPaths: readonly string[],
  tier: Uint8Array,
  dateKey: Float64Array,
  folderDepth: Uint8Array,
  deg: Uint16Array,
  inDeg: Uint16Array,
  directPrefix: string,
): number[] {
  const isDirectRoot = (idx: number): boolean => {
    if (!directPrefix) return folderDepth[idx] === 0
    const rel = relPaths[idx]!
    if (!rel.startsWith(directPrefix)) return false
    return !rel.slice(directPrefix.length).includes('/')
  }
  return [...indices].sort((a, b) => {
    if (tier[a] !== tier[b]) return tier[a]! - tier[b]!
    if (tier[a] === 0) {
      const ra = isDirectRoot(a) ? 1 : 0
      const rb = isDirectRoot(b) ? 1 : 0
      if (ra !== rb) return rb - ra
      return deg[b]! - deg[a]! || inDeg[b]! - inDeg[a]! || a - b
    }
    if (dateKey[a] !== dateKey[b]) return dateKey[b]! - dateKey[a]!
    return deg[b]! - deg[a]! || inDeg[b]! - inDeg[a]! || a - b
  })
}

/**
 * Name each community cleanly without vault-specific hardcoding:
 * 1. Count folder buckets among formal (Tier-0) members, ignoring date/process/archive buckets.
 *    Prefer specific topical folders over generic buckets (`sources`, `misc`, etc.).
 *    If a folder holds >= 25% of the community's formal notes (and >= 2 notes), use its leaf name.
 * 2. Otherwise fall back to the highest in-degree formal note title (date prefix stripped, <= 8 chars).
 */
function buildCommunities(
  count: number,
  comm: Uint8Array,
  names: readonly string[],
  normRels: readonly string[],
  tier: Uint8Array,
  dateKey: Float64Array,
  folderDepth: Uint8Array,
  inDeg: Uint16Array,
  deg: Uint16Array,
): GraphCommunity[] {
  const members: number[][] = Array.from({ length: count }, () => [])
  for (let i = 0; i < comm.length; i++) members[comm[i]!]!.push(i)

  const usedNames = new Set<string>()
  const out: GraphCommunity[] = []

  for (let c = 0; c < count; c++) {
    const list = members[c]!
    const formalMembers = list.filter((i) => tier[i] === 0)
    const pool = formalMembers.length > 0 ? formalMembers : list

    // Pick representative hub note (preferring formal Tier-0 notes)
    let hub = pool[0]!
    for (let k = 1; k < pool.length; k++) {
      const idx = pool[k]!
      if (
        inDeg[idx]! > inDeg[hub]! ||
        (inDeg[idx]! === inDeg[hub]! && deg[idx]! > deg[hub]!) ||
        (inDeg[idx]! === inDeg[hub]! &&
          deg[idx]! === deg[hub]! &&
          names[idx]!.length < names[hub]!.length)
      ) {
        hub = idx
      }
    }

    let chosen = ''
    let rootPrefix = ''
    if (list.length >= 2) {
      // Count 2-level folder buckets across all community members (so a topic
      // folder's own `_old`/`_process` subfolders still vote for that topic),
      // while skipping date/log/archive bucket leaves themselves.
      const specificCounts = new Map<string, number>()
      const anyCounts = new Map<string, number>()
      const deepCounts = new Map<string, number>()
      let nonLogCount = 0
      for (const idx of list) {
        const bucket = folderBucketOf(normRels[idx]!)
        if (!bucket) continue
        const segs = bucket.split('/')
        const leaf = segs[segs.length - 1] ?? bucket
        const cleanLeaf = stripSegmentPrefix(leaf)
        const cleanTop = stripSegmentPrefix(segs[0] ?? '')
        if (
          DATE_FOLDER_RE.test(leaf) ||
          ARCHIVE_SEG_RE.test(cleanLeaf) ||
          PROCESS_SEG_RE.test(cleanLeaf) ||
          PROCESS_SEG_RE.test(cleanTop)
        ) {
          continue
        }
        nonLogCount++
        anyCounts.set(bucket, (anyCounts.get(bucket) ?? 0) + 1)
        if (!GENERIC_TOPIC_LEAF_RE.test(cleanLeaf)) {
          specificCounts.set(bucket, (specificCounts.get(bucket) ?? 0) + 1)
        }
        // Also track deeper (3rd-level) meaningful subfolder if a 2-level folder
        // is already claimed by a larger cluster.
        const allDirs = normRels[idx]!.split('/').slice(0, -1)
        if (allDirs.length >= 3) {
          const dLeaf = allDirs[2]!
          const dClean = stripSegmentPrefix(dLeaf)
          if (
            !DATE_FOLDER_RE.test(dLeaf) &&
            !ARCHIVE_SEG_RE.test(dClean) &&
            !PROCESS_SEG_RE.test(dClean)
          ) {
            const deepPath = allDirs.slice(0, 3).join('/')
            deepCounts.set(deepPath, (deepCounts.get(deepPath) ?? 0) + 1)
          }
        }
      }

      const denom = Math.max(1, nonLogCount)
      const pickUnused = (
        counts: Map<string, number>,
        minRatio: number,
      ): [string, string, number] => {
        const sorted = [...counts.entries()].sort((a, b) => b[1] - a[1] || (a[0] < b[0] ? -1 : 1))
        for (const [fp, cnt] of sorted) {
          if (cnt < 2 || cnt / denom < minRatio) break
          const leaf = fp.split('/').pop() ?? fp
          const cleaned = stripSegmentPrefix(leaf)
          if (cleaned && !usedNames.has(cleaned)) return [fp, cleaned, cnt]
        }
        return ['', '', 0]
      }

      // 1) Dominant specific 2-level folder; 2) Deeper subfolder disambiguation; 3) Any unused folder
      let [winFolder, winName] = pickUnused(specificCounts, 0.25)
      if (!winName) {
        const [dFolder, dName] = pickUnused(deepCounts, 0.15)
        if (dName) {
          winFolder = dFolder
          winName = dName
        }
      }
      if (!winName) {
        const [aFolder, aName] = pickUnused(anyCounts, 0.2)
        if (aName) {
          winFolder = aFolder
          winName = aName
        }
      }

      if (winName) {
        rootPrefix = `${winFolder}/`
        chosen = winName
      }
    }

    if (!chosen) {
      chosen = truncateName(cleanHubTitle(names[hub]!), 18)
    }
    usedNames.add(chosen)

    const sortedNodes = sortScopeNodes(
      list,
      normRels,
      tier,
      dateKey,
      folderDepth,
      deg,
      inDeg,
      rootPrefix,
    )
    out.push({ id: c, name: chosen, size: list.length, rootPrefix, nodes: sortedNodes })
  }

  return out
}

/** Build a vault-agnostic top-level -> subfolder navigator index. */
function buildFolderSections(
  n: number,
  folderKeys: readonly string[],
  normRels: readonly string[],
  tier: Uint8Array,
  dateKey: Float64Array,
  folderDepth: Uint8Array,
  comm: Uint8Array,
  commCount: number,
  deg: Uint16Array,
  inDeg: Uint16Array,
): { sections: GraphFolderSection[]; totalFolders: number } {
  const byBucket = new Map<string, number[]>()
  for (let i = 0; i < n; i++) {
    const fk = folderKeys[i]!
    let arr = byBucket.get(fk)
    if (!arr) {
      arr = []
      byBucket.set(fk, arr)
    }
    arr.push(i)
  }

  const byTop = new Map<string, GraphFolderItem[]>()
  for (const [fk, rawList] of byBucket) {
    const top = fk.includes('/') ? fk.split('/')[0]! : fk
    const label = fk.includes('/') ? fk.split('/')[1]! : fk
    const prefix = fk ? `${fk}/` : ''
    const sorted = sortScopeNodes(rawList, normRels, tier, dateKey, folderDepth, deg, inDeg, prefix)
    const commCounts = new Int32Array(commCount)
    for (const idx of sorted) commCounts[comm[idx]!]!++
    const topComms = Array.from({ length: commCount }, (_, c) => c)
      .filter((c) => commCounts[c]! > 0)
      .sort((a, b) => commCounts[b]! - commCounts[a]! || a - b)
      .slice(0, 2)
    let list = byTop.get(top)
    if (!list) {
      list = []
      byTop.set(top, list)
    }
    list.push({ key: fk, top, label, nodes: sorted, topComms })
  }

  const sections: GraphFolderSection[] = []
  for (const [top, items] of byTop) {
    items.sort((a, b) => b.nodes.length - a.nodes.length || (a.label < b.label ? -1 : 1))
    const totalDocs = items.reduce((acc, item) => acc + item.nodes.length, 0)
    sections.push({ top, totalDocs, items })
  }

  // Sort top-level sections generically: directories containing formal docs
  // come before pure process/archive/log directories, ordered by total docs.
  const hasFormal = (sec: GraphFolderSection): number => {
    for (const item of sec.items) {
      for (const idx of item.nodes) if (tier[idx] === 0) return 1
    }
    return 0
  }
  sections.sort((a, b) => {
    if (a.top === '' && b.top !== '') return 1
    if (b.top === '' && a.top !== '') return -1
    const ha = hasFormal(a)
    const hb = hasFormal(b)
    if (ha !== hb) return hb - ha
    return b.totalDocs - a.totalDocs || (a.top < b.top ? -1 : 1)
  })

  const totalFolders = sections.reduce((acc, sec) => acc + sec.items.length, 0)
  return { sections, totalFolders }
}

/**
 * Full analysis pipeline: converts a raw WikiGraph into typed arrays, topic
 * communities, and folder sections ready for the Canvas engine and sidebar UI.
 */
export function analyzeGraph(graph: WikiGraph): AnalyzedGraph {
  const rawNodes = graph.nodes
  const rawEdges = graph.edges
  const totalNotes = rawNodes.length

  if (totalNotes === 0) {
    return {
      n: 0,
      m: 0,
      totalNotes: 0,
      hiddenHubs: 0,
      hiddenOrphans: 0,
      paths: [],
      relPaths: [],
      names: [],
      folders: [],
      shortFolders: [],
      cleanFolders: [],
      folderKeys: [],
      tier: new Uint8Array(0),
      dateKey: new Float64Array(0),
      folderDepth: new Uint8Array(0),
      indexByPath: new Map(),
      comm: new Uint8Array(0),
      communities: [],
      folderSections: [],
      totalFolders: 0,
      coreDocs: [],
      ls: new Uint32Array(0),
      lt: new Uint32Array(0),
      ost: new Int32Array(1),
      ol: new Uint32Array(0),
      ist: new Int32Array(1),
      il: new Uint32Array(0),
      deg: new Uint16Array(0),
      inDeg: new Uint16Array(0),
      hdeg: new Uint16Array(0),
      intraDeg: new Uint16Array(0),
      radius: new Float32Array(0),
      core: new Float32Array(0),
    }
  }

  const rawIndex = new Map<string, number>()
  const rawNormRel = rawNodes.map((node, i) => {
    rawIndex.set(node.path, i)
    return normalizeRelPath(node.relPath)
  })

  // Deduplicate directed edges and compute raw degrees for hub detection
  const rawOutDeg = new Int32Array(totalNotes)
  const rawInDeg = new Int32Array(totalNotes)
  const rawUndirSet = new Set<string>()
  const rawUndirDeg = new Int32Array(totalNotes)
  const validRawEdges: [number, number][] = []
  const seenDir = new Set<string>()

  for (const e of rawEdges) {
    const s = rawIndex.get(e.from)
    const t = rawIndex.get(e.to)
    if (s === undefined || t === undefined || s === t) continue
    const dirKey = `${s}:${t}`
    if (seenDir.has(dirKey)) continue
    seenDir.add(dirKey)
    validRawEdges.push([s, t])
    rawOutDeg[s]!++
    rawInDeg[t]!++
    const uKey = s < t ? `${s}:${t}` : `${t}:${s}`
    if (!rawUndirSet.has(uKey)) {
      rawUndirSet.add(uKey)
      rawUndirDeg[s]!++
      rawUndirDeg[t]!++
    }
  }

  let linkedRawCount = 0
  for (let i = 0; i < totalNotes; i++) {
    if (rawUndirDeg[i]! > 0) linkedRawCount++
  }

  // Step 1: Identify vault-wide directory hubs (only on non-trivial graphs)
  const isHub = new Uint8Array(totalNotes)
  let hiddenHubs = 0
  if (linkedRawCount >= 12) {
    for (let i = 0; i < totalNotes; i++) {
      const uDeg = rawUndirDeg[i]!
      const rel = rawNormRel[i]!
      const isRoot = !rel.includes('/')
      const stem = rawNodes[i]!.name.toLowerCase()
      const hubByName =
        isRoot && ROOT_HUB_STEMS.has(stem) && uDeg >= Math.max(10, linkedRawCount * 0.12)
      const hubByStar =
        uDeg >= Math.max(40, linkedRawCount * 0.25) && rawOutDeg[i]! >= rawInDeg[i]! * 2
      if (hubByName || hubByStar) {
        isHub[i] = 1
        hiddenHubs++
      }
    }
  }

  // Step 2: Compute subgraph degrees without hubs to find orphans
  const subUndirDeg = new Int32Array(totalNotes)
  const subUndirSeen = new Set<string>()
  for (const [s, t] of validRawEdges) {
    if (isHub[s] || isHub[t]) continue
    const uKey = s < t ? `${s}:${t}` : `${t}:${s}`
    if (!subUndirSeen.has(uKey)) {
      subUndirSeen.add(uKey)
      subUndirDeg[s]!++
      subUndirDeg[t]!++
    }
  }

  const keptRawIndices: number[] = []
  let hiddenOrphans = 0
  for (let i = 0; i < totalNotes; i++) {
    if (isHub[i]) continue
    if (subUndirDeg[i]! > 0) {
      keptRawIndices.push(i)
    } else {
      hiddenOrphans++
    }
  }

  // Fallback: if hiding hubs/orphans leaves nothing (e.g., an all-orphan vault),
  // keep every note so the canvas is never blank.
  if (keptRawIndices.length === 0) {
    hiddenHubs = 0
    hiddenOrphans = 0
    isHub.fill(0)
    for (let i = 0; i < totalNotes; i++) keptRawIndices.push(i)
  }

  const n = keptRawIndices.length
  const keptOfRaw = new Int32Array(totalNotes).fill(-1)
  const paths: string[] = new Array(n)
  const relPaths: string[] = new Array(n)
  const names: string[] = new Array(n)
  const folders: string[] = new Array(n)
  const shortFolders: string[] = new Array(n)
  const cleanFolders: string[] = new Array(n)
  const folderKeys: string[] = new Array(n)
  const tier = new Uint8Array(n)
  const dateKey = new Float64Array(n)
  const folderDepth = new Uint8Array(n)
  const indexByPath = new Map<string, number>()

  for (let i = 0; i < n; i++) {
    const rawIdx = keptRawIndices[i]!
    keptOfRaw[rawIdx] = i
    const node = rawNodes[rawIdx]!
    const normRel = rawNormRel[rawIdx]!
    paths[i] = node.path
    relPaths[i] = normRel
    names[i] = displayNameOf(node, normRel)
    folders[i] = folderLabelOf(normRel)
    shortFolders[i] = shortFolderOf(normRel)
    cleanFolders[i] = cleanFolderOf(normRel)
    folderKeys[i] = folderBucketOf(normRel)
    tier[i] = classifyDocTier(normRel)
    dateKey[i] = extractDateKey(normRel)
    folderDepth[i] = Math.min(255, Math.max(0, normRel.split('/').length - 1))
    indexByPath.set(node.path, i)
  }

  // Step 3: Filter edges to kept nodes and build undirected pairs for Louvain
  const keptEdges: [number, number][] = []
  const undirectedPairs: [number, number][] = []
  const undirSeen = new Set<string>()
  for (const [rs, rt] of validRawEdges) {
    const s = keptOfRaw[rs]!
    const t = keptOfRaw[rt]!
    if (s < 0 || t < 0) continue
    keptEdges.push([s, t])
    const key = s < t ? `${s}:${t}` : `${t}:${s}`
    if (!undirSeen.has(key)) {
      undirSeen.add(key)
      undirectedPairs.push([s, t])
    }
  }

  const m = keptEdges.length
  const ls = new Uint32Array(m)
  const lt = new Uint32Array(m)
  const deg = new Uint16Array(n)
  const inDeg = new Uint16Array(n)
  const hdeg = new Uint16Array(n)

  for (let k = 0; k < m; k++) {
    const [s, t] = keptEdges[k]!
    ls[k] = s
    lt[k] = t
    inDeg[t]!++
    deg[s]!++
    deg[t]!++
  }
  for (const [u, v] of undirectedPairs) {
    hdeg[u]!++
    hdeg[v]!++
  }

  const [ost, ol] = buildCsr(n, ls, lt)
  const [ist, il] = buildCsr(n, lt, ls)

  // Step 4: Louvain community detection + automatic generic naming & sorting
  const rawComm = runLouvain(n, undirectedPairs)
  const { comm, count } = finalizeCommunities(n, rawComm, undirectedPairs)
  const communities = buildCommunities(
    count,
    comm,
    names,
    relPaths,
    tier,
    dateKey,
    folderDepth,
    inDeg,
    deg,
  )

  // Step 5: Folder tree index & core formal docs Top 10
  const { sections: folderSections, totalFolders } = buildFolderSections(
    n,
    folderKeys,
    relPaths,
    tier,
    dateKey,
    folderDepth,
    comm,
    count,
    deg,
    inDeg,
  )

  const formalPool: number[] = []
  for (let i = 0; i < n; i++) if (tier[i] === 0) formalPool.push(i)
  const corePool = formalPool.length > 0 ? formalPool : Array.from({ length: n }, (_, i) => i)
  const coreDocs = corePool
    .sort((a, b) => deg[b]! - deg[a]! || inDeg[b]! - inDeg[a]! || a - b)
    .slice(0, 10)

  // Step 6: Per-node metrics (intra-cluster degree, radius, unselected color depth)
  const intraDeg = new Uint16Array(n)
  for (let k = 0; k < m; k++) {
    const s = ls[k]!
    const t = lt[k]!
    if (comm[s] === comm[t]) {
      intraDeg[s]!++
      intraDeg[t]!++
    }
  }

  const radius = new Float32Array(n)
  const core = new Float32Array(n)
  for (let i = 0; i < n; i++) {
    radius[i] = 3.2 + Math.sqrt(inDeg[i]!) * 2.25
    core[i] = 0.22 + (0.78 * intraDeg[i]!) / (deg[i]! + 1)
  }

  return {
    n,
    m,
    totalNotes,
    hiddenHubs,
    hiddenOrphans,
    paths,
    relPaths,
    names,
    folders,
    shortFolders,
    cleanFolders,
    folderKeys,
    tier,
    dateKey,
    folderDepth,
    indexByPath,
    comm,
    communities,
    folderSections,
    totalFolders,
    coreDocs,
    ls,
    lt,
    ost,
    ol,
    ist,
    il,
    deg,
    inDeg,
    hdeg,
    intraDeg,
    radius,
    core,
  }
}

/**
 * Connected-Papers-style relatedness from `focus` to every node in `model`:
 * - Direct link: 1.0 for mutual, 0.6 for one-way
 * - Co-citation & bibliographic coupling: 0.5 * Jaccard(out) + 0.5 * Jaccard(in)
 * Normalized to [0, 1] with score[focus] = 1.
 *
 * `outDir` bitmask: 0 = none, 1 = focus links to node, 2 = node links to focus, 3 = mutual.
 */
export function computeRelatedness(
  model: AnalyzedGraph,
  focus: number,
  outScore: Float32Array,
  outDir: Uint8Array,
  scratchMark?: Uint8Array,
): void {
  const { n, ost, ol, ist, il } = model
  outScore.fill(0)
  outDir.fill(0)
  if (focus < 0 || focus >= n) return

  const mark = scratchMark && scratchMark.length >= n ? scratchMark : new Uint8Array(n)
  const oStart = ost[focus]!
  const oEnd = ost[focus + 1]!
  const iStart = ist[focus]!
  const iEnd = ist[focus + 1]!
  const oF = oEnd - oStart
  const iF = iEnd - iStart

  for (let k = oStart; k < oEnd; k++) outDir[ol[k]!]! |= 1
  for (let k = iStart; k < iEnd; k++) outDir[il[k]!]! |= 2

  let smax = 0
  for (let t = 0; t < n; t++) {
    if (t === focus) continue

    mark.fill(0)
    for (let k = oStart; k < oEnd; k++) mark[ol[k]!] = 1
    let interOut = 0
    let nTOut = 0
    for (let k = ost[t]!; k < ost[t + 1]!; k++) {
      const v = ol[k]!
      if (v === focus) continue
      nTOut++
      if (mark[v]) interOut++
    }
    const nFOut = oF - (outDir[t]! & 1 ? 1 : 0)
    const unionOut = nFOut + nTOut - interOut
    const jOut = unionOut > 0 ? interOut / unionOut : 0

    mark.fill(0)
    for (let k = iStart; k < iEnd; k++) mark[il[k]!] = 1
    let interIn = 0
    let nTIn = 0
    for (let k = ist[t]!; k < ist[t + 1]!; k++) {
      const v = il[k]!
      if (v === focus) continue
      nTIn++
      if (mark[v]) interIn++
    }
    const nFIn = iF - (outDir[t]! & 2 ? 1 : 0)
    const unionIn = nFIn + nTIn - interIn
    const jIn = unionIn > 0 ? interIn / unionIn : 0

    const direct = outDir[t] === 3 ? 1 : outDir[t] ? 0.6 : 0
    const score = direct + 0.5 * jOut + 0.5 * jIn
    outScore[t] = score
    if (score > smax) smax = score
  }

  const denom = smax || 1
  for (let t = 0; t < n; t++) outScore[t] = outScore[t]! / denom
  outScore[focus] = 1
}
