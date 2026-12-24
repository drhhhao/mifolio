/**
 * Pure block-alignment + inline token diff engine for External Change Review.
 *
 * Designed for transient, view-only highlighting of external AI edits:
 * - Aligns top-level/leaf text blocks via unique-anchor + LCS matching so
 *   inserting or deleting a paragraph never cascades false highlights onto
 *   unchanged siblings.
 * - Diffs paired modified blocks at token granularity (CJK characters and
 *   punctuation individually; Latin words and numbers as tokens; never splits
 *   UTF-16 surrogate pairs / emoji).
 * - Enforces quadratic-time budgets so huge documents degrade cleanly to
 *   whole-block highlights instead of freezing the renderer.
 */

export interface TextBlockSnapshot {
  /** Normalized visible text of the block (e.g. paragraph, heading, table cell). */
  text: string
  /** Optional structural discriminator (e.g. "paragraph", "heading:2", "cell"). */
  kind?: string
}

export interface InlineRange {
  /** Inclusive UTF-16 code unit offset in the new block's text. */
  from: number
  /** Exclusive UTF-16 code unit offset in the new block's text. */
  to: number
}

export interface InlineDeletion {
  /** UTF-16 code unit offset in the new block's text where removed text lived. */
  offset: number
  /** Removed original text to display with a soft inline strikethrough. */
  text: string
}

export interface BlockChange {
  /** Index into the new (`after`) block array. */
  afterIndex: number
  /** True when the whole block was newly added. */
  wholeBlockAdded: boolean
  /** Highlighted spans inside `after[afterIndex].text`. */
  addedRanges: InlineRange[]
  /** Deleted spans anchored at UTF-16 offsets inside `after[afterIndex].text`. */
  deletions: InlineDeletion[]
}

export interface RemovedBlockAnchor {
  /**
   * Index into `after` immediately before which the removed block(s) sat.
   * Equals `after.length` when the deletion occurred at the very end of the document.
   */
  beforeAfterIndex: number
  /** Non-empty removed block texts in their original order. */
  texts: string[]
}

export interface BlockDiffResult {
  hasChanges: boolean
  blockChanges: BlockChange[]
  removedBlocks: RemovedBlockAnchor[]
}

interface TextToken {
  text: string
  start: number
  end: number
}

const MAX_LCS_CELLS = 400_000
const MAX_BLOCK_PAIR_GAP = 120
const MAX_INLINE_TOKENS = 1_200
const MIN_SIMILARITY = 0.28

const WORD_CHAR_RE = /^[A-Za-z0-9_'-]$/
const WHITESPACE_RE = /^\s$/

/**
 * Splits text into diff tokens while keeping UTF-16 surrogate pairs intact:
 * - Contiguous ASCII word characters stay together (word-level English diff).
 * - Contiguous whitespace stays together.
 * - CJK characters, punctuation, and emoji are individual tokens so editing
 *   a single Chinese character highlights only that character.
 */
export function tokenizeForDiff(text: string): TextToken[] {
  const tokens: TextToken[] = []
  let i = 0
  const len = text.length
  while (i < len) {
    const start = i
    const cp = text.codePointAt(i)!
    const step = cp > 0xffff ? 2 : 1
    const ch = text.slice(i, i + step)
    if (step === 1 && WORD_CHAR_RE.test(ch)) {
      i += 1
      while (i < len && WORD_CHAR_RE.test(text[i]!)) i += 1
      tokens.push({ text: text.slice(start, i), start, end: i })
      continue
    }
    if (step === 1 && WHITESPACE_RE.test(ch)) {
      i += 1
      while (i < len && WHITESPACE_RE.test(text[i]!)) i += 1
      tokens.push({ text: text.slice(start, i), start, end: i })
      continue
    }
    i += step
    tokens.push({ text: ch, start, end: i })
  }
  return tokens
}

function lcsPairs<T>(
  left: readonly T[],
  right: readonly T[],
  keyOf: (item: T) => string,
): Array<[number, number]> {
  const n = left.length
  const m = right.length
  if (n === 0 || m === 0) return []

  // Trim identical prefix and suffix before allocating DP storage.
  let prefix = 0
  while (prefix < n && prefix < m && keyOf(left[prefix]!) === keyOf(right[prefix]!)) {
    prefix++
  }
  let suffix = 0
  while (
    suffix < n - prefix &&
    suffix < m - prefix &&
    keyOf(left[n - 1 - suffix]!) === keyOf(right[m - 1 - suffix]!)
  ) {
    suffix++
  }

  const pairs: Array<[number, number]> = []
  for (let i = 0; i < prefix; i++) pairs.push([i, i])

  const ln = n - prefix - suffix
  const lm = m - prefix - suffix
  if (ln > 0 && lm > 0 && ln * lm <= MAX_LCS_CELLS) {
    const width = lm + 1
    const dp = new Int32Array((ln + 1) * width)
    const lKeys = new Array<string>(ln)
    const rKeys = new Array<string>(lm)
    for (let i = 0; i < ln; i++) lKeys[i] = keyOf(left[prefix + i]!)
    for (let j = 0; j < lm; j++) rKeys[j] = keyOf(right[prefix + j]!)

    for (let i = ln - 1; i >= 0; i--) {
      const rowOffset = i * width
      const nextRowOffset = (i + 1) * width
      const lk = lKeys[i]!
      for (let j = lm - 1; j >= 0; j--) {
        if (lk === rKeys[j]!) {
          dp[rowOffset + j] = dp[nextRowOffset + j + 1]! + 1
        } else {
          const down = dp[nextRowOffset + j]!
          const rightVal = dp[rowOffset + j + 1]!
          dp[rowOffset + j] = down >= rightVal ? down : rightVal
        }
      }
    }

    let i = 0
    let j = 0
    while (i < ln && j < lm) {
      if (lKeys[i]! === rKeys[j]!) {
        pairs.push([prefix + i, prefix + j])
        i++
        j++
      } else if (dp[(i + 1) * width + j]! >= dp[i * width + j + 1]!) {
        i++
      } else {
        j++
      }
    }
  }

  for (let k = 0; k < suffix; k++) {
    pairs.push([n - suffix + k, m - suffix + k])
  }
  return pairs
}

/** Longest increasing subsequence of right indices from anchor pairs. */
function lisAnchors(anchors: Array<[number, number]>): Array<[number, number]> {
  if (anchors.length <= 1) return anchors
  const tails: number[] = []
  const prev = new Int32Array(anchors.length).fill(-1)
  for (let i = 0; i < anchors.length; i++) {
    const val = anchors[i]![1]
    let lo = 0
    let hi = tails.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (anchors[tails[mid]!]![1] < val) lo = mid + 1
      else hi = mid
    }
    if (lo > 0) prev[i] = tails[lo - 1]!
    tails[lo] = i
  }
  const out: Array<[number, number]> = []
  let k = tails[tails.length - 1] ?? -1
  while (k >= 0) {
    out.push(anchors[k]!)
    k = prev[k]!
  }
  out.reverse()
  return out
}

function tokenSimilarity(a: string, b: string): number {
  if (a === b) return 1
  const ta = tokenizeForDiff(a).filter((t) => !WHITESPACE_RE.test(t.text[0] ?? ''))
  const tb = tokenizeForDiff(b).filter((t) => !WHITESPACE_RE.test(t.text[0] ?? ''))
  if (ta.length === 0 || tb.length === 0) return 0
  const counts = new Map<string, number>()
  for (const t of ta) counts.set(t.text, (counts.get(t.text) ?? 0) + 1)
  let shared = 0
  for (const t of tb) {
    const c = counts.get(t.text) ?? 0
    if (c > 0) {
      shared++
      counts.set(t.text, c - 1)
    }
  }
  return (2 * shared) / (ta.length + tb.length)
}

/**
 * Diffs a single modified text pair into merged highlight ranges in `after`
 * and inline deleted segments anchored at UTF-16 offsets in `after`.
 */
export function diffInlineText(
  before: string,
  after: string,
): { addedRanges: InlineRange[]; deletions: InlineDeletion[] } {
  if (before === after) return { addedRanges: [], deletions: [] }
  if (!before) {
    return {
      addedRanges: after.length > 0 ? [{ from: 0, to: after.length }] : [],
      deletions: [],
    }
  }
  if (!after) {
    return {
      addedRanges: [],
      deletions: [{ offset: 0, text: before }],
    }
  }

  const leftTokens = tokenizeForDiff(before)
  const rightTokens = tokenizeForDiff(after)
  if (
    leftTokens.length > MAX_INLINE_TOKENS ||
    rightTokens.length > MAX_INLINE_TOKENS ||
    leftTokens.length * rightTokens.length > MAX_LCS_CELLS
  ) {
    // Budget fallback: trim exact common prefix/suffix at UTF-16 safe boundaries.
    let p = 0
    while (
      p < leftTokens.length &&
      p < rightTokens.length &&
      leftTokens[p]!.text === rightTokens[p]!.text
    ) {
      p++
    }
    let s = 0
    while (
      s < leftTokens.length - p &&
      s < rightTokens.length - p &&
      leftTokens[leftTokens.length - 1 - s]!.text === rightTokens[rightTokens.length - 1 - s]!.text
    ) {
      s++
    }
    const delStart = p < leftTokens.length ? leftTokens[p]!.start : before.length
    const delEnd = s > 0 ? leftTokens[leftTokens.length - s]!.start : before.length
    const addStart = p < rightTokens.length ? rightTokens[p]!.start : after.length
    const addEnd = s > 0 ? rightTokens[rightTokens.length - s]!.start : after.length
    return {
      addedRanges: addEnd > addStart ? [{ from: addStart, to: addEnd }] : [],
      deletions:
        delEnd > delStart ? [{ offset: addStart, text: before.slice(delStart, delEnd) }] : [],
    }
  }

  const kept = lcsPairs(leftTokens, rightTokens, (t) => t.text)
  const addedRanges: InlineRange[] = []
  const deletions: InlineDeletion[] = []

  let li = 0
  let ri = 0
  const flushGap = (nextLi: number, nextRi: number) => {
    const addStart = ri < rightTokens.length ? rightTokens[ri]!.start : after.length
    if (li < nextLi) {
      const delText = before.slice(leftTokens[li]!.start, leftTokens[nextLi - 1]!.end)
      if (delText.length > 0) {
        const prevDel = deletions[deletions.length - 1]
        if (prevDel && prevDel.offset === addStart) {
          prevDel.text += delText
        } else {
          deletions.push({ offset: addStart, text: delText })
        }
      }
    }
    if (ri < nextRi) {
      const addEnd = rightTokens[nextRi - 1]!.end
      if (addEnd > addStart) {
        const prevAdd = addedRanges[addedRanges.length - 1]
        if (prevAdd && prevAdd.to === addStart) {
          prevAdd.to = addEnd
        } else {
          addedRanges.push({ from: addStart, to: addEnd })
        }
      }
    }
  }

  for (const [kl, kr] of kept) {
    flushGap(kl, kr)
    li = kl + 1
    ri = kr + 1
  }
  flushGap(leftTokens.length, rightTokens.length)

  return { addedRanges, deletions }
}

function blockKey(b: TextBlockSnapshot): string {
  return `${b.kind ?? ''}\u0000${b.text}`
}

/**
 * Aligns two sequences of document blocks and computes exact per-block changes
 * plus removed-block anchors.
 */
export function diffBlockSnapshots(
  before: readonly TextBlockSnapshot[],
  after: readonly TextBlockSnapshot[],
): BlockDiffResult {
  const n = before.length
  const m = after.length
  if (n === m && before.every((b, idx) => blockKey(b) === blockKey(after[idx]!))) {
    return { hasChanges: false, blockChanges: [], removedBlocks: [] }
  }

  // Step 1: exact unique-block anchors (Patience-style) for fast, stable alignment.
  const leftCounts = new Map<string, number>()
  const rightCounts = new Map<string, number>()
  for (const b of before) leftCounts.set(blockKey(b), (leftCounts.get(blockKey(b)) ?? 0) + 1)
  for (const b of after) rightCounts.set(blockKey(b), (rightCounts.get(blockKey(b)) ?? 0) + 1)

  const rightUniqueIndex = new Map<string, number>()
  for (let j = 0; j < m; j++) {
    const k = blockKey(after[j]!)
    if (rightCounts.get(k) === 1) rightUniqueIndex.set(k, j)
  }

  const rawAnchors: Array<[number, number]> = []
  for (let i = 0; i < n; i++) {
    const k = blockKey(before[i]!)
    if (leftCounts.get(k) === 1 && rightUniqueIndex.has(k)) {
      rawAnchors.push([i, rightUniqueIndex.get(k)!])
    }
  }
  const anchors = lisAnchors(rawAnchors)

  // Step 2: refine gaps between unique anchors with exact LCS on repeated blocks.
  const exactMatches: Array<[number, number]> = []
  let prevL = 0
  let prevR = 0
  const refineGap = (endL: number, endR: number) => {
    const subL = before.slice(prevL, endL)
    const subR = after.slice(prevR, endR)
    if (subL.length > 0 && subR.length > 0) {
      for (const [dl, dr] of lcsPairs(subL, subR, blockKey)) {
        exactMatches.push([prevL + dl, prevR + dr])
      }
    }
  }
  for (const [al, ar] of anchors) {
    refineGap(al, ar)
    exactMatches.push([al, ar])
    prevL = al + 1
    prevR = ar + 1
  }
  refineGap(n, m)

  // Step 3: inside each unmatched gap, pair sufficiently similar blocks as modified
  // and mark the rest as added or removed.
  const blockChanges: BlockChange[] = []
  const removedBlocks: RemovedBlockAnchor[] = []

  const processUnmatchedGap = (lStart: number, lEnd: number, rStart: number, rEnd: number) => {
    const lLen = lEnd - lStart
    const rLen = rEnd - rStart
    if (lLen === 0 && rLen === 0) return

    if (lLen === 0) {
      for (let r = rStart; r < rEnd; r++) {
        const txt = after[r]!.text
        if (txt.length > 0) {
          blockChanges.push({
            afterIndex: r,
            wholeBlockAdded: true,
            addedRanges: [{ from: 0, to: txt.length }],
            deletions: [],
          })
        }
      }
      return
    }

    if (rLen === 0) {
      const texts: string[] = []
      for (let l = lStart; l < lEnd; l++) {
        if (before[l]!.text.trim().length > 0) texts.push(before[l]!.text)
      }
      if (texts.length > 0) {
        removedBlocks.push({ beforeAfterIndex: rStart, texts })
      }
      return
    }

    // Single-to-single replacement in a gap: always pair for clean inline diff
    // (unless both are empty).
    if (lLen === 1 && rLen === 1) {
      const oldText = before[lStart]!.text
      const newText = after[rStart]!.text
      const inline = diffInlineText(oldText, newText)
      if (inline.addedRanges.length > 0 || inline.deletions.length > 0) {
        blockChanges.push({
          afterIndex: rStart,
          wholeBlockAdded: false,
          addedRanges: inline.addedRanges,
          deletions: inline.deletions,
        })
      }
      return
    }

    // Multi-block gap: find best monotonic similarity pairing within budget.
    const paired: Array<[number, number]> = []
    if (lLen <= MAX_BLOCK_PAIR_GAP && rLen <= MAX_BLOCK_PAIR_GAP) {
      const dp = Array.from({ length: lLen + 1 }, () => new Float64Array(rLen + 1))
      const sim = Array.from({ length: lLen }, () => new Float64Array(rLen))
      for (let i = 0; i < lLen; i++) {
        for (let j = 0; j < rLen; j++) {
          const s = tokenSimilarity(before[lStart + i]!.text, after[rStart + j]!.text)
          sim[i]![j] = s >= MIN_SIMILARITY ? s : 0
        }
      }
      for (let i = lLen - 1; i >= 0; i--) {
        for (let j = rLen - 1; j >= 0; j--) {
          let best = Math.max(dp[i + 1]![j]!, dp[i]![j + 1]!)
          const s = sim[i]![j]!
          if (s > 0) {
            const pairScore = s + dp[i + 1]![j + 1]!
            if (pairScore > best) best = pairScore
          }
          dp[i]![j] = best
        }
      }
      let i = 0
      let j = 0
      while (i < lLen && j < rLen) {
        const s = sim[i]![j]!
        if (s > 0 && Math.abs(dp[i]![j]! - (s + dp[i + 1]![j + 1]!)) < 1e-9) {
          paired.push([lStart + i, rStart + j])
          i++
          j++
        } else if (dp[i + 1]![j]! >= dp[i]![j + 1]!) {
          i++
        } else {
          j++
        }
      }
    }

    let li = lStart
    let ri = rStart
    const emitTail = (nextL: number, nextR: number) => {
      if (li < nextL) {
        const texts: string[] = []
        for (let l = li; l < nextL; l++) {
          if (before[l]!.text.trim().length > 0) texts.push(before[l]!.text)
        }
        if (texts.length > 0) {
          removedBlocks.push({ beforeAfterIndex: ri, texts })
        }
      }
      for (let r = ri; r < nextR; r++) {
        const txt = after[r]!.text
        if (txt.length > 0) {
          blockChanges.push({
            afterIndex: r,
            wholeBlockAdded: true,
            addedRanges: [{ from: 0, to: txt.length }],
            deletions: [],
          })
        }
      }
    }

    for (const [pl, pr] of paired) {
      emitTail(pl, pr)
      const inline = diffInlineText(before[pl]!.text, after[pr]!.text)
      if (inline.addedRanges.length > 0 || inline.deletions.length > 0) {
        blockChanges.push({
          afterIndex: pr,
          wholeBlockAdded: false,
          addedRanges: inline.addedRanges,
          deletions: inline.deletions,
        })
      }
      li = pl + 1
      ri = pr + 1
    }
    emitTail(lEnd, rEnd)
  }

  let curL = 0
  let curR = 0
  for (const [ml, mr] of exactMatches) {
    processUnmatchedGap(curL, ml, curR, mr)
    curL = ml + 1
    curR = mr + 1
  }
  processUnmatchedGap(curL, n, curR, m)

  // Merge adjacent removedBlocks sharing the same anchor index.
  const mergedRemoved: RemovedBlockAnchor[] = []
  for (const entry of removedBlocks) {
    const prev = mergedRemoved[mergedRemoved.length - 1]
    if (prev && prev.beforeAfterIndex === entry.beforeAfterIndex) {
      prev.texts.push(...entry.texts)
    } else {
      mergedRemoved.push({ beforeAfterIndex: entry.beforeAfterIndex, texts: [...entry.texts] })
    }
  }

  return {
    hasChanges: blockChanges.length > 0 || mergedRemoved.length > 0,
    blockChanges,
    removedBlocks: mergedRemoved,
  }
}
