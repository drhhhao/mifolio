import { Extension } from '@tiptap/core'
import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import type { Transaction } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { diffBlockSnapshots, type TextBlockSnapshot } from '@mifolio/ui'

export const externalChangeReviewKey = new PluginKey<ExternalReviewPluginState>(
  'externalChangeReview',
)

interface MappedInlineRange {
  from: number
  to: number
}

interface MappedDeletion {
  pos: number
  text: string
  block: boolean
}

interface ExternalReviewPluginState {
  active: boolean
  ranges: MappedInlineRange[]
  deletions: MappedDeletion[]
  decorations: DecorationSet
}

type ExternalReviewMeta =
  { type: 'set'; ranges: MappedInlineRange[]; deletions: MappedDeletion[] } | { type: 'clear' }

export interface IndexedPmBlock extends TextBlockSnapshot {
  /** Start PM position of the textblock node itself. */
  nodePos: number
  /** End PM position right after the textblock node. */
  nodeEnd: number
  /** Start PM position of the block's inline content (`nodePos + 1`). */
  contentStart: number
  /** End PM position of the block's inline content (`nodeEnd - 1`). */
  contentEnd: number
  /**
   * For each UTF-16 code unit index `i` in `text`, `charPositions[i]` holds its
   * exact PM document position. Length equals `text.length`.
   */
  charPositions: number[]
}

const EMPTY_STATE: ExternalReviewPluginState = {
  active: false,
  ranges: [],
  deletions: [],
  decorations: DecorationSet.empty,
}

/**
 * Extracts leaf textblocks from a ProseMirror document with exact per-character
 * PM position mapping, skipping non-text inline atoms cleanly.
 */
export function extractPmTextBlocks(doc: PmNode): IndexedPmBlock[] {
  const blocks: IndexedPmBlock[] = []
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true
    const contentStart = pos + 1
    const contentEnd = pos + node.nodeSize - 1
    const pieces: string[] = []
    const charPositions: number[] = []
    node.forEach((child, offset) => {
      if (child.isText && child.text) {
        const base = contentStart + offset
        pieces.push(child.text)
        for (let i = 0; i < child.text.length; i++) {
          charPositions.push(base + i)
        }
      }
    })
    const level = typeof node.attrs?.level === 'number' ? `:${node.attrs.level}` : ''
    blocks.push({
      text: pieces.join(''),
      kind: `${node.type.name}${level}`,
      nodePos: pos,
      nodeEnd: pos + node.nodeSize,
      contentStart,
      contentEnd,
      charPositions,
    })
    return false
  })
  return blocks
}

/** Maps a UTF-16 character range [from, to) inside a block to contiguous PM spans. */
function mapInlineRangeToPm(block: IndexedPmBlock, from: number, to: number): MappedInlineRange[] {
  const len = block.charPositions.length
  const start = Math.max(0, Math.min(from, len))
  const end = Math.max(start, Math.min(to, len))
  if (start >= end) return []

  const spans: MappedInlineRange[] = []
  let spanStart = block.charPositions[start]!
  let prevPos = spanStart
  for (let i = start + 1; i < end; i++) {
    const p = block.charPositions[i]!
    if (p === prevPos + 1) {
      prevPos = p
    } else {
      spans.push({ from: spanStart, to: prevPos + 1 })
      spanStart = p
      prevPos = p
    }
  }
  spans.push({ from: spanStart, to: prevPos + 1 })
  return spans
}

/** Maps a UTF-16 insertion offset inside a block to its exact PM position. */
function mapOffsetToPm(block: IndexedPmBlock, offset: number): number {
  const len = block.charPositions.length
  if (len === 0) return block.contentStart
  if (offset <= 0) return block.charPositions[0]!
  if (offset >= len) return block.charPositions[len - 1]! + 1
  return block.charPositions[offset]!
}

function createDeletionElement(text: string, block: boolean): HTMLElement {
  const el = document.createElement(block ? 'div' : 'span')
  el.className = block ? 'ext-ai-del ext-ai-del--block' : 'ext-ai-del'
  el.setAttribute('contenteditable', 'false')
  el.setAttribute('aria-hidden', 'true')
  el.textContent = text
  return el
}

function buildDecorationSet(
  doc: PmNode,
  ranges: readonly MappedInlineRange[],
  deletions: readonly MappedDeletion[],
): DecorationSet {
  const decos: Decoration[] = []
  const maxPos = doc.content.size
  for (const r of ranges) {
    const from = Math.max(0, Math.min(r.from, maxPos))
    const to = Math.max(from, Math.min(r.to, maxPos))
    if (to > from) {
      decos.push(Decoration.inline(from, to, { class: 'ext-ai-change' }))
    }
  }
  for (let i = 0; i < deletions.length; i++) {
    const d = deletions[i]!
    const pos = Math.max(0, Math.min(d.pos, maxPos))
    decos.push(
      Decoration.widget(pos, () => createDeletionElement(d.text, d.block), {
        side: -1,
        ignoreSelection: true,
        key: `ext-del:${i}:${d.block ? 'b' : 'i'}:${pos}:${d.text.length}`,
      }),
    )
  }
  return decos.length > 0 ? DecorationSet.create(doc, decos) : DecorationSet.empty
}

/**
 * Maps existing review ranges through a user transaction without absorbing
 * newly typed user text into the AI highlight.
 */
function remapStateThroughTransaction(
  prev: ExternalReviewPluginState,
  tr: Transaction,
): ExternalReviewPluginState {
  if (!prev.active || !tr.docChanged) return prev
  let currentRanges = prev.ranges
  for (const step of tr.steps) {
    const stepMap = step.getMap()
    const insertedSpans: Array<[number, number]> = []
    stepMap.forEach((_oldStart, _oldEnd, newStart, newEnd) => {
      if (newEnd > newStart) insertedSpans.push([newStart, newEnd])
    })
    const nextRanges: MappedInlineRange[] = []
    for (const r of currentRanges) {
      // Keep boundaries tight (assoc 1 on start, -1 on end) so typing at edges
      // does not expand the AI highlight onto user-typed characters.
      const mappedFrom = stepMap.map(r.from, 1)
      const mappedTo = stepMap.map(r.to, -1)
      if (mappedTo <= mappedFrom) continue
      // Split around any text inserted inside the highlight so user typing stays unhighlighted.
      let fragments: MappedInlineRange[] = [{ from: mappedFrom, to: mappedTo }]
      for (const [insStart, insEnd] of insertedSpans) {
        const split: MappedInlineRange[] = []
        for (const f of fragments) {
          if (insEnd <= f.from || insStart >= f.to) {
            split.push(f)
          } else {
            if (insStart > f.from) split.push({ from: f.from, to: insStart })
            if (insEnd < f.to) split.push({ from: insEnd, to: f.to })
          }
        }
        fragments = split
      }
      nextRanges.push(...fragments)
    }
    currentRanges = nextRanges
  }

  const nextDeletions: MappedDeletion[] = []
  for (const d of prev.deletions) {
    const mapped = tr.mapping.mapResult(d.pos, -1)
    if (!mapped.deleted) {
      nextDeletions.push({ ...d, pos: mapped.pos })
    }
  }

  return {
    active: true,
    ranges: currentRanges,
    deletions: nextDeletions,
    decorations: buildDecorationSet(tr.doc, currentRanges, nextDeletions),
  }
}

export function computeExternalReviewPayload(
  doc: PmNode,
  baselineBlocks: readonly TextBlockSnapshot[],
): { hasChanges: boolean; ranges: MappedInlineRange[]; deletions: MappedDeletion[] } {
  const afterBlocks = extractPmTextBlocks(doc)
  const diff = diffBlockSnapshots(baselineBlocks, afterBlocks)
  if (!diff.hasChanges) {
    return { hasChanges: false, ranges: [], deletions: [] }
  }

  const ranges: MappedInlineRange[] = []
  const deletions: MappedDeletion[] = []

  for (const change of diff.blockChanges) {
    const block = afterBlocks[change.afterIndex]
    if (!block) continue
    for (const r of change.addedRanges) {
      ranges.push(...mapInlineRangeToPm(block, r.from, r.to))
    }
    for (const d of change.deletions) {
      deletions.push({
        pos: mapOffsetToPm(block, d.offset),
        text: d.text,
        block: false,
      })
    }
  }

  for (const removed of diff.removedBlocks) {
    let anchorPos = 0
    if (afterBlocks.length > 0) {
      if (removed.beforeAfterIndex < afterBlocks.length) {
        anchorPos = afterBlocks[removed.beforeAfterIndex]!.contentStart
      } else {
        anchorPos = afterBlocks[afterBlocks.length - 1]!.contentEnd
      }
    }
    for (const text of removed.texts) {
      deletions.push({ pos: anchorPos, text, block: true })
    }
  }

  return {
    hasChanges: ranges.length > 0 || deletions.length > 0,
    ranges,
    deletions,
  }
}

/** Applies view-only external AI change highlights without touching undo history or dirty state. */
export function applyExternalChangeReview(
  editor: Editor,
  baselineBlocks: readonly TextBlockSnapshot[],
): boolean {
  if (editor.isDestroyed) return false
  const payload = computeExternalReviewPayload(editor.state.doc, baselineBlocks)
  const meta: ExternalReviewMeta = payload.hasChanges
    ? { type: 'set', ranges: payload.ranges, deletions: payload.deletions }
    : { type: 'clear' }
  editor.view.dispatch(
    editor.state.tr
      .setMeta('addToHistory', false)
      .setMeta('uiOnly', true)
      .setMeta(externalChangeReviewKey, meta),
  )
  return payload.hasChanges
}

/** Clears every transient external AI change highlight and inline deletion marker. */
export function clearExternalChangeReview(editor: Editor): void {
  if (editor.isDestroyed) return
  editor.view.dispatch(
    editor.state.tr
      .setMeta('addToHistory', false)
      .setMeta('uiOnly', true)
      .setMeta(externalChangeReviewKey, { type: 'clear' } satisfies ExternalReviewMeta),
  )
}

/**
 * Pure view-only ProseMirror extension for external AI change review.
 * Never mutates the document, never collides with `<mark>` text highlights or
 * built-in `AiHighlight`, and vanishes cleanly when the user clicks "Got it".
 */
export const ExternalChangeReview = Extension.create({
  name: 'externalChangeReview',

  addProseMirrorPlugins() {
    return [
      new Plugin<ExternalReviewPluginState>({
        key: externalChangeReviewKey,
        state: {
          init: () => EMPTY_STATE,
          apply(tr, prev) {
            const meta = tr.getMeta(externalChangeReviewKey) as ExternalReviewMeta | undefined
            if (meta?.type === 'clear') return EMPTY_STATE
            if (meta?.type === 'set') {
              return {
                active: true,
                ranges: meta.ranges,
                deletions: meta.deletions,
                decorations: buildDecorationSet(tr.doc, meta.ranges, meta.deletions),
              }
            }
            return remapStateThroughTransaction(prev, tr)
          },
        },
        props: {
          decorations(state) {
            return externalChangeReviewKey.getState(state)?.decorations ?? DecorationSet.empty
          },
        },
      }),
    ]
  },
})
