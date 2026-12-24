import { Extension, type Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type Transaction } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { diffBlockSnapshots, type TextBlockSnapshot } from '@mifolio/ui'

export const docsExternalChangeReviewKey = new PluginKey<DocsExternalReviewState>(
  'docsExternalChangeReview',
)

interface MappedRange {
  from: number
  to: number
}

interface MappedDeletion {
  pos: number
  text: string
  block: boolean
}

interface DocsExternalReviewState {
  active: boolean
  ranges: MappedRange[]
  deletions: MappedDeletion[]
  decorations: DecorationSet
}

type DocsExternalReviewMeta =
  { type: 'set'; ranges: MappedRange[]; deletions: MappedDeletion[] } | { type: 'clear' }

export interface IndexedDocsBlock extends TextBlockSnapshot {
  nodePos: number
  nodeEnd: number
  contentStart: number
  contentEnd: number
  charPositions: number[]
}

const EMPTY_STATE: DocsExternalReviewState = {
  active: false,
  ranges: [],
  deletions: [],
  decorations: DecorationSet.empty,
}

/**
 * Extracts leaf textblocks from a Docs ProseMirror document with exact per-character
 * PM position mapping, skipping tracked-deletion (`del` mark) text and inline atoms.
 */
export function extractDocsTextBlocks(doc: PmNode): IndexedDocsBlock[] {
  const blocks: IndexedDocsBlock[] = []
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true
    const contentStart = pos + 1
    const contentEnd = pos + node.nodeSize - 1
    const pieces: string[] = []
    const charPositions: number[] = []
    node.forEach((child, offset) => {
      if (!child.isText || !child.text) return
      if (child.marks.some((m) => m.type.name === 'del')) return
      const base = contentStart + offset
      pieces.push(child.text)
      for (let i = 0; i < child.text.length; i++) {
        charPositions.push(base + i)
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

function mapInlineRangeToPm(block: IndexedDocsBlock, from: number, to: number): MappedRange[] {
  const len = block.charPositions.length
  const start = Math.max(0, Math.min(from, len))
  const end = Math.max(start, Math.min(to, len))
  if (start >= end) return []

  const spans: MappedRange[] = []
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

function mapOffsetToPm(block: IndexedDocsBlock, offset: number): number {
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
  ranges: readonly MappedRange[],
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
        key: `docs-ext-del:${i}:${d.block ? 'b' : 'i'}:${pos}:${d.text.length}`,
      }),
    )
  }
  return decos.length > 0 ? DecorationSet.create(doc, decos) : DecorationSet.empty
}

function remapStateThroughTransaction(
  prev: DocsExternalReviewState,
  tr: Transaction,
): DocsExternalReviewState {
  if (!prev.active || !tr.docChanged) return prev
  let currentRanges = prev.ranges
  for (const step of tr.steps) {
    const stepMap = step.getMap()
    const insertedSpans: Array<[number, number]> = []
    stepMap.forEach((_oldStart, _oldEnd, newStart, newEnd) => {
      if (newEnd > newStart) insertedSpans.push([newStart, newEnd])
    })
    const nextRanges: MappedRange[] = []
    for (const r of currentRanges) {
      const mappedFrom = stepMap.map(r.from, 1)
      const mappedTo = stepMap.map(r.to, -1)
      if (mappedTo <= mappedFrom) continue
      let fragments: MappedRange[] = [{ from: mappedFrom, to: mappedTo }]
      for (const [insStart, insEnd] of insertedSpans) {
        const split: MappedRange[] = []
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

export function computeDocsExternalReview(
  doc: PmNode,
  baselineBlocks: readonly TextBlockSnapshot[],
): { hasChanges: boolean; ranges: MappedRange[]; deletions: MappedDeletion[] } {
  const afterBlocks = extractDocsTextBlocks(doc)
  const diff = diffBlockSnapshots(baselineBlocks, afterBlocks)
  if (!diff.hasChanges) {
    return { hasChanges: false, ranges: [], deletions: [] }
  }

  const ranges: MappedRange[] = []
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

/** Applies view-only external AI change decorations without touching dirty state or undo history. */
export function applyDocsExternalChangeReview(
  editor: Editor,
  baselineBlocks: readonly TextBlockSnapshot[],
): boolean {
  if (editor.isDestroyed) return false
  const payload = computeDocsExternalReview(editor.state.doc, baselineBlocks)
  const meta: DocsExternalReviewMeta = payload.hasChanges
    ? { type: 'set', ranges: payload.ranges, deletions: payload.deletions }
    : { type: 'clear' }
  editor.view.dispatch(
    editor.state.tr.setMeta('addToHistory', false).setMeta(docsExternalChangeReviewKey, meta),
  )
  return payload.hasChanges
}

/** Clears all transient external AI change highlights and deleted-text widgets. */
export function clearDocsExternalChangeReview(editor: Editor): void {
  if (editor.isDestroyed) return
  editor.view.dispatch(
    editor.state.tr
      .setMeta('addToHistory', false)
      .setMeta(docsExternalChangeReviewKey, { type: 'clear' } satisfies DocsExternalReviewMeta),
  )
}

/**
 * Pure view-only ProseMirror extension for external AI change review in Docs.
 * Never mutates node attributes (such as `aiChanged`), never writes to DOCX
 * serialization, and cleanly coexists with Word `w:highlight` and Track Changes.
 */
export const ExternalChangeReviewExtension = Extension.create({
  name: 'docsExternalChangeReview',

  addProseMirrorPlugins() {
    return [
      new Plugin<DocsExternalReviewState>({
        key: docsExternalChangeReviewKey,
        state: {
          init: () => EMPTY_STATE,
          apply(tr, prev) {
            const meta = tr.getMeta(docsExternalChangeReviewKey) as
              DocsExternalReviewMeta | undefined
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
            return docsExternalChangeReviewKey.getState(state)?.decorations ?? DecorationSet.empty
          },
        },
      }),
    ]
  },
})
