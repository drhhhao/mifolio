/**
 * Which section's strip the header/footer commands act on. Word works on the
 * section holding the caret, and on the kind of strip the caret's page shows.
 */
import type { Editor } from '@tiptap/core'
import type { SectionInfo } from '@mifolio/docx-engine'
import { sectionIndexAtBlock } from './ai/pending-sections'
import type { HfView } from './doc-state'
import type { PageLayout } from './editor/goto'
import { pageOfY } from './pagination-slices'

export interface HfTarget {
  section: number
  variant: HfView
  /** the caret's page, when the canvas has been laid out */
  pageIdx?: number
}

export function caretHfTarget(
  editor: Editor | null,
  sections: SectionInfo[],
  layout: Pick<PageLayout, 'blocks' | 'slices' | 'cuts'> | null,
): HfTarget {
  if (!editor) return { section: 0, variant: 'default' }
  const { $head } = editor.state.selection
  const top = $head.depth > 0 ? $head.index(0) : 0
  const section = sectionIndexAtBlock(editor.state.doc, sections, top)
  const el = layout && $head.depth > 0 ? editor.view.nodeDOM($head.before(1)) : null
  const block = el ? layout?.blocks.find((b) => b.el === el) : undefined
  if (!layout || !block || layout.cuts.length === 0) return { section, variant: 'default' }
  const pageIdx = Math.max(0, Math.min(pageOfY(layout.slices, block.top), layout.cuts.length - 1))
  return { section, variant: layout.cuts[pageIdx]?.hf.variant ?? 'default', pageIdx }
}
