/**
 * Where Layout > Breaks puts a section break. Word inserts it immediately
 * before the selection: in front of the paragraph when the caret starts it,
 * otherwise the paragraph is split and the break goes between the halves.
 */
import type { Editor } from '@tiptap/core'
import { TextSelection, type Transaction } from '@tiptap/pm/state'

export interface SectionBreakPlace {
  /** index of the top-level block the break goes after; -1 = before the first one */
  after: number
  /** the paragraph holding the caret is split in two first */
  split: boolean
}

export function sectionBreakPlace(editor: Editor): SectionBreakPlace {
  const { $from } = editor.state.selection
  if ($from.depth === 0) return { after: $from.index(0) - 1, split: false }
  const index = $from.index(0)
  // at the very start of the block (the first cell of a table too): in front of it
  let atStart = $from.parentOffset === 0
  for (let depth = $from.depth - 1; atStart && depth >= 1; depth--)
    atStart = $from.index(depth) === 0
  if (atStart) return { after: index - 1, split: false }
  return { after: index, split: $from.depth === 1 && $from.parent.isTextblock }
}

/** top-level position after block `index` (-1 = the start of the document) */
function positionAfter(tr: Transaction, index: number): number {
  let pos = 0
  for (let i = 0; i <= index && i < tr.doc.childCount; i++) pos += tr.doc.child(i).nodeSize
  return pos
}

/**
 * Insert the break paragraph `genXml` at `place`, as one undo step. The caret
 * ends at the start of the content that follows it (the new section).
 */
export function insertSectionBreakNode(
  editor: Editor,
  genXml: string,
  place: SectionBreakPlace,
  moveCaret = true,
): void {
  const node = {
    type: 'docProtected',
    attrs: {
      blockType: 'passthrough',
      label: 'Section break paragraph',
      previewText: '',
      genXml,
    },
  }
  let chain = editor.chain().focus()
  if (place.split) {
    const { from } = editor.state.selection
    // a heading split at its end starts body text, as Enter does
    const { $from } = editor.state.selection
    const headingEnd =
      $from.parent.type.name === 'docHeading' && $from.parentOffset === $from.parent.content.size
    chain = chain
      .setTextSelection(from)
      .splitBlock()
      .command(({ tr }) => {
        const caret = tr.selection.$from
        const block = caret.parent
        const attrs = { ...block.attrs }
        if ('pageBreakBefore' in attrs) attrs.pageBreakBefore = false
        if (headingEnd && 'styleId' in attrs) attrs.styleId = null
        tr.setNodeMarkup(caret.before(caret.depth), undefined, attrs)
        return true
      })
  }
  chain
    .command(({ tr, commands }) => {
      const pos = positionAfter(tr, place.after)
      const size = tr.doc.content.size
      if (!commands.insertContentAt(pos, node, { updateSelection: false })) return false
      const end = pos + (tr.doc.content.size - size)
      if (moveCaret)
        tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(end, tr.doc.content.size))))
      return true
    })
    .scrollIntoView()
    .run()
}
