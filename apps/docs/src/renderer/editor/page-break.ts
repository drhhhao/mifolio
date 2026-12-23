import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { isInTable } from '@tiptap/pm/tables'
import { splitTableAtSelection } from './table-ops'

/**
 * Word's Ctrl+Enter / Insert→Page Break writes a real break character: the
 * paragraph is split at the caret and a paragraph holding only the break
 * (`w:br w:type="page"`) goes between the halves. The caret lands at the start
 * of the second half. At a paragraph start the break paragraph goes in front;
 * in a table the table is split and the break goes between the two parts.
 * Every path dispatches once, so a single undo reverts the whole break.
 */
export function insertPageBreak(editor: Editor): boolean {
  if (isInTable(editor.state)) return insertPageBreakInTable(editor)
  const { $from, empty } = editor.state.selection
  const inText = $from.depth === 1 && $from.parent.isTextblock
  let chain = editor.chain().focus()
  if (!empty && $from.depth > 0) chain = chain.deleteSelection()
  if (inText) {
    chain = chain.command(({ state, commands }) => {
      const caret = state.selection.$from
      if (caret.parentOffset === 0) return true
      // a heading split at its end starts body text, as Enter does
      const headingEnd =
        caret.parent.type.name === 'docHeading' && caret.parentOffset === caret.parent.content.size
      if (!commands.splitBlock()) return false
      return commands.command(({ tr }) => {
        const second = tr.selection.$from
        const attrs = { ...second.parent.attrs }
        if ('pageBreakBefore' in attrs) attrs.pageBreakBefore = false
        if (headingEnd && 'styleId' in attrs) attrs.styleId = null
        tr.setNodeMarkup(second.before(second.depth), undefined, attrs)
        return true
      })
    })
  }
  return chain
    .command(({ state, tr }) => {
      const caret = tr.selection.$from
      const br = state.schema.nodes.hardBreak.create({ pageBreak: true })
      const paragraph = state.schema.nodes.docParagraph.create(null, br)
      tr.insert(caret.depth > 0 ? caret.before(1) : caret.pos, paragraph)
      return true
    })
    .scrollIntoView()
    .run()
}

function insertPageBreakInTable(editor: Editor): boolean {
  return editor
    .chain()
    .focus()
    .command(({ state, dispatch }) => splitTableAtSelection()(state, dispatch))
    .command(({ state, tr }) => {
      const br = state.schema.nodes.hardBreak.create({ pageBreak: true })
      const caret = tr.selection.$from
      if (caret.depth === 1) {
        // first row: the empty paragraph went above the table and holds the caret
        tr.insert(caret.pos, br)
        tr.setSelection(TextSelection.near(tr.doc.resolve(caret.after(1) + 1), 1))
        return true
      }
      // further down: the empty paragraph sits between the two halves
      const gap = tr.doc.resolve(caret.before(1)).nodeBefore
      if (!gap) return false
      tr.insert(caret.before(1) - 1, br)
      return true
    })
    .scrollIntoView()
    .run()
}

export function insertColumnBreak(editor: Editor): boolean {
  // Word: Ctrl+Shift+Enter inside a table splits the table
  if (isInTable(editor.state))
    return editor
      .chain()
      .focus()
      .command(({ state, dispatch }) => splitTableAtSelection()(state, dispatch))
      .run()
  return editor.commands.insertContent({ type: 'hardBreak', attrs: { colBreak: true } })
}

/** Word's Layout > Breaks > Text Wrapping: a line break whose next line clears the floats */
export function insertTextWrappingBreak(editor: Editor): boolean {
  return editor.commands.insertContent({ type: 'hardBreak', attrs: { wrapBreak: true } })
}
