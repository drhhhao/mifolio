/**
 * Pasting whole paragraphs, the last one's mark included (a copy from the start
 * of one paragraph to the start of the next). Word keeps each paragraph's own
 * style; ProseMirror's open-slice fitting would merge the first one into the
 * paragraph pasted into and drop it.
 */
import { Extension } from '@tiptap/core'
import { Fragment, type Node as PmNode, type Slice } from '@tiptap/pm/model'
import { Plugin, TextSelection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'

export function pasteWholeParagraphs(view: EditorView, slice: Slice): boolean {
  const count = slice.content.childCount
  if (slice.openStart !== 1 || slice.openEnd !== 1 || count < 2) return false
  // a copy that reaches into the next paragraph without taking any of it
  const last = slice.content.lastChild!
  if (!last.isTextblock || last.content.size > 0 || !slice.content.firstChild!.isTextblock)
    return false
  const { $from, $to } = view.state.selection
  if ($from.depth !== 1 || $to.depth !== 1) return false
  if (!$from.parent.isTextblock || !$to.parent.isTextblock) return false

  const tr = view.state.tr.deleteSelection()
  const $at = tr.selection.$from
  const nodes: PmNode[] = []
  for (let i = 0; i < count - 1; i++) nodes.push(slice.content.child(i))
  if ($at.parentOffset === 0) {
    tr.insert($at.before(), Fragment.from(nodes))
  } else {
    // the text before the caret ends with the first pasted paragraph mark
    const target = $at.parent
    const [first, ...rest] = nodes
    const head = first.type.create(
      first.attrs,
      target.content.cut(0, $at.parentOffset).append(first.content),
    )
    const tail = target.copy(target.content.cut($at.parentOffset))
    const start = $at.before()
    tr.replaceWith(start, $at.after(), Fragment.from([head, ...rest, tail]))
    const before = [head, ...rest].reduce((size, node) => size + node.nodeSize, 0)
    tr.setSelection(TextSelection.create(tr.doc, start + before + 1))
  }
  view.dispatch(tr.setMeta('paste', true).setMeta('uiEvent', 'paste').scrollIntoView())
  return true
}

export const PasteWholeParagraphs = Extension.create({
  name: 'pasteWholeParagraphs',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        props: { handlePaste: (view, _event, slice) => pasteWholeParagraphs(view, slice) },
      }),
    ]
  },
})
