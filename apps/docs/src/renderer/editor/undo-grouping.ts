import { Extension } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { ReplaceStep } from '@tiptap/pm/transform'
import { recordTypedInput } from '../commands/repeat'
import { autocorrectKey } from './autocorrect'

const undoGroupingKey = new PluginKey<boolean>('actionUndoGrouping')

/**
 * Word-style action-based undo grouping:
 * - Paired with a large UndoRedo `newGroupDelay`, continuous single-character
 *   typing stays merged in one undo group regardless of typing speed.
 * - Pressing Enter, moving the caret/selection after typing, or running a
 *   non-typing edit immediately after typing closes the typing group so each
 *   action is a distinct undo step — without breaking multi-transaction
 *   compound commands or triggering updates on bare caret moves.
 */
function isSingleCharTypingTx(
  transactions: readonly import('@tiptap/pm/state').Transaction[],
  oldDoc: import('@tiptap/pm/model').Node,
  newDoc: import('@tiptap/pm/model').Node,
): boolean {
  if (oldDoc.childCount !== newDoc.childCount) return false
  let sawReplace = false
  for (const tr of transactions) {
    if (!tr.docChanged) continue
    const uiEvent = tr.getMeta('uiEvent')
    if (uiEvent === 'paste' || uiEvent === 'cut' || uiEvent === 'drop') return false
    for (const step of tr.steps) {
      if (!(step instanceof ReplaceStep)) return false
      if (step.slice.openStart !== 0 || step.slice.openEnd !== 0) return false
      if (step.slice.content.childCount > 1) return false
      const insertedSize = step.slice.size
      const deletedSize = step.to - step.from
      // Plain single-char insert or single-char Backspace/Delete
      const singleInsert = deletedSize === 0 && insertedSize >= 1 && insertedSize <= 2
      const singleDelete = insertedSize === 0 && deletedSize >= 1 && deletedSize <= 2
      if (!singleInsert && !singleDelete) return false
      sawReplace = true
    }
  }
  return sawReplace
}

export const ActionUndoGroupingExtension = Extension.create({
  name: 'actionUndoGrouping',
  addProseMirrorPlugins() {
    const editor = this.editor
    return [
      new Plugin<boolean>({
        key: undoGroupingKey,
        state: {
          init: () => false,
          apply(tr, wasTyping, oldState, newState) {
            const explicit = tr.getMeta(undoGroupingKey)
            if (typeof explicit === 'boolean') return explicit
            if (tr.getMeta('history$') || tr.getMeta(autocorrectKey)) return false
            if (!tr.docChanged) return wasTyping
            if (tr.getMeta('addToHistory') === false) return wasTyping
            return isSingleCharTypingTx([tr], oldState.doc, newState.doc)
          },
        },
        props: {
          handleKeyDown(view, event) {
            // Start a fresh undo group before Enter splits the paragraph so
            // typing before Enter and typing after Enter are separate steps.
            if (
              event.key === 'Enter' &&
              !event.ctrlKey &&
              !event.metaKey &&
              !event.altKey &&
              !event.shiftKey &&
              !event.isComposing
            ) {
              view.dispatch(closeHistory(view.state.tr).setMeta(undoGroupingKey, false))
            }
            return false
          },
        },
        appendTransaction(transactions, oldState, newState) {
          if (transactions.some((t) => t.getMeta(undoGroupingKey) !== undefined)) return null
          if (transactions.some((t) => t.getMeta('history$') || t.getMeta(autocorrectKey))) {
            return null
          }

          const wasTyping = undoGroupingKey.getState(oldState) === true
          const anyDocChanged = transactions.some((t) => t.docChanged)

          if (!anyDocChanged) {
            // Only break the history group on caret/selection jumps when a typing
            // run was active — avoids extra transactions on idle cursor moves.
            if (wasTyping && !oldState.selection.eq(newState.selection)) {
              return closeHistory(newState.tr).setMeta(undoGroupingKey, false)
            }
            return null
          }

          if (transactions.every((t) => !t.docChanged || t.getMeta('addToHistory') === false)) {
            return null
          }

          // Track single-character typing runs for F4 / Alt+Enter Repeat
          if (oldState.doc.childCount === newState.doc.childCount) {
            const docTxs = transactions.filter((t) => t.docChanged)
            if (
              docTxs.length === 1 &&
              docTxs[0]!.steps.length === 1 &&
              !docTxs[0]!.getMeta('uiEvent')
            ) {
              const step = docTxs[0]!.steps[0]
              if (
                step instanceof ReplaceStep &&
                step.from === step.to &&
                step.slice.openStart === 0 &&
                step.slice.openEnd === 0 &&
                step.slice.content.childCount === 1 &&
                step.slice.content.firstChild?.isText
              ) {
                const inserted = step.slice.content.firstChild.text ?? ''
                if (inserted.length >= 1 && inserted.length <= 2) {
                  recordTypedInput(
                    editor,
                    inserted,
                    step.from,
                    step.from + inserted.length,
                    newState.doc,
                  )
                }
              }
            }
          }

          // Close the history group when a typing run ends OR after a block split
          // (e.g. Enter after handleKeyDown already closed the pre-Enter typing
          // group), so subsequent typing starts in its own undo step without
          // splitting multi-transaction compound commands that keep block count.
          const blockBoundaryChanged = oldState.doc.childCount !== newState.doc.childCount
          if (
            (wasTyping || blockBoundaryChanged) &&
            !isSingleCharTypingTx(transactions, oldState.doc, newState.doc)
          ) {
            return closeHistory(newState.tr).setMeta(undoGroupingKey, false)
          }
          return null
        },
      }),
    ]
  },
})
