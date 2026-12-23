import { Extension } from '@tiptap/core'
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state'
import { autocorrectEnabled } from '../autocorrect-pref'

const smartCutPasteKey = new PluginKey('smartCutPaste')
const LEAF = '\ufffc'
const ASCII_WORD = /^[A-Za-z0-9]$/
const HAS_WORD_CHAR = /[\p{L}\p{N}]/u

let suppressDepth = 0

/** Run a programmatic paste (AutoText, Insert File) without Word's Smart Paste spacing adjustment. */
export function withoutSmartCutPaste<T>(fn: () => T): T {
  suppressDepth++
  try {
    return fn()
  } finally {
    suppressDepth--
  }
}

/**
 * Word's Smart Cut and Paste (SmartCutPaste / PasteAdjustWordSpacing):
 * 1. Deleting or cutting a trimmed word surrounded by spaces on both sides
 *    collapses the resulting double space to a single space.
 * 2. Pasting a trimmed inline word adjacent to another ASCII/Latin word inserts
 *    the missing separating space(s), leaving CJK text and punctuation untouched.
 */
export const SmartCutPasteExtension = Extension.create({
  name: 'smartCutPaste',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: smartCutPasteKey,
        appendTransaction(transactions, oldState, newState) {
          if (suppressDepth > 0 || !autocorrectEnabled('smartCutPaste')) return null
          const docTx = transactions.find((t) => t.docChanged)
          if (!docTx) return null
          if (
            docTx.getMeta(smartCutPasteKey) ||
            docTx.getMeta('history$') ||
            docTx.getMeta('addToHistory') === false
          ) {
            return null
          }

          const oldSel = oldState.selection
          if (!(oldSel instanceof TextSelection)) return null
          const { $from: oldFromPos, $to: oldToPos } = oldSel
          if (!oldFromPos.sameParent(oldToPos) || !oldFromPos.parent.isTextblock) return null

          const uiEvent = docTx.getMeta('uiEvent')

          // 1. Smart Paste: adjust word spacing around an inline single-paragraph paste.
          if (uiEvent === 'paste') {
            const newFrom = oldSel.from
            const newTo = docTx.mapping.map(oldSel.to, 1)
            if (newTo <= newFrom || newTo > newState.doc.content.size) return null
            const $newFrom = newState.doc.resolve(newFrom)
            const $newTo = newState.doc.resolve(newTo)
            if (!$newFrom.sameParent($newTo) || !$newFrom.parent.isTextblock) return null

            const pasted = newState.doc.textBetween(newFrom, newTo, LEAF, LEAF)
            if (!pasted || /^\s|\s$/.test(pasted) || pasted.includes(LEAF)) return null

            const paraText = $newFrom.parent.textBetween(0, $newFrom.parent.content.size, LEAF, LEAF)
            const offStart = $newFrom.parentOffset
            const offEnd = $newTo.parentOffset
            const charBefore = offStart > 0 ? paraText[offStart - 1]! : ''
            const charAfter = offEnd < paraText.length ? paraText[offEnd]! : ''
            const addBefore =
              ASCII_WORD.test(charBefore) &&
              ASCII_WORD.test(pasted[0]!) &&
              ASCII_WORD.test(charAfter)
            const addAfter = ASCII_WORD.test(pasted[pasted.length - 1]!) && ASCII_WORD.test(charAfter)
            if (!addBefore && !addAfter) return null

            const tr = newState.tr.setMeta(smartCutPasteKey, true)
            const marksAfter = $newTo.marks()
            const marksBefore = $newFrom.marks()
            if (addAfter) tr.insert(newTo, newState.schema.text(' ', marksAfter))
            if (addBefore) tr.insert(newFrom, newState.schema.text(' ', marksBefore))
            const caretAfter = newTo + (addBefore ? 1 : 0) + (addAfter ? 1 : 0)
            tr.setSelection(TextSelection.create(tr.doc, caretAfter))
            return tr
          }

          // 2. Smart Delete / Smart Cut: collapse double space left when a trimmed
          //    word selection is deleted or cut with spaces on both sides.
          if (oldSel.empty) return null
          const deletedLen = oldSel.to - oldSel.from
          const sizeDelta = newState.doc.content.size - oldState.doc.content.size
          if (sizeDelta !== -deletedLen) return null
          if (!newState.selection.empty || newState.selection.from !== oldSel.from) return null

          const deleted = oldState.doc.textBetween(oldSel.from, oldSel.to, LEAF, LEAF)
          if (
            !deleted ||
            deleted.includes(LEAF) ||
            /^\s|\s$/.test(deleted) ||
            !HAS_WORD_CHAR.test(deleted)
          ) {
            return null
          }

          const paraText = oldFromPos.parent.textBetween(
            0,
            oldFromPos.parent.content.size,
            LEAF,
            LEAF,
          )
          const startOff = oldFromPos.parentOffset
          const endOff = oldToPos.parentOffset
          if (startOff <= 0 || endOff >= paraText.length) return null
          if (paraText[startOff - 1] !== ' ' || paraText[endOff] !== ' ') return null

          const pos = newState.selection.from
          if (pos >= newState.doc.content.size) return null
          const tr = newState.tr
            .delete(pos, pos + 1)
            .setMeta(smartCutPasteKey, true)
          tr.setSelection(TextSelection.create(tr.doc, pos))
          return tr
        },
      }),
    ]
  },
})
