import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'

export type CaseMode =
  'upper' | 'lower' | 'title' | 'sentence' | 'toggle' | 'halfWidth' | 'fullWidth'

// Half-width katakana (U+FF61-U+FF9F) and their full-width forms, generated
// from NFKC so voiced pairs like U+FF76 U+FF9E compose to one code point.
const HALF_KANA_START = 0xff61
const HALF_KANA_END = 0xff9f
const HALF_TO_FULL_KANA = new Map<string, string>()
const FULL_TO_HALF_KANA = new Map<string, string>()
for (let code = HALF_KANA_START; code <= HALF_KANA_END; code++) {
  const half = String.fromCharCode(code)
  const full = code === 0xff9e ? '\u309b' : code === 0xff9f ? '\u309c' : half.normalize('NFKC')
  HALF_TO_FULL_KANA.set(half, full)
  FULL_TO_HALF_KANA.set(full, half)
  for (const voiced of ['\uff9e', '\uff9f']) {
    const composed = (half + voiced).normalize('NFKC')
    if (composed.length === 1) {
      HALF_TO_FULL_KANA.set(half + voiced, composed)
      FULL_TO_HALF_KANA.set(composed, half + voiced)
    }
  }
}

function toFullWidth(s: string): string {
  let out = ''
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]!
    const code = ch.charCodeAt(0)
    if (code === 0x20) out += '\u3000'
    else if (code >= 0x21 && code <= 0x7e) out += String.fromCharCode(code + 0xfee0)
    else if (code >= HALF_KANA_START && code <= HALF_KANA_END) {
      const pair = HALF_TO_FULL_KANA.get(ch + (s[i + 1] ?? ''))
      if (pair) {
        out += pair
        i++
      } else out += HALF_TO_FULL_KANA.get(ch) ?? ch
    } else out += ch
  }
  return out
}

function toHalfWidth(s: string): string {
  let out = ''
  for (const ch of s) {
    const code = ch.codePointAt(0)!
    if (code === 0x3000) out += ' '
    else if (code >= 0xff01 && code <= 0xff5e) out += String.fromCharCode(code - 0xfee0)
    else out += FULL_TO_HALF_KANA.get(ch) ?? ch
  }
  return out
}

function toggleCase(s: string): string {
  let out = ''
  for (const ch of s) {
    const lower = ch.toLowerCase()
    out += ch === lower ? ch.toUpperCase() : lower
  }
  return out
}

export function transformCase(s: string, mode: CaseMode): string {
  switch (mode) {
    case 'upper':
      return s.toUpperCase()
    case 'lower':
      return s.toLowerCase()
    case 'title':
      return s.toLowerCase().replace(/(^|\s)(\p{L})/gu, (m) => m.toUpperCase())
    case 'sentence':
      return s.toLowerCase().replace(/(^\s*\p{L})|([.!?。!?]\s*\p{L})/gu, (m) => m.toUpperCase())
    case 'toggle':
      return toggleCase(s)
    case 'halfWidth':
      return toHalfWidth(s)
    case 'fullWidth':
      return toFullWidth(s)
  }
}

/**
 * Word's Shift+F3 cycle (verified on Word 2024): lowercase -> Title Case ->
 * UPPERCASE -> lowercase. Which step comes next is read off the target text,
 * so repeated presses walk the ring.
 */
export function nextCaseMode(text: string): CaseMode {
  const letters = text.replace(/\P{L}/gu, '')
  if (!letters) return 'lower'
  if (letters === letters.toLowerCase()) return 'title'
  if (letters === letters.toUpperCase()) return 'lower'
  return 'upper'
}

const WORD_CHAR_RE = /[\p{L}\p{N}_]/u

/** Target range for Shift+F3: the non-empty selection, or the word enclosing a collapsed caret. */
function caseTargetRange(editor: Editor): { from: number; to: number; collapsed: boolean } | null {
  const { from, to, $from } = editor.state.selection
  if (from !== to) return { from, to, collapsed: false }
  if (!$from.parent.isTextblock) return null
  const text = $from.parent.textBetween(0, $from.parent.content.size, '\ufffc', '\ufffc')
  const off = $from.parentOffset
  let start = off
  let end = off
  while (start > 0 && WORD_CHAR_RE.test(text[start - 1]!)) start--
  while (end < text.length && WORD_CHAR_RE.test(text[end]!)) end++
  if (start === end) return null
  const blockStart = $from.start()
  return { from: blockStart + start, to: blockStart + end, collapsed: true }
}

/** rewrite every text run in the selection (or word at caret), keeping its marks */
export function applyCase(editor: Editor, mode: CaseMode): boolean {
  const range = caseTargetRange(editor)
  if (!range) return false
  const { from, to, collapsed } = range
  const caretBefore = editor.state.selection.from
  return editor
    .chain()
    .focus()
    .command(({ state, tr }) => {
      state.doc.nodesBetween(from, to, (node, pos) => {
        if (!node.isText || !node.text) return
        const start = Math.max(from, pos)
        const end = Math.min(to, pos + node.nodeSize)
        const slice = node.text.slice(start - pos, end - pos)
        const next = transformCase(slice, mode)
        if (next !== slice) {
          tr.replaceWith(
            tr.mapping.map(start),
            tr.mapping.map(end),
            state.schema.text(next, node.marks),
          )
        }
      })
      // Restore the range (or collapsed caret): without this, replacing the
      // leading run pushes the anchor to its end and the next Shift+F3 only
      // sees the tail of the phrase.
      if (tr.docChanged) {
        if (collapsed) {
          const clamped = Math.min(caretBefore, tr.doc.content.size)
          tr.setSelection(TextSelection.create(tr.doc, clamped))
        } else {
          const grew = tr.doc.content.size - state.doc.content.size
          tr.setSelection(TextSelection.create(tr.doc, from, to + grew))
        }
      }
      return true
    })
    .run()
}

/** the selection's (or enclosing word's) text, used to decide where the Shift+F3 ring resumes */
export function selectionText(editor: Editor): string {
  const range = caseTargetRange(editor)
  if (!range) return ''
  return editor.state.doc.textBetween(range.from, range.to, '\n', '\n')
}
