import type { Editor } from '@tiptap/core'
import type { Node as PMNode } from '@tiptap/pm/model'
import type { ActionCommandId } from '../../shared/commands'
import { editsDocument } from './menu-state'
import { withCommandName } from './undo-names'

/**
 * Edit > Repeat (F4 / Ctrl+Y / Alt+Enter) runs the last editing action again
 * on the current selection. Supports menu/ribbon/shortcut commands, custom
 * keyboard formatting actions, and the most recent contiguous typing run.
 */
interface LastBase {
  /** the editors the action could have written to, each with the document it left */
  docs: [Editor, PMNode][]
  /** sub-editors opened after the action ran: any edit in one came after it */
  entered: WeakSet<Editor>
}

interface LastCommand extends LastBase {
  kind: 'command'
  command: ActionCommandId
  payload: string | undefined
}

interface LastCustom extends LastBase {
  kind: 'custom'
  replay: () => void
}

interface LastTyping extends LastBase {
  kind: 'typing'
  editor: Editor
  text: string
  endPos: number
}

type LastAction = LastCommand | LastCustom | LastTyping

export type RepeatableAction =
  | { kind: 'command'; command: ActionCommandId; payload: string | undefined }
  | { kind: 'custom'; replay: () => void }
  | { kind: 'typing'; text: string }

let last: LastAction | null = null

const snapshot = (editors: (Editor | null)[]): [Editor, PMNode][] =>
  editors.filter((e): e is Editor => !!e && !e.isDestroyed).map((e) => [e, e.state.doc])

/** runs a command's handler and remembers the command when the document changed under it */
export function runRecorded(
  editors: () => (Editor | null)[],
  command: ActionCommandId,
  payload: string | undefined,
  run: () => void,
): void {
  // New, Open and the like also replace the document, and are not something to run again
  if (!editsDocument(command)) return run()
  const before = snapshot(editors())
  const prior = last
  withCommandName(command, run)
  // the handler ran another command, which is the one to repeat
  if (last !== prior) return
  const after = snapshot(editors())
  const changed = after.some(([editor, doc]) => before.find(([e]) => e === editor)?.[1] !== doc)
  if (changed) last = { kind: 'command', command, payload, docs: after, entered: new WeakSet() }
}

/** runs a keyboard formatting/editing action outside runMenuCommand and remembers it for F4/Alt+Enter */
export function recordCustomRepeat(
  editors: () => (Editor | null)[],
  run: () => void,
  replay: () => void,
): void {
  const before = snapshot(editors())
  run()
  const after = snapshot(editors())
  const changed = after.some(([editor, doc]) => before.find(([e]) => e === editor)?.[1] !== doc)
  if (changed) last = { kind: 'custom', replay, docs: after, entered: new WeakSet() }
}

/** records a contiguous typing run so F4 / Ctrl+Y / Alt+Enter can repeat the typed text */
export function recordTypedInput(
  editor: Editor,
  text: string,
  startPos: number,
  endPos: number,
  doc: PMNode = editor.state.doc,
  replace = false,
): void {
  if (!text || editor.isDestroyed) return
  if (!replace && last?.kind === 'typing' && last.editor === editor && startPos === last.endPos) {
    last.text += text
    last.endPos = endPos
    last.docs = [[editor, doc]]
    return
  }
  last = {
    kind: 'typing',
    editor,
    text,
    endPos,
    docs: [[editor, doc]],
    entered: new WeakSet(),
  }
}

/**
 * A repaint of what the last command left behind (a theme pick's colours reaching
 * the page) is still that command's document: call with the document from before it.
 */
export function repainted(editor: Editor, before: PMNode): void {
  const seen = last?.docs.find(([e]) => e === editor)
  if (seen && seen[1] === before) seen[1] = editor.state.doc
}

function liveLastAction(editors: (Editor | null)[]): LastAction | null {
  if (!last) return null
  const recorded = last.docs
  // a text box or header entered since is a new place to repeat in, not a change
  for (const entry of snapshot(editors)) {
    if (recorded.some(([editor]) => editor === entry[0])) continue
    recorded.push(entry)
    last.entered.add(entry[0])
  }
  // a closed text box wrote any edit into the main document; a strip reported its own on closing
  const [main, ...boxes] = recorded
  last.docs = [main, ...boxes.filter(([editor]) => !editor.isDestroyed)]
  const same = last.docs.every(([editor, doc]) => !editor.isDestroyed && editor.state.doc === doc)
  return same ? last : null
}

/** the action Repeat would run now (command, custom keyboard action, or typed text), or null */
export function repeatableAction(editors: (Editor | null)[]): RepeatableAction | null {
  const active = liveLastAction(editors)
  if (!active) return null
  if (active.kind === 'command')
    return { kind: 'command', command: active.command, payload: active.payload }
  if (active.kind === 'custom') return { kind: 'custom', replay: active.replay }
  return { kind: 'typing', text: active.text }
}

/** the command Repeat would run now, if the document has not moved on since it ran */
export function repeatable(
  editors: (Editor | null)[],
): { command: ActionCommandId; payload: string | undefined } | null {
  const active = liveLastAction(editors)
  return active?.kind === 'command'
    ? { command: active.command, payload: active.payload }
    : null
}

/**
 * A header or footer strip keeps its edits out of the main document, so it says on
 * closing whether it was edited; call before the editor is destroyed.
 */
export function subEditorClosing(editor: Editor, edited: boolean): void {
  if (!last || !edited) return
  const seen = last.docs.find(([e]) => e === editor)
  if (!seen || last.entered.has(editor) || seen[1] !== editor.state.doc) last = null
}
