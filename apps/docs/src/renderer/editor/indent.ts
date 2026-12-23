import type { Editor } from '@tiptap/core'
import { runUiOps } from '../ai/ops'

const DEFAULT_INDENT_STEP_TWIPS = 720

function indentStepTwips(editor: Editor): number {
  const raw = (editor.storage as { tabStops?: { defaultTabStopTwips?: number | null } }).tabStops
    ?.defaultTabStopTwips
  return typeof raw === 'number' && raw > 0 ? raw : DEFAULT_INDENT_STEP_TWIPS
}

/** Word's Ctrl+T / Ctrl+Shift+T: hanging indent one default tab stop out or back */
export function stepHangingIndent(editor: Editor, delta: 1 | -1): boolean {
  const step = indentStepTwips(editor)
  return runUiOps(editor, [{ op: 'stepHangingIndent', target: { scope: 'selection' }, delta, step }])
}

/** Ribbon / Ctrl+M increase/decrease indent: list items change level, paragraphs snap to next tab stop */
export function stepParagraphIndent(editor: Editor, delta: 1 | -1): boolean {
  const step = indentStepTwips(editor)
  return runUiOps(editor, [{ op: 'stepIndent', target: { scope: 'selection' }, delta, step }])
}
