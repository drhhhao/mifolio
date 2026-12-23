/**
 * Excel AutoComplete (I-M1): while typing plain text in a cell, look up a
 * unique case-insensitive prefix match among contiguous non-empty text cells
 * in the same column (above and below the active cell) and show the remaining
 * suffix highlighted in the in-cell editor.
 *
 * - Enter / Tab commits the completed string.
 * - Backspace / Delete clears the highlighted suffix (and suppresses
 *   re-suggesting for that exact prefix until the user types more).
 * - Typing a non-matching character replaces the highlighted suffix naturally.
 */
import {
  CellValueType,
  DOCS_NORMAL_EDITOR_UNIT_ID_KEY,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
  extractPureTextFromCell,
  type ICellData,
  type Nullable,
  type Workbook,
} from '@univerjs/core'
import { DeleteLeftCommand, DeleteRightCommand, IEditorService, InsertCommand } from '@univerjs/docs-ui'
import { IEditorBridgeService } from '@univerjs/sheets-ui'

import type { UniverRuntime } from './univer-state'

export type AutoCompleteCellProbe = Nullable<Pick<ICellData, 'v' | 't' | 'f' | 'si' | 'p'>>

export interface AutoCompleteMatch {
  readonly fullText: string
  readonly suffix: string
}

const MAX_SCAN_DISTANCE = 1000

function isPlainEmptyCell(cell: AutoCompleteCellProbe): boolean {
  if (!cell) return true
  if (cell.f || cell.si || cell.p) return false
  return cell.v === undefined || cell.v === null || cell.v === ''
}

function extractTextCandidate(cell: AutoCompleteCellProbe): string | null {
  if (!cell) return null
  // Formulas, numbers, and booleans do not participate in Excel AutoComplete.
  if (cell.f || cell.si) return null
  if (cell.t === CellValueType.NUMBER || cell.t === CellValueType.BOOLEAN) return null
  if (cell.p) {
    const plain = extractPureTextFromCell(cell as ICellData)
    return plain.length > 0 && !/[\r\n]/.test(plain) ? plain : null
  }
  if (typeof cell.v === 'string' && cell.v.length > 0 && !/[\r\n]/.test(cell.v)) {
    return cell.v
  }
  return null
}

/**
 * Pure Excel AutoComplete lookup across the contiguous non-empty block in the
 * same column (above and below `row`). Returns a match only when there is
 * exactly one unique (case-insensitive) text candidate starting with `typed`
 * and strictly longer than `typed`.
 */
export function findAutoCompleteMatch(
  typed: string,
  row: number,
  col: number,
  cellAt: (r: number, c: number) => AutoCompleteCellProbe,
  maxRows: number,
): AutoCompleteMatch | null {
  if (typed.length === 0) return null
  // Formulas, multiline text, and plain numeric input are never auto-completed.
  if (typed.startsWith('=') || /[\r\n]/.test(typed)) return null
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(typed.trim())) return null

  const lowerTyped = typed.toLowerCase()
  const uniqueLowerToText = new Map<string, string>()

  const visit = (r: number): boolean => {
    const cell = cellAt(r, col)
    if (isPlainEmptyCell(cell)) return false
    const text = extractTextCandidate(cell)
    if (text && text.length > typed.length && text.toLowerCase().startsWith(lowerTyped)) {
      const key = text.toLowerCase()
      if (!uniqueLowerToText.has(key)) {
        uniqueLowerToText.set(key, text)
      }
    }
    return true
  }

  // Scan contiguous non-empty cells above `row`.
  for (let r = row - 1, steps = 0; r >= 0 && steps < MAX_SCAN_DISTANCE; r -= 1, steps += 1) {
    if (!visit(r)) break
    if (uniqueLowerToText.size > 1) return null
  }

  // Scan contiguous non-empty cells below `row`.
  for (let r = row + 1, steps = 0; r < maxRows && steps < MAX_SCAN_DISTANCE; r += 1, steps += 1) {
    if (!visit(r)) break
    if (uniqueLowerToText.size > 1) return null
  }

  if (uniqueLowerToText.size !== 1) return null
  const [fullText] = uniqueLowerToText.values()
  if (!fullText) return null
  return {
    fullText,
    suffix: fullText.slice(typed.length),
  }
}

interface EditorLike {
  getDocumentData?: () => { body?: { dataStream?: string } } | null
  getSelectionRanges?: () => Array<{ startOffset: number; endOffset: number; collapsed: boolean }>
  replaceText?: (
    text: string,
    resetCursor?: boolean | Array<{ startOffset: number; endOffset: number; collapsed: boolean }>,
  ) => void
}

/**
 * Installs Excel AutoComplete on Univer's in-cell editor.
 */
export function installExcelAutoComplete(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  let bridge: IEditorBridgeService | null = null
  let commandService: ICommandService | null = null
  let editorService: IEditorService | null = null
  let instanceService: IUniverInstanceService | null = null
  try {
    bridge = injector.get(IEditorBridgeService)
    commandService = injector.get(ICommandService)
    editorService = injector.get(IEditorService)
    instanceService = injector.get(IUniverInstanceService)
  } catch {
    return { dispose() {} }
  }
  if (!bridge || !commandService || !editorService || !instanceService) {
    return { dispose() {} }
  }

  let activeEdit: { unitId: string; sheetId: string; row: number; column: number } | null = null
  let applyingSuggestion = false
  let suppressedPrefix: string | null = null

  const visibleSub = bridge.visible$.subscribe((param) => {
    if (!param.visible) {
      activeEdit = null
      suppressedPrefix = null
      return
    }
    const state = bridge?.getEditCellState()
    activeEdit = state
      ? {
          unitId: state.unitId,
          sheetId: state.sheetId,
          row: state.row,
          column: state.column,
        }
      : null
    suppressedPrefix = null
  })

  const cmdSub = commandService.onCommandExecuted((command) => {
    if (applyingSuggestion || !activeEdit) return
    const cmdId = command?.id
    if (cmdId === DeleteLeftCommand.id || cmdId === DeleteRightCommand.id) {
      const editor = editorService?.getEditor(DOCS_NORMAL_EDITOR_UNIT_ID_KEY) as
        | EditorLike
        | undefined
      const stream = editor?.getDocumentData?.()?.body?.dataStream ?? ''
      suppressedPrefix = stream.replace(/\r?\n$/, '').replace(/\r$/, '')
      return
    }
    if (cmdId !== InsertCommand.id) return

    const params = command.params as { unitId?: string; body?: { dataStream?: string } } | undefined
    if (params?.unitId && params.unitId !== DOCS_NORMAL_EDITOR_UNIT_ID_KEY) return

    const editor = editorService?.getEditor(DOCS_NORMAL_EDITOR_UNIT_ID_KEY) as
      | EditorLike
      | undefined
    if (!editor?.getDocumentData || !editor.getSelectionRanges || !editor.replaceText) return

    const rawStream = editor.getDocumentData()?.body?.dataStream ?? ''
    const typed = rawStream.replace(/\r?\n$/, '').replace(/\r$/, '')
    if (!typed || typed === suppressedPrefix) return
    suppressedPrefix = null

    // Only suggest when caret is collapsed at the very end of the typed text.
    const ranges = editor.getSelectionRanges()
    const caret = ranges[0]
    if (!caret || !caret.collapsed || caret.endOffset !== typed.length) return

    const workbook = instanceService?.getUnit<Workbook>(
      activeEdit.unitId,
      UniverInstanceType.UNIVER_SHEET,
    )
    const worksheet = workbook?.getSheetBySheetId(activeEdit.sheetId)
    if (!worksheet) return

    const match = findAutoCompleteMatch(
      typed,
      activeEdit.row,
      activeEdit.column,
      (r, c) => worksheet.getCellRaw(r, c),
      worksheet.getRowCount(),
    )
    if (!match) return

    applyingSuggestion = true
    try {
      editor.replaceText(match.fullText, [
        {
          startOffset: typed.length,
          endOffset: match.fullText.length,
          collapsed: false,
        },
      ])
    } finally {
      applyingSuggestion = false
    }
  })

  return {
    dispose() {
      visibleSub.unsubscribe()
      cmdSub.dispose()
    },
  }
}
