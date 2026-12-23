/**
 * Close-guard decision, kept free of Electron so it can be reasoned about (and
 * tested) on its own.
 *
 * 'proceed' lets the window go without writing anything; 'prompt' asks the user
 * Save / Don't Save / Cancel. Shutdown must always be 'proceed': a dialog raised
 * while the app is quitting resolves to its default button, and with Save as the
 * default that silently overwrote the user's original file on SIGTERM — a restart,
 * an installer, or killall could rewrite a model nobody chose to save.
 * Unsaved work is covered by the periodic recovery copy, which the next launch
 * offers to restore.
 */
export function closeGuardDecision(state: {
  /** Pending edits the renderer last reported */
  pendingEdits: number
  /** The renderer is already gone */
  destroyed: boolean
  /** before-quit / SIGTERM / SIGINT seen */
  shuttingDown: boolean
}): 'proceed' | 'prompt' {
  if (state.pendingEdits <= 0) return 'proceed'
  if (state.destroyed) return 'proceed'
  if (state.shuttingDown) return 'proceed'
  return 'prompt'
}

/**
 * Tracks an in-flight quit for the close guard. Set by before-quit / SIGTERM /
 * SIGINT; MUST be reset when the quit is vetoed (a prevented window close that
 * ends up not proceeding). Left set after a cancelled quit, every later
 * interactive close would read `shuttingDown: true` and silently discard the
 * user's unsaved edits.
 */
export class ShutdownLatch {
  private shuttingDown = false

  /** before-quit / SIGTERM / SIGINT seen */
  mark(): void {
    this.shuttingDown = true
  }

  /** the quit was vetoed (window close prevented and not proceeding) */
  reset(): void {
    this.shuttingDown = false
  }

  get active(): boolean {
    return this.shuttingDown
  }
}

/**
 * Formats the unsaved-workbook close confirmation prompt with the workbook name
 * (Office parity C-M11).
 */
export function formatCloseUnsavedMessage(lang: string, workbookName: string): string {
  const safeName = workbookName.trim() || defaultUntitledWorkbookName(lang, 1)
  switch (lang) {
    case 'zh':
      return `是否保存对“${safeName}”的更改？`
    case 'zh-TW':
      return `是否儲存對「${safeName}」的變更？`
    case 'ja':
      return `「${safeName}」への変更を保存しますか？`
    case 'ko':
      return `'${safeName}'의 변경 내용을 저장하시겠습니까?`
    case 'de':
      return `Möchten Sie Ihre Änderungen an „${safeName}“ speichern?`
    case 'fr':
      return `Voulez-vous enregistrer vos modifications dans « ${safeName} » ?`
    case 'es':
      return `¿Desea guardar los cambios efectuados en "${safeName}"?`
    default:
      return `Do you want to save changes to “${safeName}”?`
  }
}

/**
 * Numbered Excel-style default name for a new unsaved workbook (e.g. Book1).
 */
export function defaultUntitledWorkbookName(lang: string, index: number): string {
  const n = Math.max(1, Math.trunc(index))
  switch (lang) {
    case 'zh':
      return `工作簿${n}`
    case 'zh-TW':
      return `活頁簿${n}`
    case 'ko':
      return `통합 문서${n}`
    default:
      return `Book${n}`
  }
}

/**
 * Localized label for the File > New Workbook menu item (C-M3).
 */
export function menuNewWorkbookLabel(lang: string): string {
  switch (lang) {
    case 'zh':
      return '新建工作簿'
    case 'zh-TW':
      return '新增活頁簿'
    case 'ja':
      return '新規ブック'
    case 'ko':
      return '새 통합 문서'
    case 'de':
      return 'Neue Arbeitsmappe'
    case 'fr':
      return 'Nouveau classeur'
    case 'es':
      return 'Nuevo libro'
    default:
      return 'New Workbook'
  }
}

/**
 * Localized PDF Save As dialog filter label (C-H5).
 */
export function filterPdfLabel(lang: string): string {
  switch (lang) {
    case 'zh':
      return 'PDF 文档'
    case 'zh-TW':
      return 'PDF 文件'
    case 'ja':
      return 'PDF ドキュメント'
    case 'ko':
      return 'PDF 문서'
    default:
      return 'PDF'
  }
}

/**
 * Extracts a clean display name from a workbook path (stripping directory and .xlsx/.xlsm).
 */
export function workbookDisplayNameFromPath(filePath: string | null | undefined, lang: string): string {
  if (!filePath) return defaultUntitledWorkbookName(lang, 1)
  const parts = filePath.split(/[\\/]/)
  const base = parts[parts.length - 1] ?? ''
  const stripped = base.replace(/\.(xlsx|xlsm|xls|csv|ods)$/i, '').trim()
  return stripped || defaultUntitledWorkbookName(lang, 1)
}
