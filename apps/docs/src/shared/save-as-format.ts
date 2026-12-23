export type SaveAsExportFormat = 'pdf' | 'html' | 'md' | 'txt' | 'dotx'

const EXPORT_FORMAT_BY_EXTENSION: Record<string, SaveAsExportFormat> = {
  pdf: 'pdf',
  html: 'html',
  htm: 'html',
  md: 'md',
  txt: 'txt',
  dotx: 'dotx',
}

export const SAVE_AS_EXPORT_FILTERS = [
  { name: 'Word Template', extensions: ['dotx'] },
  { name: 'PDF', extensions: ['pdf'] },
  { name: 'HTML', extensions: ['html', 'htm'] },
  { name: 'Markdown', extensions: ['md'] },
  { name: 'Plain Text', extensions: ['txt'] },
]

/** The export a Save As destination asks for; null means the document itself is saved there. */
export function saveAsExportFormat(filePath: string): SaveAsExportFormat | null {
  const extension = filePath.toLowerCase().match(/\.([a-z0-9]+)$/)?.[1] ?? ''
  return EXPORT_FORMAT_BY_EXTENSION[extension] ?? null
}
