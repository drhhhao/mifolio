/**
 * Unified PDF export pipeline for Sheets: supports active sheet, selection,
 * and entire-workbook (all visible sheets) exports for both PrintDialog and
 * headless CLI `--all-sheets` invocations.
 */
import type { WorkbookExportPdfRequest, WorkbookExportPdfResult } from '../shared/desktop-api'
import { columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'
import { isSheetRemoved, type PageSetupJournalState } from './edit-journal'
import { settleFormulas } from './formula-settle'
import { t } from './i18n/locale'
import { effectivePageBreaks } from './page-break-preview'
import type { PageLayoutContext } from './page-layout-actions'
import {
  layoutSheetPrint,
  PrintError,
  printRequestParts,
  type HeaderFooterPictures,
  type PrintWorksheet,
  type SheetPrintDocument,
  type SheetPrintOptions,
} from './print-html'
import {
  resolveEffectivePageSetup,
  type EffectivePageSetup,
  type ExtendedPageSetupInput,
} from './print-settings'
import type { PrintVisualSnapshot } from './print-visuals'
import { ensureSheetFileState, runPayloadWrapMeasuresNow } from './univer-sync'

export type PdfExportScope = 'active' | 'workbook' | 'selection'

export interface PdfExportPageRange {
  readonly from: number
  readonly to: number
}

export interface PdfExportOptions {
  /// Export scope: `'active'` (current sheet), `'workbook'` (all visible sheets),
  /// or `'selection'` (current selection on active sheet).
  readonly scope?: PdfExportScope | undefined
  /// CLI `--all-sheets` / PrintDialog convenience flag; when true, forces `'workbook'`.
  readonly allSheets?: boolean | undefined
  /// Explicit destination path for headless CLI exports (skips save dialog).
  readonly outPath?: string | undefined
  /// 1-based inclusive page range across the entire job; null/undefined exports all pages.
  readonly pages?: PdfExportPageRange | null | undefined
  /// Optional unsaved page-setup overrides (applied to the active sheet, or all sheets
  /// when `applyOverridesToAllSheets` is set).
  readonly overrides?: (PageSetupJournalState & ExtendedPageSetupInput) | undefined
  readonly applyOverridesToAllSheets?: boolean | undefined
  /// Fixed timestamp for deterministic header/footer dates (useful in tests).
  readonly now?: Date | undefined
}

/// Structural sheet descriptor for pure multi-sheet PDF layout and testing.
export interface PdfExportSheetEntry {
  readonly id: string
  readonly name: string
  readonly hidden?: boolean | undefined
  readonly removed?: boolean | undefined
  readonly worksheet: PrintWorksheet
  readonly setup: EffectivePageSetup
  readonly pictures?: HeaderFooterPictures | undefined
  readonly visuals?: PrintVisualSnapshot | undefined
  readonly options?: SheetPrintOptions | undefined
}

/// Resolves the effective export scope: `allSheets: true` always selects `'workbook'`,
/// explicit `scope` wins next, and headless `outPath` defaults to `'workbook'`.
export function resolvePdfExportScope(
  options?: Pick<PdfExportOptions, 'scope' | 'allSheets' | 'outPath'>,
): PdfExportScope {
  if (options?.allSheets === true) return 'workbook'
  if (options?.scope !== undefined) return options.scope
  if (options?.outPath !== undefined && options.outPath !== '') return 'workbook'
  return 'active'
}

/// Selects the ordered list of printable sheets according to `scope`, skipping
/// hidden and removed sheets.
export function selectExportSheets<
  T extends {
    readonly id: string
    readonly hidden?: boolean | undefined
    readonly removed?: boolean | undefined
  },
>(sheets: readonly T[], activeSheetId: string | null, scope: PdfExportScope): T[] {
  const visible = sheets.filter((sheet) => !sheet.hidden && !sheet.removed)
  if (scope === 'workbook') return visible
  if (activeSheetId === null) return visible.slice(0, 1)
  const active = visible.find((sheet) => sheet.id === activeSheetId)
  return active ? [active] : []
}

/// Lays out one or all visible sheets into `SheetPrintDocument` records in workbook order.
export function buildWorkbookPdfDocuments(
  sheets: readonly PdfExportSheetEntry[],
  fileName: string,
  options: {
    readonly activeSheetId?: string | null | undefined
    readonly scope?: PdfExportScope | undefined
    readonly allSheets?: boolean | undefined
    readonly selection?: string | null | undefined
    readonly now?: Date | undefined
  } = {},
): SheetPrintDocument[] {
  const scope = resolvePdfExportScope({ scope: options.scope, allSheets: options.allSheets })
  const targets = selectExportSheets(sheets, options.activeSheetId ?? sheets[0]?.id ?? null, scope)
  if (targets.length === 0) throw new PrintError(t('appPrintNothing'))
  const baseName = fileName.replace(/\.pdf$/i, '')
  const now = options.now ?? new Date()
  const documents: SheetPrintDocument[] = []
  for (const entry of targets) {
    const selection =
      scope === 'selection' && options.selection ? options.selection : entry.options?.selection
    const doc = layoutSheetPrint(
      entry.worksheet,
      entry.setup,
      baseName,
      entry.name,
      entry.pictures ?? new Map(),
      entry.visuals ?? { visuals: [], css: '' },
      {
        ...entry.options,
        ...(selection !== undefined ? { selection } : {}),
        now,
      },
    )
    if (doc.pages.length > 0) documents.push(doc)
  }
  if (documents.length === 0) throw new PrintError(t('appPrintNothing'))
  return documents
}

/// Builds paginated IPC PDF export parts for the selected sheet scope and optional page range.
export function buildWorkbookPdfParts(
  sheets: readonly PdfExportSheetEntry[],
  fileName: string,
  options: {
    readonly activeSheetId?: string | null | undefined
    readonly scope?: PdfExportScope | undefined
    readonly allSheets?: boolean | undefined
    readonly selection?: string | null | undefined
    readonly pages?: PdfExportPageRange | null | undefined
    readonly maxChars?: number | undefined
    readonly now?: Date | undefined
  } = {},
): WorkbookExportPdfRequest[] {
  const documents = buildWorkbookPdfDocuments(sheets, fileName, options)
  const pdfFileName = fileName.toLowerCase().endsWith('.pdf') ? fileName : `${fileName}.pdf`
  const include =
    options.pages !== undefined && options.pages !== null
      ? (page: number) => page >= options.pages!.from && page <= options.pages!.to
      : undefined
  return printRequestParts(documents, pdfFileName, options.maxChars, include)
}

async function sendPdfExportParts(
  parts: readonly WorkbookExportPdfRequest[],
  outPath?: string,
): Promise<WorkbookExportPdfResult> {
  const id = parts.length > 1 ? crypto.randomUUID() : ''
  let result: WorkbookExportPdfResult = { canceled: true }
  for (const [index, request] of parts.entries()) {
    result = await window.desktopApi.exportPdf({
      ...request,
      ...(outPath ? { outPath } : {}),
      ...(parts.length > 1 ? { part: { id, index, count: parts.length } } : {}),
    })
    if (result.canceled) break
  }
  return result
}

/// High-level workbook PDF export wired to Univer + PageLayoutContext:
/// handles active sheet, selection, and all-visible-sheets (`scope: 'workbook'`
/// or `allSheets: true`) for both PrintDialog and CLI headless `--all-sheets`.
export async function exportWorkbookPdf(
  ctx: PageLayoutContext,
  options: PdfExportOptions = {},
): Promise<WorkbookExportPdfResult> {
  const runtime = ctx.univerRef.current
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  const activeSheet = workbook?.getActiveSheet()
  if (!runtime || !workbook || !activeSheet) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return { canceled: true }
  }
  const state = ctx.lazyWorkbookRef.current
  await settleFormulas(runtime)
  runPayloadWrapMeasuresNow()

  const scope = resolvePdfExportScope(options)
  const activeId = activeSheet.getSheetId()
  const allSheets = workbook.getSheets()
  const visibleSheets = allSheets.filter(
    (sheet) =>
      !sheet.isSheetHidden() && !(state && isSheetRemoved(state.editJournal, sheet.getSheetId())),
  )
  const targetSheets =
    scope === 'workbook'
      ? visibleSheets
      : visibleSheets.filter((sheet) => sheet.getSheetId() === activeId)
  if (targetSheets.length === 0) {
    ctx.setMessage(t('appPrintNothing'))
    return { canceled: true }
  }

  let selectionA1: string | null = null
  if (scope === 'selection') {
    const activeRange = workbook.getActiveRange()
    if (activeRange) {
      const startColumn = activeRange.getColumn()
      const startRow = activeRange.getRow()
      selectionA1 =
        `${columnLabel(startColumn)}${startRow + 1}` +
        `:${columnLabel(startColumn + activeRange.getWidth() - 1)}${startRow + activeRange.getHeight()}`
    }
  }

  const now = options.now ?? new Date()
  const baseName = (state?.file.name ?? 'Book1').replace(/\.[^.]+$/, '')
  const entries: PdfExportSheetEntry[] = []
  for (const sheet of targetSheets) {
    const sheetId = sheet.getSheetId()
    if (state) await ensureSheetFileState(state, sheetId, ctx.lazyWorkbookRef)
    const isActive = sheetId === activeId
    const overridePatch =
      isActive || options.applyOverridesToAllSheets ? (options.overrides ?? {}) : {}
    const journal = {
      ...(state?.editJournal.pageSetup.get(sheetId) ?? {}),
      ...overridePatch,
    }
    const fileSetup = state?.sheetFilePageSetups.get(sheetId) ?? null
    const fileSheet = state?.file.sheets.find((item) => item.id === sheetId)
    const setup = resolveEffectivePageSetup(
      journal,
      fileSetup,
      {
        ...(fileSheet?.printArea === undefined ? {} : { printArea: fileSheet.printArea }),
        ...(fileSheet?.printTitles === undefined ? {} : { printTitles: fileSheet.printTitles }),
      },
      state?.editJournal.structuralOps.get(sheetId) ?? [],
    )
    entries.push({
      id: sheetId,
      name: sheet.getSheetName(),
      worksheet: sheet as unknown as PrintWorksheet,
      setup,
      options: {
        breaks: state ? effectivePageBreaks(state, sheetId) : null,
        now,
      },
    })
  }

  try {
    const parts = buildWorkbookPdfParts(entries, `${baseName}.pdf`, {
      activeSheetId: activeId,
      scope,
      selection: selectionA1,
      pages: options.pages,
      now,
    })
    const result = await sendPdfExportParts(parts, options.outPath)
    ctx.setMessage(
      result.canceled ? t('appPdfCanceled') : t('appPdfExported', { path: result.path }),
    )
    return result
  } catch (error: unknown) {
    ctx.setMessage(error instanceof Error ? error.message : t('appPdfExportFailed'))
    return { canceled: true }
  }
}
