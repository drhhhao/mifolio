/**
 * Copy semantics for filtered sheets: copying a range on a sheet
 * with an active auto-filter copies visible rows only.
 *
 * Univer's built-in clipboard hook already skips rows its own filter model
 * marks as filtered, which covers filters applied inside the app. Workbooks
 * opened from file are different: the sidecar delivers the filter range but
 * not its criteria, so the app re-applies the file's filtered-out rows as
 * plain hidden rows (`hideRows`). Those rows are invisible to the user but
 * not "filtered" to Univer, and the default copy would include them. This
 * hook reports raw-hidden rows inside the filter range as filtered-out too.
 * Hidden rows outside a filter range keep copying: manually hidden rows are
 * still included in copies.
 */
import { IUniverInstanceService, type IRange } from '@univerjs/core'
import { ISheetClipboardService } from '@univerjs/preset-sheets-core'
// The plugin package, not the preset: the preset re-exports the filter UI,
// whose module scope needs a browser canvas (Path2D) and cannot load in
// node-side tests.
import { SheetsFilterService } from '@univerjs/sheets-filter'

import type { UniverRuntime } from './univer-state'

/// Rows of `range` that fall inside `filterRange` and are hidden. Pure so the
/// row-exclusion rule is unit-testable without a Univer instance.
export function hiddenRowsInFilterRange(
  range: IRange,
  filterRange: IRange | null,
  isRowHidden: (row: number) => boolean,
): number[] {
  if (!filterRange) return []
  const start = Math.max(range.startRow, filterRange.startRow)
  const end = Math.min(range.endRow, filterRange.endRow)
  const rows: number[] = []
  for (let row = start; row <= end; row += 1) {
    if (isRowHidden(row)) rows.push(row)
  }
  return rows
}

/**
 * Excel contiguous paste expansion (D-M4): when pasting a copied block (e.g.
 * visible rows copied from a filtered range) onto a destination cell such as
 * E1, Excel writes consecutive target rows E1:E6 rather than skipping rows
 * hidden by an active auto-filter elsewhere on the sheet.
 */
export function expandPasteRangeContiguously(
  range: { readonly rows: readonly number[]; readonly cols: readonly number[] },
  colCount: number,
  rowCount: number,
): { readonly rows: number[]; readonly cols: number[] } {
  const startRow = range.rows[0] ?? 0
  const startCol = range.cols[0] ?? 0
  const newRows =
    range.rows.length >= rowCount &&
    range.rows[rowCount - 1]! - startRow === rowCount - 1
      ? range.rows.slice(0, rowCount)
      : Array.from({ length: rowCount }, (_, i) => startRow + i)
  const newCols =
    range.cols.length >= colCount &&
    range.cols[colCount - 1]! - startCol === colCount - 1
      ? range.cols.slice(0, colCount)
      : Array.from({ length: colCount }, (_, i) => startCol + i)
  return { rows: newRows, cols: newCols }
}

interface ClipboardExpandInternals {
  _expandOrShrinkRowsCols?: (
    unitId: string,
    subUnitId: string,
    range: { rows: number[]; cols: number[] },
    colCount: number,
    rowCount: number,
  ) => { rows: number[]; cols: number[] }
}

export function installFilteredCopyHook(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const clipboardService = injector.get(ISheetClipboardService)
  const filterService = injector.get(SheetsFilterService)
  const instanceService = injector.get(IUniverInstanceService)

  // Patch Univer's paste destination expansion so pasting a copied block
  // writes to contiguous rows instead of skipping filtered-out rows (D-M4).
  const internals = clipboardService as unknown as ClipboardExpandInternals
  const origExpand = internals._expandOrShrinkRowsCols?.bind(clipboardService)
  if (typeof internals._expandOrShrinkRowsCols === 'function') {
    internals._expandOrShrinkRowsCols = (_unitId, _subUnitId, range, colCount, rowCount) =>
      expandPasteRangeContiguously(range, colCount, rowCount)
  }

  const hook = clipboardService.addClipboardHook({
    id: 'mifolio-filtered-copy',
    getFilteredOutRows: (unitId, subUnitId, range) => {
      const filterModel = filterService.getFilterModel(unitId, subUnitId)
      const worksheet = instanceService.getUniverSheetInstance(unitId)?.getSheetBySheetId(subUnitId)
      if (!filterModel || !worksheet) return []
      return hiddenRowsInFilterRange(
        range,
        filterModel.getRange(),
        // Raw visibility ignores the filter model — model-filtered rows are
        // already excluded by Univer's own default hook.
        (row) => !worksheet.getRowRawVisible(row),
      )
    },
  })

  return {
    dispose() {
      hook.dispose()
      if (origExpand) {
        internals._expandOrShrinkRowsCols = origExpand
      }
    },
  }
}
