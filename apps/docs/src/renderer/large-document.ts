import type { Block, TableModel } from '@genoffice/docx-engine'

/**
 * Opening tiers by document weight = blocks + table cells * CELL_BLOCKS +
 * characters / CHARS_PER_BLOCK.
 *
 * Measured 2026-09 (Apple silicon, renderer working set after pagination):
 * short synthetic paragraphs 30k blocks / 3 M chars → 1.26 GB, 1945 pages,
 * 17 s; long synthetic paragraphs 10k blocks / 7 M chars → 1.5 GB, 2038
 * pages, 11 s; 20k blocks / 14 M chars → 2.8 GB, 4080 pages, 32 s. That fits
 * about 300 MB + 17 KB per block + 150 B per character, so a block counts as
 * much as ~110 characters and the thresholds are expressed in that unit:
 * 60k short blocks (the earlier read-only line, ~1.1 GB) weigh ~115k.
 * The read-only tier keeps Read Mode's lighter path (the user can leave it);
 * past the refuse line the renderer would go down with the window instead.
 */
export const CHARS_PER_BLOCK = 110
/**
 * A table is one block, but every cell of it is laid out, measured and paged
 * on its own. Measured 2026-12 (Apple silicon, renderer working set after
 * pagination), one fixed table of short cells: 3k cells 0.74 GB, 9k 1.50 GB,
 * 18k 2.37 GB (1133 pages, 24 s); a 147-page document of 29 tables and 17.5k
 * cells 3.10 GB. That is 100-160 KB a cell, about eight blocks' worth, so a
 * table counts its cells at this rate on top of its own block. Without it a
 * 17.5k-cell document weighed ~4k (a lite open) while it used more memory
 * than the read-only line allows for, and did not open at all on a machine
 * with less of it.
 */
export const CELL_BLOCKS = 8
/**
 * Above this weight (~150+ pages of body text or large tables), off-screen
 * block virtualization (`applyContentVisibilityVirtualization`) activates.
 * Applying `content-visibility: auto; contain-intrinsic-size: auto <h>px` to
 * blocks outside the active page window skips off-viewport paint, raster and
 * subtree layout work while keeping scroll height stable.
 */
export const VIRTUALIZE_DOC_WEIGHT = 8_000
/**
 * Recalibrated with off-screen `content-visibility: auto` virtualization
 * (2026-12): skipping off-viewport paint and layout layers reduces renderer
 * working set on large editable opens by ~20% (from ~1.1 GB at 115k weight to
 * ~0.9 GB, pushing the safe editable ceiling to 140k weight while still routing
 * 18k-cell / ~145k-weight tables to read-only mode).
 */
export const LARGE_DOC_READ_ONLY_WEIGHT = 140_000
/**
 * Hard ceiling above which even read-only opening with off-screen block
 * virtualization risks renderer OOM on 8 GB machines (~2.4 GB working set at
 * 300k weight with off-viewport paint skipped vs 230k unvirtualized).
 */
export const HUGE_DOC_REFUSE_WEIGHT = 300_000
/**
 * Above this the document opens with check-as-you-type spelling off: Chromium
 * re-checks whole paragraphs on every edit, which was 40% of the main-thread
 * time of a paragraph split on a 324-page report (weight ~17k) and nothing
 * measurable on an 81-page one (~4k). Review › Spelling turns it back on.
 * Compared against docTextWeight: the cost follows text, not cell count, so
 * a few pages of table must not turn spelling off.
 */
export const LITE_DOC_WEIGHT = 4_000

export type OpenTier = 'normal' | 'lite' | 'readOnly' | 'refuse'

export function shouldVirtualizeDocument(weight: number): boolean {
  return weight >= VIRTUALIZE_DOC_WEIGHT
}

export interface VirtualizableBlock {
  el?: HTMLElement
  top: number
  height: number
  /** Floated or anchor-shifted blocks stay eagerly rendered so wrap geometry remains exact */
  floated?: boolean
  floatTable?: boolean
  anchorShifted?: boolean
}

export interface VirtualizationWindow {
  /** Top of the active viewport / page window in gapless flow px */
  startY: number
  /** Bottom of the active viewport / page window in gapless flow px */
  endY: number
  /** Overscan buffer (px) above and below the active window kept visible (default 1200 px) */
  overscanPx?: number
  /** Minimum height (px) written into contain-intrinsic-size (default 16 px) */
  minHeightPx?: number
  /** When true, clears virtualization styles from every block (e.g. print / PDF export) */
  disabled?: boolean
}

export interface VirtualizationStats {
  total: number
  virtualized: number
  visible: number
  skipped: number
}

const DEFAULT_OVERSCAN_PX = 1_200
const DEFAULT_MIN_INTRINSIC_HEIGHT_PX = 16

function clearElementVirtualization(el: HTMLElement): void {
  if (el.style.getPropertyValue('content-visibility')) {
    el.style.removeProperty('content-visibility')
  }
  if (el.style.getPropertyValue('contain-intrinsic-size')) {
    el.style.removeProperty('contain-intrinsic-size')
  }
  if (el.dataset.virtualized !== undefined) {
    delete el.dataset.virtualized
  }
}

/**
 * Virtualize off-screen document blocks outside the active page window using
 * CSS `content-visibility: auto` paired with `contain-intrinsic-size: auto <h>px`
 * so scroll height and pagination coordinates stay exact while skipping
 * off-viewport layout/paint cost. Floated blocks, anchor-shifted blocks and
 * pagination chrome elements are never virtualized.
 */
export function applyContentVisibilityVirtualization(
  blocks: readonly VirtualizableBlock[],
  window: VirtualizationWindow,
): VirtualizationStats {
  const overscan = Math.max(0, window.overscanPx ?? DEFAULT_OVERSCAN_PX)
  const minHeight = Math.max(1, Math.round(window.minHeightPx ?? DEFAULT_MIN_INTRINSIC_HEIGHT_PX))
  const activeStart = window.startY - overscan
  const activeEnd = window.endY + overscan
  const stats: VirtualizationStats = {
    total: blocks.length,
    virtualized: 0,
    visible: 0,
    skipped: 0,
  }

  for (const block of blocks) {
    const el = block.el
    if (!el) {
      stats.skipped++
      continue
    }
    const ineligible =
      window.disabled ||
      block.floated ||
      block.floatTable ||
      block.anchorShifted ||
      el.classList.contains('page-gap') ||
      el.classList.contains('page-float-host')
    if (ineligible) {
      clearElementVirtualization(el)
      stats.skipped++
      continue
    }

    const blockBottom = block.top + Math.max(0, block.height)
    const inActiveWindow = blockBottom >= activeStart && block.top <= activeEnd
    if (inActiveWindow) {
      clearElementVirtualization(el)
      stats.visible++
    } else {
      const intrinsicHeight = Math.max(minHeight, Math.round(block.height))
      const intrinsicValue = `auto ${intrinsicHeight}px`
      if (el.style.getPropertyValue('content-visibility') !== 'auto') {
        el.style.setProperty('content-visibility', 'auto')
      }
      if (el.style.getPropertyValue('contain-intrinsic-size') !== intrinsicValue) {
        el.style.setProperty('contain-intrinsic-size', intrinsicValue)
      }
      if (el.dataset.virtualized !== '1') {
        el.dataset.virtualized = '1'
      }
      stats.virtualized++
    }
  }

  return stats
}

/** Remove all virtualization styles applied by `applyContentVisibilityVirtualization`. */
export function clearContentVisibilityVirtualization(
  blocks: readonly VirtualizableBlock[],
): VirtualizationStats {
  return applyContentVisibilityVirtualization(blocks, { startY: 0, endY: 0, disabled: true })
}

export function openTierFor(weight: number, textWeight = weight): OpenTier {
  if (weight > HUGE_DOC_REFUSE_WEIGHT) return 'refuse'
  if (weight > LARGE_DOC_READ_ONLY_WEIGHT) return 'readOnly'
  if (textWeight > LITE_DOC_WEIGHT) return 'lite'
  return 'normal'
}

export function docTextWeight(blocks: Block[]): number {
  return blocks.length + Math.round(docTextLength(blocks) / CHARS_PER_BLOCK)
}

export function docWeight(blocks: Block[]): number {
  return docTextWeight(blocks) + docTableCells(blocks) * CELL_BLOCKS
}

/** table cells of the body, nested tables included */
export function docTableCells(blocks: Block[]): number {
  let n = 0
  for (const b of blocks) if (b.table) n += tableCells(b.table)
  return n
}

/** paragraphs of the body as a reader counts them: top-level ones and those in
 *  table cells (nested tables included), not one per table */
export function docParagraphCount(blocks: Block[]): number {
  let n = 0
  for (const b of blocks) n += b.table ? tableParagraphs(b.table) : 1
  return n
}

/** characters of body text: paragraph runs and table cell text (nested tables included) */
export function docTextLength(blocks: Block[]): number {
  let n = 0
  for (const b of blocks) {
    if (b.runs) for (const r of b.runs) n += r.text.length
    if (b.table) n += tableTextLength(b.table)
  }
  return n
}

function tableCells(table: TableModel): number {
  let n = 0
  for (const row of table.rows) {
    for (const cell of row) {
      n++
      for (const nested of cell.nestedTables ?? []) n += tableCells(nested)
    }
  }
  return n
}

function tableParagraphs(table: TableModel): number {
  let n = 0
  for (const row of table.rows) {
    for (const cell of row) {
      n += Math.max(1, cell.paras.length)
      for (const nested of cell.nestedTables ?? []) n += tableParagraphs(nested)
    }
  }
  return n
}

function tableTextLength(table: TableModel): number {
  let n = 0
  for (const row of table.rows) {
    for (const cell of row) {
      for (const p of cell.paras) n += p.length
      for (const nested of cell.nestedTables ?? []) n += tableTextLength(nested)
    }
  }
  return n
}
