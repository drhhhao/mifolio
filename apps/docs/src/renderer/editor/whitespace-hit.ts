/**
 * Word's Hide / Show White Space hit targets in Print Layout view:
 * hovering the gray gap between pages (or the very top/bottom edge of the
 * first/last page) shows the collapse/expand cursor and tooltip; double-clicking
 * toggles top/bottom margins and headers/footers without changing pagination.
 *
 * Mid-paragraph page gaps carry pointer-events: none for ProseMirror selection
 * stability, so targets are resolved from PageCut geometry (like hf-margin-hit).
 */
import { pagePaperEdges, type PageCut } from '../pagination-cuts'

/** hit-target overhang outside the first/last paper edge (flow px at zoom 1) */
export const WS_EDGE_OUTER_PX = 8
/** inner rim of the page-1 top margin that toggles white space before opening header edit */
export const WS_TOP_EDGE_INNER_PX = 8
/** inner rim of the last page's bottom margin that toggles white space */
export const WS_BOTTOM_EDGE_INNER_PX = 6
/** inner rim when white space is already collapsed (hugs the edge without taking body text) */
export const WS_COLLAPSED_EDGE_INNER_PX = 4
/** vertical forgiveness around a collapsed inter-page seam (flow px at zoom 1) */
export const WS_COLLAPSED_PAD_PX = 2

export interface WhitespaceBand {
  /** top of the interactive zone in flow px from the editor box top (zoom 1) */
  top: number
  /** bottom of the interactive zone in flow px from the editor box top (zoom 1) */
  bottom: number
  /** page index opened by this gap (0 for top edge of page 1, last page for bottom edge) */
  page: number
  edge: 'top' | 'gap' | 'bottom'
}

/**
 * Interactive zones that toggle Hide / Show White Space on double-click.
 * When white space is shown: the top rim of page 1, every gray inter-page band
 * (prevBottom..top), and the bottom rim of the last page.
 * When white space is hidden: the top edge of page 1, every collapsed seam
 * (padded slightly for easy targeting), and the bottom edge of the last page.
 */
export function whitespaceToggleBands(
  cuts: readonly PageCut[],
  firstMarginTop: number,
  flowHeight: number,
  hidden: boolean,
): WhitespaceBand[] {
  if (cuts.length === 0) return []
  const bands: WhitespaceBand[] = []
  const topInner = hidden
    ? WS_COLLAPSED_EDGE_INNER_PX
    : Math.min(WS_TOP_EDGE_INNER_PX, Math.max(WS_COLLAPSED_EDGE_INNER_PX, firstMarginTop))
  bands.push({
    top: -WS_EDGE_OUTER_PX,
    bottom: topInner,
    page: 0,
    edge: 'top',
  })
  const pad = hidden ? WS_COLLAPSED_PAD_PX : 0
  for (const e of pagePaperEdges(cuts, firstMarginTop)) {
    if (e.gap.kind === 'cut' || e.gap.floatGap) continue
    if (!(e.top > e.prevBottom)) continue
    bands.push({
      top: e.prevBottom - pad,
      bottom: e.top + pad,
      page: e.page,
      edge: 'gap',
    })
  }
  const bottomInner = hidden ? WS_COLLAPSED_EDGE_INNER_PX : WS_BOTTOM_EDGE_INNER_PX
  if (flowHeight > bottomInner) {
    bands.push({
      top: flowHeight - bottomInner,
      bottom: flowHeight + WS_EDGE_OUTER_PX,
      page: cuts.length - 1,
      edge: 'bottom',
    })
  }
  return bands
}

/** the white-space toggle band holding flow Y `y`, if any */
export function whitespaceBandAt(
  bands: readonly WhitespaceBand[],
  y: number,
): WhitespaceBand | null {
  for (const b of bands) {
    if (y >= b.top && y <= b.bottom) return b
  }
  return null
}
