import { gutterSide, type SectionSettings } from '@mifolio/docx-engine'

export type SideMargins = Pick<SectionSettings, 'marginLeft' | 'marginRight'>

/**
 * Side margins (twips) of the page whose displayed number is `pageNo`. With
 * w:mirrorMargins, w:left (the gutter already folded in by the parser) is the
 * inside margin and w:right the outside one: odd pages read them as left/right,
 * even pages swap them. Parity follows the displayed number like Word's
 * odd/even headers (w:pgNumType start and even/odd section starts included).
 */
export function pageMargins(
  set: SideMargins,
  pageNo: number,
  mirror: boolean,
): { left: number; right: number } {
  return mirror && pageNo % 2 === 0
    ? { left: set.marginRight, right: set.marginLeft }
    : { left: set.marginLeft, right: set.marginRight }
}

/** Horizontal shift (px) of a page's text column from the section's odd-page placement. */
export function mirrorShiftPx(set: SideMargins, pageNo: number, mirror: boolean): number {
  return ((pageMargins(set, pageNo, mirror).left - set.marginLeft) / 1440) * 96
}

/**
 * The page turned to `orientation`, as Word turns it: width and height swap and
 * the margins turn with the sheet (portrait to landscape the left margin
 * becomes the top one). The gutter stays on its own side.
 */
export function turnedPage(
  section: SectionSettings,
  orientation: SectionSettings['orientation'],
): SectionSettings {
  if (section.orientation === orientation) return section
  const side = gutterSide(section)
  const gutter = section.gutter ?? 0
  const on = (edge: 'top' | 'left' | 'right') => (side === edge ? gutter : 0)
  const top = section.marginTop - on('top')
  const left = section.marginLeft - on('left')
  const right = section.marginRight - on('right')
  const bottom = section.marginBottom
  const turned =
    orientation === 'landscape'
      ? { top: left, bottom: right, left: bottom, right: top }
      : { top: right, bottom: left, left: top, right: bottom }
  return {
    ...section,
    orientation,
    pageWidth: section.pageHeight,
    pageHeight: section.pageWidth,
    marginTop: turned.top + on('top'),
    marginBottom: turned.bottom,
    marginLeft: turned.left + on('left'),
    marginRight: turned.right + on('right'),
    marginTopFixed: undefined,
    marginBottomFixed: undefined,
  }
}
