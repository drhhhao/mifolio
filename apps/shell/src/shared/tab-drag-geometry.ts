/**
 * Pure geometry shared by the tab strip renderer (tear-off gesture, dock
 * insertion indicator) and the main process (native window-drag docking).
 * No Electron or DOM imports so both sides — and unit tests — can use it.
 */

/** rendered height of the shell's tab strip (apps/shell/src/renderer/src/tabbar.css) */
export const TAB_STRIP_HEIGHT = 40

/**
 * The strip's rendered height at an interface scale.
 *
 * The main process positions every editor view at `y = tabStripHeight()` so it
 * starts below the strip. When the strip is scaled but that number is not, a
 * 150% strip paints 20px down into the document — the exact clipping mifolio#1913
 * asks to avoid, and invisible until someone looks at the seam.
 */
export function tabStripHeight(scale = 1): number {
  return Math.round(TAB_STRIP_HEIGHT * scale)
}

/**
 * How far (px) the pointer must leave the strip's vertical band before a
 * drag-to-reorder becomes a tear-off. Chrome uses a similar dead zone so a
 * wobbly horizontal drag never accidentally detaches.
 */
export const TEAR_OFF_SLACK = 28

/**
 * Vertical tolerance (px) around the strip when a detached window is dragged
 * back over it: the cursor sits in the dragged window's title bar, so a few
 * pixels of forgiveness keep the target easy to hit.
 */
export const DOCK_BAND_SLACK = 8

/** Hover dwell (ms) over the strip before a natively dragged window docks. */
export const DOCK_DWELL_MS = 180

/**
 * The approach zone around the strip (px beyond it: above, below, either
 * side): a window dragged in here gets the "almost there" feedback before
 * the strip itself says "release to dock". Deeper below the strip than above
 * it — a window comes back down from the screen top less often than up from
 * the document.
 */
export const DOCK_NEAR_ABOVE = 24
export const DOCK_NEAR_BELOW = 48
export const DOCK_NEAR_SIDE = 24

/** Where a dragged window's pointer is relative to the strip. */
export type DockZone = 'near' | 'on'

/**
 * Which dock zone the point (x, y) is in, given the strip's band `[top,
 * bottom]` across `[left, right]`: on the strip (within `slack` vertically),
 * in the approach zone around it, or neither (null).
 */
export function dockZoneAt(
  x: number,
  y: number,
  strip: { left: number; right: number; top: number; bottom: number },
  slack: number = DOCK_BAND_SLACK,
): DockZone | null {
  if (x < strip.left - DOCK_NEAR_SIDE || x >= strip.right + DOCK_NEAR_SIDE) return null
  if (x >= strip.left && x < strip.right && y >= strip.top - slack && y < strip.bottom + slack)
    return 'on'
  if (y >= strip.top - DOCK_NEAR_ABOVE && y < strip.bottom + DOCK_NEAR_BELOW) return 'near'
  return null
}

export interface Rect {
  x: number
  y: number
  width: number
  height: number
}

/**
 * A client rect the OS has actually settled on: finite coordinates, positive
 * size. A minimized or mid-restore window can report a degenerate content
 * rect; applying one would blank the views it is meant to fit.
 */
export function isSettledRect(rect: Rect): boolean {
  return (
    Number.isFinite(rect.x) &&
    Number.isFinite(rect.y) &&
    Number.isFinite(rect.width) &&
    Number.isFinite(rect.height) &&
    rect.width > 0 &&
    rect.height > 0
  )
}

/** true when `y` is more than `slack` px outside the [top, bottom] band */
export function isBeyondBand(y: number, top: number, bottom: number, slack: number): boolean {
  return y < top - slack || y > bottom + slack
}

export function pointInRect(x: number, y: number, rect: Rect): boolean {
  return x >= rect.x && x < rect.x + rect.width && y >= rect.y && y < rect.y + rect.height
}

/**
 * The screen rectangle a detached window's cursor must hover to dock into
 * the shell: the tab strip at the top of the shell window's content area,
 * grown by `slack` above and below.
 */
export function dockBand(
  shellContentBounds: Rect,
  slack: number = DOCK_BAND_SLACK,
  scale = 1,
): Rect {
  return {
    x: shellContentBounds.x,
    y: shellContentBounds.y - slack,
    width: shellContentBounds.width,
    height: tabStripHeight(scale) + 2 * slack,
  }
}

export interface TabRect {
  left: number
  width: number
}

/**
 * Insertion slot for a tab dropped at horizontal position `x`, given the
 * strip's current tab rectangles in order. Slot 0 is Home (pinned), so the
 * result is clamped to [1, rects.length]: `x` left of a tab's midpoint means
 * "before it", past every midpoint means "append".
 */
export function insertionIndexForX(rects: readonly TabRect[], x: number): number {
  for (let i = 1; i < rects.length; i++) {
    if (x < rects[i].left + rects[i].width / 2) return i
  }
  return Math.max(1, rects.length)
}
