import { clampZoom, officeZoomStepPct, type ZoomWheelIntent } from '@genoffice/ui'

export const DOCS_ZOOM_MIN = 10
export const DOCS_ZOOM_MAX = 500

export function clampDocsZoom(zoom: number): number {
  return clampZoom(zoom, DOCS_ZOOM_MIN, DOCS_ZOOM_MAX)
}

/** Word's Zoom In / Zoom Out buttons and shortcuts: progressive 10% boundaries. */
export function stepDocsZoom(zoom: number, dir: 1 | -1): number {
  return officeZoomStepPct(zoom, dir, DOCS_ZOOM_MIN, DOCS_ZOOM_MAX)
}

/** Word steps cleanly to the next 10% boundary per wheel notch; a pinch stays continuous. */
export function nextDocsZoom(
  zoom: number,
  intent: Exclude<ZoomWheelIntent, null>,
  deltaY: number,
): number {
  if (intent === 'pinch') return clampDocsZoom(zoom - deltaY * 0.6)
  const dir = intent === 'zoom-in' ? 1 : -1
  return officeZoomStepPct(zoom, dir, DOCS_ZOOM_MIN, DOCS_ZOOM_MAX)
}

export type ZoomFitMode = 'width' | 'text' | 'page' | 'multi'
