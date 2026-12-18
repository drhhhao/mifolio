// Office progressive zoom stepping: menu/keyboard shortcuts, Ctrl+wheel notches,
// and status-bar +/- buttons all move in clean 10 percentage point steps within 10-400%.

import { clampZoom as clampZoomTo, officeZoomStep } from '@genoffice/ui'

export const ZOOM_MIN = 0.1
export const ZOOM_MAX = 4

export function clampZoom(z: number): number {
  return clampZoomTo(z, ZOOM_MIN, ZOOM_MAX)
}

export function nextPreset(z: number): number {
  return officeZoomStep(z, 1, ZOOM_MIN, ZOOM_MAX)
}

export function prevPreset(z: number): number {
  return officeZoomStep(z, -1, ZOOM_MIN, ZOOM_MAX)
}

export function notchStep(z: number, dir: 1 | -1): number {
  return officeZoomStep(z, dir, ZOOM_MIN, ZOOM_MAX)
}
