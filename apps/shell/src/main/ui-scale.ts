/**
 * Interface scale (issue mifolio#1913) — the user's "make the UI bigger" preference.
 *
 * ## One mechanism: the page zoom factor of every UI surface
 *
 * The shell window, every editor view and the popup windows all take the scale
 * as their `webContents` zoom factor, which is what Windows display scaling
 * does, per app: ribbons, menus, side panes and dialogs grow together without
 * any stylesheet opting in. The earlier per-container CSS `zoom` reached only
 * the shell and parts of Sheets, so the other editors ignored the setting.
 *
 * Document pages grow with the interface; each editor's own zoom stays
 * independent. Print output does not change with the page zoom.
 *
 * Chromium shares the zoom level between pages of one host, and in development
 * every renderer is served from `localhost`, so all UI surfaces must carry the
 * same factor. Scaling only some of them cannot work.
 *
 * Main-process layout is in DIPs and multiplies by the scale. Code that takes
 * coordinates from a renderer (native menus, popups, screenshots) multiplies by
 * the zoom factor. `--ui-scale` is still written to `:root` for the opposite
 * case: room reserved for controls that stay fixed in native pixels.
 */
import { webContents } from 'electron'
import { isAbsolute, join, relative } from 'node:path'
import { fileURLToPath } from 'node:url'

import { RENDERER_SCHEME } from '@mifolio/electron-utils/renderer-scheme'

import { TAB_STRIP_HEIGHT, tabStripHeight } from '../shared/tab-drag-geometry'
import { UI_SCALE_STEPS } from '../shared/ui-scale'
import { readAppSettings, writeAppSetting } from './app-settings'

/** `app-settings.json` key; absent or 1 means "no scaling" */
export const UI_SCALE_KEY = 'uiScale'

export { UI_SCALE_STEPS }

export const UI_SCALE_MIN = UI_SCALE_STEPS[0]
export const UI_SCALE_MAX = UI_SCALE_STEPS[UI_SCALE_STEPS.length - 1]

/**
 * Minimum document content dimensions (px) preserved when calculating bounds at
 * high UI scales (175%/200%) so chrome never clips or collapses the editor view.
 */
export const MIN_CONTENT_WIDTH_PX = 240
export const MIN_CONTENT_HEIGHT_PX = 120

/**
 * Effective tab-strip / titleBarOverlay height for a UI scale, clamped to the
 * supported scale range so native caption buttons align cleanly at 175%/200%.
 */
export function scaledTabStripHeight(scale: number): number {
  const safe = Number.isFinite(scale) ? clampUiScale(scale) : UI_SCALE_DEFAULT
  return Math.max(Math.round(TAB_STRIP_HEIGHT * UI_SCALE_MIN), tabStripHeight(safe))
}

/**
 * Compute non-clipping editor content bounds given a window size, UI scale,
 * sidebar inset + docking side, and optional top banner height.
 */
export function computeScaledContentBounds(options: {
  windowWidth: number
  windowHeight: number
  uiScale: number
  sidebarInsetPx: number
  topBannerPx: number
  sidebarSide?: 'left' | 'right'
}): { x: number; y: number; width: number; height: number } {
  const {
    windowWidth,
    windowHeight,
    uiScale,
    sidebarInsetPx,
    topBannerPx,
    sidebarSide = 'left',
  } = options
  const strip = scaledTabStripHeight(uiScale)
  const safeBanner = Number.isFinite(topBannerPx) ? Math.max(0, Math.round(topBannerPx)) : 0
  // Keep top chrome from consuming the entire window height on compact viewports.
  const maxTop = Math.max(strip, windowHeight - MIN_CONTENT_HEIGHT_PX)
  const top = Math.min(strip + safeBanner, Math.max(0, maxTop))
  const safeSidebar = Number.isFinite(sidebarInsetPx) ? Math.max(0, Math.round(sidebarInsetPx)) : 0
  const clampedSidebar = Math.min(safeSidebar, Math.max(0, windowWidth - MIN_CONTENT_WIDTH_PX))
  const width = Math.max(0, windowWidth - clampedSidebar)
  const height = Math.max(0, windowHeight - top)
  return {
    x: sidebarSide === 'right' ? 0 : clampedSidebar,
    y: top,
    width,
    height,
  }
}

/**
 * "No scaling": what an unset or unreadable setting means, and what Reset
 * returns to. Its own constant now that the smallest preset sits below 100%.
 */
export const UI_SCALE_DEFAULT = 1

/**
 * The stored value, clamped into range.
 *
 * `app-settings.json` is a plain JSON file a user can edit, so the number is
 * treated as untrusted: anything unreadable, non-finite, or out of range falls
 * back to 1 rather than propagating a `zoom: 0` or `zoom: 1e9` into the layout.
 */
export function readUiScale(settingsPath: string): number {
  const stored: unknown = readAppSettings(settingsPath)[UI_SCALE_KEY]
  return typeof stored === 'number' && Number.isFinite(stored)
    ? clampUiScale(stored)
    : UI_SCALE_DEFAULT
}

export function clampUiScale(scale: number): number {
  return Math.min(UI_SCALE_MAX, Math.max(UI_SCALE_MIN, scale))
}

/** The next preset above / below `scale`, clamped at the ends. */
export function stepUiScale(scale: number, direction: 1 | -1): number {
  const next =
    direction === 1
      ? UI_SCALE_STEPS.find((step) => step > scale + 1e-9)
      : UI_SCALE_STEPS.filter((step) => step < scale - 1e-9).at(-1)
  return next ?? clampUiScale(scale)
}

/** The shell's own built pages: its window and popups. */
const SHELL_PAGES_DIR = join(__dirname, '../renderer')

const DEV_SERVER_URL = /^http:\/\/(localhost|127\.0\.0\.1):/

/**
 * Whether a page is interface the user looks at. Print and export windows load
 * temporary files, and zooming one could change what it renders.
 */
export function isUiSurfaceUrl(url: string): boolean {
  if (url.startsWith(`${RENDERER_SCHEME}://`) || DEV_SERVER_URL.test(url)) return true
  if (!url.startsWith('file:')) return false
  try {
    const inside = relative(SHELL_PAGES_DIR, fileURLToPath(url))
    return !inside.startsWith('..') && !isAbsolute(inside)
  } catch {
    return false
  }
}

let activeScale = 1

/** The scale the interface carries now; native popups size their windows by it. */
export function activeUiScale(): number {
  return activeScale
}

/**
 * Zoom one renderer and publish the factor on its `:root`.
 *
 * An inline style, not `insertCSS`: the shared token sheet already declares
 * `--ui-scale: 1` on `:root`, and a second author-level `:root` rule loses to
 * it on sheet order.
 */
export function applyUiScaleTo(contents: Electron.WebContents, scale: number): void {
  if (contents.isDestroyed() || !isUiSurfaceUrl(contents.getURL())) return
  const factor = clampUiScale(scale)
  contents.setZoomFactor(factor)
  void contents
    .executeJavaScript(`document.documentElement.style.setProperty('--ui-scale', '${factor}')`)
    .catch(() => {
      // A renderer torn down mid-call has nothing left to style.
    })
}

/** Push the scale to every live webContents — shell window, tab views, detached windows. */
export function applyUiScaleToAll(scale: number): void {
  activeScale = clampUiScale(scale)
  for (const contents of webContents.getAllWebContents()) applyUiScaleTo(contents, activeScale)
}

/**
 * Persist a new scale and apply it everywhere.
 *
 * Persist first, then apply: `writeAppSetting` rethrows when the file is
 * unwritable, and applying first would show a preference that silently reverts
 * on the next launch.
 *
 * Listeners run last because the scale changes more than pixels: the shell
 * positions every editor view below the tab strip, and that strip grows with the
 * scale, so the main process has to re-lay-out or the document stays underneath
 * a strip that has quietly grown over it.
 */
export function setUiScale(settingsPath: string, scale: number): number {
  const next = clampUiScale(scale)
  writeAppSetting(settingsPath, UI_SCALE_KEY, next)
  applyUiScaleToAll(next)
  for (const listener of changeListeners) listener(next)
  return next
}

const changeListeners = new Set<(scale: number) => void>()

/**
 * Register what has to happen when the scale changes — today that is the
 * shell's re-layout and its title-bar overlay.
 *
 * A listener registry rather than an import of the shell's window code: the
 * per-editor menu modules live in the editor apps and call `changeUiScale`, so
 * the scale cannot depend on anything in the shell's main entry point.
 */
export function onUiScaleChanged(listener: (scale: number) => void): void {
  changeListeners.add(listener)
}

/** `0` resets; `1` / `-1` step through the presets. */
export function changeUiScale(settingsPath: string, direction: 1 | -1 | 0): number {
  if (direction === 0) return setUiScale(settingsPath, UI_SCALE_DEFAULT)
  return setUiScale(settingsPath, stepUiScale(readUiScale(settingsPath), direction))
}
