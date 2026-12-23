import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'

import { describe, expect, it, vi } from 'vitest'

// The module reaches for `webContents` to zoom live renderers; fakes stand in.
const live = vi.hoisted(() => ({ contents: [] as unknown[] }))
vi.mock('electron', () => ({ webContents: { getAllWebContents: () => live.contents } }))

const {
  UI_SCALE_DEFAULT,
  UI_SCALE_MAX,
  UI_SCALE_MIN,
  UI_SCALE_STEPS,
  activeUiScale,
  applyUiScaleToAll,
  changeUiScale,
  clampUiScale,
  computeScaledContentBounds,
  isUiSurfaceUrl,
  readUiScale,
  scaledTabStripHeight,
  stepUiScale,
} = await import('../src/main/ui-scale')

/**
 * The interface scale (mifolio#1913): the user's "make the UI bigger" preference, and
 * the arithmetic behind the View menu.
 *
 * The setting lives in a plain JSON file a user can hand-edit, so reading it
 * has to survive anything that ends up in there — that is most of these tests.
 */

function settingsFile(contents: unknown): string {
  const dir = mkdtempSync(join(tmpdir(), 'ui-scale-'))
  const path = join(dir, 'app-settings.json')
  writeFileSync(path, typeof contents === 'string' ? contents : JSON.stringify(contents))
  return path
}

describe('isUiSurfaceUrl', () => {
  const shellPage = (name: string) => pathToFileURL(join(__dirname, '../src/renderer', name)).href

  it('takes editor renderers, the dev server and the shell pages', () => {
    expect(isUiSurfaceUrl('mifolio-app://docs/index.html?mode=tab')).toBe(true)
    expect(isUiSurfaceUrl('http://localhost:5173/?mode=tab')).toBe(true)
    expect(isUiSurfaceUrl(shellPage('index.html'))).toBe(true)
    expect(isUiSurfaceUrl(`${shellPage('update.html')}?theme=dark`)).toBe(true)
  })

  it('leaves print and export pages unzoomed', () => {
    const printPage = pathToFileURL(join(tmpdir(), 'mifolio-print', 'doc.html')).href
    expect(isUiSurfaceUrl(printPage)).toBe(false)
    expect(isUiSurfaceUrl('data:text/html,<p>x</p>')).toBe(false)
    expect(isUiSurfaceUrl('https://example.com/')).toBe(false)
    expect(isUiSurfaceUrl('')).toBe(false)
  })
})

describe('applyUiScaleToAll', () => {
  const fake = (url: string) => ({
    isDestroyed: () => false,
    getURL: () => url,
    setZoomFactor: vi.fn(),
    executeJavaScript: vi.fn(() => Promise.resolve()),
  })

  it('zooms every UI surface by the same factor and nothing else', () => {
    const docs = fake('mifolio-app://docs/index.html')
    const sheets = fake('mifolio-app://sheets/index.html')
    const print = fake('data:text/html,x')
    live.contents = [docs, sheets, print]
    applyUiScaleToAll(1.25)
    expect(docs.setZoomFactor).toHaveBeenCalledWith(1.25)
    expect(sheets.setZoomFactor).toHaveBeenCalledWith(1.25)
    expect(print.setZoomFactor).not.toHaveBeenCalled()
    expect(activeUiScale()).toBe(1.25)
    applyUiScaleToAll(1)
    expect(docs.setZoomFactor).toHaveBeenLastCalledWith(1)
    live.contents = []
  })
})

describe('clampUiScale', () => {
  it('keeps a value inside the preset range', () => {
    expect(clampUiScale(1.25)).toBe(1.25)
    expect(clampUiScale(0.4)).toBe(UI_SCALE_MIN)
    expect(clampUiScale(8)).toBe(UI_SCALE_MAX)
  })

  it('supports HiDPI presets up to 200%', () => {
    expect(UI_SCALE_MAX).toBe(2)
    expect(UI_SCALE_STEPS).toEqual([0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2])
  })

  it('offers steps below 100% without making them the default', () => {
    expect(UI_SCALE_MIN).toBe(0.8)
    expect(UI_SCALE_DEFAULT).toBe(1)
  })
})

describe('stepUiScale', () => {
  it('walks up and down through the presets', () => {
    expect(stepUiScale(1, 1)).toBe(1.1)
    expect(stepUiScale(1.1, 1)).toBe(1.25)
    expect(stepUiScale(1.25, -1)).toBe(1.1)
  })

  it('zooms out below 100% one step at a time', () => {
    expect(stepUiScale(1, -1)).toBe(0.9)
    expect(stepUiScale(0.9, -1)).toBe(0.8)
    expect(stepUiScale(0.8, 1)).toBe(0.9)
    expect(stepUiScale(0.9, 1)).toBe(1)
  })

  it('walks up through 175% and 200% presets for 4K/HiDPI screens', () => {
    expect(stepUiScale(1.5, 1)).toBe(1.75)
    expect(stepUiScale(1.75, 1)).toBe(2)
    expect(stepUiScale(2, 1)).toBe(2)
    expect(stepUiScale(2, -1)).toBe(1.75)
    expect(stepUiScale(1.75, -1)).toBe(1.5)
  })

  it('stops at both ends instead of running off', () => {
    // Stepping past the last preset has to stay there, not wrap or clamp to a
    // value the menu never offers.
    expect(stepUiScale(UI_SCALE_MAX, 1)).toBe(UI_SCALE_MAX)
    expect(stepUiScale(UI_SCALE_MIN, -1)).toBe(UI_SCALE_MIN)
  })

  it('snaps to the nearest preset in the step direction when the stored value is not one', () => {
    // `readUiScale` clamps the range but does not snap to a preset, so a user
    // who typed `1.05` into the JSON really does get 1.05 here. Zooming in
    // lands on the first preset above it, zooming out on the first below.
    expect(stepUiScale(1.05, 1)).toBe(1.1)
    expect(stepUiScale(1.05, -1)).toBe(1)
    expect(stepUiScale(1.2, 1)).toBe(1.25)
    expect(stepUiScale(1.3, 1)).toBe(1.5)
    expect(stepUiScale(1.3, -1)).toBe(1.25)
  })
})

describe('readUiScale', () => {
  it('reads a stored value', () => {
    expect(readUiScale(settingsFile({ uiScale: 1.25 }))).toBe(1.25)
  })

  it('treats a workbook that never set it as no scaling', () => {
    expect(readUiScale(settingsFile({ onboardingSeen: true }))).toBe(1)
  })

  it('treats a missing settings file as no scaling', () => {
    expect(readUiScale(join(tmpdir(), 'mifolio-does-not-exist', 'app-settings.json'))).toBe(1)
  })

  const rejected: readonly (readonly [string, unknown])[] = [
    ['a string', { uiScale: '150' }],
    ['null', { uiScale: null }],
    ['NaN written as a bare token', '{ "uiScale": NaN }'],
    ['a corrupt file', '{ not json'],
    ['an array', [1, 2, 3]],
  ]
  for (const [what, contents] of rejected) {
    it(`falls back to 1 for ${what} rather than putting it in the layout`, () => {
      // Anything that reached `zoom` unvetted would be `zoom: NaN` or
      // `zoom: "150"`, and the chrome would collapse or vanish.
      expect(readUiScale(settingsFile(contents))).toBe(1)
    })
  }

  it('clamps a stored value outside the range instead of honouring it', () => {
    expect(readUiScale(settingsFile({ uiScale: 99 }))).toBe(UI_SCALE_MAX)
    expect(readUiScale(settingsFile({ uiScale: -3 }))).toBe(UI_SCALE_MIN)
  })

  it('reads a stored value below 100%', () => {
    expect(readUiScale(settingsFile({ uiScale: 0.8 }))).toBe(0.8)
  })
})

describe('changeUiScale', () => {
  it('resets to 100%, not to the smallest preset', () => {
    const path = settingsFile({ uiScale: 0.8 })
    expect(changeUiScale(path, 0)).toBe(1)
    expect(readUiScale(path)).toBe(1)
  })

  it('persists a step below 100%', () => {
    const path = settingsFile({})
    expect(changeUiScale(path, -1)).toBe(0.9)
    expect(changeUiScale(path, -1)).toBe(0.8)
    expect(changeUiScale(path, -1)).toBe(0.8)
    expect(readUiScale(path)).toBe(0.8)
  })
})

describe('scaledTabStripHeight & computeScaledContentBounds at 175%/200%', () => {
  it('computes tab strip heights at 175% and 200% and clamps out-of-range scales', () => {
    expect(scaledTabStripHeight(1.75)).toBe(70)
    expect(scaledTabStripHeight(2)).toBe(80)
    expect(scaledTabStripHeight(5)).toBe(80)
    expect(scaledTabStripHeight(0.1)).toBe(32)
  })

  it('computes non-clipping content bounds at 175% and 200% in both LTR and RTL', () => {
    // 4K/HiDPI window at 200% scale, LTR sidebar
    expect(
      computeScaledContentBounds({
        windowWidth: 1600,
        windowHeight: 1000,
        uiScale: 2,
        sidebarInsetPx: 608,
        topBannerPx: 72,
        sidebarSide: 'left',
      }),
    ).toEqual({
      x: 608,
      y: 152,
      width: 992,
      height: 848,
    })

    // Same window in RTL: sidebar docks on physical right, content starts at x = 0
    expect(
      computeScaledContentBounds({
        windowWidth: 1600,
        windowHeight: 1000,
        uiScale: 2,
        sidebarInsetPx: 608,
        topBannerPx: 72,
        sidebarSide: 'right',
      }),
    ).toEqual({
      x: 0,
      y: 152,
      width: 992,
      height: 848,
    })

    // Compact window at 200%: preserves at least 240px width and 120px height
    expect(
      computeScaledContentBounds({
        windowWidth: 800,
        windowHeight: 300,
        uiScale: 2,
        sidebarInsetPx: 700,
        topBannerPx: 72,
        sidebarSide: 'left',
      }),
    ).toEqual({
      x: 560,
      y: 152,
      width: 240,
      height: 148,
    })
  })
})
