/**
 * @vitest-environment jsdom
 *
 * Wave 3B Slides wiring verification tests:
 * - P2-07a: MasterView structural management IPCs (insert/duplicate/rename/delete layout,
 *           insert placeholder, edit master text style)
 * - P2-07b: Custom 12-slot theme colors (applyCustomThemeColors) & ThemeFontsDialog + Ribbon trigger
 * - P2-07c: AnimationItem extended fields, set-animation-options & reorder-animation IPC, AnimationPane wiring
 * - P2-07d: Freeform Shape & Scribble gallery buttons and FreeformDrawOverlay commit
 * - P2-02:  IconsDialog + RibbonInsertTab Icons button, 5 built-in slide templates in
 *           slides:list-templates / slides:open-template, MS Office `~$` lockfile wiring
 * - P2-08:  InkOverlay palmRejection={true} wiring
 */
import { readFileSync, mkdtempSync, writeFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'

vi.mock('react-konva', () => {
  const stub = () => null
  return {
    Stage: stub,
    Layer: stub,
    Rect: stub,
    Group: stub,
    Transformer: stub,
    Line: stub,
    Arrow: stub,
    Text: stub,
    Ellipse: stub,
    Image: stub,
    Path: stub,
    Circle: stub,
    Arc: stub,
  }
})

import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { flushSync } from 'react-dom'
import { acquireOfficeLock, readOfficeLock, releaseOfficeLock } from '@mifolio/electron-utils'
import {
  captureSelectionSnapshot,
  FreeformDrawOverlay,
  isSameSelectionSnapshot,
  shouldIgnoreMiniToolbarKeyup,
} from '../src/renderer/App'
import { InsertShapeGallery, RibbonInsertTab } from '../src/renderer/components/RibbonInsertTab'
import { FREEFORM_SCRIBBLE_KIND, FREEFORM_SHAPE_KIND } from '../src/renderer/draw-shape'
import type { RibbonTabCtx } from '../src/renderer/components/ribbon-shared'

const slidesMainSrc = readFileSync(join(import.meta.dirname, '../src/main/slides-main.ts'), 'utf8')
const preloadSrc = readFileSync(join(import.meta.dirname, '../src/preload/index.ts'), 'utf8')
const ipcSrc = readFileSync(join(import.meta.dirname, '../src/shared/ipc.ts'), 'utf8')
const appSrc = readFileSync(join(import.meta.dirname, '../src/renderer/App.tsx'), 'utf8')
const ribbonSrc = readFileSync(
  join(import.meta.dirname, '../src/renderer/components/Ribbon.tsx'),
  'utf8',
)

let mounted: { root: Root; container: HTMLElement } | null = null

afterEach(() => {
  if (mounted) {
    flushSync(() => mounted!.root.unmount())
    mounted.container.remove()
    mounted = null
  }
  vi.restoreAllMocks()
})

function mountEl(el: React.ReactElement): HTMLElement {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  mounted = { root, container }
  flushSync(() => root.render(el))
  return container
}

describe('P2-07a: MasterView structural management IPC wiring', () => {
  it('registers all 6 master structural handlers in slides-main.ts and exposes them in preload & ipc', () => {
    const channels = [
      ['slides:master-insert-layout', 'insertSlideLayout', 'masterInsertLayout'],
      ['slides:master-duplicate-layout', 'duplicateSlideLayout', 'masterDuplicateLayout'],
      ['slides:master-rename-layout', 'renameSlideLayout', 'masterRenameLayout'],
      ['slides:master-delete-layout', 'deleteSlideLayout', 'masterDeleteLayout'],
      ['slides:master-insert-placeholder', 'insertLayoutPlaceholder', 'masterInsertPlaceholder'],
      ['slides:master-edit-text-style', 'editMasterTextStyle', 'masterEditTextStyle'],
    ] as const

    for (const [channel, engineFn, apiMethod] of channels) {
      expect(slidesMainSrc).toContain(`'${channel}'`)
      expect(slidesMainSrc).toContain(engineFn)
      expect(preloadSrc).toContain(`'${channel}'`)
      expect(preloadSrc).toContain(`${apiMethod}:`)
      expect(ipcSrc).toContain(`${apiMethod}:`)
    }
  })

  it('passes all 6 structural management callbacks into <MasterView> in App.tsx', () => {
    for (const prop of [
      'onInsertLayout=',
      'onDuplicateLayout=',
      'onRenameLayout=',
      'onDeleteLayout=',
      'onInsertPlaceholder=',
      'onEditMasterTextStyle=',
    ]) {
      expect(appSrc).toContain(prop)
    }
  })
})

describe('P2-07b: Custom 12-slot Theme Colors & ThemeFontsDialog wiring', () => {
  it('wires applyCustomThemeColors, slides:get-theme-fonts, and slides:apply-theme-fonts across IPC layers', () => {
    expect(slidesMainSrc).toContain('applyCustomThemeColors')
    expect(slidesMainSrc).toContain("'slides:get-theme-fonts'")
    expect(slidesMainSrc).toContain('readThemeFonts')
    expect(slidesMainSrc).toContain("'slides:apply-theme-fonts'")
    expect(slidesMainSrc).toContain('applyThemeFonts')

    expect(preloadSrc).toContain(
      "getThemeFonts: () => ipcRenderer.invoke('slides:get-theme-fonts')",
    )
    expect(preloadSrc).toContain("ipcRenderer.invoke('slides:apply-theme-fonts', op)")
    expect(ipcSrc).toContain('getThemeFonts:')
    expect(ipcSrc).toContain('applyThemeFonts:')
  })

  it('mounts <ThemeFontsDialog> in App.tsx and renders Theme Fonts… trigger in Ribbon Design tab', () => {
    expect(appSrc).toContain('<ThemeFontsDialog')
    expect(appSrc).toContain('onOpenThemeFonts=')
    expect(appSrc).toContain('onOpenThemeColors=')
    expect(ribbonSrc).toContain('data-testid="ribbon-theme-colors-btn"')
    expect(ribbonSrc).toContain('data-testid="ribbon-theme-fonts-btn"')
    expect(ribbonSrc).toContain('Theme Fonts…')
  })
})

describe('P2-07c: Animation Effect Options & Visual Timeline Drag wiring', () => {
  it('extends AnimationItem in ipc.ts & slides-main.ts with all 9 SlideAnimation option fields', () => {
    const fields = [
      'repeatCount',
      'rewind',
      'smoothStartSec',
      'smoothEndSec',
      'autoReverse',
      'afterAnimation',
      'soundName',
      'textAnimateBy',
      'textAnimateDelayPct',
    ] as const
    for (const field of fields) {
      expect(ipcSrc).toContain(`${field}?:`)
      expect(slidesMainSrc).toContain(field)
    }
  })

  it('registers slides:set-animation-options and slides:reorder-animation and wires AnimationPane props', () => {
    expect(slidesMainSrc).toContain("'slides:set-animation-options'")
    expect(slidesMainSrc).toContain("'slides:reorder-animation'")
    expect(preloadSrc).toContain("'slides:set-animation-options'")
    expect(preloadSrc).toContain("'slides:reorder-animation'")
    expect(ipcSrc).toContain('setAnimationOptions:')
    expect(ipcSrc).toContain('reorderAnimation:')

    expect(appSrc).toContain('onReorder=')
    expect(appSrc).toContain('onTimingChange=')
    expect(appSrc).toContain('onEffectOptions=')
  })
})

describe('P2-07d: Freeform Shape & Scribble wiring', () => {
  it('offers Freeform: Shape and Freeform: Scribble inside InsertShapeGallery', () => {
    const onPick = vi.fn()
    const el = mountEl(createElement(InsertShapeGallery, { onPick }))

    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="shape-freeform-shape"]')!.click()
    })
    expect(onPick).toHaveBeenCalledWith(FREEFORM_SHAPE_KIND)

    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="shape-freeform-scribble"]')!.click()
    })
    expect(onPick).toHaveBeenCalledWith(FREEFORM_SCRIBBLE_KIND)
  })

  it('commits a smoothed <a:custGeom> shape from FreeformDrawOverlay scribble pointer events', () => {
    const onCommit = vi.fn()
    const el = mountEl(
      createElement(FreeformDrawOverlay, {
        widthPx: 960,
        heightPx: 540,
        mode: 'scribble',
        onCommit,
        onCancel: vi.fn(),
      }),
    )
    const overlay = el.querySelector<HTMLElement>('[data-testid="freeform-draw-overlay"]')!
    overlay.getBoundingClientRect = () => ({
      left: 0,
      top: 0,
      width: 960,
      height: 540,
      right: 960,
      bottom: 540,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    })

    const mkPtr = (type: string, x: number, y: number) => {
      const ev = new Event(type, { bubbles: true })
      Object.assign(ev, { button: 0, clientX: x, clientY: y })
      return ev
    }
    flushSync(() => {
      overlay.dispatchEvent(mkPtr('pointerdown', 40, 40))
      overlay.dispatchEvent(mkPtr('pointermove', 120, 60))
      overlay.dispatchEvent(mkPtr('pointermove', 200, 140))
      overlay.dispatchEvent(mkPtr('pointerup', 200, 140))
    })

    expect(onCommit).toHaveBeenCalledTimes(1)
    const res = onCommit.mock.calls[0]![0]
    expect(res.custGeomXml).toContain('<a:custGeom>')
    expect(res.box.w).toBeGreaterThan(100)
  })
})

describe('P2-02 & P2-08: IconsDialog, Built-in Templates, ~$ Lockfile, and Ink Palm Rejection', () => {
  it('opens IconsDialog via RibbonInsertTab Icons button and mounts IconsDialog in App.tsx', () => {
    const onOpenIconsDialog = vi.fn()
    const rb = {
      closePanels: vi.fn(),
      editing: false,
      hasDoc: true,
      hasSelection: false,
      layouts: null,
      layoutSize: null,
      onAddSlide: vi.fn(),
      onAddSlideWithLayout: vi.fn(),
      onPickShape: vi.fn(),
      onInsertChart: vi.fn(),
      onInsertField: vi.fn(),
      onInsertIcon: vi.fn(),
      onInsertImage: vi.fn(),
      onInsertMedia: vi.fn(),
      onInsertModel3d: vi.fn(),
      onInsertSmartArt: vi.fn(),
      onInsertTable: vi.fn(),
      onInsertWordArt: vi.fn(),
      onOpenZoom: vi.fn(),
      hasSections: false,
      onNewComment: vi.fn(),
      onOpenEquation: vi.fn(),
      onInsertEquation: vi.fn(),
      onEquationPress: vi.fn(),
      onCommand: vi.fn(),
      onOpenHeaderFooter: vi.fn(),
      onOpenLink: vi.fn(),
      onToggleScreenRecord: vi.fn(),
      recording: false,
      dropBig: () => null,
      iconColor: '#000000',
      layoutOpen: false,
      setIconColor: vi.fn(),
      setInsertDrop: vi.fn(),
      setLayoutOpen: vi.fn(),
      setTableDialogOpen: vi.fn(),
      setTableHover: vi.fn(),
      setTableOpen: vi.fn(),
      t: (k: string) => k,
      tableDialogOpen: false,
      tableHover: null,
      tableOpen: false,
    } as unknown as RibbonTabCtx

    const el = mountEl(createElement(RibbonInsertTab, { rb, onOpenIconsDialog }))
    const btn = el.querySelector<HTMLButtonElement>('[data-testid="ribbon-insert-icons-btn"]')!
    expect(btn).toBeTruthy()
    flushSync(() => btn.click())
    expect(onOpenIconsDialog).toHaveBeenCalledTimes(1)

    expect(appSrc).toContain('<IconsDialog')
    expect(appSrc).toContain('onOpenIconsDialog=')
  })

  it('merges builtin-templates into slides:list-templates and slides:open-template', () => {
    expect(slidesMainSrc).toContain('listBuiltinSlideTemplates')
    expect(slidesMainSrc).toContain('createBuiltinTemplatePptx')
    expect(slidesMainSrc).toContain("'slides:list-templates'")
    expect(slidesMainSrc).toContain("'slides:open-template'")
    expect(preloadSrc).toContain('openTemplate: (templateId: string, fitWidthPx: number)')
    expect(preloadSrc).toContain("'slides:open-template'")
    expect(ipcSrc).toContain('openTemplate:')
  })

  it('checks external MS Office ~$ lockfiles passively without creating Mifolio lockfiles and passes palmRejection={true} to InkOverlay', () => {
    expect(slidesMainSrc).toContain('readOfficeLock')
    expect(slidesMainSrc).not.toContain('acquireOfficeLock(')
    expect(slidesMainSrc).toContain('releaseOfficeLock')
    expect(slidesMainSrc).toContain('acquireSessionOfficeLock')
    expect(slidesMainSrc).toContain('releaseSessionOfficeLock')
    expect(appSrc).toContain('palmRejection={true}')

    // Real filesystem sanity check of the ~$ lockfile lifecycle on a .pptx deck path
    const dir = mkdtempSync(join(tmpdir(), 'slides-lock-'))
    try {
      const deckPath = join(dir, 'quarterly-deck.pptx')
      writeFileSync(deckPath, 'placeholder')
      expect(readOfficeLock(deckPath)).toBeNull()
      const acq = acquireOfficeLock(deckPath, 'Test Presenter')
      expect(acq.acquired).toBe(true)
      const info = readOfficeLock(deckPath)
      expect(info?.owner).toBe('Test Presenter')
      expect(info?.source).toBe('mifolio')
      expect(releaseOfficeLock(deckPath, { pid: process.pid })).toBe(true)
      expect(readOfficeLock(deckPath)).toBeNull()
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('ignores Escape/modifier keyups and tracks dismissed selection so MiniToolbar does not reopen on Escape', () => {
    expect(shouldIgnoreMiniToolbarKeyup('Escape')).toBe(true)
    expect(shouldIgnoreMiniToolbarKeyup('Shift')).toBe(true)
    expect(shouldIgnoreMiniToolbarKeyup('Control')).toBe(true)
    expect(shouldIgnoreMiniToolbarKeyup('Alt')).toBe(true)
    expect(shouldIgnoreMiniToolbarKeyup('Meta')).toBe(true)
    expect(shouldIgnoreMiniToolbarKeyup('ArrowRight')).toBe(false)

    const host = document.createElement('div')
    host.textContent = 'Selected heading'
    document.body.appendChild(host)
    const textNode = host.firstChild!
    const sel = window.getSelection()!

    const r1 = document.createRange()
    r1.setStart(textNode, 0)
    r1.setEnd(textNode, 8)
    sel.removeAllRanges()
    sel.addRange(r1)
    const snap1 = captureSelectionSnapshot(sel)
    expect(snap1?.text).toBe('Selected')
    expect(isSameSelectionSnapshot(snap1, captureSelectionSnapshot(sel))).toBe(true)

    const r2 = document.createRange()
    r2.setStart(textNode, 9)
    r2.setEnd(textNode, 16)
    sel.removeAllRanges()
    sel.addRange(r2)
    const snap2 = captureSelectionSnapshot(sel)
    expect(snap2?.text).toBe('heading')
    expect(isSameSelectionSnapshot(snap1, snap2)).toBe(false)

    sel.removeAllRanges()
    expect(captureSelectionSnapshot(sel)).toBeNull()
    host.remove()

    expect(appSrc).toContain('shouldIgnoreMiniToolbarKeyup')
    expect(appSrc).toContain('onDismiss={handleMiniToolbarDismiss}')
  })
})
