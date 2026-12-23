/**
 * Unit tests for P2-07 (MasterView structural controls, ThemeColorsDialog customizer,
 * ThemeFontsDialog, AnimationEffectOptionsDialog, AnimationPane drag-reorder & timeline,
 * draw-shape freeform/scribble RDP), P2-02 (builtin templates, IconsDialog), and
 * P2-08 (InkOverlay pen pressure & palm rejection).
 */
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
import { listSlideLayouts, openPptx, readThemeFonts, readThemeScheme } from '@mifolio/pptx-engine'
import type { RenderSlide } from '@mifolio/pptx-render'
import type { AnimationItem, MasterPartItem } from '../src/shared/ipc'
import { MasterView } from '../src/renderer/MasterView'
import { ThemeColorsDialog } from '../src/renderer/components/ThemeColorsDialog'
import { OFFICE_SCHEMES } from '../src/renderer/theme-variants'
import {
  OFFICE_THEME_FONT_PAIRS,
  ThemeFontsDialog,
} from '../src/renderer/components/ThemeFontsDialog'
import { AnimationEffectOptionsDialog } from '../src/renderer/components/AnimationEffectOptionsDialog'
import {
  AnimationPane,
  computeTimelineEdgeDrag,
  computeTimelineLayout,
  reorderAnimationList,
} from '../src/renderer/components/AnimationPane'
import {
  addFreeformDragCurve,
  addFreeformVertex,
  finalizeFreeformScribble,
  finishFreeformShape,
  FREEFORM_SCRIBBLE_KIND,
  FREEFORM_SHAPE_KIND,
  isFreeformDrawKind,
  shouldCloseFreeformAt,
  simplifyRdp,
  startFreeformShape,
} from '../src/renderer/draw-shape'
import {
  buildVariableWidthSegments,
  InkOverlay,
  normalizePointerPressure,
  PALM_REJECTION_WINDOW_MS,
  pressureStrokeWidth,
  shouldRejectPalmPointer,
} from '../src/renderer/InkOverlay'
import {
  BUILTIN_SLIDE_TEMPLATES,
  createBuiltinTemplatePptx,
  listBuiltinSlideTemplates,
} from '../src/main/builtin-templates'
import {
  buildSlideIconSvg,
  IconsDialog,
  searchSlideIcons,
  SLIDE_ICONS,
} from '../src/renderer/components/IconsDialog'

let mounted: { root: Root; container: HTMLElement } | null = null

afterEach(() => {
  mounted?.root.unmount()
  mounted?.container.remove()
  mounted = null
  vi.unstubAllGlobals()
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

function makeRenderSlide(): RenderSlide {
  return {
    widthPx: 960,
    heightPx: 540,
    scale: 1,
    background: { kind: 'solid', color: '#ffffff' },
    nodes: [],
  }
}

describe('P2-07a: MasterView structural management toolbar', () => {
  it('wires Insert/Duplicate/Rename/Delete Layout, Insert Placeholder, and Master Text Style callbacks', async () => {
    const slide = makeRenderSlide()
    const baseItems: MasterPartItem[] = [
      { partPath: 'ppt/slideMasters/slideMaster1.xml', kind: 'master', name: 'Master', slide },
      { partPath: 'ppt/slideLayouts/slideLayout1.xml', kind: 'layout', name: 'Title', slide },
    ]
    const afterInsert: MasterPartItem[] = [
      ...baseItems,
      {
        partPath: 'ppt/slideLayouts/slideLayout2.xml',
        kind: 'layout',
        name: 'Custom Layout',
        slide,
      },
    ]

    Object.defineProperty(window, 'slidesApi', {
      configurable: true,
      writable: true,
      value: {
        masterGuides: vi.fn(async () => []),
        inheritedGuides: vi.fn(async () => ({ master: [], layout: [] })),
        masterOpen: vi.fn(async () => slide),
      },
    })

    const onInsertLayout = vi.fn(async () => afterInsert)
    const onDuplicateLayout = vi.fn(async () => afterInsert)
    const onRenameLayout = vi.fn(async () => afterInsert)
    const onDeleteLayout = vi.fn(async () => baseItems)
    const onInsertPlaceholder = vi.fn(async () => slide)
    const onEditMasterTextStyle = vi.fn(async () => afterInsert)

    const el = mountEl(
      createElement(MasterView, {
        view: 'slide',
        slideRatio: 16 / 9,
        slidesPerPage: 6,
        onSlidesPerPage: vi.fn(),
        initialItems: baseItems,
        onClose: vi.fn(),
        showGuides: false,
        guideActions: { current: null },
        runCommand: vi.fn(),
        onInsertLayout,
        onDuplicateLayout,
        onRenameLayout,
        onDeleteLayout,
        onInsertPlaceholder,
        onEditMasterTextStyle,
      }),
    )

    // Initially on Master: layout-only actions disabled, Insert Layout enabled
    expect(
      el.querySelector<HTMLButtonElement>('[data-testid="master-duplicate-layout"]')!.disabled,
    ).toBe(true)
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="master-insert-layout"]')!.click()
    })
    await vi.waitFor(() =>
      expect(onInsertLayout).toHaveBeenCalledWith('ppt/slideMasters/slideMaster1.xml'),
    )

    // Now on the newly inserted layout (slideLayout2): layout actions enabled
    await vi.waitFor(() =>
      expect(
        el.querySelector<HTMLButtonElement>('[data-testid="master-duplicate-layout"]')!.disabled,
      ).toBe(false),
    )

    // Open Insert Placeholder menu and insert a Chart placeholder
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="master-insert-placeholder"]')!.click()
    })
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="master-ph-chart"]')!.click()
    })
    await vi.waitFor(() =>
      expect(onInsertPlaceholder).toHaveBeenCalledWith(
        'ppt/slideLayouts/slideLayout2.xml',
        'chart',
      ),
    )

    // Rename layout via inline popover
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="master-rename-layout"]')!.click()
    })
    const renameInput = el.querySelector<HTMLInputElement>('[data-testid="master-rename-input"]')!
    const nativeSetter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
    flushSync(() => {
      nativeSetter.call(renameInput, 'Agenda Grid')
      renameInput.dispatchEvent(new Event('input', { bubbles: true }))
    })
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="master-rename-apply"]')!.click()
    })
    await vi.waitFor(() =>
      expect(onRenameLayout).toHaveBeenCalledWith(
        'ppt/slideLayouts/slideLayout2.xml',
        'Agenda Grid',
      ),
    )

    // Edit Master Text Style
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="master-text-style"]')!.click()
    })
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="master-style-apply"]')!.click()
    })
    await vi.waitFor(() =>
      expect(onEditMasterTextStyle).toHaveBeenCalledWith(
        'ppt/slideMasters/slideMaster1.xml',
        'titleStyle',
        1,
        expect.objectContaining({ fontFamily: 'Calibri', fontSizePt: 32 }),
      ),
    )

    // Duplicate & Delete layout
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="master-duplicate-layout"]')!.click()
    })
    await vi.waitFor(() =>
      expect(onDuplicateLayout).toHaveBeenCalledWith('ppt/slideLayouts/slideLayout2.xml'),
    )
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="master-delete-layout"]')!.click()
    })
    await vi.waitFor(() =>
      expect(onDeleteLayout).toHaveBeenCalledWith('ppt/slideLayouts/slideLayout2.xml'),
    )
  })
})

describe('P2-07b: ThemeColorsDialog customizer & ThemeFontsDialog', () => {
  it('renders 12-slot color customizer with live preview and saves customized scheme', () => {
    const onApply = vi.fn()
    const el = mountEl(
      createElement(ThemeColorsDialog, {
        current: OFFICE_SCHEMES[0]!,
        schemes: OFFICE_SCHEMES,
        onApply,
        onClose: vi.fn(),
      }),
    )

    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="customize-theme-colors-btn"]')!.click()
    })

    const grid = el.querySelector('[data-testid="theme-colors-slot-grid"]')!
    expect(grid.querySelectorAll('input[type="color"]')).toHaveLength(12)
    expect(el.querySelector('[data-testid="theme-colors-preview"]')).toBeTruthy()

    const accent1 = el.querySelector<HTMLInputElement>('[data-testid="theme-slot-accent1"]')!
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
    flushSync(() => {
      setter.call(accent1, '#12ab34')
      accent1.dispatchEvent(new Event('input', { bubbles: true }))
    })
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="theme-colors-save-btn"]')!.click()
    })

    expect(onApply).toHaveBeenCalledTimes(1)
    const saved = onApply.mock.calls[0]![0]
    expect(Object.keys(saved.colors)).toHaveLength(12)
    expect(saved.colors.accent1).toBe('12AB34')
  })

  it('supports Office font pairs and custom Latin + CJK font editing with live preview', () => {
    const onApply = vi.fn()
    const el = mountEl(
      createElement(ThemeFontsDialog, {
        current: OFFICE_THEME_FONT_PAIRS[0]!,
        onApply,
        onClose: vi.fn(),
      }),
    )

    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="customize-theme-fonts-btn"]')!.click()
    })
    expect(el.querySelector('[data-testid="theme-fonts-preview"]')).toBeTruthy()

    const majorLatin = el.querySelector<HTMLSelectElement>(
      '[data-testid="theme-font-major-latin"]',
    )!
    const majorEa = el.querySelector<HTMLSelectElement>('[data-testid="theme-font-major-ea"]')!
    const selectSetter = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value')!.set!
    flushSync(() => {
      selectSetter.call(majorLatin, 'Georgia')
      majorLatin.dispatchEvent(new Event('change', { bubbles: true }))
      selectSetter.call(majorEa, 'Microsoft YaHei')
      majorEa.dispatchEvent(new Event('change', { bubbles: true }))
    })
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="theme-fonts-save-btn"]')!.click()
    })

    expect(onApply).toHaveBeenCalledWith(
      expect.objectContaining({
        majorLatin: 'Georgia',
        majorEa: 'Microsoft YaHei',
      }),
    )
  })
})

describe('P2-07c: AnimationPane timeline, drag-reorder & AnimationEffectOptionsDialog', () => {
  const sampleItems: AnimationItem[] = [
    {
      sourceId: 's1',
      targetName: 'Title',
      effect: 'fade',
      trigger: 'onClick',
      durationMs: 1000,
      delayMs: 0,
    },
    {
      sourceId: 's2',
      targetName: 'Body',
      effect: 'flyIn',
      trigger: 'afterPrev',
      durationMs: 1500,
      delayMs: 500,
    },
    {
      sourceId: 's3',
      targetName: 'Badge',
      effect: 'fadeOut',
      trigger: 'withPrev',
      durationMs: 500,
      delayMs: 250,
    },
  ]

  it('computes proportional timeline bars and second ruler ticks', () => {
    const layout = computeTimelineLayout(sampleItems)
    expect(layout.totalSec).toBeGreaterThanOrEqual(5)
    expect(layout.ticks[0]).toBe(0)
    expect(layout.bars[0]!.startSec).toBe(0)
    expect(layout.bars[0]!.endSec).toBe(1)
    // afterPrev: starts at 1.0 + 0.5 = 1.5s, ends at 3.0s
    expect(layout.bars[1]!.startSec).toBeCloseTo(1.5, 5)
    expect(layout.bars[1]!.endSec).toBeCloseTo(3.0, 5)
    // withPrev: shares the afterPrev node start (1.0s) + its own delay (0.25s) = 1.25s (PowerPoint clock)
    expect(layout.bars[2]!.startSec).toBeCloseTo(1.25, 5)
  })

  it('computes snapped delay/duration updates when dragging left, right, or body edges', () => {
    // Track 200px wide representing 5 seconds => 40px per second (25ms per px)
    const right = computeTimelineEdgeDrag('right', 500, 1000, 40, 200, 5)
    expect(right).toEqual({ delayMs: 500, durationMs: 2000 })

    const left = computeTimelineEdgeDrag('left', 500, 1000, 20, 200, 5)
    expect(left).toEqual({ delayMs: 1000, durationMs: 500 })

    const body = computeTimelineEdgeDrag('body', 200, 1000, 40, 200, 5)
    expect(body).toEqual({ delayMs: 1200, durationMs: 1000 })
  })

  it('reorders animation rows cleanly and opens Effect Options dialog via button or double-click', () => {
    expect(reorderAnimationList(['a', 'b', 'c'], 2, 0)).toEqual(['c', 'a', 'b'])

    const onReorder = vi.fn()
    const onEffectOptions = vi.fn()
    const el = mountEl(
      createElement(AnimationPane, {
        slideIndex: 0,
        items: sampleItems,
        selected: [0],
        onSelect: vi.fn(),
        onMove: vi.fn(),
        onDelete: vi.fn(),
        onPreview: vi.fn(),
        onCollapse: vi.fn(),
        onReorder,
        onEffectOptions,
      }),
    )

    expect(el.querySelector('[data-testid="anim-timeline-ruler"]')).toBeTruthy()
    expect(el.querySelector('[data-testid="anim-timeline-bar-0"]')).toBeTruthy()

    // Drag row 2 onto row 0
    const row2 = el.querySelector<HTMLElement>('[data-anim-index="2"]')!
    const row0 = el.querySelector<HTMLElement>('[data-anim-index="0"]')!
    flushSync(() => {
      row2.dispatchEvent(new Event('dragstart', { bubbles: true }))
    })
    flushSync(() => {
      row0.dispatchEvent(new Event('drop', { bubbles: true, cancelable: true }))
    })
    expect(onReorder).toHaveBeenCalledWith(2, 0)

    // Open Effect Options dialog on row 1
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="anim-options-btn-1"]')!.click()
    })
    expect(el.querySelector('[data-testid="anim-effect-options-dialog"]')).toBeTruthy()

    // Switch to Timing tab, set repeat = 3 and rewind = true, then save
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="anim-tab-timing"]')!.click()
    })
    const repeatSel = el.querySelector<HTMLSelectElement>('[data-testid="anim-opt-repeat"]')!
    const selectSetter = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value')!.set!
    flushSync(() => {
      selectSetter.call(repeatSel, '3')
      repeatSel.dispatchEvent(new Event('change', { bubbles: true }))
    })
    flushSync(() => {
      el.querySelector<HTMLInputElement>('[data-testid="anim-opt-rewind"]')!.click()
    })
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="anim-opt-save"]')!.click()
    })

    expect(onEffectOptions).toHaveBeenCalledWith(
      1,
      expect.objectContaining({ repeatCount: 3, rewind: true }),
    )
  })

  it('edits all 3 tabs inside AnimationEffectOptionsDialog cleanly', () => {
    const onSave = vi.fn()
    const el = mountEl(
      createElement(AnimationEffectOptionsDialog, {
        item: sampleItems[0]!,
        effectLabel: 'Fade',
        onSave,
        onClose: vi.fn(),
      }),
    )
    const selectSetter = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value')!.set!
    const soundSel = el.querySelector<HTMLSelectElement>('[data-testid="anim-opt-sound"]')!
    const afterSel = el.querySelector<HTMLSelectElement>('[data-testid="anim-opt-after"]')!
    const textBySel = el.querySelector<HTMLSelectElement>('[data-testid="anim-opt-text-by"]')!
    flushSync(() => {
      selectSetter.call(soundSel, 'Bell')
      soundSel.dispatchEvent(new Event('change', { bubbles: true }))
      selectSetter.call(afterSel, 'hideOnNextClick')
      afterSel.dispatchEvent(new Event('change', { bubbles: true }))
      selectSetter.call(textBySel, 'byWord')
      textBySel.dispatchEvent(new Event('change', { bubbles: true }))
    })
    flushSync(() => {
      el.querySelector<HTMLInputElement>('[data-testid="anim-opt-autoreverse"]')!.click()
    })
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="anim-opt-save"]')!.click()
    })

    expect(onSave).toHaveBeenCalledWith(
      expect.objectContaining({
        soundName: 'Bell',
        afterAnimation: 'hideOnNextClick',
        textAnimateBy: 'byWord',
        textAnimateDelayPct: 10,
        autoReverse: true,
      }),
    )
  })
})

describe('P2-07d: Freeform Shape & Freeform Scribble RDP', () => {
  it('recognizes freeform draw kinds', () => {
    expect(isFreeformDrawKind(FREEFORM_SHAPE_KIND)).toBe(true)
    expect(isFreeformDrawKind(FREEFORM_SCRIBBLE_KIND)).toBe(true)
    expect(isFreeformDrawKind('rect')).toBe(false)
  })

  it('builds a closed polygon + drag curve into valid <a:custGeom> XML', () => {
    let draft = startFreeformShape({ x: 10, y: 10 })
    draft = addFreeformVertex(draft, { x: 110, y: 10 })
    draft = addFreeformDragCurve(draft, [
      { x: 110, y: 10 },
      { x: 120, y: 60 },
      { x: 110, y: 110 },
      { x: 60, y: 120 },
    ])
    expect(shouldCloseFreeformAt(draft, { x: 14, y: 13 })).toBe(true)
    draft = addFreeformVertex(draft, { x: 14, y: 13 })
    expect(draft.closed).toBe(true)

    const result = finishFreeformShape(draft)!
    expect(result.closed).toBe(true)
    expect(result.box.w).toBeGreaterThan(100)
    expect(result.custGeomXml).toContain('<a:custGeom>')
    expect(result.custGeomXml).toContain('<a:moveTo>')
    expect(result.custGeomXml).toContain('<a:lnTo>')
    expect(result.custGeomXml).toContain('<a:cubicBezTo>')
    expect(result.custGeomXml).toContain('<a:close/>')
  })

  it('simplifies noisy scribble strokes via Ramer-Douglas-Peucker into smooth <a:custGeom>', () => {
    // Generate 50 nearly-collinear points plus a sharp corner
    const raw = [
      ...Array.from({ length: 25 }, (_, i) => ({ x: i * 4, y: (i % 2) * 0.4 })),
      ...Array.from({ length: 25 }, (_, i) => ({ x: 96, y: i * 4 })),
    ]
    const simplified = simplifyRdp(raw, 2.0)
    expect(simplified.length).toBeLessThan(6)
    expect(simplified[0]).toEqual({ x: 0, y: 0 })
    expect(simplified[simplified.length - 1]).toEqual({ x: 96, y: 96 })

    const res = finalizeFreeformScribble(raw, { epsilonPx: 2.0, smooth: true })!
    expect(res.closed).toBe(false)
    expect(res.custGeomXml).toContain('<a:custGeom>')
    expect(res.custGeomXml).toContain('<a:cubicBezTo>')
    expect(res.box).toEqual({ x: 0, y: 0, w: 96, h: 96 })
  })
})

describe('P2-08: InkOverlay pen pressure & palm rejection', () => {
  it('rejects palm touch contacts while allowing stylus pen and mouse input', () => {
    const now = 5000
    expect(
      shouldRejectPalmPointer({
        pointerType: 'pen',
        nowMs: now,
        lastPenMs: now,
        activePointerType: null,
      }),
    ).toBe(false)

    // Touch within palm rejection window after pen use -> rejected
    expect(
      shouldRejectPalmPointer({
        pointerType: 'touch',
        nowMs: now,
        lastPenMs: now - PALM_REJECTION_WINDOW_MS + 100,
        activePointerType: null,
      }),
    ).toBe(true)

    // Oversized palm contact -> rejected even without prior pen
    expect(
      shouldRejectPalmPointer({
        pointerType: 'touch',
        width: 44,
        height: 44,
        nowMs: now,
        lastPenMs: null,
        activePointerType: null,
      }),
    ).toBe(true)

    // penOnly mode rejects all touch contacts
    expect(
      shouldRejectPalmPointer({
        pointerType: 'touch',
        width: 8,
        height: 8,
        nowMs: now,
        lastPenMs: null,
        activePointerType: null,
        penOnly: true,
      }),
    ).toBe(true)

    // Normal finger touch outside pen window -> allowed
    expect(
      shouldRejectPalmPointer({
        pointerType: 'touch',
        width: 10,
        height: 10,
        nowMs: now,
        lastPenMs: null,
        activePointerType: null,
      }),
    ).toBe(false)
  })

  it('modulates stroke width by pen pressure for pen and pencil, keeping highlighter uniform', () => {
    expect(normalizePointerPressure('pen', 0.8)).toBe(0.8)
    expect(normalizePointerPressure('mouse', 0.9)).toBe(0.5)

    const light = pressureStrokeWidth(4, 'pen', 0.1)
    const mid = pressureStrokeWidth(4, 'pen', 0.5)
    const heavy = pressureStrokeWidth(4, 'pen', 1.0)
    expect(light).toBeLessThan(mid)
    expect(mid).toBe(4)
    expect(heavy).toBeGreaterThan(mid)

    expect(pressureStrokeWidth(4, 'pencil', 1.0)).toBeGreaterThan(4)
    expect(pressureStrokeWidth(12, 'highlighter', 0.1)).toBe(12)
    expect(pressureStrokeWidth(12, 'highlighter', 1.0)).toBe(12)

    const segs = buildVariableWidthSegments(
      [
        { x: 0, y: 0, pressure: 0.1 },
        { x: 10, y: 0, pressure: 0.5 },
        { x: 20, y: 0, pressure: 1.0 },
      ],
      4,
      'pen',
    )
    expect(segs).toHaveLength(2)
    expect(segs[1]!.width).toBeGreaterThan(segs[0]!.width)
  })

  it('mounts InkOverlay and ignores touch input in penOnly mode', () => {
    const onCommit = vi.fn()
    const el = mountEl(
      createElement(InkOverlay, {
        slide: makeRenderSlide(),
        tool: 'pen',
        color: '112233',
        width: 4,
        onCommit,
        onErase: vi.fn(),
        eraser: 'stroke',
        onErasePath: vi.fn(),
        onLasso: vi.fn(),
        penOnly: true,
      }),
    )
    const overlay = el.querySelector<HTMLElement>('.ink-overlay')!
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

    // Dispatch touch pointer events -> rejected in penOnly mode
    const mkPtr = (type: string, props: Record<string, unknown>) => {
      const ev = new Event(type, { bubbles: true })
      Object.assign(ev, props)
      return ev
    }
    flushSync(() => {
      overlay.dispatchEvent(
        mkPtr('pointerdown', {
          pointerId: 1,
          pointerType: 'touch',
          button: 0,
          clientX: 50,
          clientY: 50,
          pressure: 0.5,
        }),
      )
      overlay.dispatchEvent(
        mkPtr('pointerup', { pointerId: 1, pointerType: 'touch', clientX: 60, clientY: 60 }),
      )
    })
    expect(onCommit).not.toHaveBeenCalled()

    // Dispatch stylus pen events with firm pressure -> commits widened stroke
    flushSync(() => {
      overlay.dispatchEvent(
        mkPtr('pointerdown', {
          pointerId: 2,
          pointerType: 'pen',
          button: 0,
          clientX: 100,
          clientY: 100,
          pressure: 1.0,
        }),
      )
      overlay.dispatchEvent(
        mkPtr('pointermove', {
          pointerId: 2,
          pointerType: 'pen',
          clientX: 140,
          clientY: 120,
          pressure: 1.0,
        }),
      )
      overlay.dispatchEvent(
        mkPtr('pointerup', {
          pointerId: 2,
          pointerType: 'pen',
          clientX: 140,
          clientY: 120,
          pressure: 1.0,
        }),
      )
    })
    expect(onCommit).toHaveBeenCalledTimes(1)
    expect(onCommit.mock.calls[0]![0].width).toBeGreaterThan(4)
  })
})

describe('P2-02: Built-in slide templates & IconsDialog', () => {
  it('ships 5 valid built-in .pptx templates with real theme colors, fonts, and layouts', async () => {
    const list = listBuiltinSlideTemplates()
    expect(list).toHaveLength(5)
    expect(BUILTIN_SLIDE_TEMPLATES.map((t) => t.id)).toEqual([
      'blank',
      'executive-pitch',
      'minimal-light',
      'dark-tech',
      'project-review',
    ])

    for (const tpl of list) {
      const bytes = await createBuiltinTemplatePptx(tpl.id)
      expect(bytes.byteLength).toBeGreaterThan(500)
      const opened = await openPptx(bytes)
      expect(opened.deck.slides.length).toBe(tpl.slideCount)
      const scheme = readThemeScheme(opened)!
      expect(scheme.colors.accent1).toBe(tpl.accentHex)
      const fonts = readThemeFonts(opened)!
      expect(fonts.majorLatin).toBe(tpl.majorFont)
      expect(fonts.minorLatin).toBe(tpl.minorFont)
      const layouts = listSlideLayouts(opened.archive)
      expect(layouts.length).toBeGreaterThanOrEqual(5)
    }
  })

  it('searches, selects, and outputs standalone SVG payloads in IconsDialog', async () => {
    expect(searchSlideIcons(SLIDE_ICONS, 'rocket').some((i) => i.name === 'rocket')).toBe(true)
    expect(searchSlideIcons(SLIDE_ICONS, 'security').length).toBeGreaterThanOrEqual(3)
    const svg = buildSlideIconSvg(SLIDE_ICONS[0]!)
    expect(svg).toContain('<svg xmlns="http://www.w3.org/2000/svg"')
    expect(svg).toContain('<path d="')

    const onInsert = vi.fn()
    const el = mountEl(createElement(IconsDialog, { onInsert, onClose: vi.fn() }))

    const search = el.querySelector<HTMLInputElement>('[data-testid="slides-icons-search"]')!
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
    flushSync(() => {
      setter.call(search, 'rocket')
      search.dispatchEvent(new Event('input', { bubbles: true }))
    })
    const rocketBtn = el.querySelector<HTMLButtonElement>('[data-icon="rocket"]')!
    expect(rocketBtn).toBeTruthy()
    flushSync(() => rocketBtn.click())
    flushSync(() => {
      el.querySelector<HTMLButtonElement>('[data-testid="slides-icons-insert-btn"]')!.click()
    })

    await vi.waitFor(() => expect(onInsert).toHaveBeenCalledTimes(1))
    expect(onInsert.mock.calls[0]![0][0]).toMatchObject({
      name: 'rocket',
      label: 'Rocket',
    })
    expect(onInsert.mock.calls[0]![0][0].svg).toContain('<svg')
  })
})
