import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'

vi.mock('konva', () => ({ default: {} }))
vi.mock('react-konva', () => ({}))
vi.mock('../src/renderer/export-render', () => ({
  renderSlidesToPngBase64: vi.fn(async () => []),
  renderSlidesToImageBase64: vi.fn(async () => []),
}))
vi.mock('../src/renderer/video-export/export-video', () => ({ exportVideo: vi.fn() }))
vi.mock('../src/renderer/components/toast-bus', () => ({ showToast: vi.fn() }))
vi.mock('../src/renderer/i18n/locale', () => ({ t: (k: string) => k }))

import type { RenderSlide } from '@mifolio/pptx-render'
import { resolveDrawRect } from '../src/renderer/draw-shape'
import { handleGlobalKeydown } from '../src/renderer/keyboard-actions'
import {
  clearRepeatableAction,
  hasRepeatableAction,
  recordRepeatableAction,
} from '../src/renderer/repeat-action'
import {
  clearSelectionCharFormat,
  extractParagraphs,
  resizeSelectionFont,
} from '../src/renderer/TextEditOverlay'
import {
  buildCloseUnsavedMessage,
  numberedPresentationName,
  pickNumberedUntitledPath,
  SLIDES_SAVE_AS_FILTERS,
} from '../src/main/save-helpers'
import type { ActionCtx } from '../src/renderer/action-context'
import type { CommandId } from '../src/shared/commands'

function makeSlides(n: number): RenderSlide[] {
  return Array.from({ length: n }, (_, i) => ({
    index: i,
    partPath: `ppt/slides/slide${i + 1}.xml`,
    widthPx: 960,
    heightPx: 540,
    scale: 1,
    background: { kind: 'solid', color: '#FFFFFF' },
    nodes: [],
  })) as unknown as RenderSlide[]
}

function makeCtx(overrides: Partial<ActionCtx> = {}): ActionCtx {
  const slides = overrides.slides ?? makeSlides(4)
  const ctx = {
    latest: () => ctx,
    slides,
    setSlides: vi.fn(),
    setSections: vi.fn(),
    sections: [],
    current: 1,
    setCurrent: vi.fn(),
    selectedSlides: [1],
    setSelectedSlides: vi.fn(),
    slide: slides[1],
    path: null,
    setPath: vi.fn(),
    setDirty: vi.fn(),
    setStatus: vi.fn(),
    images: new Map(),
    selectedIds: [],
    setSelectedIds: vi.fn(),
    editing: null,
    setEditing: vi.fn(),
    editingCell: null,
    setEditingCell: vi.fn(),
    tableRange: null,
    setTableRange: vi.fn(),
    chartPick: null,
    setChartPick: vi.fn(),
    smartArtPick: null,
    setSmartArtPick: vi.fn(),
    smartArtPaneOpen: false,
    setSmartArtPaneOpen: vi.fn(),
    enteredGroupId: null,
    setEnteredGroupId: vi.fn(),
    enteredGroupNode: null,
    selectedNode: null,
    ungroupedSets: [],
    setUngroupedSets: vi.fn(),
    setHasClipboard: vi.fn(),
    hasClipboard: false,
    canPasteSlide: false,
    setCanPasteSlide: vi.fn(),
    pasteFloater: null,
    setPasteFloater: vi.fn(),
    brushFormat: null,
    setBrushFormat: vi.fn(),
    brushMode: null,
    setBrushMode: vi.fn(),
    canRedo: false,
    inkTool: 'select',
    setInkTool: vi.fn(),
    viewMode: 'normal',
    showSetup: null,
    setShowSetup: vi.fn(),
    showSetupLoadRef: { current: Promise.resolve(null) },
    slideShow: null,
    setSlideShow: vi.fn(),
    presenter: null,
    setPresenter: vi.fn(),
    masterItems: null,
    cropTarget: null,
    readOnly: false,
    overlayOpen: false,
    editPointsTarget: null,
    setEditPointsTarget: vi.fn(),
    animPainter: null,
    setAnimPainter: vi.fn(),
    animSelectionShown: false,
    undo: vi.fn(),
    redo: vi.fn(),
    flushNotes: vi.fn(() => Promise.resolve()),
    setFindOpen: vi.fn(),
    setPrintDlgOpen: vi.fn(),
    setCtxMenu: vi.fn(),
    toggleGuides: vi.fn(),
    toggleGrid: vi.fn(),
    setZoom: vi.fn(),
    findNodeCtx: vi.fn(() => null),
    groupIdOf: vi.fn(() => undefined),
    applySlide: vi.fn(),
    gridStepPx: null,
    zoom: 1,
    ...overrides,
  } as unknown as ActionCtx
  return ctx
}

function keyEvent(
  key: string,
  opts: Partial<KeyboardEventInit> & { defaultPrevented?: boolean } = {},
): KeyboardEvent {
  const ev = new KeyboardEvent('keydown', { key, cancelable: true, bubbles: true, ...opts })
  if (opts.defaultPrevented) ev.preventDefault()
  return ev
}

describe('Phase 2A Slides fixes', () => {
  const moveSlides = vi.fn(async () => ({
    order: [
      'ppt/slides/slide2.xml',
      'ppt/slides/slide1.xml',
      'ppt/slides/slide3.xml',
      'ppt/slides/slide4.xml',
    ],
    sections: [],
    slides: {},
  }))
  const duplicateSlides = vi.fn(async () => ({
    index: 2,
    order: [
      'ppt/slides/slide1.xml',
      'ppt/slides/slide2.xml',
      'ppt/slides/slide5.xml',
      'ppt/slides/slide3.xml',
      'ppt/slides/slide4.xml',
    ],
    slides: {},
  }))
  const addBlankSlide = vi.fn(async () => ({
    index: 2,
    order: [
      'ppt/slides/slide1.xml',
      'ppt/slides/slide2.xml',
      'ppt/slides/slide5.xml',
      'ppt/slides/slide3.xml',
      'ppt/slides/slide4.xml',
    ],
    slides: {},
  }))
  const newPresentation = vi.fn(async () => {})

  beforeEach(() => {
    clearRepeatableAction()
    moveSlides.mockClear()
    duplicateSlides.mockClear()
    addBlankSlide.mockClear()
    newPresentation.mockClear()
    document.body.innerHTML = ''
    vi.stubGlobal('slidesApi', {
      moveSlides,
      duplicateSlides,
      addBlankSlide,
      newPresentation,
    })
  })

  afterEach(() => {
    vi.unstubAllGlobals()
    clearRepeatableAction()
    document.body.innerHTML = ''
  })

  it('E-H6: defaultPrevented Escape does not deselect selected shapes', () => {
    const ctx = makeCtx({ selectedIds: ['shape1'] })
    const ev = keyEvent('Escape', { defaultPrevented: true })
    handleGlobalKeydown(ctx, ev, 'Win32')
    expect(ctx.setSelectedIds).not.toHaveBeenCalled()

    // A fresh unconsumed Escape still deselects the shape
    handleGlobalKeydown(ctx, keyEvent('Escape'), 'Win32')
    expect(ctx.setSelectedIds).toHaveBeenCalledWith([])
  })

  it('E-M1: thumbnail pane Ctrl+ArrowUp/Down and Ctrl+Shift+ArrowUp/Down reorder slides', () => {
    const rail = document.createElement('div')
    rail.className = 'slide-list'
    const btn = document.createElement('button')
    rail.appendChild(btn)
    document.body.appendChild(rail)
    btn.focus()

    const ctx = makeCtx({ current: 1, selectedSlides: [1] })

    handleGlobalKeydown(ctx, keyEvent('ArrowUp', { ctrlKey: true }), 'Win32')
    expect(moveSlides).toHaveBeenLastCalledWith({ slideIndexes: [1], insertAt: 0 })

    handleGlobalKeydown(ctx, keyEvent('ArrowDown', { ctrlKey: true }), 'Win32')
    expect(moveSlides).toHaveBeenLastCalledWith({ slideIndexes: [1], insertAt: 3 })

    handleGlobalKeydown(ctx, keyEvent('ArrowUp', { ctrlKey: true, shiftKey: true }), 'Win32')
    expect(moveSlides).toHaveBeenLastCalledWith({ slideIndexes: [1], insertAt: 0 })

    handleGlobalKeydown(ctx, keyEvent('ArrowDown', { ctrlKey: true, shiftKey: true }), 'Win32')
    expect(moveSlides).toHaveBeenLastCalledWith({ slideIndexes: [1], insertAt: 4 })
  })

  it('E-M2: Ctrl+Shift+D duplicates slide on Windows even without shape selection', () => {
    const ctx = makeCtx({ current: 1, selectedSlides: [1], selectedIds: [] })
    handleGlobalKeydown(ctx, keyEvent('D', { ctrlKey: true, shiftKey: true }), 'Win32')
    expect(duplicateSlides).toHaveBeenCalledWith({ slideIndexes: [1], fitWidthPx: 1280 })
  })

  it('E-M4: resolveDrawRect expands shapes and lines symmetrically when fromCenter is true', () => {
    expect(resolveDrawRect('rect', 700, 400, 800, 460, false, true)).toEqual({
      x: 600,
      y: 340,
      w: 200,
      h: 120,
    })
    expect(resolveDrawRect('rect', 700, 400, 800, 460, true, true)).toEqual({
      x: 600,
      y: 300,
      w: 200,
      h: 200,
    })
    expect(resolveDrawRect('lineArrow', 100, 100, 150, 130, false, true)).toEqual({
      x: 50,
      y: 70,
      w: 100,
      h: 60,
    })
  })

  it('E-M5: F4 and Ctrl+Y (when redo stack empty) repeat last action; Ctrl+Y redoes when canRedo is true', () => {
    const repeated = vi.fn()
    recordRepeatableAction(repeated)
    expect(hasRepeatableAction()).toBe(true)

    const ctxNoRedo = makeCtx({ canRedo: false })
    handleGlobalKeydown(ctxNoRedo, keyEvent('F4'), 'Win32')
    expect(repeated).toHaveBeenCalledTimes(1)

    handleGlobalKeydown(ctxNoRedo, keyEvent('y', { ctrlKey: true }), 'Win32')
    expect(repeated).toHaveBeenCalledTimes(2)
    expect(ctxNoRedo.redo).not.toHaveBeenCalled()

    const ctxWithRedo = makeCtx({ canRedo: true })
    handleGlobalKeydown(ctxWithRedo, keyEvent('y', { ctrlKey: true }), 'Win32')
    expect(ctxWithRedo.redo).toHaveBeenCalledTimes(1)
    expect(repeated).toHaveBeenCalledTimes(2)
  })

  it('E-M6: clearSelectionCharFormat clears bold/italic/underline/size/color on selected text', () => {
    const editor = document.createElement('div')
    editor.setAttribute('contenteditable', 'true')
    editor.dataset.norm = '1'
    editor.innerHTML =
      '<div data-src-para="0"><span data-run-container="true" data-src-run="0" style="font-weight: bold; font-style: italic; text-decoration: underline; font-size: 32px; color: rgb(255, 0, 0);">Hello</span></div>'
    document.body.appendChild(editor)
    editor.focus()

    const range = document.createRange()
    range.selectNodeContents(editor)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)

    expect(clearSelectionCharFormat()).toBe(true)
    const paras = extractParagraphs(editor, 1)
    const run = paras[0]!.runs[0]!
    expect(run.text).toBe('Hello')
    expect(run.clearFormat).toBe(true)
    expect(run.bold).toBe(false)
    expect(run.italic).toBe(false)
    expect(run.underline).toBe(false)
    expect(run.fontSize).toBeUndefined()
    expect(run.color).toBeUndefined()
  })

  it('E-M7: resizeSelectionFont steps font size repeatedly inside styled spans and extracts cleanly', () => {
    const editor = document.createElement('div')
    editor.setAttribute('contenteditable', 'true')
    editor.dataset.norm = '1'
    // 18pt = 24px at norm=1
    editor.innerHTML =
      '<div data-src-para="0"><span data-run-container="true" data-src-run="0" style="font-size: 24px;">Hello</span></div>'
    document.body.appendChild(editor)
    editor.focus()

    const range = document.createRange()
    range.selectNodeContents(editor)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)

    // Ctrl+] x2 (+1pt each: 18 -> 19 -> 20), then Ctrl+Shift+> (ladder: 20 -> 24)
    resizeSelectionFont(1, 'point')
    resizeSelectionFont(1, 'point')
    resizeSelectionFont(1, 'ladder')

    const paras = extractParagraphs(editor, 1)
    expect(paras[0]!.runs[0]!.fontSize).toBe(24)
  })

  it('E-M10: pressing Enter in thumbnail pane inserts a new slide', async () => {
    const rail = document.createElement('div')
    rail.className = 'slide-list'
    const btn = document.createElement('button')
    rail.appendChild(btn)
    document.body.appendChild(rail)
    btn.focus()

    const ctx = makeCtx({ current: 0, selectedSlides: [0] })
    handleGlobalKeydown(ctx, keyEvent('Enter'), 'Win32')
    await new Promise((r) => setTimeout(r, 0))
    expect(addBlankSlide).toHaveBeenCalledWith({ sourceIndex: 0, fitWidthPx: 1280 })
  })

  it('D-M3: Alt+F5 starts Presenter View from beginning on Windows without starting normal Slide Show', () => {
    const ctx = makeCtx({ showSetup: { type: 'speaker' } as ActionCtx['showSetup'] })
    handleGlobalKeydown(ctx, keyEvent('F5', { altKey: true }), 'Win32')
    expect(ctx.setPresenter).toHaveBeenCalledTimes(1)
    expect(ctx.setSlideShow).not.toHaveBeenCalled()
  })

  it('C-M1 & C-M3: F12, Shift+F12, Ctrl+F12, Ctrl+Shift+F12, Ctrl+N, and Ctrl+S dispatch cleanly', () => {
    const commands: CommandId[] = []
    const ctx = makeCtx()
    const onCmd = (id: CommandId) => commands.push(id)

    handleGlobalKeydown(ctx, keyEvent('F12'), 'Win32', onCmd)
    handleGlobalKeydown(ctx, keyEvent('F12', { shiftKey: true }), 'Win32', onCmd)
    handleGlobalKeydown(ctx, keyEvent('F12', { ctrlKey: true }), 'Win32', onCmd)
    handleGlobalKeydown(ctx, keyEvent('F12', { ctrlKey: true, shiftKey: true }), 'Win32', onCmd)
    handleGlobalKeydown(ctx, keyEvent('s', { ctrlKey: true }), 'Win32', onCmd)
    handleGlobalKeydown(ctx, keyEvent('n', { ctrlKey: true }), 'Win32', onCmd)

    expect(commands).toEqual(['save-as', 'save', 'open', 'print', 'save'])
    expect(newPresentation).toHaveBeenCalledTimes(1)
  })

  it('C-H3 / C-H5 / C-M11: numbered untitled save path, Save As filters, and named close prompt', () => {
    expect(numberedPresentationName('zh', 1)).toBe('演示文稿1')
    expect(numberedPresentationName('en', 2)).toBe('Presentation2')

    const existing = new Set(['C:\\drafts\\演示文稿1.pptx', 'C:/drafts/演示文稿1.pptx'])
    const picked = pickNumberedUntitledPath('C:\\drafts', 'zh', (p) => existing.has(p))
    expect(picked).toMatch(/演示文稿2\.pptx$/)

    expect(SLIDES_SAVE_AS_FILTERS.flatMap((f) => f.extensions)).toEqual([
      'pptx',
      'pdf',
      'potx',
      'ppsx',
    ])

    expect(buildCloseUnsavedMessage('zh', '演示文稿1')).toBe('是否保存对“演示文稿1”的更改？')
    expect(buildCloseUnsavedMessage('en', 'Deck.pptx')).toBe(
      'Do you want to save changes to “Deck.pptx”?',
    )
  })

  it('C-H3 / C-M14 / C-M16 / KeyTips source wiring checks', () => {
    const slidesMain = readFileSync(join(import.meta.dirname, '../src/main/slides-main.ts'), 'utf8')
    const saveHandler = slidesMain.slice(
      slidesMain.indexOf("'slides:save', async"),
      slidesMain.indexOf('async function saveSessionAs('),
    )
    expect(saveHandler).toContain('pickNumberedUntitledPath(')
    expect(saveHandler).toContain('return saveSessionAs(')

    const printDlg = readFileSync(
      join(import.meta.dirname, '../src/renderer/components/PrintDialog.tsx'),
      'utf8',
    )
    expect(printDlg).not.toContain('<legend>Color</legend>')
    expect(printDlg).not.toContain('Pure Black and White')

    const ribbon = readFileSync(
      join(import.meta.dirname, '../src/renderer/components/Ribbon.tsx'),
      'utf8',
    )
    expect(ribbon).not.toContain('ribbon-keytips-bar')
    expect(ribbon).toContain("targetScope: 'home-shapes'")
    expect(ribbon).toContain("targetScope: 'insert-shapes'")
    expect(ribbon).toContain("targetScope: 'home-layout'")
    expect(ribbon).toContain('onStepBack:')

    const app = readFileSync(join(import.meta.dirname, '../src/renderer/App.tsx'), 'utf8')
    expect(app).toContain('status-view-switcher')
    expect(app).toContain('status-fit-btn')

    const animSlide = readFileSync(
      join(import.meta.dirname, '../src/renderer/components/AnimatedSlide.tsx'),
      'utf8',
    )
    expect(animSlide).toContain('const stepBack = useCallback')
    const showView = readFileSync(
      join(import.meta.dirname, '../src/renderer/components/SlideShowView.tsx'),
      'utf8',
    )
    expect(showView).toContain('if (player.stepBack()) return')
    expect(showView).toContain("case 'zoomOut':")

    const insertDialogs = readFileSync(
      join(import.meta.dirname, '../src/renderer/components/InsertDialogs.tsx'),
      'utf8',
    )
    expect(insertDialogs).toContain("t('ribbonDlgHideOnTitle')")
    expect(insertDialogs).toContain("scope: 'current'")
    expect(insertDialogs).toContain("scope: 'all'")
  })
})
