/**
 * Unit tests for Slides UX P0 fixes:
 * - P0-07: aspectLocked canvas resize + TextEditOverlay in-edit undo/redo stack
 * - P0-10: Ctrl+K Hyperlink + Windows PowerPoint keyboard shortcuts
 * - P0-15: CJK IME auto-enter edit + Home Ribbon Paragraph strip un-collapse
 * - P0-16: PrintDialog left/right layout + Status Bar Zoom % dialog trigger
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { flushSync } from 'react-dom'
import type { RenderNode, ShapeRenderNode } from '@genoffice/pptx-render'
import { isResizeRatioLocked } from '../src/renderer/SlideCanvas'

vi.mock('react-konva', () => ({}))
import {
  TextEditOverlay,
  applySelectionParagraphFormat,
  applySelectionRunMarks,
  cycleCaseText,
  cycleSelectionCase,
  initEditorHistory,
  redoEditor,
  undoEditor,
} from '../src/renderer/TextEditOverlay'
import { handleGlobalKeydown } from '../src/renderer/keyboard-actions'
import * as arrangeActions from '../src/renderer/arrange-actions'
import * as insertActions from '../src/renderer/insert-actions'
import * as slideActions from '../src/renderer/slide-actions'
import * as styleActions from '../src/renderer/style-actions'
import * as animationActions from '../src/renderer/animation-actions'
import * as fileActions from '../src/renderer/file-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import type { CommandId } from '../src/shared/commands'

const here = dirname(fileURLToPath(import.meta.url))
const read = (rel: string) => readFileSync(join(here, '..', rel), 'utf8')

describe('P0-07: SlideCanvas aspectLocked resize locking', () => {
  const shape = (aspectLocked?: boolean): RenderNode =>
    ({
      sourceId: 's1',
      type: 'shape',
      box: { x: 0, y: 0, w: 100, h: 50, rotationDeg: 0 },
      ...(aspectLocked ? { aspectLocked: true } : {}),
    }) as RenderNode
  const pic = (): RenderNode =>
    ({
      sourceId: 'p1',
      type: 'picture',
      box: { x: 0, y: 0, w: 100, h: 50, rotationDeg: 0 },
    }) as RenderNode

  it('locks ratio when any selected node has aspectLocked=true, even without Shift', () => {
    expect(isResizeRatioLocked([shape(true)], false)).toBe(true)
    expect(isResizeRatioLocked([shape(false), shape(true)], false)).toBe(true)
  })

  it('keeps unlocked shapes free when Shift is not held, and locks pictures or Shift', () => {
    expect(isResizeRatioLocked([shape(false)], false)).toBe(false)
    expect(isResizeRatioLocked([shape(false)], true)).toBe(true)
    expect(isResizeRatioLocked([pic()], false)).toBe(true)
    expect(isResizeRatioLocked([], false)).toBe(false)
  })
})

describe('P0-07: TextEditOverlay in-edit undo/redo stack', () => {
  let mounted: { root: Root; container: HTMLElement } | null = null

  afterEach(() => {
    mounted?.root.unmount()
    mounted?.container.remove()
    mounted = null
    document.body.innerHTML = ''
    window.getSelection()?.removeAllRanges()
  })

  function mountEditor(text = 'hello world') {
    const node = {
      sourceId: 't1',
      type: 'shape',
      box: { x: 10, y: 10, w: 300, h: 100, rotationDeg: 0 },
      text: {
        lines: [
          {
            paraStart: true,
            align: 'left',
            top: 0,
            height: 24,
            baselineY: 20,
            runs: [
              {
                text,
                fontFamily: 'Arial',
                fontSizePx: 20,
                color: '#000000',
                x: 0,
                baselineY: 20,
                widthPx: 100,
              },
            ],
          },
        ],
      },
    } as unknown as ShapeRenderNode

    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    mounted = { root, container }
    flushSync(() =>
      root.render(
        createElement(TextEditOverlay, {
          node,
          scale: 1,
          onCommit: vi.fn(),
          onCancel: vi.fn(),
        }),
      ),
    )
    const editor = container.querySelector('.slide-text-editor') as HTMLElement
    editor.focus()
    return editor
  }

  function selectAllIn(editor: HTMLElement) {
    const range = document.createRange()
    range.selectNodeContents(editor)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)
  }

  it('undoes and redoes run marks, paragraph bullets, case cycling, and Tab indent via Ctrl+Z / Ctrl+Y', () => {
    Object.defineProperty(navigator, 'platform', { value: 'Win32', configurable: true })
    const editor = mountEditor('hello world')
    const initialHtml = editor.innerHTML

    // 1. Apply paragraph bullet
    selectAllIn(editor)
    expect(applySelectionParagraphFormat({ bullet: 'char' })).toBe(true)
    const afterBulletHtml = editor.innerHTML
    expect(afterBulletHtml).not.toBe(initialHtml)

    // 2. Apply run mark (all-caps)
    selectAllIn(editor)
    expect(applySelectionRunMarks({ cap: 'all' })).toBe(true)
    const afterCapHtml = editor.innerHTML
    expect(afterCapHtml).not.toBe(afterBulletHtml)

    // 3. Cycle case via Shift+F3 helper
    selectAllIn(editor)
    expect(cycleSelectionCase()).toBe(true)
    expect(editor.textContent).toBe('Hello World')
    const afterCaseHtml = editor.innerHTML

    // Undo step 3 (case) -> back to afterCapHtml via Ctrl+Z keydown
    flushSync(() => {
      editor.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true }),
      )
    })
    expect(editor.innerHTML).toBe(afterCapHtml)

    // Undo step 2 (cap) -> back to afterBulletHtml
    flushSync(() => {
      editor.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true }),
      )
    })
    expect(editor.innerHTML).toBe(afterBulletHtml)

    // Undo step 1 (bullet) -> back to initialHtml
    flushSync(() => {
      editor.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true }),
      )
    })
    expect(editor.innerHTML).toBe(initialHtml)

    // Redo via Ctrl+Y -> back to afterBulletHtml
    flushSync(() => {
      editor.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'y', ctrlKey: true, bubbles: true, cancelable: true }),
      )
    })
    expect(editor.innerHTML).toBe(afterBulletHtml)

    // Redo via Ctrl+Shift+Z -> back to afterCapHtml, then afterCaseHtml
    flushSync(() => {
      editor.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'Z',
          ctrlKey: true,
          shiftKey: true,
          bubbles: true,
          cancelable: true,
        }),
      )
    })
    expect(editor.innerHTML).toBe(afterCapHtml)
    expect(redoEditor(editor)).toBe(true)
    expect(editor.innerHTML).toBe(afterCaseHtml)
    expect(undoEditor(editor)).toBe(true)
    expect(editor.innerHTML).toBe(afterCapHtml)
  })

  it('cycles text through Title -> UPPER -> lower with cycleCaseText', () => {
    expect(cycleCaseText('hello world')).toBe('Hello World')
    expect(cycleCaseText('Hello World')).toBe('HELLO WORLD')
    expect(cycleCaseText('HELLO WORLD')).toBe('hello world')
  })

  it('records Tab indent and Shift+Enter soft break as undoable steps', () => {
    const editor = mountEditor('item one')
    initEditorHistory(editor)
    const before = editor.innerHTML

    selectAllIn(editor)
    flushSync(() => {
      editor.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'Tab',
          shiftKey: false,
          bubbles: true,
          cancelable: true,
        }),
      )
    })
    // Shift+Enter soft break
    const range = document.createRange()
    range.selectNodeContents(editor)
    range.collapse(false)
    window.getSelection()!.removeAllRanges()
    window.getSelection()!.addRange(range)
    flushSync(() => {
      editor.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'Enter',
          shiftKey: true,
          bubbles: true,
          cancelable: true,
        }),
      )
    })
    expect(editor.textContent).toContain('\n')
    expect(undoEditor(editor)).toBe(true)
    expect(editor.textContent).not.toContain('\n')
    // Undo back to initial state
    undoEditor(editor)
    expect(editor.innerHTML).toBe(before)
  })
})

describe('P0-10 & P0-15b: Windows shortcuts, Ctrl+K hyperlink, and CJK IME auto-enter', () => {
  beforeEach(() => {
    vi.restoreAllMocks()
    document.body.innerHTML = ''
    window.getSelection()?.removeAllRanges()
  })

  function makeCtx(over: Record<string, unknown> = {}): ActionCtx {
    return {
      slideShow: false,
      presenter: false,
      editing: null,
      editingCell: null,
      selectedIds: ['s1'],
      slide: { nodes: [] },
      slides: [{}, {}],
      current: 0,
      selectedSlides: [0],
      masterItems: null,
      inkTool: 'select',
      viewMode: 'normal',
      brushMode: null,
      animPainter: null,
      enteredGroupId: null,
      overlayOpen: false,
      readOnly: false,
      cropTarget: null,
      findNodeCtx: () => null,
      setFindOpen: vi.fn(),
      setEditing: vi.fn(),
      openAskPopover: vi.fn(),
      toggleGuides: vi.fn(),
      toggleGrid: vi.fn(),
      setAnimPainter: vi.fn(),
      setStatus: vi.fn(),
      applySlide: vi.fn(),
      ...over,
    } as unknown as ActionCtx
  }

  const winKey = (key: string, init: KeyboardEventInit = {}) =>
    new KeyboardEvent('keydown', { key, cancelable: true, ...init })

  it('binds Ctrl+K and Cmd+K to Insert/Edit Hyperlink instead of AI Ask Popover', () => {
    const spy = vi.spyOn(insertActions, 'openLinkDialog').mockResolvedValue(undefined)
    const ctx = makeCtx({ selectedIds: ['s1'] })

    const eWin = winKey('k', { ctrlKey: true })
    handleGlobalKeydown(ctx, eWin, 'Win32')
    expect(eWin.defaultPrevented).toBe(true)
    expect(spy).toHaveBeenCalledTimes(1)
    expect(ctx.openAskPopover).not.toHaveBeenCalled()

    const eMac = winKey('k', { metaKey: true })
    handleGlobalKeydown(ctx, eMac, 'MacIntel')
    expect(eMac.defaultPrevented).toBe(true)
    expect(spy).toHaveBeenCalledTimes(2)
    expect(ctx.openAskPopover).not.toHaveBeenCalled()
  })

  it('allows Ctrl+F while editing text and binds Ctrl+H for Replace on Windows', async () => {
    const flushSpy = vi.spyOn(fileActions, 'flushActiveEdit').mockResolvedValue(undefined)
    const ctxEditing = makeCtx({ editing: { sourceId: 's1' } })
    const eFind = winKey('f', { ctrlKey: true })
    handleGlobalKeydown(ctxEditing, eFind, 'Win32')
    expect(eFind.defaultPrevented).toBe(true)
    await Promise.resolve()
    expect(flushSpy).toHaveBeenCalledWith(ctxEditing)
    expect(ctxEditing.setFindOpen).toHaveBeenCalledWith(true)

    const ctxIdle = makeCtx()
    const eReplace = winKey('h', { ctrlKey: true })
    handleGlobalKeydown(ctxIdle, eReplace, 'Win32')
    expect(eReplace.defaultPrevented).toBe(true)
    expect(ctxIdle.setFindOpen).toHaveBeenCalledWith(true)
  })

  it('dispatches Alt+F9, Shift+F9, Alt+F10, Ctrl+Alt+O, Ctrl+Alt+V, F7, Shift+F7, Ctrl+Shift+J, Alt+Shift+C', () => {
    const commands: CommandId[] = []
    const onCommand = (id: CommandId) => commands.push(id)
    const regroupSpy = vi.spyOn(arrangeActions, 'regroupSelected').mockResolvedValue(undefined)
    const animSpy = vi.spyOn(animationActions, 'toggleAnimPainter').mockImplementation(() => {})
    const ctx = makeCtx()

    handleGlobalKeydown(ctx, winKey('F9', { altKey: true }), 'Win32', onCommand)
    expect(ctx.toggleGuides).toHaveBeenCalledTimes(1)

    handleGlobalKeydown(ctx, winKey('F9', { shiftKey: true }), 'Win32', onCommand)
    expect(ctx.toggleGrid).toHaveBeenCalledTimes(1)

    handleGlobalKeydown(ctx, winKey('F10', { altKey: true }), 'Win32', onCommand)
    handleGlobalKeydown(ctx, winKey('o', { ctrlKey: true, altKey: true }), 'Win32', onCommand)
    handleGlobalKeydown(ctx, winKey('v', { ctrlKey: true, altKey: true }), 'Win32', onCommand)
    handleGlobalKeydown(ctx, winKey('F7'), 'Win32', onCommand)
    handleGlobalKeydown(ctx, winKey('F7', { shiftKey: true }), 'Win32', onCommand)
    expect(commands).toEqual([
      'selection-pane',
      'zoom-fit',
      'paste-special',
      'spelling',
      'thesaurus',
    ])

    handleGlobalKeydown(ctx, winKey('J', { ctrlKey: true, shiftKey: true }), 'Win32', onCommand)
    expect(regroupSpy).toHaveBeenCalledTimes(1)

    handleGlobalKeydown(ctx, winKey('C', { altKey: true, shiftKey: true }), 'Win32', onCommand)
    expect(animSpy).toHaveBeenCalledTimes(1)
  })

  it('routes Ctrl+Shift+]/[ and Ctrl+]/[ to z-order on Windows canvas, keeping Ctrl+]/[ font size while editing', () => {
    const reorderSpy = vi.spyOn(arrangeActions, 'reorderSelected').mockResolvedValue(undefined)
    const fontSpy = vi.spyOn(styleActions, 'onFontSizeStep').mockImplementation(() => {})
    const ctx = makeCtx({ selectedIds: ['s1'] })

    handleGlobalKeydown(ctx, winKey(']', { ctrlKey: true, shiftKey: true }), 'Win32')
    handleGlobalKeydown(ctx, winKey('[', { ctrlKey: true, shiftKey: true }), 'Win32')
    handleGlobalKeydown(ctx, winKey(']', { ctrlKey: true }), 'Win32')
    handleGlobalKeydown(ctx, winKey('[', { ctrlKey: true }), 'Win32')
    expect(reorderSpy.mock.calls.map((c) => c[2])).toEqual(['front', 'back', 'forward', 'backward'])
    expect(fontSpy).not.toHaveBeenCalled()

    // While inside the text editor on Windows, Ctrl+] still adjusts font size by +1pt
    const editor = document.createElement('div')
    editor.className = 'slide-text-editor'
    editor.contentEditable = 'true'
    document.body.appendChild(editor)
    editor.focus()
    const editCtx = makeCtx({ editing: { sourceId: 's1' }, selectedIds: ['s1'] })
    handleGlobalKeydown(editCtx, winKey(']', { ctrlKey: true }), 'Win32')
    expect(fontSpy).toHaveBeenCalledWith(editCtx, { dir: 1, mode: 'point' })
  })

  it('cycles shape text case on Shift+F3', async () => {
    const editText = vi.fn(async () => ({ nodes: [] }))
    vi.stubGlobal('window', {
      ...window,
      slidesApi: { editText },
    })
    const shapeNode = {
      sourceId: 's1',
      type: 'shape',
      box: { x: 0, y: 0, w: 100, h: 50, rotationDeg: 0 },
      text: {
        lines: [
          {
            paraStart: true,
            align: 'left',
            runs: [{ text: 'hello world', fontSizePx: 24, bold: true }],
          },
        ],
      },
    }
    const ctx = makeCtx({
      selectedIds: ['s1'],
      findNodeCtx: () => ({ node: shapeNode }),
    })
    const e = winKey('F3', { shiftKey: true })
    handleGlobalKeydown(ctx, e, 'Win32')
    expect(e.defaultPrevented).toBe(true)
    await vi.waitFor(() => expect(editText).toHaveBeenCalledTimes(1))
    expect(editText).toHaveBeenCalledWith(
      expect.objectContaining({
        slideIndex: 0,
        sourceId: 's1',
        paragraphs: [
          expect.objectContaining({
            runs: [expect.objectContaining({ text: 'Hello World', bold: true })],
          }),
        ],
      }),
    )
    vi.unstubAllGlobals()
  })

  it('duplicates selected slides on Ctrl+D when the thumbnail rail has focus', () => {
    const dupSpy = vi.spyOn(slideActions, 'duplicateSlides').mockResolvedValue(undefined)
    const rail = document.createElement('div')
    rail.className = 'slide-list'
    rail.tabIndex = 0
    document.body.appendChild(rail)
    rail.focus()

    const ctx = makeCtx({ selectedIds: [], selectedSlides: [0, 1] })
    const e = winKey('d', { ctrlKey: true })
    handleGlobalKeydown(ctx, e, 'Win32')
    expect(e.defaultPrevented).toBe(true)
    expect(dupSpy).toHaveBeenCalledWith(ctx, [0, 1])
  })

  it('P0-15b: enters text edit mode immediately on CJK IME Process / isComposing without preventDefault', () => {
    const shapeNode = { sourceId: 'txt1', type: 'shape' }
    const ctx = makeCtx({
      selectedIds: ['txt1'],
      findNodeCtx: () => ({ node: shapeNode }),
    })

    const eProcess = winKey('Process')
    handleGlobalKeydown(ctx, eProcess, 'Win32')
    expect(eProcess.defaultPrevented).toBe(false)
    expect(ctx.setEditing).toHaveBeenCalledWith({ sourceId: 'txt1', selectAll: true })

    const ctx2 = makeCtx({
      selectedIds: ['txt1'],
      findNodeCtx: () => ({ node: shapeNode }),
    })
    const eComp = new KeyboardEvent('keydown', {
      key: 'Unidentified',
      isComposing: true,
      cancelable: true,
    })
    handleGlobalKeydown(ctx2, eComp, 'Win32')
    expect(eComp.defaultPrevented).toBe(false)
    expect(ctx2.setEditing).toHaveBeenCalledWith({ sourceId: 'txt1', selectAll: true })
  })
})

describe('P0-15c & P0-16: Home Ribbon Paragraph strip, PrintDialog layout, and Status Bar Zoom % click', () => {
  it('surfaces core Paragraph buttons directly on Home Ribbon outside the dropdown', () => {
    const src = read('src/renderer/components/RibbonHomeTab.tsx')
    const start = src.indexOf("<Group label={t('ribbonGroupParagraph')}>")
    const drop = src.indexOf('className="rb-drop rb-para-drop"', start)
    expect(start).toBeGreaterThan(-1)
    expect(drop).toBeGreaterThan(start)
    const bandSlice = src.slice(start, drop)
    for (const key of [
      'ribbonBullets',
      'ribbonNumbering',
      'ribbonIndentDec',
      'ribbonIndentInc',
      'ribbonLineSpacing',
      'ribbonAlignLeft',
      'ribbonAlignCenter',
      'ribbonAlignRight',
      'ribbonAlignJustify',
    ]) {
      expect(bandSlice, key).toContain(key)
    }
  })

  it('places PrintDialog settings (.print-options) on the left and preview (.print-preview-pane) on the right', () => {
    const src = read('src/renderer/components/PrintDialog.tsx')
    const body = src.indexOf('className="print-dialog-body"')
    const options = src.indexOf('className="print-options"', body)
    const preview = src.indexOf('className="print-preview-pane"', body)
    expect(options).toBeGreaterThan(body)
    expect(preview).toBeGreaterThan(options)
  })

  it('opens ViewZoomDialog on single-click of the status bar Zoom % button', () => {
    const src = read('src/renderer/App.tsx')
    expect(src).toContain('onOpenZoomDialog={() => setViewZoomOpen(true)}')
    const zc = src.slice(src.indexOf('function ZoomControls('))
    expect(zc).toContain('className="zoom-value"')
    expect(zc).toContain('onClick={onOpenZoomDialog}')
  })
})
