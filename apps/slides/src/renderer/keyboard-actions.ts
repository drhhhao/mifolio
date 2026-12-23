/**
 * Global keyboard shortcuts extracted from App.tsx: ⌘Z undo, ⌘F
 * find, zoom, element clipboard, format painter, selection cycling, nudging…
 * The handler reads the latest App state through ActionCtx, so App attaches it
 * once with an empty dependency list.
 */
import { flushSync } from 'react-dom'
import { isCommandKey } from '@mifolio/ui/command-key'
import type { ShapeRenderNode } from '@mifolio/pptx-render'
import type { CommandId } from '../shared/commands'
import { nextTabStop, tabStops } from './tab-walk'
import { cellAt, stepRange, type RangeStep } from './table-range'
import { deleteSelectedVertex } from './edit-points-actions'
import { moveBack, type Matrix } from './crop-frame'
import { groupsMatrix, inFlippedGroup, memberSlideBox } from './group-members'
import type { FontSizeStep } from '@mifolio/pptx-ops/font-size'
import type { ActionCtx, EditingState } from './action-context'
import type { EditParagraph, EditRun, EditTransformMultiOp } from '../shared/ipc'
import { FIT_WIDTH } from './app-constants'
import { arrowMove, scaleAboutCenter, type KeyBox } from './arrow-keys'
import { isConnectorNode, isEditableText } from './konva-adapter'
import * as clipboardActions from './clipboard-actions'
import * as arrangeActions from './arrange-actions'
import * as insertActions from './insert-actions'
import * as slideActions from './slide-actions'
import * as showActions from './show-actions'
import * as styleActions from './style-actions'
import { canSmartArtAction, diagramOf, smartArtNodeAction } from './smartart-design'
import * as tableActions from './table-actions'
import { deleteAnimations, selectedAnimRows, toggleAnimPainter } from './animation-actions'
import { flushActiveEdit } from './file-actions'
import { inSmartArtItem } from './active-edit'
import { shouldRouteHistoryToDeck } from './undo-routing'
import { rangeSelection } from '../shared/slide-selection'
import { nextPreset, prevPreset } from './zoom-steps'
import { hasRepeatableAction, repeatLastAction } from './repeat-action'
import { cycleSelectionCase, nextCaseTarget, transformCaseChunk } from './TextEditOverlay'

/** Whether focus is in a text input (input/textarea/contentEditable) — these cases use native undo/delete */
export function inTextField(): boolean {
  const el = document.activeElement as HTMLElement | null
  return !!el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable)
}

/** The text edit overlay (shape text or table cell) is the one contentEditable the format shortcuts act in */
export function inEditorOverlay(): boolean {
  return !!document.activeElement?.closest('.slide-text-editor')
}

/** Text of the slide is being typed: shape text, a table cell or a SmartArt item */
export function typingSlideText(ctx: ActionCtx): boolean {
  return (!!(ctx.editing || ctx.editingCell) && inEditorOverlay()) || inSmartArtItem()
}

const ALIGN_KEYS: Record<string, 'left' | 'center' | 'right' | 'justify'> = {
  l: 'left',
  e: 'center',
  r: 'right',
  j: 'justify',
}

const TOGGLE_KEYS: Record<string, 'bold' | 'italic' | 'underline'> = {
  b: 'bold',
  i: 'italic',
  u: 'underline',
}

/** ⌘]/⌘[ = ±1 pt; ⇧⌘> / ⇧⌘< = next/previous ladder rung (key is layout-resolved, so '.'/',' and code cover keyboards where Shift yields no '>'/'<') */
function fontSizeStepFor(e: KeyboardEvent): FontSizeStep | null {
  if (!e.shiftKey) {
    if (e.key === ']' || e.code === 'BracketRight') return { dir: 1, mode: 'point' }
    if (e.key === '[' || e.code === 'BracketLeft') return { dir: -1, mode: 'point' }
    return null
  }
  if (e.key === '>' || e.key === '.' || e.code === 'Period') return { dir: 1, mode: 'ladder' }
  if (e.key === '<' || e.key === ',' || e.code === 'Comma') return { dir: -1, mode: 'ladder' }
  return null
}

/** PowerPoint deletes/cuts/copies whole slides only while the thumbnail pane, outline pane or sorter has keyboard focus */
export function slideRailHasFocus(): boolean {
  return !!document.activeElement?.closest('.slide-list, .outline-pane, .sorter-view')
}

const ARROW_STEPS: Record<string, RangeStep | undefined> = {
  ArrowLeft: 'left',
  ArrowRight: 'right',
  ArrowUp: 'up',
  ArrowDown: 'down',
}

/**
 * How a key pressed on a lone selected text shape opens the edit session (PowerPoint):
 * a printable character replaces the whole text, Enter selects all of it, F2 leaves the
 * caret after it. An IME start key ('Process' or isComposing) also enters edit mode
 * immediately without calling preventDefault so the IME composition lands inside the shape.
 */
function editEntry(
  e: KeyboardEvent,
  ctx: ActionCtx,
): { state: Partial<EditingState>; preventDefault: boolean } | null {
  if (e.metaKey || e.ctrlKey || e.altKey) return null
  if (e.defaultPrevented || ctx.masterItems || ctx.viewMode === 'reading' || ctx.readOnly)
    return null
  if (e.key === 'Process' || e.isComposing)
    return { state: { selectAll: true }, preventDefault: false }
  if (e.key.length === 1) return { state: { replaceWith: e.key }, preventDefault: true }
  if (e.key !== 'Enter' && e.key !== 'F2') return null
  if (e.shiftKey) return null
  return { state: e.key === 'Enter' ? { selectAll: true } : {}, preventDefault: true }
}

/** Shift+F3 on selected shape(s): cycle text case of all runs while preserving run formatting. */
async function cycleSelectedShapeCase(ctx: ActionCtx): Promise<void> {
  if (!ctx.slide || ctx.selectedIds.length === 0) return
  const updates: Array<{ sourceId: string; groupId?: string; paragraphs: EditParagraph[] }> = []

  for (const id of ctx.selectedIds) {
    const resolved = ctx.findNodeCtx(id)
    const node = resolved?.node
    if (!node || (node.type !== 'shape' && node.type !== 'text')) continue
    const shape = node as ShapeRenderNode
    const lines = shape.text?.lines ?? []
    if (!lines.length) continue

    const fullText = lines
      .flatMap((l) => l.runs.filter((r) => !r.isBullet).map((r) => r.text))
      .join('\n')
    const target = nextCaseTarget(fullText)
    if (!target) continue

    const paraGroups: (typeof lines)[number][][] = []
    for (const line of lines) {
      if (line.paraStart !== false || paraGroups.length === 0) paraGroups.push([line])
      else paraGroups[paraGroups.length - 1]!.push(line)
    }

    const paragraphs: EditParagraph[] = paraGroups.map((group, pi) => {
      const firstLine = group[0]!
      const state = { atWordStart: true }
      const runs: EditRun[] = []
      for (const line of group) {
        for (const r of line.runs) {
          if (r.isBullet) continue
          const run: EditRun = {
            text: transformCaseChunk(r.text, target, state),
            ...(r.bold != null ? { bold: r.bold } : {}),
            ...(r.italic != null ? { italic: r.italic } : {}),
            ...(r.underline != null ? { underline: r.underline } : {}),
            ...(r.fontFamily ? { fontFamily: r.fontFamily } : {}),
            ...(r.fontSizePx
              ? { fontSize: Math.round(((r.fontSizePx * 72) / 96) * 100) / 100 }
              : {}),
            ...(r.color ? { color: r.color } : {}),
            ...(r.srcRunIdx != null ? { srcRun: r.srcRunIdx } : {}),
          }
          runs.push(run)
        }
      }
      if (runs.length === 0) runs.push({ text: '' })
      return {
        runs,
        ...(firstLine.align ? { align: firstLine.align } : {}),
        srcPara: pi,
      }
    })

    updates.push({
      sourceId: id,
      ...(resolved.groupId ? { groupId: resolved.groupId } : {}),
      paragraphs,
    })
  }

  if (!updates.length) return
  const opened = updates.length > 1 ? await window.slidesApi.beginHistoryBatch?.() : false
  let latest = null
  try {
    for (const u of updates) {
      const updated = await window.slidesApi.editText({
        slideIndex: ctx.current,
        sourceId: u.sourceId,
        paragraphs: u.paragraphs,
        ...(u.groupId ? { groupId: u.groupId } : {}),
      })
      if (updated) latest = updated
    }
  } finally {
    if (opened) await window.slidesApi.endHistoryBatch?.()
  }
  if (latest) ctx.applySlide(ctx.current, latest)
}

function openFindOrReplace(ctx: ActionCtx): void {
  if (ctx.editing || ctx.editingCell) {
    void flushActiveEdit(ctx).then(() => ctx.setFindOpen(true))
  } else {
    ctx.setFindOpen(true)
  }
}

// Shortcuts: ⌘/Ctrl+Z undo, ⇧⌘Z / Ctrl+Y redo, ⌘/Ctrl+=/-/0 zoom,
// Delete/Backspace delete selection, arrow keys nudge selection
export function handleGlobalKeydown(
  ctx: ActionCtx,
  e: KeyboardEvent,
  platform = navigator.platform,
  onCommand?: (id: CommandId) => void,
): void {
  if (ctx.slideShow || ctx.presenter) return // In show/presenter view: navigation keys are handled by those views
  const mac = /mac/i.test(platform)
  // ⌘ on the Mac, Ctrl elsewhere: Control stays with the Mac's text keys (⌃E end of line…)
  const mod = isCommandKey(e, mac)
  const inField = inTextField()
  const { editing, selectedIds, slide } = ctx
  // Alt+F5: Presenter View from beginning (Windows/Linux PowerPoint);
  // F5: Slide Show from start; Shift+F5: Slide Show from current slide
  if (e.key === 'F5' && !mod) {
    if (e.altKey && !e.shiftKey && !mac) {
      e.preventDefault()
      showActions.startPresenterView(ctx, true)
      return
    }
    if (!e.altKey) {
      e.preventDefault()
      showActions.startSlideShow(ctx, !e.shiftKey)
      return
    }
  }
  // File shortcuts (renderer fallback for silent/menuless windows + Windows F12 Office chords):
  // Ctrl+S Save, Ctrl+Shift+S Save As, F12 Save As, Shift+F12 Save, Ctrl+F12 Open, Ctrl+Shift+F12 Print, Ctrl+N New
  if (mod && !e.altKey && (e.key === 's' || e.key === 'S')) {
    if (!e.defaultPrevented) {
      e.preventDefault()
      onCommand?.(e.shiftKey ? 'save-as' : 'save')
      return
    }
  }
  if (e.key === 'F12' && !e.altKey && !e.defaultPrevented) {
    if (!mod && !e.shiftKey) {
      e.preventDefault()
      onCommand?.('save-as')
      return
    }
    if (!mod && e.shiftKey) {
      e.preventDefault()
      onCommand?.('save')
      return
    }
    if (mod && !e.shiftKey) {
      e.preventDefault()
      onCommand?.('open')
      return
    }
    if (mod && e.shiftKey) {
      e.preventDefault()
      onCommand?.('print')
      return
    }
  }
  if (!mac && mod && !e.altKey && !e.shiftKey && (e.key === 'n' || e.key === 'N')) {
    if (!editing && !inField && !e.defaultPrevented) {
      e.preventDefault()
      void window.slidesApi.newPresentation?.()
      return
    }
  }
  if (mod && !e.altKey && !e.shiftKey && (e.key === 'o' || e.key === 'O')) {
    if (!editing && !inField && !e.defaultPrevented) {
      e.preventDefault()
      onCommand?.('open')
      return
    }
  }
  // PowerPoint for macOS: ⌘+Enter starts from the current slide. Keep
  // Ctrl+Enter untouched on Windows, where PowerPoint uses it to move between
  // placeholders (and Shift+F5 already starts from the current slide).
  if (
    /mac/i.test(platform) &&
    e.metaKey &&
    !e.ctrlKey &&
    !e.altKey &&
    !e.shiftKey &&
    e.key === 'Enter'
  ) {
    // from the text being typed the show starts too, once that text is committed
    const typing = typingSlideText(ctx)
    if (ctx.cropTarget || (!typing && (e.defaultPrevented || editing || inField))) return
    e.preventDefault()
    showActions.startSlideShow(ctx, false)
    return
  }
  // PowerPoint's new-slide chord: Ctrl+M on Windows, ⇧⌘N on mac. The renderer sees ⌘M
  // before the menu accelerator (measured), so it must stay untouched there for Minimize.
  // Commits an open text edit and the notes draft first, in save()'s order.
  if (
    mod &&
    !e.altKey &&
    ((!mac && !e.shiftKey && (e.key === 'm' || e.key === 'M')) ||
      (mac && e.metaKey && e.shiftKey && (e.key === 'n' || e.key === 'N')))
  ) {
    if (e.defaultPrevented || ctx.viewMode === 'reading' || ctx.masterItems || ctx.cropTarget)
      return
    e.preventDefault()
    void flushActiveEdit(ctx)
      .then(() => ctx.flushNotes())
      .then(() => slideActions.addSlide(ctx))
    return
  }
  // Undo/redo (menu accelerators normally intercept; fallback for shell/menuless scenarios)
  if (mod && !e.altKey && (e.key === 'z' || e.key === 'Z')) {
    if (editing || (inField && !shouldRouteHistoryToDeck(e.target as HTMLElement))) return
    e.preventDefault()
    void (e.shiftKey ? ctx.redo() : ctx.undo())
    return
  }
  if (mod && !e.altKey && !e.shiftKey && (e.key === 'y' || e.key === 'Y')) {
    if (editing || (inField && !shouldRouteHistoryToDeck(e.target as HTMLElement))) return
    e.preventDefault()
    if (ctx.canRedo !== false) {
      void ctx.redo()
    } else if (
      !ctx.masterItems &&
      ctx.viewMode !== 'reading' &&
      !ctx.cropTarget &&
      !ctx.readOnly &&
      hasRepeatableAction()
    ) {
      repeatLastAction(ctx)
    }
    return
  }
  // F4: Repeat last action (PowerPoint Windows/Linux)
  if (
    !mod &&
    !e.altKey &&
    !e.shiftKey &&
    e.key === 'F4' &&
    !editing &&
    !inField &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget &&
    !ctx.readOnly
  ) {
    if (hasRepeatableAction()) {
      e.preventDefault()
      repeatLastAction(ctx)
      return
    }
  }
  // ⌘F / Ctrl+F find (also allowed while editing text — commits active edit first)
  // ⇧⌘F is the menu bar's Bring to Front on macOS
  if (mod && !e.altKey && !(mac && e.shiftKey) && (e.key === 'f' || e.key === 'F')) {
    if (ctx.masterItems) return
    e.preventDefault()
    openFindOrReplace(ctx)
    return
  }
  // Ctrl+H (Windows) / ⇧⌘H (macOS): Find & Replace
  if (
    mod &&
    !e.altKey &&
    ((!mac && !e.shiftKey) || (mac && e.shiftKey)) &&
    (e.key === 'h' || e.key === 'H')
  ) {
    if (ctx.masterItems) return
    e.preventDefault()
    openFindOrReplace(ctx)
    return
  }
  // Ctrl+K / Cmd+K: Insert or Edit Hyperlink (in text editor or on a selected shape)
  if (mod && !e.altKey && !e.shiftKey && (e.key === 'k' || e.key === 'K')) {
    const inEditor = !!(editing || ctx.editingCell) && inEditorOverlay()
    if (
      e.defaultPrevented ||
      ctx.masterItems ||
      ctx.viewMode === 'reading' ||
      ctx.cropTarget ||
      ctx.readOnly
    )
      return
    if (!inEditor && (inField || selectedIds.length === 0)) return
    e.preventDefault()
    void insertActions.openLinkDialog(ctx)
    return
  }
  // Alt+F9: toggle Guides; Shift+F9: toggle Gridlines (Windows PowerPoint shortcuts)
  if (!mod && e.key === 'F9' && ctx.slide && !ctx.masterItems) {
    if (e.altKey && !e.shiftKey) {
      e.preventDefault()
      ctx.toggleGuides()
      return
    }
    if (e.shiftKey && !e.altKey) {
      e.preventDefault()
      ctx.toggleGrid()
      return
    }
  }
  // Alt+F10: toggle Selection Pane
  if (!mod && e.altKey && !e.shiftKey && e.key === 'F10' && ctx.slide && !ctx.masterItems) {
    e.preventDefault()
    onCommand?.('selection-pane')
    return
  }
  // Ctrl+Alt+O: Fit to Window
  if (
    mod &&
    e.altKey &&
    !e.shiftKey &&
    (e.key === 'o' || e.key === 'O') &&
    ctx.slide &&
    !ctx.masterItems
  ) {
    e.preventDefault()
    onCommand?.('zoom-fit')
    return
  }
  // Ctrl+Alt+V: Paste Special
  if (
    mod &&
    e.altKey &&
    !e.shiftKey &&
    (e.key === 'v' || e.key === 'V') &&
    ctx.slide &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget &&
    !ctx.readOnly
  ) {
    e.preventDefault()
    onCommand?.('paste-special')
    return
  }
  // F7: Spelling; Shift+F7: Thesaurus
  if (!mod && !e.altKey && e.key === 'F7' && ctx.slide && !ctx.masterItems) {
    if (e.shiftKey) {
      e.preventDefault()
      onCommand?.('thesaurus')
      return
    }
    if (ctx.viewMode !== 'reading' && !ctx.cropTarget && !ctx.readOnly) {
      e.preventDefault()
      onCommand?.('spelling')
      return
    }
  }
  // Shift+F3: Change Case (in active text editor or on selected shapes)
  if (
    !mod &&
    !e.altKey &&
    e.shiftKey &&
    e.key === 'F3' &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget &&
    !ctx.readOnly
  ) {
    const inEditor = !!(editing || ctx.editingCell) && inEditorOverlay()
    if (inEditor) {
      e.preventDefault()
      cycleSelectionCase()
      return
    }
    if (!inField && selectedIds.length > 0) {
      e.preventDefault()
      void cycleSelectedShapeCase(ctx)
      return
    }
  }
  // ⌘P print
  if (mod && !e.altKey && !e.shiftKey && (e.key === 'p' || e.key === 'P')) {
    if (editing || inField) return
    e.preventDefault()
    ctx.setPrintDlgOpen(true)
    return
  }
  // Windows PowerPoint z-order shortcuts when objects are selected on canvas (not while editing text):
  // Ctrl+Shift+] Bring to Front, Ctrl+Shift+[ Send to Back, Ctrl+] Bring Forward, Ctrl+[ Send Backward
  if (
    !mac &&
    mod &&
    !e.altKey &&
    !e.defaultPrevented &&
    !editing &&
    !ctx.editingCell &&
    !inField &&
    selectedIds.length > 0 &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget &&
    !ctx.readOnly
  ) {
    const isRightBracket = e.key === ']' || e.key === '}' || e.code === 'BracketRight'
    const isLeftBracket = e.key === '[' || e.key === '{' || e.code === 'BracketLeft'
    if (isRightBracket || isLeftBracket) {
      e.preventDefault()
      const dir = isRightBracket
        ? e.shiftKey
          ? 'front'
          : 'forward'
        : e.shiftKey
          ? 'back'
          : 'backward'
      void arrangeActions.reorderSelected(ctx, selectedIds[0]!, dir)
      return
    }
  }
  // PowerPoint text formatting: ⌘L/E/R/J align, ⌘]/⌘[ ±1 pt, ⇧⌘>/⇧⌘< grow/shrink
  // font, ⌘B/I/U. Inside the edit overlay they hit the selection (B/I/U stay
  // native there); with shapes selected they change the whole shapes; any other
  // field keeps its native keys.
  if (
    mod &&
    !e.altKey &&
    !e.defaultPrevented &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget
  ) {
    const inEditor = !!(editing || ctx.editingCell) && inEditorOverlay()
    if (inEditor || (!inField && selectedIds.length > 0)) {
      const lower = e.key.toLowerCase()
      const align = e.shiftKey ? undefined : ALIGN_KEYS[lower]
      if (align) {
        e.preventDefault()
        styleActions.onAlign(ctx, align)
        return
      }
      const step = fontSizeStepFor(e)
      if (step) {
        e.preventDefault()
        styleActions.onFontSizeStep(ctx, step)
        return
      }
      const toggle = e.shiftKey ? undefined : TOGGLE_KEYS[lower]
      if (toggle && !inEditor) {
        e.preventDefault()
        styleActions.onTextToggle(ctx, toggle)
        return
      }
    }
  }
  // Zoom shortcut fallback
  if (mod && !inField && (e.key === '=' || e.key === '+')) {
    e.preventDefault()
    ctx.setZoom(nextPreset)
    return
  }
  if (mod && !inField && e.key === '-') {
    e.preventDefault()
    ctx.setZoom(prevPreset)
    return
  }
  if (mod && !inField && e.key === '0') {
    e.preventDefault()
    ctx.setZoom(1)
    return
  }
  if (editing || inField) return
  // Alt+Shift+C: Animation Painter (Windows PowerPoint shortcut)
  if (
    !mod &&
    e.altKey &&
    e.shiftKey &&
    (e.key === 'c' || e.key === 'C') &&
    ctx.slide &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget &&
    !ctx.readOnly
  ) {
    e.preventDefault()
    toggleAnimPainter(ctx)
    return
  }
  // Ctrl+Shift+J: Regroup (Windows PowerPoint shortcut)
  if (
    mod &&
    !e.altKey &&
    e.shiftKey &&
    (e.key === 'j' || e.key === 'J') &&
    ctx.slide &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget &&
    !ctx.readOnly
  ) {
    e.preventDefault()
    void arrangeActions.regroupSelected(ctx)
    return
  }
  // ⌘C/⌘X with text dragged in plain DOM (e.g. AI panel, focus on body): let the
  // native copy run instead of hijacking it for the slide/element clipboard
  if (mod && !e.altKey && !e.shiftKey && ['c', 'C', 'x', 'X'].includes(e.key)) {
    const sel = window.getSelection()
    if (sel && !sel.isCollapsed) return
  }
  // An open overlay (menu, dialog, popover, crop, media, draw mode) owns Escape outright
  if (e.key === 'Escape' && ctx.overlayOpen) return
  // Esc: drop the ink pen/highlighter/eraser back to the select tool (PowerPoint behavior)
  if (e.key === 'Escape' && ctx.inkTool !== 'select') {
    e.preventDefault()
    ctx.setInkTool('select')
    return
  }
  // Esc: exit format painter continuous mode
  if (e.key === 'Escape' && ctx.brushMode) {
    e.preventDefault()
    ctx.setBrushMode(null)
    ctx.setStatus('')
    return
  }
  if (e.key === 'Escape' && ctx.animPainter) {
    e.preventDefault()
    ctx.setAnimPainter(null)
    ctx.setStatus('')
    return
  }
  if (e.key === 'Escape' && ctx.editPointsTarget) {
    e.preventDefault()
    ctx.setEditPointsTarget(null)
    return
  }
  // Edit Points: Delete removes the selected vertex, not the shape
  if ((e.key === 'Delete' || e.key === 'Backspace') && ctx.editPointsTarget?.vertex != null) {
    e.preventDefault()
    deleteSelectedVertex(ctx)
    return
  }
  // Element clipboard (text editing uses the native clipboard, not intercepted).
  // ⌃⌘V is the menu's Paste Special, not a paste.
  if (mod && !e.altKey && !(e.metaKey && e.ctrlKey) && (e.key === 'v' || e.key === 'V')) {
    if (e.shiftKey) {
      // ⌘⇧V: paste format
      e.preventDefault()
      void clipboardActions.pasteFormat(ctx)
      return
    }
    e.preventDefault()
    void clipboardActions.pasteClipboard(ctx)
    return
  }
  // Cells picked in a table: arrows and Tab move the pick, Shift+arrow extends it, Enter or
  // F2 opens the cell, a typed character opens it and replaces its text, Esc drops the pick
  // and leaves the table selected, Delete empties the cells. A ribbon control with the focus keeps the keys it navigates and acts with
  const range = ctx.tableRange
  const tbl = range && slide?.nodes.find((n) => n.sourceId === range.sourceId)
  const onCanvas = document.activeElement === document.body
  if (range && tbl?.type === 'table' && !mod && !e.altKey && !inField) {
    const step = ARROW_STEPS[e.key]
    if (step && onCanvas) {
      e.preventDefault()
      ctx.setTableRange(stepRange(tbl.cells, range, step, e.shiftKey))
      return
    }
    if (e.key === 'Tab' && onCanvas) {
      e.preventDefault()
      void tableActions.tabPick(ctx, e.shiftKey ? -1 : 1)
      return
    }
    if ((e.key === 'Enter' || e.key === 'F2') && onCanvas) {
      e.preventDefault()
      ctx.setEditing(null)
      ctx.setEditingCell({ sourceId: range.sourceId, ...range.focus })
      return
    }
    if (e.key.length === 1 && onCanvas && !ctx.masterItems && ctx.viewMode !== 'reading') {
      e.preventDefault()
      const cell = cellAt(tbl.cells, range.anchor) ?? range.anchor
      ctx.setEditing(null)
      ctx.setEditingCell({
        sourceId: range.sourceId,
        row: cell.row,
        col: cell.col,
        replaceWith: e.key,
      })
      return
    }
    if (e.key === 'Escape') {
      e.preventDefault()
      ctx.setTableRange(null)
      return
    }
    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault()
      void tableActions.clearTarget(ctx)
      return
    }
  }
  // Esc steps out of a pick inside a chart: the point, then its series, then the chart
  if (e.key === 'Escape' && ctx.chartPick) {
    e.preventDefault()
    const { sourceId, row, pt } = ctx.chartPick
    ctx.setChartPick(pt == null ? null : { sourceId, row })
    return
  }
  // Esc leaves the item picked inside a diagram and keeps the diagram selected
  if (e.key === 'Escape' && ctx.smartArtPick) {
    e.preventDefault()
    ctx.setSmartArtPick(null)
    return
  }
  // Esc deselects (PowerPoint), from a member of a group as well: not back to the group
  if (e.key === 'Escape' && !e.defaultPrevented && (selectedIds.length > 0 || ctx.enteredGroupId)) {
    e.preventDefault()
    ctx.setSelectedIds([])
    if (ctx.enteredGroupId) ctx.setEnteredGroupId(null)
    return
  }
  // Ctrl+Shift+D: Duplicate Slide on Windows/Linux (macOS leaves Shift+Cmd+D to the menu bar)
  if (!mac && mod && !e.altKey && e.shiftKey && (e.key === 'd' || e.key === 'D')) {
    if (ctx.masterItems || ctx.viewMode === 'reading' || ctx.cropTarget || ctx.readOnly) return
    e.preventDefault()
    const targets = ctx.selectedSlides.length ? ctx.selectedSlides : [ctx.current]
    void slideActions.duplicateSlides(ctx, targets)
    return
  }
  // Thumbnail pane / Slide Sorter: Ctrl+ArrowUp/Down moves selected slides by 1;
  // Ctrl+Shift+ArrowUp/Down moves to first/last; Enter inserts a new slide.
  if (
    slideRailHasFocus() &&
    !e.altKey &&
    !e.defaultPrevented &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget &&
    !ctx.readOnly &&
    ctx.slides.length > 0
  ) {
    if (mod && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) {
      e.preventDefault()
      const sel = [...new Set(ctx.selectedSlides.length ? ctx.selectedSlides : [ctx.current])].sort(
        (a, b) => a - b,
      )
      const insertAt = e.shiftKey
        ? e.key === 'ArrowUp'
          ? 0
          : ctx.slides.length
        : e.key === 'ArrowUp'
          ? Math.max(0, sel[0]! - 1)
          : Math.min(ctx.slides.length, sel[sel.length - 1]! + 2)
      void slideActions.moveSlidesTo(ctx, sel, insertAt)
      return
    }
    if (
      !mod &&
      !e.shiftKey &&
      e.key === 'Enter' &&
      document.activeElement?.closest('.slide-list, .sorter-view')
    ) {
      e.preventDefault()
      void flushActiveEdit(ctx)
        .then(() => ctx.flushNotes())
        .then(() => slideActions.addSlide(ctx))
      return
    }
  }
  // Typing / Enter / F2 / CJK IME directly on a selected text shape enters editing
  if (selectedIds.length === 1 && document.activeElement === document.body) {
    const entry = editEntry(e, ctx)
    const ctx0 = entry && ctx.findNodeCtx(selectedIds[0]!)
    const n0 = ctx0?.node
    // the text overlay cannot follow a flipped group
    const upright = !ctx0?.groups || !inFlippedGroup(ctx0.groups)
    if (entry && n0 && isEditableText(n0) && upright) {
      if (entry.preventDefault) e.preventDefault()
      const nextEditing: EditingState = {
        sourceId: n0.sourceId,
        ...entry.state,
        ...(ctx0.groupId ? { groupId: ctx0.groupId } : {}),
      }
      if (!entry.preventDefault) {
        // IME start: flush synchronously so TextEditOverlay mounts and takes focus before compositionstart
        flushSync(() => ctx.setEditing(nextEditing))
      } else {
        ctx.setEditing(nextEditing)
      }
      return
    }
  }
  // Tab / Shift+Tab: walk the objects in z-order, a group's members after the group. Only take over when
  // focus is on the canvas/body, not hijacking focus navigation in ribbon controls etc.
  if (e.key === 'Tab' && !mod && !e.altKey && document.activeElement === document.body) {
    const last = selectedIds[selectedIds.length - 1]
    const current = last
      ? {
          id: last,
          ...(ctx.enteredGroupId && ctx.groupIdOf(last) ? { groupId: ctx.enteredGroupId } : {}),
        }
      : null
    const next = nextTabStop(tabStops(slide?.nodes ?? []), current, e.shiftKey ? -1 : 1)
    if (next) {
      e.preventDefault()
      // a member is selected inside its group; anything else is selected from outside one
      if ((next.groupId ?? null) !== ctx.enteredGroupId) ctx.setEnteredGroupId(next.groupId ?? null)
      ctx.setSelectedIds([next.id])
    }
    return
  }
  // ⌘A: every slide with the rail/sorter focused (PowerPoint), otherwise every
  // element on the page (excluding decoration layer/placeholder chips/full-page backgrounds)
  if (mod && !e.altKey && (e.key === 'a' || e.key === 'A')) {
    e.preventDefault()
    if (slideRailHasFocus() && ctx.slides.length > 0) {
      ctx.setSelectedSlides(rangeSelection(0, ctx.slides.length - 1))
      return
    }
    const ids = (slide?.nodes ?? [])
      .filter((n) => !n.decoration && !n.background && n.type !== 'placeholder-chip')
      .map((n) => n.sourceId)
    if (ids.length) ctx.setSelectedIds(ids)
    return
  }
  // Nothing selected: ↑/↓ and PageUp/PageDown switch slides from either the
  // canvas (body focus) or the thumbnail rail (PowerPoint behavior; mac
  // keyboards have no physical PageUp/PageDown). defaultPrevented skips events
  // already consumed by the reading view's capture-phase handler; the focus
  // check keeps ribbon widgets untouched.
  if (selectedIds.length === 0) {
    const railFocus = slideRailHasFocus()
    if (
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      ctx.slides.length > 0 &&
      (railFocus || document.activeElement === document.body) &&
      (e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'PageUp' || e.key === 'PageDown')
    ) {
      e.preventDefault()
      const delta = e.key === 'ArrowUp' || e.key === 'PageUp' ? -1 : 1
      const next = Math.max(0, Math.min(ctx.current + delta, ctx.slides.length - 1))
      ctx.setCurrent(next)
      ctx.setSelectedSlides([next])
      return
    }
    // PowerPoint: with no shape selected Delete takes the effects selected in the Animation Pane
    const animRows = ctx.animSelectionShown ? selectedAnimRows(ctx) : []
    if (
      !railFocus &&
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      !ctx.overlayOpen &&
      ctx.inkTool === 'select' &&
      ctx.viewMode !== 'reading' &&
      (window.getSelection()?.isCollapsed ?? true) &&
      animRows.length &&
      (e.key === 'Delete' || e.key === 'Backspace')
    ) {
      e.preventDefault()
      deleteAnimations(ctx, animRows)
      return
    }
    // Slide-level Delete/Backspace/⌘C/⌘X/Home/End only with the rail or sorter focused:
    // deselecting on the canvas and pressing Delete must not drop the slide.
    if (!railFocus) return
    // Home/End jump to the first/last slide; with Shift the range grows from the anchor (PowerPoint)
    if (
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      ctx.slides.length > 0 &&
      (e.key === 'Home' || e.key === 'End')
    ) {
      e.preventDefault()
      const edge = e.key === 'Home' ? 0 : ctx.slides.length - 1
      if (e.shiftKey) {
        ctx.setSelectedSlides(rangeSelection(ctx.current, edge))
      } else {
        ctx.setCurrent(edge)
        ctx.setSelectedSlides([edge])
      }
      return
    }
    // Delete/Backspace removes the selected slides (same action as the thumbnail
    // context menu; deleteSlides keeps ≥1 slide). Not while inking or in
    // reading view (both clear the selection), and not with plain-DOM text
    // dragged (AI panel): the key targets that text.
    if (
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      ctx.inkTool === 'select' &&
      ctx.viewMode !== 'reading' &&
      ctx.slides.length > 0 &&
      (window.getSelection()?.isCollapsed ?? true) &&
      (e.key === 'Delete' || e.key === 'Backspace')
    ) {
      e.preventDefault()
      void slideActions.deleteSlides(ctx, ctx.selectedSlides)
      return
    }
    if (mod && !e.altKey && !e.shiftKey && (e.key === 'c' || e.key === 'C')) {
      e.preventDefault()
      void clipboardActions.copySlides(ctx, ctx.selectedSlides)
    } else if (mod && !e.altKey && !e.shiftKey && (e.key === 'x' || e.key === 'X')) {
      e.preventDefault()
      void slideActions.cutSlides(ctx, ctx.selectedSlides)
    } else if (mod && !e.altKey && !e.shiftKey && (e.key === 'd' || e.key === 'D')) {
      if (ctx.masterItems || ctx.viewMode === 'reading' || ctx.cropTarget || ctx.readOnly) return
      e.preventDefault()
      void slideActions.duplicateSlides(ctx, ctx.selectedSlides)
    }
    return
  }
  if (mod && !e.altKey && (e.key === 'c' || e.key === 'C')) {
    if (e.shiftKey) {
      // ⌘⇧C: copy format
      e.preventDefault()
      clipboardActions.copyFormat(ctx)
      return
    }
    e.preventDefault()
    void clipboardActions.copySelected(ctx)
    return
  }
  if (mod && !e.altKey && (e.key === 'x' || e.key === 'X')) {
    e.preventDefault()
    void clipboardActions.cutSelected(ctx)
    return
  }
  // ⌘D / Ctrl+D duplicate in place (or duplicate slide when thumbnail rail is focused)
  // ⇧⌘D is the menu bar's Duplicate Slide on macOS
  if (mod && !e.altKey && !(mac && e.shiftKey) && (e.key === 'd' || e.key === 'D')) {
    if (!e.shiftKey && slideRailHasFocus()) {
      if (ctx.masterItems || ctx.viewMode === 'reading' || ctx.cropTarget || ctx.readOnly) return
      e.preventDefault()
      void slideActions.duplicateSlides(ctx, ctx.selectedSlides)
      return
    }
    e.preventDefault()
    void clipboardActions.duplicateSelected(ctx, selectedIds)
    return
  }
  // ⌘G group / ⌘⇧G ungroup
  if (mod && !e.altKey && (e.key === 'g' || e.key === 'G')) {
    e.preventDefault()
    if (e.shiftKey) void arrangeActions.ungroupSelected(ctx)
    else void arrangeActions.groupSelected(ctx)
    return
  }
  if (e.key === 'Delete' || e.key === 'Backspace') {
    e.preventDefault()
    // an item picked inside a diagram goes alone; the last one goes with its diagram
    if (canSmartArtAction(diagramOf(ctx.selectedNode), ctx.smartArtPick, 'delete'))
      void smartArtNodeAction(ctx, 'delete')
    else void clipboardActions.deleteSelected(ctx)
    return
  }
  // Option/Alt+Left/Right turns the selection 15 degrees, with Control one degree (PowerPoint)
  if (e.altKey) {
    const side = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0
    const turn = side * (e.ctrlKey ? 1 : 15)
    if (!turn || e.metaKey || e.shiftKey || ctx.masterItems || ctx.viewMode === 'reading') return
    e.preventDefault()
    const turned: EditTransformMultiOp['items'] = []
    for (const id of selectedIds) {
      const nodeCtx = ctx.findNodeCtx(id)
      // connectors and tables have no rotation handle either
      if (!nodeCtx || isConnectorNode(nodeCtx.node) || nodeCtx.node.type === 'table') continue
      const b = nodeCtx.node.box
      turned.push({
        sourceId: id,
        xPx: b.x,
        yPx: b.y,
        wPx: b.w,
        hPx: b.h,
        rotationDeg: ((((b.rotationDeg ?? 0) + turn) % 360) + 360) % 360,
        ...(nodeCtx.groupId ? { groupId: nodeCtx.groupId } : {}),
      })
    }
    void commitTransforms(ctx, turned)
    return
  }
  let ux = 0
  let uy = 0
  if (e.key === 'ArrowLeft') ux = -1
  else if (e.key === 'ArrowRight') ux = 1
  else if (e.key === 'ArrowUp') uy = -1
  else if (e.key === 'ArrowDown') uy = 1
  else return
  e.preventDefault()
  // PowerPoint tiers: an arrow moves to the next grid line while Snap to Grid is on and one
  // screen pixel while it is off, ⌘ (Mac) / Ctrl always one pixel — on the Mac ⌃+arrows belong to
  // Mission Control; Shift changes the width (Left /
  // Right) or the height (Up / Down) about the centre, both for an object with Lock aspect
  // ratio on, as a picture has from the start.
  // A multi-selection commits as one undo step.
  const scale = e.shiftKey && !mod
  const moved: Array<{
    id: string
    groupId?: string
    via?: Matrix
    box: KeyBox & { rotationDeg: number }
    /** the box as it stands on the slide: a member's own box is in its group's px */
    onSlide: KeyBox
  }> = []
  for (const id of selectedIds) {
    const nodeCtx = ctx.findNodeCtx(id)
    if (!nodeCtx || nodeCtx.node.locked) continue
    if (scale && isConnectorNode(nodeCtx.node)) continue
    const b = nodeCtx.node.box
    const box = { x: b.x, y: b.y, w: b.w, h: b.h, rotationDeg: b.rotationDeg }
    moved.push({
      id,
      ...(nodeCtx.groupId ? { groupId: nodeCtx.groupId } : {}),
      ...(nodeCtx.groups ? { via: groupsMatrix(nodeCtx.groups) } : {}),
      onSlide: nodeCtx.groups ? memberSlideBox(nodeCtx.node, nodeCtx.groups).box : box,
      box: scale
        ? scaleAboutCenter(
            box,
            ux > 0 || uy < 0,
            nodeCtx.node.aspectLocked ? 'both' : ux ? 'w' : 'h',
          )
        : box,
    })
  }
  if (!scale && moved.length) {
    // the selection moves as one: its leading edge is the one that finds the grid line
    const lo = Math.min(...moved.map((m) => (ux ? m.onSlide.x : m.onSlide.y)))
    const hi = Math.max(
      ...moved.map((m) => (ux ? m.onSlide.x + m.onSlide.w : m.onSlide.y + m.onSlide.h)),
    )
    const by = arrowMove(
      lo,
      hi,
      ux + uy > 0 ? 1 : -1,
      mod ? null : ctx.gridStepPx,
      1 / (ctx.zoom || 1),
    )
    for (const m of moved) {
      // a member moves along the slide's axes, whatever way its groups are turned
      const [dx, dy] = m.via
        ? moveBack(m.via, ux ? by : 0, uy ? by : 0)
        : [ux ? by : 0, uy ? by : 0]
      m.box.x += dx
      m.box.y += dy
    }
  }
  const items: EditTransformMultiOp['items'] = moved.map((m) => ({
    sourceId: m.id,
    xPx: m.box.x,
    yPx: m.box.y,
    wPx: m.box.w,
    hPx: m.box.h,
    rotationDeg: m.box.rotationDeg,
    ...(m.groupId ? { groupId: m.groupId } : {}),
  }))
  void commitTransforms(ctx, items)
}

/** One element keeps the per-element transform path; several go out as a single batch. */
async function commitTransforms(
  ctx: ActionCtx,
  items: EditTransformMultiOp['items'],
): Promise<void> {
  if (!items.length) return
  if (items.length === 1) {
    const it = items[0]!
    await ctx.onTransform(
      it.sourceId,
      { x: it.xPx, y: it.yPx, w: it.wPx, h: it.hPx, rotationDeg: it.rotationDeg },
      undefined,
      it.groupId,
    )
    return
  }
  const updated = await window.slidesApi.editTransformMulti({
    slideIndex: ctx.current,
    fitWidthPx: FIT_WIDTH,
    items,
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}
