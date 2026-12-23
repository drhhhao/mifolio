/**
 * Clipboard and format-painter actions extracted from App.tsx:
 * element copy/cut/paste/duplicate, slide copy/paste, external clipboard
 * ingestion, and the format painter. Functions take the ActionCtx built fresh per call.
 */
import type { ActionCtx } from './action-context'
import { flushActiveEdit } from './active-edit'
import type { GroupRenderNode, RenderNode, RenderSlide } from '@mifolio/pptx-render'
import type { PasteSlideMode, PasteSlideResult, PastedElements } from '../shared/ipc'
import { groupsMatrix, inFlippedGroup, memberSlideBox } from './group-members'
import { rangeSelection } from '../shared/slide-selection'
import { mergeSlideUpdate } from '../shared/slide-update'
import { FIT_WIDTH } from './app-constants'
import { recordRepeatableAction } from './repeat-action'
import { renderSlidesToPngBase64 } from './export-render'
import { renderSelectionToPngBase64 } from './selection-image'
import {
  extractBrushFormat,
  computeBrushApply,
  buildEditParagraphsWithFormat,
} from './format-brush'
import { t } from './i18n/locale'
import { SLIDE_PASTE_MODE, type PasteFormat } from './paste-special'
import { restoreEditSelection } from './TextEditOverlay'
import { parseClipboardTable, type ParsedTableGrid } from './table-paste-parse'

/**
 * Step-and-repeat state for Ctrl/Cmd+D: remembers the last duplicated node IDs,
 * the slide index, and the source position before that duplication. If the user
 * moves the duplicate before pressing Ctrl/Cmd+D again, the next duplicate applies
 * the new offset (currentPos - prevSourcePos) and keeps chaining evenly.
 */
interface StepRepeatState {
  slideIndex: number
  lastIds: string[]
  prevSourcePos: { x: number; y: number }
}

let stepRepeat: StepRepeatState | null = null

export function resetStepRepeat(): void {
  stepRepeat = null
}

/** Reset step-and-repeat when the user changes selection away from the last duplicate. */
export function notifySelectionChanged(selectedIds: readonly string[]): void {
  if (!stepRepeat) return
  if (!sameIdList(selectedIds, stepRepeat.lastIds)) {
    stepRepeat = null
  }
}

function sameIdList(a: readonly string[], b: readonly string[]): boolean {
  if (a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) {
    if (a[i] !== b[i]) return false
  }
  return true
}

/** Recursively find a node by sourceId, tracking the top-level groupId when nested. */
function findNodeRecursive(
  nodes: readonly RenderNode[],
  id: string,
  topGroupId?: string,
): { node: RenderNode; groupId?: string } | null {
  for (const n of nodes) {
    if (n.sourceId === id) {
      return topGroupId ? { node: n, groupId: topGroupId } : { node: n }
    }
    if (n.type === 'group') {
      const found = findNodeRecursive((n as GroupRenderNode).children, id, topGroupId ?? n.sourceId)
      if (found) return found
    }
  }
  return null
}

/** Resolve a node and optional top-level groupId via ctx.findNodeCtx or recursive slide lookup. */
function resolveNodeCtx(ctx: ActionCtx, id: string): { node: RenderNode; groupId?: string } | null {
  const viaCtx = ctx.findNodeCtx?.(id)
  if (viaCtx) return viaCtx
  if (!ctx.slide?.nodes) return null
  return findNodeRecursive(ctx.slide.nodes, id)
}

/** Compute the anchor position (top-left of selection bounding box) for step-and-repeat. */
function selectionAnchorPos(
  ctx: ActionCtx,
  ids: readonly string[],
): { x: number; y: number } | null {
  let minX = Infinity
  let minY = Infinity
  let found = false
  for (const id of ids) {
    const resolved = resolveNodeCtx(ctx, id)
    if (!resolved?.node?.box) continue
    found = true
    if (resolved.node.box.x < minX) minX = resolved.node.box.x
    if (resolved.node.box.y < minY) minY = resolved.node.box.y
  }
  return found ? { x: minX, y: minY } : null
}

export async function deleteSelected(ctx: ActionCtx): Promise<void> {
  resetStepRepeat()
  if (ctx.selectedIds.length) {
    const groupId = ctx.enteredGroupId ? ctx.groupIdOf(ctx.selectedIds[0]!) : undefined
    const updated = await window.slidesApi.deleteElements({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
      ...(groupId ? { groupId } : {}),
    })
    if (updated) ctx.applySlide(ctx.current, updated)
    if (groupId) ctx.setEnteredGroupId(null)
  }
  ctx.setSelectedIds([])
}

/** The top-level group these ids are members of, while it is the group being edited */
const memberGroupOf = (ctx: ActionCtx, ids: readonly string[]): { groupId?: string } => {
  const groupId = ctx.enteredGroupId && ids.length ? ctx.groupIdOf(ids[0]!) : undefined
  return groupId ? { groupId } : {}
}

/** The slide with the selected members standing on it as top-level nodes, for the picture of a copy */
function slideOfMembers(ctx: ActionCtx, slide: RenderSlide, ids: readonly string[]): RenderSlide {
  const nodes = ids.flatMap((id) => {
    const m = ctx.findNodeCtx(id)
    if (!m?.groups) return []
    // a mirrored group has no upright box for its members: the copy goes without a picture
    if (inFlippedGroup(m.groups)) throw new Error('member of a flipped group')
    return memberSlideBox(m.node, m.groups)
  })
  return { ...slide, nodes }
}

export async function copySelected(ctx: ActionCtx): Promise<void> {
  if (ctx.selectedIds.length === 0) return
  resetStepRepeat()
  const clipboardToken = crypto.randomUUID()
  const sourceIds = [...ctx.selectedIds]
  const member = memberGroupOf(ctx, sourceIds)
  const n = await window.slidesApi.copyElements({
    slideIndex: ctx.current,
    sourceIds,
    clipboardToken,
    ...member,
  })
  if (n > 0) {
    ctx.setHasClipboard(true)
    ctx.setStatus(t('appStatusCopied', { count: n }))
    if (ctx.slide) {
      try {
        const from = member.groupId ? slideOfMembers(ctx, ctx.slide, sourceIds) : ctx.slide
        const png = await renderSelectionToPngBase64(from, sourceIds, ctx.images)
        await window.slidesApi.copyElementsImage(clipboardToken, png)
      } catch {
        // The editable copy is already available if rendering or image decoding fails.
      }
    }
  }
}

export async function cutSelected(ctx: ActionCtx): Promise<void> {
  if (ctx.selectedIds.length === 0) return
  resetStepRepeat()
  const n = await window.slidesApi.copyElements({
    slideIndex: ctx.current,
    sourceIds: ctx.selectedIds,
    cut: true,
    ...memberGroupOf(ctx, ctx.selectedIds),
  })
  if (n > 0) {
    ctx.setHasClipboard(true)
    await deleteSelected(ctx)
    ctx.setStatus(t('appStatusCut', { count: n }))
  }
}

/** Insert an external image at PowerPoint's dpi-aware size (main's pictureFrame), centered on the page or `atPx`. */
export async function insertExternalImage(
  ctx: ActionCtx,
  base64: string,
  ext: string,
  atPx?: { x: number; y: number },
): Promise<void> {
  resetStepRepeat()
  const naturalPx = await new Promise<{ width: number; height: number }>((resolve) => {
    const img = new Image()
    img.onload = () => resolve({ width: img.naturalWidth || 320, height: img.naturalHeight || 240 })
    img.onerror = () => resolve({ width: 320, height: 240 })
    img.src = `data:image/${ext};base64,${base64}`
  })
  const r = await window.slidesApi.addImageBytes({
    slideIndex: ctx.current,
    base64,
    ext,
    naturalPx,
    ...(atPx ? { centerPx: atPx } : {}),
    fitWidthPx: FIT_WIDTH,
  })
  if (!r) return
  if ('error' in r) {
    ctx.setSelectedIds([])
    ctx.setStatus(t('appStatusImageUnsupported', { ext: r.ext.toUpperCase() }))
    return
  }
  ctx.applySlide(ctx.current, r.slide)
  ctx.setSelectedIds([r.sourceId])
}

export async function copySlides(ctx: ActionCtx, indexes: number[]): Promise<void> {
  const sel = [...new Set(indexes)].sort((a, b) => a - b).filter((i) => ctx.slides[i])
  if (!sel.length) return
  // Renderings ride along for 'picture'-mode pastes (the source deck may be
  // gone by paste time). Copy still succeeds if the capture fails.
  let pngs: string[] | undefined
  try {
    pngs = await renderSlidesToPngBase64(
      sel.map((i) => ctx.slides[i]!),
      ctx.images,
    )
  } catch {
    pngs = undefined
  }
  const ok = await window.slidesApi.copySlides({ slideIndexes: sel, ...(pngs ? { pngs } : {}) })
  ctx.setCanPasteSlide(ok)
  ctx.setStatus(ok ? t('appStatusSlideCopied') : t('appStatusSlideCopyFailed'))
}

function applySlidePaste(ctx: ActionCtx, r: PasteSlideResult, mode: PasteSlideMode): void {
  ctx.setSlides((slides) => mergeSlideUpdate(slides, r))
  ctx.setCurrent(r.index)
  ctx.setSelectedSlides(rangeSelection(r.index, r.index + Math.max(r.count - 1, 0)))
  ctx.setSelectedIds(r.sourceIds ?? [])
  ctx.setEditing(null)
  ctx.setDirty(true)
  ctx.setPasteFloater({ index: r.index, mode })
}

export async function pasteSlideAfter(
  ctx: ActionCtx,
  index: number,
  mode: PasteSlideMode = 'theme',
): Promise<void> {
  resetStepRepeat()
  const r = await window.slidesApi.pasteSlide({ afterIndex: index, fitWidthPx: FIT_WIDTH, mode })
  if (!r) {
    ctx.setStatus(t('appStatusSlidePasteFailed'))
    return
  }
  applySlidePaste(ctx, r, mode)
}

/** Paste-options floater: redo the just-completed paste with another mode. */
export async function repasteSlideAs(ctx: ActionCtx, mode: PasteSlideMode): Promise<void> {
  if (ctx.pasteFloater?.mode === mode) return
  const r = await window.slidesApi.repasteSlide({ mode, fitWidthPx: FIT_WIDTH })
  if (!r) {
    ctx.setPasteFloater(null)
    ctx.setStatus(t('appStatusPasteOptionsExpired'))
    return
  }
  applySlidePaste(ctx, r, mode)
}

/**
 * Paste: whole slide (slide marker newest) → app elements (element marker not
 * overwritten externally) → external images → external text into a text box
 */
/**
 * OS clipboard text is attacker-influenced input: cap the expansion before
 * building the addElement op (a multi-MB paste would blow up IPC + engine).
 */
export const MAX_PASTE_TEXT_CHARS = 1_000_000
export const MAX_PASTE_PARAGRAPHS = 50_000

export function pasteParagraphs(text: string): {
  paragraphs: { runs: { text: string }[] }[]
  truncated: boolean
} {
  const lines = text.slice(0, MAX_PASTE_TEXT_CHARS).split(/\r?\n/)
  const kept = lines.slice(0, MAX_PASTE_PARAGRAPHS)
  return {
    paragraphs: kept.map((line) => ({ runs: [{ text: line }] })),
    truncated: text.length > MAX_PASTE_TEXT_CHARS || kept.length < lines.length,
  }
}

async function pasteTextBox(ctx: ActionCtx, text: string): Promise<void> {
  const w = 400
  const { paragraphs, truncated } = pasteParagraphs(text)
  const r = await window.slidesApi.addElement({
    slideIndex: ctx.current,
    kind: 'textbox',
    xPx: ((ctx.slide?.widthPx ?? FIT_WIDTH) - w) / 2,
    yPx: (ctx.slide?.heightPx ?? FIT_WIDTH * 0.5625) / 2 - 40,
    wPx: w,
    hPx: 80,
    fitWidthPx: FIT_WIDTH,
    themeStyle: true,
    paragraphs,
  })
  if (r) {
    ctx.applySlide(ctx.current, r.slide)
    ctx.setSelectedIds([r.sourceId])
    if (truncated) ctx.setStatus(t('appStatusPasteTruncated'))
  }
}

async function pasteCopiedElements(ctx: ActionCtx): Promise<void> {
  const r = await window.slidesApi.pasteElements({
    slideIndex: ctx.current,
    fitWidthPx: FIT_WIDTH,
  })
  if (r) {
    applyPasted(ctx, r)
    ctx.setEditing(null)
  }
}

/** The slide was reparsed: the group being edited is found again by its new id, or left */
function applyPasted(ctx: ActionCtx, r: PastedElements): void {
  ctx.applySlide(ctx.current, r.slide)
  if (ctx.enteredGroupId || r.groupId) ctx.setEnteredGroupId(r.groupId ?? null)
  ctx.setSelectedIds(r.sourceIds)
}

const pasteSlideHere = (ctx: ActionCtx, mode?: PasteSlideMode): Promise<void> =>
  pasteSlideAfter(ctx, Math.max(...ctx.selectedSlides, ctx.current), mode)

async function readClipboardHtmlSafe(): Promise<string | null> {
  try {
    const clip = navigator?.clipboard
    if (!clip || typeof clip.read !== 'function') return null
    const items = await clip.read()
    for (const item of items) {
      if (item.types.includes('text/html')) {
        const blob = await item.getType('text/html')
        const html = await blob.text()
        if (html) return html
      }
    }
  } catch {
    // Clipboard HTML permission or unavailable API falls back to plain-text TSV detection
  }
  return null
}

/** Insert a parsed HTML/TSV table grid as a real native PPTX table inside one undo batch. */
export async function pasteNativeTable(ctx: ActionCtx, grid: ParsedTableGrid): Promise<boolean> {
  if (typeof window.slidesApi.addTable !== 'function') return false
  const slideW = ctx.slide?.widthPx ?? FIT_WIDTH
  const slideH = ctx.slide?.heightPx ?? FIT_WIDTH * 0.5625
  const wPx = Math.round(Math.min(slideW * 0.85, Math.max(240, grid.colCount * 120)))
  const hPx = Math.round(Math.min(slideH * 0.8, Math.max(72, grid.rowCount * 36)))
  const xPx = Math.round((slideW - wPx) / 2)
  const yPx = Math.round((slideH - hPx) / 2)

  let latestSlide: RenderSlide | null = null
  let tableId: string | null = null

  await withHistoryBatch(async () => {
    const added = await window.slidesApi.addTable({
      slideIndex: ctx.current,
      rows: grid.rowCount,
      cols: grid.colCount,
      xPx,
      yPx,
      wPx,
      hPx,
      fitWidthPx: FIT_WIDTH,
    })
    if (!added) return
    latestSlide = added.slide
    tableId = added.sourceId

    // Populate cell text & basic bold styling
    if (typeof window.slidesApi.editTableCell === 'function') {
      for (let r = 0; r < grid.rowCount; r++) {
        for (let c = 0; c < grid.colCount; c++) {
          const cell = grid.rows[r]?.[c]
          if (!cell || (!cell.text && !cell.bold)) continue
          const lines = cell.text.split(/\r?\n/)
          const paragraphs = lines.map((line) => ({
            runs: [
              {
                text: line,
                ...(cell.bold ? { bold: true } : {}),
              },
            ],
          }))
          const updated = await window.slidesApi.editTableCell({
            slideIndex: ctx.current,
            sourceId: tableId,
            row: r,
            col: c,
            paragraphs,
          })
          if (updated) latestSlide = updated
        }
      }
    }

    // Apply header row emphasis and cell shading fills when present
    if (typeof window.slidesApi.editTableStyle === 'function') {
      if (grid.hasHeaderRow) {
        const styled = await window.slidesApi.editTableStyle({
          slideIndex: ctx.current,
          sourceId: tableId,
          firstRow: true,
        })
        if (styled) {
          latestSlide = styled.slide
          if (styled.sourceId) tableId = styled.sourceId
        }
      }

      const fillsByColor = new Map<string, Array<{ row: number; col: number }>>()
      for (let r = 0; r < grid.rowCount; r++) {
        for (let c = 0; c < grid.colCount; c++) {
          const fill = grid.rows[r]?.[c]?.fillColor
          if (!fill) continue
          const list = fillsByColor.get(fill) ?? []
          list.push({ row: r, col: c })
          fillsByColor.set(fill, list)
        }
      }
      for (const [shadingColor, cells] of fillsByColor.entries()) {
        const styled = await window.slidesApi.editTableStyle({
          slideIndex: ctx.current,
          sourceId: tableId,
          shadingColor,
          cells,
        })
        if (styled) {
          latestSlide = styled.slide
          if (styled.sourceId) tableId = styled.sourceId
        }
      }
    }
  })

  if (!latestSlide || !tableId) return false
  ctx.applySlide(ctx.current, latestSlide)
  ctx.setSelectedIds([tableId])
  return true
}

export async function pasteClipboard(ctx: ActionCtx): Promise<void> {
  resetStepRepeat()
  const external = await window.slidesApi.clipboardExternal()
  if (external.kind === 'slide') return pasteSlideHere(ctx)
  if (external.kind === 'image') return insertExternalImage(ctx, external.base64, external.ext)
  if (external.kind === 'text') {
    const extHtml = (external as { html?: string }).html ?? (await readClipboardHtmlSafe())
    const grid = parseClipboardTable({ html: extHtml, text: external.text })
    if (grid && (await pasteNativeTable(ctx, grid))) return
    return pasteTextBox(ctx, external.text)
  }
  await pasteCopiedElements(ctx)
}

/** Paste Special: the clipboard taken as the one format picked, through the same paths a plain paste uses */
export async function pasteAs(ctx: ActionCtx, format: PasteFormat): Promise<void> {
  resetStepRepeat()
  const editing = !!(ctx.editing || ctx.editingCell)
  // what lands on the slide waits for the text edit left open under the dialog to commit
  if (editing && format !== 'html' && format !== 'text' && restoreEditSelection())
    await flushActiveEdit(ctx)
  const slideMode = SLIDE_PASTE_MODE[format]
  if (slideMode) return pasteSlideHere(ctx, slideMode)
  if (format === 'object') return pasteCopiedElements(ctx)
  if (format === 'picture') {
    const clip = await window.slidesApi.clipboardExternal('image')
    if (clip.kind === 'image') await insertExternalImage(ctx, clip.base64, clip.ext)
    return
  }
  if (editing) {
    // the dialog held the focus: the caret goes back first so the paste lands there
    if (restoreEditSelection())
      await window.slidesApi.nativeClipboard(format === 'html' ? 'paste' : 'pasteAndMatchStyle')
    return
  }
  const clip = await window.slidesApi.clipboardExternal('text')
  if (clip.kind === 'text') await pasteTextBox(ctx, clip.text)
}

/**
 * Duplicate in place (⌘D / Option+drag copy): doesn't touch the app clipboard, the copy becomes
 * selected. A member's copy joins its group. The step is on the slide; a drag inside a group
 * was measured along the axes of the groups above the dragged member and is turned to it.
 * When invoked without an explicit offset (`by`), tracks PowerPoint-style step-and-repeat:
 * moving the just-duplicated selection before pressing Ctrl/Cmd+D again repeats that spacing.
 */
export async function duplicateSelected(
  ctx: ActionCtx,
  ids: string[],
  by?: { dxPx: number; dyPx: number; dragged?: boolean },
): Promise<void> {
  if (!ids.length) return
  const srcPos = !by ? selectionAnchorPos(ctx, ids) : null
  let step: { dxPx: number; dyPx: number; dragged?: boolean }
  if (by) {
    resetStepRepeat()
    step = by
  } else if (
    stepRepeat &&
    stepRepeat.slideIndex === ctx.current &&
    sameIdList(ids, stepRepeat.lastIds) &&
    srcPos
  ) {
    step = {
      dxPx: srcPos.x - stepRepeat.prevSourcePos.x,
      dyPx: srcPos.y - stepRepeat.prevSourcePos.y,
    }
  } else {
    step = { dxPx: 16, dyPx: 16 }
  }
  const member = memberGroupOf(ctx, ids)
  const groups = member.groupId && step.dragged ? ctx.findNodeCtx(ids[0]!)?.groups : undefined
  const m = groupsMatrix(groups ?? [])
  const r = await window.slidesApi.duplicateElements({
    slideIndex: ctx.current,
    sourceIds: ids,
    dxPx: m[0] * step.dxPx + m[2] * step.dyPx,
    dyPx: m[1] * step.dxPx + m[3] * step.dyPx,
    fitWidthPx: FIT_WIDTH,
    ...member,
  })
  if (r) {
    applyPasted(ctx, r)
    if (!by && srcPos && r.sourceIds.length > 0) {
      stepRepeat = {
        slideIndex: ctx.current,
        lastIds: [...r.sourceIds],
        prevSourcePos: srcPos,
      }
    } else if (!by) {
      resetStepRepeat()
    }
    recordRepeatableAction((nextCtx) => {
      if (nextCtx.selectedIds.length) return duplicateSelected(nextCtx, nextCtx.selectedIds)
    })
  }
}

// ── Format painter operations ───────────────────────────────────────────────

/** Run an async callback inside a single undo history batch when supported by slidesApi. */
async function withHistoryBatch<T>(fn: () => Promise<T>): Promise<T> {
  const opened = await window.slidesApi.beginHistoryBatch?.()
  try {
    return await fn()
  } finally {
    if (opened) await window.slidesApi.endHistoryBatch?.()
  }
}

/** Apply a BrushFormat plan to a single resolved target node, returning the latest RenderSlide. */
async function applyBrushToNode(
  ctx: ActionCtx,
  targetId: string,
  node: RenderNode,
  groupId?: string,
): Promise<RenderSlide | null> {
  if (!ctx.brushFormat) return null
  const plan = computeBrushApply(ctx.brushFormat, node)
  const groupOpt = groupId ? { groupId } : {}
  let latest: RenderSlide | null = null

  if (plan.fillColor !== undefined) {
    const updated = await window.slidesApi.editFill({
      slideIndex: ctx.current,
      sourceId: targetId,
      fill: plan.fillColor,
      ...groupOpt,
    })
    if (updated) latest = updated
  }
  if (plan.stroke !== undefined) {
    const updated = await window.slidesApi.editStroke({
      slideIndex: ctx.current,
      sourceId: targetId,
      stroke: plan.stroke,
      ...groupOpt,
    })
    if (updated) latest = updated
  }
  if ((plan.runFormat || plan.align) && (node.type === 'shape' || node.type === 'text')) {
    const paras = buildEditParagraphsWithFormat(node, plan.runFormat, plan.align)
    if (paras) {
      const updated = await window.slidesApi.editText({
        slideIndex: ctx.current,
        sourceId: targetId,
        paragraphs: paras,
        ...groupOpt,
      })
      if (updated) latest = updated
    }
  }
  return latest
}

/** ⌘⇧C: copy the selected single element's format to the clipboard (without entering paste mode) */
export function copyFormat(ctx: ActionCtx): void {
  if (ctx.selectedIds.length !== 1 || !ctx.slide) return
  const resolved = resolveNodeCtx(ctx, ctx.selectedIds[0]!)
  if (!resolved) return
  const fmt = extractBrushFormat(resolved.node)
  if (fmt) {
    ctx.setBrushFormat(fmt)
    ctx.setStatus(t('appStatusFormatCopied'))
  }
}

/** ⌘⇧V: paste format onto selected elements (format must have been copied first) */
export async function pasteFormat(ctx: ActionCtx): Promise<void> {
  if (!ctx.brushFormat || ctx.selectedIds.length === 0 || !ctx.slide) return
  resetStepRepeat()
  const targets = ctx.selectedIds
    .map((id) => {
      const resolved = resolveNodeCtx(ctx, id)
      return resolved ? { id, node: resolved.node, groupId: resolved.groupId } : null
    })
    .filter((item): item is { id: string; node: RenderNode; groupId: string | undefined } => !!item)
  if (targets.length === 0) return

  let latest: RenderSlide | null = null
  await withHistoryBatch(async () => {
    for (const target of targets) {
      const updated = await applyBrushToNode(ctx, target.id, target.node, target.groupId)
      if (updated) latest = updated
    }
  })
  if (latest) ctx.applySlide(ctx.current, latest)
  ctx.setStatus(t('appStatusFormatPasted'))
}

/** Format painter button single click: copy current format + enter single-paste mode */
export function onFormatBrushClick(ctx: ActionCtx): void {
  if (ctx.selectedIds.length !== 1 || !ctx.slide) return
  const resolved = resolveNodeCtx(ctx, ctx.selectedIds[0]!)
  if (!resolved) return
  const fmt = extractBrushFormat(resolved.node)
  if (!fmt) return
  ctx.setBrushFormat(fmt)
  ctx.setBrushMode('once')
  ctx.setStatus(t('appStatusBrushOnce'))
}

/** Format painter button double click: enter continuous mode */
export function onFormatBrushDoubleClick(ctx: ActionCtx): void {
  if (ctx.selectedIds.length !== 1 || !ctx.slide) return
  const resolved = resolveNodeCtx(ctx, ctx.selectedIds[0]!)
  if (!resolved) return
  const fmt = extractBrushFormat(resolved.node)
  if (!fmt) return
  ctx.setBrushFormat(fmt)
  ctx.setBrushMode('continuous')
  ctx.setStatus(t('appStatusBrushContinuous'))
}

/** Apply format when an element is clicked in format painter mode */
export async function applyBrushToElement(ctx: ActionCtx, targetId: string): Promise<void> {
  if (!ctx.brushFormat || !ctx.slide) return
  const resolved = resolveNodeCtx(ctx, targetId)
  if (!resolved) return
  resetStepRepeat()

  let latest: RenderSlide | null = null
  await withHistoryBatch(async () => {
    latest = await applyBrushToNode(ctx, targetId, resolved.node, resolved.groupId)
  })
  if (latest) ctx.applySlide(ctx.current, latest)

  if (ctx.brushMode === 'once') {
    ctx.setBrushMode(null)
    ctx.setStatus(t('appStatusFormatApplied'))
  }
}
