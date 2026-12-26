import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type {
  GroupRenderNode,
  RenderNode,
  RenderSlide,
  ShapeRenderNode,
  ChartRenderNode,
  PictureRenderNode,
  TableRenderNode,
} from '@mifolio/pptx-render'
import { handleSlidesControl, type ControlRequest } from './control'
import { SpringTrack } from './components/SpringTrack'
import type {
  AnimEffectKind,
  AnimationItem,
  EditGroupMemberOp,
  EditChartOp,
  EditParagraph,
  EditStrokeOp,
  EditTableStyleOp,
  GetLayoutsResult,
  GradientFillSpec,
  SchemeFillSpec,
  InsertKind,
  LinkTargetOp,
  MasterPartItem,
  MasterViewKind,
  MediaPlaybackSettings,
  NotesPageFrames,
  NotesPageText,
  PasteSlideMode,
  ReuseSource,
  SectionInfo,
  ShowSetup,
  DeckEncryptionState,
  DeckPropertiesInfo,
  PictureFormatPatch,
  SetEffectsPatch,
  SlideSizeScaleMode,
  ElementTarget,
  SlideComment,
  SlideObjectRow,
  TransitionInfo,
  TransitionKind,
  TransitionVariant,
} from '../shared/ipc'
import { baseName } from '../shared/base-name'
import { mergeBroadcastUpdate, mergeSlideUpdate, setDeckRefresh } from '../shared/slide-update'
import {
  SlideCanvas,
  selectionChromeColor,
  type SlideCanvasHandle,
  type SnapOptions,
} from './SlideCanvas'
import { tableCellOverlayBox } from './table-hit'
import { ZOOM_PREVIEW_EVENT } from './zoom-preview'
import { ZOOM_MAX, ZOOM_MIN, clampZoom, nextPreset, notchStep, prevPreset } from './zoom-steps'
import {
  addFreeformDragCurve,
  addFreeformVertex,
  finalizeFreeformScribble,
  finishFreeformShape,
  isFreeformDrawKind,
  isFreeformScribbleKind,
  startFreeformShape,
  type DrawRect,
  type FreeformPoint,
  type FreeformResult,
  type FreeformShapeDraft,
} from './draw-shape'
import { defaultShapeStyle } from './default-shape'
import { paragraphsBlank } from './textbox-insert'
import { SlideThumb } from './SlideThumb'
import { GUIDE_STEP_EMU, NO_INHERITED_GUIDES, gridDrawStep, useGridGuides } from './use-grid-guides'
import { GuideLines } from './components/GuideLines'
import { effectiveAlignTarget, type AlignTarget, type ArrangeState } from './commands/arrange-menu'
import { GridOptionsDialog } from './components/GridOptionsDialog'
import {
  AutoCorrectDialog,
  fileMoveError,
  LanguageDialog,
  PropertiesDialog,
  ReadOnlyPrompt,
  RenameDialog,
  TemplateGalleryDialog,
} from './components/FileToolsDialogs'
import {
  autocorrectExceptions,
  autocorrectPrefs,
  replaceEntries,
  setAutocorrectExceptions,
  setAutocorrectPrefs,
  setReplaceEntries,
} from './autocorrect'
import { matchCase } from './thesaurus'
import { ThesaurusPane } from './components/ThesaurusPane'
import { ReorderObjectsView } from './components/ReorderObjectsView'
import { mergeLayerOrder } from './reorder-view'
import { useVisibleThumbs } from './use-visible-thumbs'
import { MasterView, masterFitWidth, type MasterGuideActions } from './MasterView'
import type { InheritedGuides, ShapeKey } from '../shared/ipc'
import type { HandoutPick } from '../shared/handout-page'
import {
  TextEditOverlay,
  firstFontFamily,
  insertAtEditSelection,
  editSelectionText,
  lookupWordAtSelection,
  liveAlign,
  markSelectionColorScheme,
  liveBulletChar,
  liveRtl,
  redoEditor,
  restoreEditSelection,
  saveEditSelection,
  undoEditor,
} from './TextEditOverlay'
import { CropOverlay } from './CropOverlay'
import { createImageLoader } from './image-loader'
import { runHeadlessPdfExport } from './headless-export'
import { syncPrivateFonts } from './doc-fonts'
import { toPickerHex } from './color-input'
import { InkOverlay } from './InkOverlay'
import { ActionSettingsDialog } from './components/ActionSettingsDialog'
import { InsertObjectDialog } from './components/InsertObjectDialog'
import { RecordAudioDialog } from './components/RecordAudioDialog'
import { ScreenshotDialog } from './components/ScreenshotDialog'
import { inkNodesOf, isInkNode, type InkPoint, type InkStroke, type InkTool } from './ink'
import type { EraserKind } from './ink-erase'
import { loadInkPresets, saveInkPresets, type InkPreset } from './ink-presets'
import type { SlideThemePreset } from './themes'
import { Ribbon, type FormatCmd, type SlidesViewMode } from './components/Ribbon'
import {
  contextElementTypeForNode,
  isDiagramNode,
  isShapeNode,
  contextElementTypeForNodes,
  type ContextElementType,
  type ContextTab,
  type ContextTabRequest,
} from './components/context-tabs'
import { MorphStage, morphOption } from './components/MorphStage'
import { SlideShowView } from './components/SlideShowView'
import type { NarrationTake } from './narration/use-recording'
import {
  IconAlignCenter,
  IconAlignLeft,
  IconAlignRight,
  IconArrangeAll,
  IconBullets,
  IconFillColor,
  IconFitWindow,
  IconFormatPainter,
  IconGrowFont,
  IconNotes,
  IconPageBorders,
  IconPlayBoxed,
  IconPrintLayout,
  IconReadMode,
  IconShrinkFont,
} from './components/icons'
import { PresenterView } from './components/PresenterView'
import { CustomShowDialog } from './components/CustomShowDialog'
import { PrintDialog } from './components/PrintDialog'
import { ExportPdfDialog } from './components/ExportPdfDialog'
import { ExportVideoDialog } from './components/ExportVideoDialog'
import {
  DEFAULT_MEDIA_PLAYBACK_CONFIG,
  type MediaPlaybackConfig,
} from './components/RibbonMediaTab'
import { FindReplaceDialog } from './components/FindReplaceDialog'
import { formatClock, fromStoredShows, type CustomShow, type ShowSeqState } from './slideshow-utils'
import { ContextMenu } from './components/ContextMenu'
import { ShapeGalleryPopover } from './components/ShapeGalleryPopover'
import { PasteOptionsFloater } from './components/PasteOptionsFloater'
import { CollapseChevron, PresenceWrap, usePresenceValue } from './components/PresenceSlot'
import { FormatBackgroundPane, type BgPaneOp } from './components/FormatBackgroundPane'
import { FormatPane } from './components/FormatPane'
import { CommentsPane } from './components/CommentsPane'
import { SelectionPane } from './components/SelectionPane'
import { AnimationPane } from './components/AnimationPane'
import type { AnimationEffectOptionsPatch } from './components/AnimationEffectOptionsDialog'
import {
  IconsDialog,
  SLIDE_ICON_INSERT_PX,
  type SelectedSlideIconPayload,
} from './components/IconsDialog'
import { AnimPreviewOverlay } from './components/AnimatedSlide'
import {
  EquationDialog,
  HeaderFooterDialog,
  LinkDialog,
  TableInsertDialog,
} from './components/InsertDialogs'
import {
  canEditDeck,
  canPaintAnimation,
  checkedMenuCommands,
  disabledMenuCommands,
  runMenuCommand,
  runRibbonCommand,
  type CommandHost,
} from './commands/menu-commands'
import { isCommandId } from '../shared/commands'
import { ZoomDialog } from './components/ZoomDialog'
import { PasteSpecialDialog } from './components/PasteSpecialDialog'
import { AltTextDialog, CompressPicturesDialog } from './components/RibbonPictureMenus'
import { SlideSizeDialog } from './components/SlideSizeDialog'
import { EncryptedDeckPasswordDialog } from './components/EncryptedDeckPasswordDialog'
import { ChangeDeckPasswordDialog } from './components/ChangeDeckPasswordDialog'
import { SpellingDialog } from './components/SpellingDialog'
import { NotesPageView } from './components/NotesPageView'
import { SetUpShowDialog } from './components/SetUpShowDialog'
import type { ShowInk } from './show-ink'
import type { LinkedShow } from './linked-show'
import { fitViewport } from './view-zoom'
import { ViewZoomDialog } from './components/ViewZoomDialog'
import { ThemeColorsDialog } from './components/ThemeColorsDialog'
import {
  OFFICE_THEME_FONT_PAIRS,
  ThemeFontsDialog,
  type ThemeFontPair,
} from './components/ThemeFontsDialog'
import { variantsFor, type ThemeScheme } from './theme-variants'
import { SymbolDialog } from './components/SymbolDialog'
import { ReplaceFontsDialog } from './components/ReplaceFontsDialog'
import {
  CellMarginsDialog,
  ColumnsDialog,
  SplitCellsDialog,
  FontDialog,
  ParagraphDialog,
  type CellTextLayoutChange,
  type CellTextLayoutValues,
} from './components/TextDialogs'
import {
  applyColumns,
  applyFontPatch,
  applyParagraphPatch,
  applyProofingScope,
  columnTargets,
  readColumns,
  readFontValues,
  readParagraphValues,
  readProofingScopes,
  type ColumnsValues,
  type FontDialogValues,
  type ParagraphDialogValues,
} from './text-dialogs'
import { applyTextAnchor, applyTextDirection, readTextBody } from './text-direction'
import { convertSource } from './smartart-convert'
import { SmartArtTextPane } from './components/SmartArtTextPane'
import { diagramOf, smartArtEdit, smartArtInlineTarget, type SmartArtPick } from './smartart-design'
import { SmartArtInlineEdit, type SmartArtInlineTarget } from './components/SmartArtInlineEdit'
import { fillSmartArtPicture } from './smartart-picture'
import { ReuseSlidesPane } from './components/ReuseSlidesPane'
import { collectSlideImageUrls } from './slide-image-urls'
import * as reuseSlides from './reuse-slides'
import { defaultNewSlideSize } from './slide-size'
import { defaultNewGrid } from './use-grid-guides'
import { CutoutDialog } from './components/CutoutDialog'
import {
  ExternalReloadToast,
  MiniToolbar,
  createWheelPager,
  createZoomWheelClassifier,
  publishViewState,
  registerSidebarMotionTarget,
  useAutoSavePref,
  usePaneCycle,
  usePresence,
  type MiniToolbarAction,
  type MiniToolbarAnchorRect,
  type PaneCycleZone,
  type WordArtPreset,
  ImageViewer,
  ColorPickerThemeContext,
  type ThemeColorPick,
  type ThemePaletteCell,
  useStorageFollow,
} from '@mifolio/ui'
import type { ChartPresetDef, IconDef, SmartArtDef } from './insert-presets'
import { ToastHost } from './components/toast'
import { showToast } from './components/toast-bus'
import { t, useI18n } from './i18n/locale'
import { transitionPlay, type TransitionPlay } from './transition-options'
import { TransitionCanvas, type StageShot } from './components/TransitionCanvas'
import { WHOLE_PAGE } from './video-export/transitions'
import { ChartDataDialog } from './components/ChartDataDialog'
import { readsColumnsByPosition } from './components/ChartTypeDialog'
import type { BrushFormat } from './format-brush'
import { isTextUndoTarget, shouldRouteHistoryToDeck } from './undo-routing'
import type {
  ActionCtx,
  CropTargetState,
  CtxMenuState,
  CutoutTargetState,
  EditingCellState,
  EditCaret,
  EditingState,
  HfDialogState,
  ActionDialogState,
  LinkDialogState,
  PresenterState,
  SlideShowState,
  EditPointsState,
  UngroupedSet,
  FormatSection,
} from './action-context'
import { canEditPoints, type PathCmd } from './edit-points'
import { createPreviewTracker, type EditPointsCommit } from './edit-points-actions'
import { FIT_WIDTH } from './app-constants'
import { StageRuler } from './components/StageRuler'
import { formatRulerValue, type RulerUnit } from './ruler-ticks'
import { useMeasurementUnit } from './measurement-unit'
import { afterActiveEdit, editCommitted, flushActiveEdit, trackInlineCommit } from './active-edit'
import * as fileActions from './file-actions'
import * as clipboardActions from './clipboard-actions'
import * as insertActions from './insert-actions'
import * as model3dActions from './model3d/actions'
import { Model3dTurnHandle } from './model3d/Model3dTurnHandle'
import type { Model3dRotation } from '@mifolio/pptx-engine/model3d'
import { bytesToBase64 } from './insert-actions'
import { classifyDroppedFile, fileExt } from '../shared/media-kinds'
import * as animationActions from './animation-actions'
import type { AnimSequence } from './animation-actions'
import { canvasMotionPathOf, type PathDrawKind } from './motion-path-edit'
import * as showActions from './show-actions'
import * as slideActions from './slide-actions'
import * as zoomActions from './zoom-actions'
import { groupSections, sectionOfSlide } from './section-groups'
import * as pictureEditActions from './picture-edit-actions'
import * as pictureFormatActions from './picture-format-actions'
import { TransparentColorOverlay } from './TransparentColorOverlay'
import { naturalSize, resetSize } from './picture-presets'
import * as arrangeActions from './arrange-actions'
import * as tableActions from './table-actions'
import { canMergeRange, cellsInRange, wholeTable, type TableRange } from './table-range'
import { pickTakesFill, recolorPickOp, type ChartSelection } from './chart-pick'
import * as styleActions from './style-actions'
import * as effectsActions from './effects-actions'
import { accentColors } from './effect-presets'
import { selectionTargets, takesEffects } from './selection-targets'
import {
  findMember,
  findOnSlide,
  leafMembers,
  mediaOnSlide,
  memberOnSlide,
  memberSlideBox,
} from './group-members'
import { handleGlobalKeydown, inEditorOverlay, slideRailHasFocus } from './keyboard-actions'
import { pasteFormats, type PasteFormat } from './paste-special'
import { clickSelection, currentAfterHistory, normalizeSelection } from '../shared/slide-selection'
import {
  notesBaselineAfterFlush,
  notesDraftIndex,
  notesLoadedFor,
  retargetNotesDraft,
  startNotesDraft,
  type LoadedNotes,
  type NotesDraft,
} from '../shared/notes-draft'
import { useEscOverlay, useEscOverlayOpen } from './esc-overlay'
import { notesMathOf } from './notes-math'
import { NotesText } from './components/NotesText'
import type { NotesMath } from '../shared/notes-math'
import { buildCtxItems } from './context-menu-items'
import { viewablePicture } from './dblclick-action'
import { isMac, nextSelection } from './platform-modifiers'
import * as placeholderNav from './placeholder-nav'

const AUTO_PREVIEW_KEY = 'ai-slides-anim-autopreview'

/** Resizable thumbnail sidebar: drag the right edge; width persisted, clamped to a sane range */
const THUMBS_W_KEY = 'ai-slides-thumbs-width'
const THUMBS_W_DEFAULT = 120
const THUMBS_W_MIN = 110

function clampThumbsW(w: number): number {
  return Math.min(Math.max(w, THUMBS_W_MIN), Math.min(400, Math.round(window.innerWidth * 0.4)))
}

function loadThumbsW(): number {
  const saved = Number(localStorage.getItem(THUMBS_W_KEY))
  return Number.isFinite(saved) && saved > 0 ? clampThumbsW(saved) : THUMBS_W_DEFAULT
}

/** Collect fonts/sizes (pt) of all text runs in a node (including group children, table cells) for ribbon display.
 * fontSizePx includes viewport scale and autofit fontScale; divide them out to get pt. */
function collectFontRuns(
  node: RenderNode,
  scale: number,
  out: Array<{ family: string; sizePt: number }>,
) {
  const pushLayout = (text?: {
    lines: Array<{
      runs: Array<{ fontFamily: string; srcFontFamily?: string; fontSizePx: number }>
    }>
    fontScale?: number
  }) => {
    const norm = scale * (text?.fontScale ?? 1) || 1
    for (const line of text?.lines ?? [])
      for (const run of line.runs)
        out.push({
          // Prefer the model's font name: fontFamily may be a missing-font substitution product
          // (DengXian on mac shows Arial otherwise, even though the file says DengXian)
          family: run.srcFontFamily ?? run.fontFamily,
          sizePt: Math.round((((run.fontSizePx / norm) * 72) / 96) * 2) / 2,
        })
  }
  if (node.type === 'shape' || node.type === 'text') pushLayout(node.text)
  else if (node.type === 'table') for (const cell of node.cells) pushLayout(cell.text)
  else if (node.type === 'group')
    for (const child of node.children) collectFontRuns(child, scale, out)
}

/** Per-paragraph bullet chars of one laid-out text body for the ribbon bullet gallery: '' for a
 * paragraph with no bullet, '#img' for a picture bullet, '#num:<scheme>' for numbered. Lines group into
 * paragraphs on paraStart so wrap continuations don't count. */
function collectBodyBulletChars(
  text:
    | {
        lines: Array<{
          runs: Array<{ text: string; isBullet?: boolean; image?: string; numType?: string }>
          paraStart?: boolean
        }>
      }
    | undefined,
  out: Set<string>,
) {
  if (!text) return
  if (!text.lines.length) {
    out.add('')
    return
  }
  for (let i = 0; i < text.lines.length;) {
    let j = i + 1
    while (j < text.lines.length && !text.lines[j]!.paraStart) j++
    const bullet = text.lines
      .slice(i, j)
      .flatMap((l) => l.runs)
      .find((r) => r.isBullet)
    out.add(
      bullet
        ? bullet.image
          ? '#img'
          : bullet.numType
            ? `#num:${bullet.numType}`
            : bullet.text.trim()
        : '',
    )
    i = j
  }
}

/** Same collection across a node's text bodies (group children, all table cells). */
function collectBulletChars(node: RenderNode, out: Set<string>) {
  if (node.type === 'shape' || node.type === 'text') collectBodyBulletChars(node.text, out)
  else if (node.type === 'table')
    for (const cell of node.cells) collectBodyBulletChars(cell.text, out)
  else if (node.type === 'group') for (const child of node.children) collectBulletChars(child, out)
}

type ParaAlign = 'left' | 'center' | 'right' | 'justify'

/** Per-paragraph alignment of one laid-out text body: layout stamps `align` on every line
 * of a paragraph only when explicit, so an unset line reads as 'left' (the engine default —
 * some alignment is always current). Only paragraph-start lines count (wrap continuations
 * repeat the same value). */
function collectBodyAligns(
  text: { lines: Array<{ align?: ParaAlign; paraStart?: boolean }> } | undefined,
  out: Set<ParaAlign>,
) {
  if (!text) return
  if (!text.lines.length) {
    out.add('left')
    return
  }
  for (const line of text.lines) if (line.paraStart) out.add(line.align ?? 'left')
}

/** Same collection across a node's text bodies (group children, all table cells). */
function collectAligns(node: RenderNode, out: Set<ParaAlign>) {
  if (node.type === 'shape' || node.type === 'text') collectBodyAligns(node.text, out)
  else if (node.type === 'table') for (const cell of node.cells) collectBodyAligns(cell.text, out)
  else if (node.type === 'group') for (const child of node.children) collectAligns(child, out)
}

function collectBodyRtls(
  text: { lines: Array<{ rtl?: boolean; paraStart?: boolean }> } | undefined,
  out: Set<boolean>,
) {
  if (!text) return
  if (!text.lines.length) {
    out.add(false)
    return
  }
  for (const line of text.lines) if (line.paraStart) out.add(line.rtl === true)
}

/** Effective paragraph base direction across a node's text bodies (mirrors collectAligns). */
function collectRtls(node: RenderNode, out: Set<boolean>) {
  if (node.type === 'shape' || node.type === 'text') collectBodyRtls(node.text, out)
  else if (node.type === 'table') for (const cell of node.cells) collectBodyRtls(cell.text, out)
  else if (node.type === 'group') for (const child of node.children) collectRtls(child, out)
}

/** Same box a SlideThumb Stage would occupy, so an unmounted thumbnail keeps the list's scroll geometry */
function thumbBox(slide: RenderSlide, width: number) {
  return { width, height: (slide.heightPx * width) / slide.widthPx }
}

/** Compact deterministic digest of a slide's content for cross-slide undo/redo diffing. */
function slideContentDigest(slide: RenderSlide): string {
  return JSON.stringify(
    { hidden: !!slide.hidden, background: slide.background ?? null, nodes: slide.nodes },
    (key, value: unknown) => {
      if (key === 'dataUrl' && typeof value === 'string' && value.length > 160) {
        return `${value.length}:${value.slice(0, 64)}:${value.slice(-32)}`
      }
      return value
    },
  )
}

/** Collect every element sourceId on a slide, recursing into group children. */
function collectSlideSourceIds(nodes: readonly RenderNode[], out: Set<string>): void {
  for (const n of nodes) {
    out.add(n.sourceId)
    if (n.type === 'group' && Array.isArray(n.children)) {
      collectSlideSourceIds(n.children, out)
    }
  }
}

/**
 * Resolve target slide index and surviving selection after Undo/Redo:
 * - If another slide was altered while `current` did not change, jump to that modified slide.
 * - If a slide was added/deleted, jump to the first index where slide order diverged.
 * - Preserve previously selected element IDs that still exist on the target slide.
 */
export function resolveHistoryNavigation(
  prevSlides: readonly RenderSlide[],
  nextSlides: readonly RenderSlide[],
  current: number,
  prevPartPath: string | undefined,
  prevSelectedIds: readonly string[],
): { nextIndex: number; nextSelectedIds: string[] } {
  if (nextSlides.length === 0) return { nextIndex: 0, nextSelectedIds: [] }

  let nextIndex: number
  if (prevSlides.length !== nextSlides.length) {
    const minLen = Math.min(prevSlides.length, nextSlides.length)
    let diffIdx = -1
    for (let i = 0; i < minLen; i++) {
      if (prevSlides[i]!.partPath !== nextSlides[i]!.partPath) {
        diffIdx = i
        break
      }
    }
    if (diffIdx >= 0) {
      nextIndex = Math.min(diffIdx, nextSlides.length - 1)
    } else {
      nextIndex = Math.min(minLen, nextSlides.length - 1)
    }
  } else {
    const reordered = prevSlides.some((s, i) => s.partPath !== nextSlides[i]!.partPath)
    if (reordered) {
      const followed = prevPartPath ? nextSlides.findIndex((s) => s.partPath === prevPartPath) : -1
      if (followed >= 0) {
        nextIndex = followed
      } else {
        const firstMoved = prevSlides.findIndex((s, i) => s.partPath !== nextSlides[i]!.partPath)
        nextIndex =
          firstMoved >= 0 ? firstMoved : currentAfterHistory(nextSlides, current, prevPartPath)
      }
    } else {
      const changed: number[] = []
      for (let i = 0; i < nextSlides.length; i++) {
        if (slideContentDigest(prevSlides[i]!) !== slideContentDigest(nextSlides[i]!)) {
          changed.push(i)
        }
      }
      if (changed.length > 0) {
        nextIndex = changed.includes(current) ? current : changed[0]!
      } else {
        nextIndex = currentAfterHistory(nextSlides, current, prevPartPath)
      }
    }
  }

  const targetSlide = nextSlides[nextIndex]
  const validIds = new Set<string>()
  if (targetSlide) collectSlideSourceIds(targetSlide.nodes, validIds)
  const nextSelectedIds = prevSelectedIds.filter((id) => validIds.has(id))
  return { nextIndex, nextSelectedIds }
}

/** Group playback settings by slide index for SlideShowView / PresenterView consumption. */
function playbackMapBySlide(
  playbackByKey: Readonly<Record<string, MediaPlaybackSettings>>,
): Record<number, Record<string, MediaPlaybackSettings>> {
  const bySlide: Record<number, Record<string, MediaPlaybackSettings>> = {}
  for (const [key, pb] of Object.entries(playbackByKey)) {
    const sep = key.indexOf(':')
    if (sep <= 0) continue
    const si = Number(key.slice(0, sep))
    const sourceId = key.slice(sep + 1)
    if (!Number.isInteger(si) || !sourceId) continue
    ;(bySlide[si] ??= {})[sourceId] = pb
  }
  return bySlide
}

export interface OutlineParaItem {
  text: string
  level: number
  srcPara: number
  align?: 'left' | 'center' | 'right' | 'justify'
}

export interface OutlineTextBlock {
  sourceId: string
  groupId?: string
  y: number
  fontSize: number
  paragraphs: OutlineParaItem[]
}

/** Extract editable title + body text blocks from a RenderSlide for Outline View. */
export function extractOutlineBlocks(slide: RenderSlide): {
  title: OutlineTextBlock | null
  bodies: OutlineTextBlock[]
} {
  const blocks: OutlineTextBlock[] = []
  const walk = (nodes: readonly RenderNode[], topGroupId?: string) => {
    for (const n of nodes) {
      if ((n.type === 'shape' || n.type === 'text') && n.text) {
        const lines = n.text.lines ?? []
        const paragraphs: OutlineParaItem[] = []
        let paraIdx = -1
        for (const line of lines) {
          const lineText = line.runs.map((r) => r.text).join('')
          const trail = line.trailingSpace ? (line.trailingText ?? ' ') : ''
          if (line.paraStart || paragraphs.length === 0) {
            paraIdx++
            paragraphs.push({
              text: `${lineText}${trail}`,
              level: line.level ?? 0,
              srcPara: paraIdx,
              ...(line.align ? { align: line.align } : {}),
            })
          } else {
            paragraphs[paragraphs.length - 1]!.text += `${lineText}${trail}`
          }
        }
        if (paragraphs.length === 0) {
          paragraphs.push({ text: '', level: 0, srcPara: 0 })
        }
        blocks.push({
          sourceId: n.sourceId,
          ...(topGroupId ? { groupId: topGroupId } : {}),
          y: n.box?.y ?? 0,
          fontSize: lines[0]?.runs[0]?.fontSizePx ?? 0,
          paragraphs,
        })
      }
      if (n.type === 'group' && Array.isArray(n.children)) {
        walk(n.children, topGroupId ?? n.sourceId)
      }
    }
  }
  walk(slide.nodes)
  if (blocks.length === 0) return { title: null, bodies: [] }
  const nonEmpty = blocks.filter((b) => b.paragraphs.some((p) => p.text.trim().length > 0))
  const pool = nonEmpty.length > 0 ? nonEmpty : blocks
  const title = [...pool].sort((a, b) => b.fontSize - a.fontSize || a.y - b.y)[0]!
  const bodies = blocks.filter((b) => b !== title).sort((a, b) => a.y - b.y)
  return { title, bodies }
}

function buildEditParagraphs(paras: readonly OutlineParaItem[]): EditParagraph[] {
  return paras.map((p) => ({
    runs: [{ text: p.text }],
    level: p.level,
    srcPara: p.srcPara,
    ...(p.align ? { align: p.align } : {}),
  }))
}

export interface EditableOutlineViewProps {
  slides: readonly RenderSlide[]
  current: number
  readOnly?: boolean
  noTextLabel: string
  onSelectSlide: (slideIndex: number) => void
  onCommitText: (
    slideIndex: number,
    sourceId: string,
    paragraphs: EditParagraph[],
    groupId?: string,
  ) => Promise<void> | void
  onAddSlideAfter: (slideIndex: number) => Promise<void> | void
  onMoveSlide: (fromIndex: number, toIndex: number) => Promise<void> | void
}

/**
 * Interactive Editable Outline View: inline slide title and paragraph editing via editText,
 * Enter to insert a paragraph, Ctrl/Cmd+Enter to insert a new slide, Tab/Shift+Tab to indent
 * or outdent outline level, and drag-and-drop slide reordering.
 */
export function EditableOutlineView({
  slides,
  current,
  readOnly = false,
  noTextLabel,
  onSelectSlide,
  onCommitText,
  onAddSlideAfter,
  onMoveSlide,
}: EditableOutlineViewProps) {
  const [drafts, setDrafts] = useState<Record<string, string>>({})
  const [dragIdx, setDragIdx] = useState<number | null>(null)
  const [dropIdx, setDropIdx] = useState<number | null>(null)
  const inputRefs = useRef<Record<string, HTMLInputElement | null>>({})
  const pendingFocusRef = useRef<string | null>(null)

  useEffect(() => {
    const key = pendingFocusRef.current
    if (!key) return
    const el = inputRefs.current[key]
    if (el) {
      pendingFocusRef.current = null
      el.focus()
    }
  })

  const fieldKey = (si: number, sourceId: string, paraIdx: number) => `${si}:${sourceId}:${paraIdx}`

  const commitBlock = (si: number, block: OutlineTextBlock, nextParas: OutlineParaItem[]) => {
    if (readOnly) return
    void onCommitText(si, block.sourceId, buildEditParagraphs(nextParas), block.groupId)
  }

  const handleFieldBlur = (si: number, block: OutlineTextBlock, paraIdx: number) => {
    const key = fieldKey(si, block.sourceId, paraIdx)
    const draft = drafts[key]
    if (draft === undefined) return
    setDrafts((prev) => {
      const next = { ...prev }
      delete next[key]
      return next
    })
    const original = block.paragraphs[paraIdx]?.text ?? ''
    if (draft === original) return
    const nextParas = block.paragraphs.map((p, idx) =>
      idx === paraIdx ? { ...p, text: draft } : p,
    )
    commitBlock(si, block, nextParas)
  }

  const handleFieldKeyDown = (
    e: React.KeyboardEvent<HTMLInputElement>,
    si: number,
    block: OutlineTextBlock,
    paraIdx: number,
    isTitle: boolean,
  ) => {
    if (readOnly) return
    const key = fieldKey(si, block.sourceId, paraIdx)
    const curText = drafts[key] ?? block.paragraphs[paraIdx]?.text ?? ''

    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
      e.preventDefault()
      handleFieldBlur(si, block, paraIdx)
      void onAddSlideAfter(si)
      return
    }

    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault()
      const currentParas = block.paragraphs.map((p, idx) =>
        idx === paraIdx ? { ...p, text: curText } : p,
      )
      const inserted: OutlineParaItem = {
        text: '',
        level: currentParas[paraIdx]?.level ?? 0,
        srcPara: currentParas[paraIdx]?.srcPara ?? paraIdx,
        ...(currentParas[paraIdx]?.align ? { align: currentParas[paraIdx]!.align } : {}),
      }
      const nextParas = [
        ...currentParas.slice(0, paraIdx + 1),
        inserted,
        ...currentParas.slice(paraIdx + 1),
      ]
      setDrafts((prev) => {
        const next = { ...prev }
        delete next[key]
        return next
      })
      pendingFocusRef.current = fieldKey(si, block.sourceId, paraIdx + 1)
      commitBlock(si, block, nextParas)
      return
    }

    if (e.key === 'Tab') {
      e.preventDefault()
      const curLevel = block.paragraphs[paraIdx]?.level ?? 0
      const nextLevel = e.shiftKey ? Math.max(0, curLevel - 1) : Math.min(8, curLevel + 1)
      if (nextLevel === curLevel && curText === (block.paragraphs[paraIdx]?.text ?? '')) return
      const nextParas = block.paragraphs.map((p, idx) =>
        idx === paraIdx ? { ...p, text: curText, level: nextLevel } : p,
      )
      setDrafts((prev) => {
        const next = { ...prev }
        delete next[key]
        return next
      })
      commitBlock(si, block, nextParas)
      return
    }

    if (e.key === 'Backspace' && !isTitle && curText === '' && block.paragraphs.length > 1) {
      e.preventDefault()
      const nextParas = block.paragraphs.filter((_, idx) => idx !== paraIdx)
      setDrafts((prev) => {
        const next = { ...prev }
        delete next[key]
        return next
      })
      pendingFocusRef.current = fieldKey(si, block.sourceId, Math.max(0, paraIdx - 1))
      commitBlock(si, block, nextParas)
    }
  }

  return (
    <SpringTrack
      className="outline-pane"
      role="listbox"
      aria-label="Outline View"
      tabIndex={0}
      activeKey={String(current)}
      axis="y"
      preset="treeActive"
      hoverPreset="treeHover"
      keyAttr="data-outline-slide"
      itemSelector=".outline-item"
      skipSelector=".active"
      indicatorClassName="spring-active-row"
      hoverClassName="spring-hover-row"
      accentClassName="spring-accent-bar"
      accentInsetPx={6}
      disabled={dragIdx !== null}
    >
      {slides.map((s, si) => {
        const { title, bodies } = extractOutlineBlocks(s)
        const isDragging = dragIdx === si
        const isDropTarget = dropIdx === si && dragIdx !== null && dragIdx !== si
        return (
          <div
            key={s.partPath || si}
            role="option"
            aria-selected={si === current}
            data-outline-slide={si}
            draggable={!readOnly}
            onDragStart={(e) => {
              if (readOnly) return
              setDragIdx(si)
              e.dataTransfer.effectAllowed = 'move'
              e.dataTransfer.setData('text/plain', String(si))
            }}
            onDragOver={(e) => {
              if (readOnly || dragIdx === null) return
              e.preventDefault()
              setDropIdx(si)
            }}
            onDragLeave={() => {
              if (dropIdx === si) setDropIdx(null)
            }}
            onDrop={(e) => {
              e.preventDefault()
              const from = dragIdx
              setDragIdx(null)
              setDropIdx(null)
              if (from !== null && from !== si && !readOnly) {
                void onMoveSlide(from, si)
              }
            }}
            onDragEnd={() => {
              setDragIdx(null)
              setDropIdx(null)
            }}
            className={`outline-item${si === current ? ' active' : ''}${isDragging ? ' is-dragging' : ''}${isDropTarget ? ' is-drop-target' : ''}`}
            onClick={() => onSelectSlide(si)}
          >
            <span className="outline-num">{si + 1}</span>
            <div className="outline-body">
              {title ? (
                <>
                  {title.paragraphs.map((p, pi) => {
                    const key = fieldKey(si, title.sourceId, pi)
                    const val = drafts[key] ?? p.text
                    const isFirst = pi === 0
                    return (
                      <input
                        key={key}
                        ref={(el) => {
                          inputRefs.current[key] = el
                        }}
                        type="text"
                        className={isFirst ? 'outline-title-input' : 'outline-line-input'}
                        data-outline-role={isFirst ? 'title' : 'line'}
                        data-outline-level={p.level}
                        style={
                          !isFirst && p.level > 0 ? { paddingLeft: `${p.level * 14}px` } : undefined
                        }
                        readOnly={readOnly}
                        placeholder={isFirst ? noTextLabel : undefined}
                        value={val}
                        onFocus={() => onSelectSlide(si)}
                        onClick={(e) => e.stopPropagation()}
                        onChange={(e) => setDrafts((prev) => ({ ...prev, [key]: e.target.value }))}
                        onBlur={() => handleFieldBlur(si, title, pi)}
                        onKeyDown={(e) => handleFieldKeyDown(e, si, title, pi, isFirst)}
                      />
                    )
                  })}
                </>
              ) : (
                <div className="outline-title">{noTextLabel}</div>
              )}
              {bodies.map((block) =>
                block.paragraphs.map((p, pi) => {
                  const key = fieldKey(si, block.sourceId, pi)
                  const val = drafts[key] ?? p.text
                  return (
                    <input
                      key={key}
                      ref={(el) => {
                        inputRefs.current[key] = el
                      }}
                      type="text"
                      className="outline-line-input"
                      data-outline-role="line"
                      data-outline-level={p.level}
                      style={p.level > 0 ? { paddingLeft: `${p.level * 14}px` } : undefined}
                      readOnly={readOnly}
                      value={val}
                      onFocus={() => onSelectSlide(si)}
                      onClick={(e) => e.stopPropagation()}
                      onChange={(e) => setDrafts((prev) => ({ ...prev, [key]: e.target.value }))}
                      onBlur={() => handleFieldBlur(si, block, pi)}
                      onKeyDown={(e) => handleFieldKeyDown(e, si, block, pi, false)}
                    />
                  )
                }),
              )}
            </div>
          </div>
        )
      })}
    </SpringTrack>
  )
}

export interface SelectionSnapshot {
  startContainer: Node
  startOffset: number
  endContainer: Node
  endOffset: number
  text: string
}

/** Capture a lightweight signature for a non-collapsed DOM Selection. */
export function captureSelectionSnapshot(sel: Selection | null): SelectionSnapshot | null {
  if (!sel || sel.isCollapsed || sel.rangeCount === 0) return null
  const range = sel.getRangeAt(0)
  return {
    startContainer: range.startContainer,
    startOffset: range.startOffset,
    endContainer: range.endContainer,
    endOffset: range.endOffset,
    text: sel.toString(),
  }
}

/** Return true when two selection snapshots point to the exact same range and text. */
export function isSameSelectionSnapshot(
  a: SelectionSnapshot | null,
  b: SelectionSnapshot | null,
): boolean {
  if (!a || !b) return false
  return (
    a.startContainer === b.startContainer &&
    a.startOffset === b.startOffset &&
    a.endContainer === b.endContainer &&
    a.endOffset === b.endOffset &&
    a.text === b.text
  )
}

/** Ignore Escape and modifier-only keyups so dismissing MiniToolbar does not re-open it. */
export function shouldIgnoreMiniToolbarKeyup(key: string): boolean {
  return key === 'Escape' || key === 'Shift' || key === 'Control' || key === 'Alt' || key === 'Meta'
}

export function App() {
  const { lang } = useI18n()
  const [slides, setSlides] = useState<RenderSlide[]>([])
  // Layouts may reference Office-private fonts (resolved in main); register them as FontFaces
  useEffect(() => {
    if (slides.length) void syncPrivateFonts()
  }, [slides])
  const [path, setPath] = useState<string | null>(null)
  // Deck references catalog fonts that are missing locally → one-click download banner
  const [missingFonts, setMissingFonts] = useState<string[]>([])
  const [fontBannerBusy, setFontBannerBusy] = useState(false)
  const missingFontsDismissed = useRef(false)
  const refreshMissingFonts = useCallback(() => {
    if (missingFontsDismissed.current) return
    window.slidesApi
      .fontMissing?.()
      .then((m) => setMissingFonts(m ?? []))
      .catch(() => {})
  }, [])
  const hasSlides = slides.length > 0
  useEffect(() => {
    missingFontsDismissed.current = false
    if (hasSlides) refreshMissingFonts()
  }, [path, hasSlides, refreshMissingFonts])
  // Font store changed (download / local install): re-register FontFaces, refresh the banner
  useEffect(
    () =>
      window.slidesApi.onFontsChanged?.(() => {
        void syncPrivateFonts()
        refreshMissingFonts()
      }),
    [refreshMissingFonts],
  )
  const downloadMissingFonts = useCallback(async () => {
    setFontBannerBusy(true)
    try {
      for (const f of missingFonts) await window.slidesApi.fontDownload?.(f)
    } finally {
      setFontBannerBusy(false)
      refreshMissingFonts()
    }
  }, [missingFonts, refreshMissingFonts])
  /** Theme body default font (fallback for the font box when the selection has no text element) */
  const [defaultFont, setDefaultFont] = useState<string | null>(null)
  const [current, setCurrent] = useState(0)
  const [slideSelRaw, setSelectedSlides] = useState<number[]>([0])
  const [selectedIds, setSelectedIds] = useState<string[]>([])
  /** Group being edited from inside (double-click to enter, click outside/Esc to exit); the selection may contain its children */
  const [enteredGroupId, setEnteredGroupId] = useState<string | null>(null)
  const [ungroupedSets, setUngroupedSets] = useState<UngroupedSet[]>([])
  const [contextTabRequest, setContextTabRequest] = useState<ContextTabRequest | null>(null)
  const openContextTab = useCallback(
    (tab: ContextTab) => setContextTabRequest((prev) => ({ tab, seq: (prev?.seq ?? 0) + 1 })),
    [],
  )
  const [editing, setEditing] = useState<EditingState | null>(null)
  const [editingCell, setEditingCell] = useState<EditingCellState | null>(null)
  const [tableRangeRaw, setTableRange] = useState<TableRange | null>(null)
  const [chartPickRaw, setChartPick] = useState<ChartSelection | null>(null)
  const [smartArtPickRaw, setSmartArtPick] = useState<SmartArtPick | null>(null)
  const [smartArtPaneOpen, setSmartArtPaneOpen] = useState(false)
  const [smartArtInline, setSmartArtInline] = useState<
    (SmartArtInlineTarget & { slideIndex: number }) | null
  >(null)
  // asked once, of the pane of one diagram: that pane puts the caret there and clears it
  const [smartArtFocus, setSmartArtFocus] = useState<{ key: string; path: number[] } | null>(null)
  // Armed shape draw mode (ribbon gallery pick); null = normal selection behavior
  const [drawKind, setDrawKind] = useState<InsertKind | null>(null)
  /** Latest-state bundle for the extracted action modules; refreshed every render (see action-context.ts). */
  const ctxRef = useRef<ActionCtx>(null as unknown as ActionCtx)
  const [zoom, setZoom] = useState(1)
  /** unscaled layout size of .stage-scale — its transform-scaled visual size is
   * scaleBox * zoom, which the wrapper zoom-box adopts so scrolling can reach it all */
  const stageScaleRef = useRef<HTMLDivElement | null>(null)
  const stageRelRef = useRef<HTMLDivElement | null>(null)
  const zoomBoxRef = useRef<HTMLDivElement | null>(null)
  const [scaleBox, setScaleBox] = useState<{ w: number; h: number } | null>(null)
  const [dirty, setDirty] = useState(false)
  const [status, setStatus] = useState('')
  // Status messages auto-dismiss after 4s: operation feedback needs only a brief showing; persistent info (page number/file name) lives on the left and in the title bar
  useEffect(() => {
    if (!status) return
    const t = window.setTimeout(() => setStatus(''), 4000)
    return () => window.clearTimeout(t)
  }, [status])
  const [showThumbs, setShowThumbs] = useState(true)
  // ── Thumbnail sidebar width (drag the divider to resize; persisted) ─────────
  const [thumbsW, setThumbsW] = useState(loadThumbsW)
  const [resizingThumbs, setResizingThumbs] = useState(false)
  const thumbsListRef = useRef<HTMLDivElement | null>(null)
  // Re-clamp when the window shrinks (max is 40% of the window), like the AI panel
  useEffect(() => {
    const onResize = () => setThumbsW((w) => clampThumbsW(w))
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])
  /** Drag to resize: width state follows the pointer (rAF-throttled so the Konva
   * thumbnails re-render at most once per frame); persisted on release. */
  const startThumbsResize = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault()
    const list = thumbsListRef.current
    if (!list) return
    const left = list.getBoundingClientRect().left
    setResizingThumbs(true)
    document.body.style.cursor = 'col-resize'
    document.body.style.userSelect = 'none'
    let w = thumbsW
    let raf = 0
    const onMove = (ev: PointerEvent) => {
      w = clampThumbsW(ev.clientX - left)
      if (!raf)
        raf = requestAnimationFrame(() => {
          raf = 0
          setThumbsW(w)
        })
    }
    const onUp = () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
      if (raf) cancelAnimationFrame(raf)
      setResizingThumbs(false)
      document.body.style.cursor = ''
      document.body.style.userSelect = ''
      setThumbsW(w)
      localStorage.setItem(THUMBS_W_KEY, String(Math.round(w)))
    }
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
  }
  const [autoSave, setAutoSave] = useAutoSavePref('ai-slides-auto-save', window.slidesApi)
  useEffect(() => {
    window.slidesApi.setAutoSavePref?.(autoSave)
  }, [autoSave])
  const [showFormat, setShowFormat] = useState(false)
  const [showBgFormat, setShowBgFormat] = useState(false)
  const [_recent, setRecent] = useState<string[]>([])
  const consumePendingRef = useRef<ReturnType<typeof window.slidesApi.consumePendingOpen> | null>(
    null,
  )
  const bootHandledRef = useRef(false)
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(new Map())
  const imageLoaderRef = useRef<ReturnType<typeof createImageLoader> | null>(null)
  const [hasClipboard, setHasClipboard] = useState(false)
  // The clipboard is app-wide (copies land from other windows) and external content counts too
  useEffect(() => {
    const probe = () => void window.slidesApi.clipboardProbe().then(setHasClipboard)
    probe()
    window.addEventListener('focus', probe)
    return () => window.removeEventListener('focus', probe)
  }, [])
  const [transition, setTransition] = useState<TransitionKind>('none')
  const [transInfo, setTransInfo] = useState<TransitionInfo>({
    kind: 'none',
    variant: null,
    durationMs: null,
    advanceOnClick: true,
    advanceMs: null,
  })
  // ── Animations tab: current page's animation list + pane/preview ─────────────
  const [animations, setAnimations] = useState<AnimationItem[]>([])
  const [showAnimPane, setShowAnimPane] = useState(false)
  // PowerPoint moves a path drawn for a shape to the shape's centre only once the document has shown its Animation Pane
  const animPaneShownRef = useRef(false)
  if (showAnimPane) animPaneShownRef.current = true
  /** Effect Options > Path > Edit Points is on for the picked path effect */
  const [pathEdit, setPathEdit] = useState<number | null>(null)
  /**
   * Path Animation > Custom: the path being drawn on the slide, for the selected objects or,
   * with `rows`, for the effects selected in the pane
   */
  const [pathDraw, setPathDraw] = useState<{
    sourceIds: string[]
    rows: number[] | null
    kind: PathDrawKind
    fromCentre: boolean
  } | null>(null)
  const [animTabOpen, setAnimTabOpen] = useState(false)
  const onRibbonTab = useCallback((tab: string) => setAnimTabOpen(tab === 'animations'), [])
  /** Animation pane selection, the row the timing controls bind to last */
  const [selAnims, setSelAnims] = useState<number[]>([])
  const selAnim = selAnims.at(-1) ?? -1
  const setSelAnim = useCallback((value: React.SetStateAction<number>) => {
    setSelAnims((sel) => {
      const cur = sel.at(-1) ?? -1
      const next = typeof value === 'function' ? value(cur) : value
      return next === cur ? sel : next < 0 ? [] : [next]
    })
  }, [])
  /** Canvas animation preview (plays when nonce>0; re-entering +1) */
  const [animPreview, setAnimPreview] = useState(0)
  /** AutoPreview: the effect just applied, played on its objects */
  const [hoverAnim, setHoverAnim] = useState<{
    nonce: number
    items: AnimationItem[]
    applied?: boolean
  } | null>(null)
  const [inkTool, setInkTool] = useState<InkTool>('select')
  const [inkEraser, setInkEraser] = useState<EraserKind>('stroke')
  // Review > Hide Ink: a view setting of this window; the ink stays in the file
  const [inkHidden, setInkHidden] = useState(false)
  const inkEraserRef = useRef(inkEraser)
  inkEraserRef.current = inkEraser
  const [inkPresets, setInkPresets] = useState<InkPreset[]>(loadInkPresets)
  const [inkActiveId, setInkActiveId] = useState(() => loadInkPresets()[0]!.id)
  const inkActive = inkPresets.find((p) => p.id === inkActiveId) ?? inkPresets[0]!
  const onInkPresets = useCallback((next: InkPreset[]) => {
    setInkPresets(next)
    saveInkPresets(next)
  }, [])
  const [ctxMenu, setCtxMenu] = useState<CtxMenuState>(null)
  /** "Change Shape" gallery popover: anchor point + the shape it retargets */
  const [shapeGalleryAt, setShapeGalleryAt] = useState<{
    targetId: string
    x: number
    y: number
  } | null>(null)
  // ── Sections: grouping data + collapsed state + renaming state ────────────────
  const [sections, setSections] = useState<SectionInfo[]>([])
  const [collapsedSecs, setCollapsedSecs] = useState<Set<string>>(new Set())
  const [renamingSec, setRenamingSec] = useState<{ id: string; value: string } | null>(null)
  const stageWrapRef = useRef<HTMLDivElement | null>(null)
  const [stageViewportSize, setStageViewportSize] = useState({ w: 0, h: 0 })
  // ── View tab: view mode + display toggles ─────────────────────────────
  const [viewMode, setViewMode] = useState<SlidesViewMode>('normal')
  // Follow slide changes made outside the list (arrow keys, canvas paging); viewMode/showThumbs
  // re-run it because the list remounts at scroll 0 when the normal view returns
  useEffect(() => {
    thumbsListRef.current?.querySelector('.thumb.active')?.scrollIntoView({ block: 'nearest' })
  }, [current, showThumbs, viewMode])
  const [masterItems, setMasterItems] = useState<MasterPartItem[] | null>(null)
  const [masterView, setMasterView] = useState<MasterViewKind>('slide')
  // Handout Master's Slides Per Page lives for the session: PowerPoint does not store it either
  const [handoutPerPage, setHandoutPerPage] = useState<HandoutPick | null>(null)
  const [notesFrames, setNotesFrames] = useState<NotesPageFrames | null>(null)
  const [notesTexts, setNotesTexts] = useState<{ index: number; texts: NotesPageText[] } | null>(
    null,
  )
  // ── Slide show: when non-null, covers the whole window (startAt is the start page index;
  //    customOrder = custom show playback sequence; rehearse = rehearsal timing mode) ────────
  const [slideShow, setSlideShow] = useState<SlideShowState | null>(null)
  /** Presenter view (single-window version; mutually exclusive with slideShow) */
  const [presenter, setPresenter] = useState<PresenterState | null>(null)
  // ── Custom shows: document-level list (persisted to localStorage by file path) + management dialog ──
  const [customShows, setCustomShows] = useState<CustomShow[]>([])
  const [customShowDlgOpen, setCustomShowDlgOpen] = useState(false)
  const [findOpen, setFindOpen] = useState(false)
  /** Per-page dwell seconds awaiting confirmation after rehearsal (non-null shows the "save?" confirmation dialog) */
  const [pendingRehearse, setPendingRehearse] = useState<number[] | null>(null)
  const [pendingRecording, setPendingRecording] = useState<NarrationTake | null>(null)
  const [showRuler, setShowRuler] = useState(false)
  const grid = useGridGuides(() => setDirty(true))
  const { showGrid, showGuides, guides } = grid
  const masterGuides = useRef<MasterGuideActions | null>(null)
  const [inherited, setInherited] = useState<InheritedGuides>(NO_INHERITED_GUIDES)
  const [gridDlgOpen, setGridDlgOpen] = useState(false)
  /** Align to Slide / Align Selected Objects as last picked; null follows the selection */
  const [alignPref, setAlignPref] = useState<AlignTarget | null>(null)
  /** Reorder Objects: the layered view, over every object or only those overlapping the picked one */
  const [reorderView, setReorderView] = useState<{ overlapOnly: boolean } | null>(null)
  const [formatSection, setFormatSection] = useState<{
    section: FormatSection
    nonce: number
  } | null>(null)
  // PowerPoint model: the notes pane is SHOWN by default (type in place); the
  // Notes buttons hide/show it entirely; drag its top edge to any height, all
  // the way down to hide.
  const [showNotes, setShowNotes] = useState(true)
  const [notesText, setNotesText] = useState('')
  /** The equations in the current page's notes, drawn in place of their readings */
  const [notesMaths, setNotesMaths] = useState<NotesMath[]>([])
  /** The slide `notesText` was read for; behind `current` while a page's notes load */
  const [notesFor, setNotesFor] = useState(-1)
  /** Unsaved notes draft (flushed before page switch/save) */
  const notesDraftRef = useRef<NotesDraft | null>(null)
  const [notesDrafting, setNotesDrafting] = useState(false)
  /** Notes as last read from the document, so a draft knows what it started from */
  const notesLoadedRef = useRef<LoadedNotes | null>(null)
  /** Notes pane height (px): default shows ~4 lines (PowerPoint-like), drag-resizable */
  const [notesHeight, setNotesHeight] = useState(100)
  const [resizingNotes, setResizingNotes] = useState(false)
  const notesDragRef = useRef<{ startY: number; startH: number } | null>(null)
  /** Splitter drag shared by the pane's top handle (startH = current height) and
   * the invisible pull-zone when hidden (startH = 0): below 20px = hidden
   * (restoring the pre-drag height for the Notes button), else live-resize. */
  const startNotesDrag = useCallback((e: React.MouseEvent, startH: number) => {
    e.preventDefault()
    setResizingNotes(true)
    notesDragRef.current = { startY: e.clientY, startH }
    const onMove = (ev: MouseEvent) => {
      const d = notesDragRef.current
      if (!d) return
      const raw = d.startH - (ev.clientY - d.startY)
      if (raw < 20) {
        setShowNotes(false)
        if (d.startH >= 30) setNotesHeight(Math.max(30, Math.min(480, d.startH)))
      } else {
        setShowNotes(true)
        setNotesHeight(Math.max(30, Math.min(480, raw)))
      }
    }
    const onUp = () => {
      notesDragRef.current = null
      setResizingNotes(false)
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
  }, [])
  // ── Review tab: comments ────────────────────────────────────────────────
  const [comments, setComments] = useState<SlideComment[]>([])
  const [showComments, setShowComments] = useState(false)
  const [showSelPane, setShowSelPane] = useState(false)
  const [objectRows, setObjectRows] = useState<SlideObjectRow[]>([])
  const [commentsFocusNonce, setCommentsFocusNonce] = useState(0)
  /** Notes/comments must be re-fetched after undo/redo (they're not in RenderSlide) */
  const [annotationsNonce, setAnnotationsNonce] = useState(0)
  // ── Insert tab extensions: dialogs + screen recording ──────────────────────
  const [linkDialog, setLinkDialog] = useState<LinkDialogState | null>(null)
  const [actionDialog, setActionDialog] = useState<ActionDialogState | null>(null)
  const [recordAudioOpen, setRecordAudioOpen] = useState(false)
  const [insertObjectOpen, setInsertObjectOpen] = useState(false)
  const [screenshotOpen, setScreenshotOpen] = useState(false)
  const [hfDialog, setHfDialog] = useState<HfDialogState | null>(null)
  // the dialog, with the text an equation goes into (captured before the dialog takes focus)
  // and, when one is being changed, its formula
  const [eqDialog, setEqDialog] = useState<{
    target?: insertActions.EquationTarget
    latex?: string
  } | null>(null)
  const eqTargetRef = useRef<insertActions.EquationTarget | undefined>(undefined)
  const noteEquationTarget = useCallback(() => {
    eqTargetRef.current = insertActions.equationTargetNow(ctxRef.current)
  }, [])
  const setEqDialogOpen = useCallback((open: React.SetStateAction<boolean>) => {
    if (open === false) return setEqDialog(null)
    setEqDialog({ target: insertActions.equationTargetNow(ctxRef.current) ?? eqTargetRef.current })
    eqTargetRef.current = undefined
  }, [])
  const [viewZoomOpen, setViewZoomOpen] = useState(false)
  /** Set Up Show dialog, open on the setup read from the deck */
  const [showSetupDialog, setShowSetupDialog] = useState<ShowSetup | null>(null)
  /** The deck's Set Up Show, held so a show starts without waiting on it */
  const [showSetup, setShowSetup] = useState<ShowSetup | null>(null)
  /** Ticks when a window on the same file changed the deck: what is not in RenderSlide is read again */
  const [sharedEditNonce, setSharedEditNonce] = useState(0)
  const [renameOpen, setRenameOpen] = useState(false)
  const [propsDialog, setPropsDialog] = useState<DeckPropertiesInfo | null>(null)
  const [templateGalleryOpen, setTemplateGalleryOpen] = useState(false)
  const [readOnly, setReadOnly] = useState(false)
  const [readOnlyRecommended, setReadOnlyRecommended] = useState(false)
  const [readOnlyPrompt, setReadOnlyPrompt] = useState(false)
  const [encryptionState, setEncryptionState] = useState<DeckEncryptionState>({
    encrypted: false,
    diskEncrypted: false,
    pendingChange: false,
  })
  const [passwordPrompt, setPasswordPrompt] = useState<{
    path: string
    fileName?: string
    error: string | null
    busy: boolean
  } | null>(null)
  const [changePasswordOpen, setChangePasswordOpen] = useState(false)
  const [spellingOpen, setSpellingOpen] = useState(false)
  const spellIgnoredRef = useRef<Set<string>>(new Set())
  const [languageDialog, setLanguageDialog] = useState<ReturnType<
    typeof readProofingScopes
  > | null>(null)
  const [autoCorrectOpen, setAutoCorrectOpen] = useState(false)
  const [thesaurus, setThesaurus] = useState<{ word: string; seq: number } | null>(null)
  // what the file says about opening read-only, and what this session answered
  const loadReadOnly = useCallback(() => {
    void Promise.resolve(window.slidesApi.getReadOnly?.())
      .catch(() => null)
      .then((state) => {
        setReadOnlyRecommended(!!state?.recommended)
        setReadOnly(!!state?.readOnly)
        setReadOnlyPrompt(!!state?.recommended && !state.asked)
      })
  }, [])
  const loadEncryptionState = useCallback(() => {
    void Promise.resolve(window.slidesApi.getEncryptionState?.())
      .catch(() => null)
      .then((state) => {
        setEncryptionState(
          state ?? { encrypted: false, diskEncrypted: false, pendingChange: false },
        )
      })
  }, [])
  /** The read of the open deck's setup now under way; a newer read (another deck, an undo) replaces it */
  const showSetupLoadRef = useRef<Promise<ShowSetup | null> | null>(null)
  const loadShowSetup = useCallback(() => {
    const load = window.slidesApi.getShowSetup().catch(() => null)
    showSetupLoadRef.current = load
    void load.then((setup) => {
      if (showSetupLoadRef.current === load) setShowSetup(setup)
    })
  }, [])
  const [symbolOpen, setSymbolOpen] = useState(false)
  const [replaceFontsOpen, setReplaceFontsOpen] = useState(false)
  const [themeColorsOpen, setThemeColorsOpen] = useState(false)
  const [themeFontsOpen, setThemeFontsOpen] = useState(false)
  const [themeFonts, setThemeFonts] = useState<ThemeFontPair | null>(null)
  const [iconsDialogOpen, setIconsDialogOpen] = useState(false)
  const [themeScheme, setThemeScheme] = useState<ThemeScheme | null>(null)
  const [reuseSource, setReuseSource] = useState<ReuseSource | null>(null)
  const [tableDialogOpen, setTableDialogOpen] = useState(false)
  const [zoomDialog, setZoomDialog] = useState<zoomActions.ZoomMode | null>(null)
  /** Design › Slide Size › Custom Size… open, with the deck size it opened on */
  const [slideSizeDialog, setSlideSizeDialog] = useState<{ cx: number; cy: number } | null>(null)
  const [fontDialog, setFontDialog] = useState<FontDialogValues | null>(null)
  const [paragraphDialog, setParagraphDialog] = useState<ParagraphDialogValues | null>(null)
  const [columnsDialog, setColumnsDialog] = useState<ColumnsValues | null>(null)
  const [cellMarginsDialog, setCellMarginsDialog] = useState<CellTextLayoutValues | null>(null)
  const [splitCellsOpen, setSplitCellsOpen] = useState(false)
  // View Gridlines (Table Layout): dashed lines on the editing canvas where a table has no border
  const [tableGridlines, setTableGridlines] = useState(false)
  const recorderRef = useRef<{ rec: MediaRecorder; stream: MediaStream } | null>(null)
  const [recording, setRecording] = useState(false)
  // ── Layout picking: layout list + slide size (loaded after the file opens) ─────────────────
  const [layoutsResult, setLayoutsResult] = useState<GetLayoutsResult | null>(null)
  // ── Picture crop mode ─────────────────────────────────────────────────────
  /** Non-null enters crop mode */
  const [cropTarget, setCropTarget] = useState<CropTargetState | null>(null)
  const [editPointsTarget, setEditPointsTarget] = useState<EditPointsState | null>(null)
  // ── Picture cutout (background removal) mode ───────────────────────────────
  /** Non-null opens the cutout dialog (dataUrl is the full original image data) */
  const [cutoutTarget, setCutoutTarget] = useState<CutoutTargetState | null>(null)
  // ── Format painter ───────────────────────────────────────────────────────
  /** Copied format (null = nothing copied yet) */
  const [brushFormat, setBrushFormat] = useState<BrushFormat | null>(null)
  /**
   * Format painter mode:
   *  - null    = not in format painter mode
   *  - 'once'  = paste format once (exits after one click)
   *  - 'continuous' = continuous mode (double-click the button to enter, Esc to exit)
   */
  const [brushMode, setBrushMode] = useState<'once' | 'continuous' | null>(null)
  const [animPainter, setAnimPainter] = useState<AnimationItem[] | null>(null)
  const [pasteSpecial, setPasteSpecial] = useState<PasteFormat[] | null>(null)

  const slide = slides[current]
  // Rail multi-selection: stale entries (page deleted, anchor moved elsewhere) collapse to the anchor
  const selectedSlides = useMemo(
    () => normalizeSelection(slideSelRaw, current, slides.length),
    [slideSelRaw, current, slides.length],
  )
  useEffect(() => {
    // Compare by content: with no deck the normalizer yields a fresh [0] every render
    const same =
      selectedSlides.length === slideSelRaw.length &&
      selectedSlides.every((v, k) => v === slideSelRaw[k])
    if (!same) setSelectedSlides(selectedSlides)
  }, [selectedSlides, slideSelRaw])
  const hasDoc = !!slide

  /// True when no slide carries real content (only master decorations and
  /// untouched empty placeholders) — the ribbon's one-click AI actions grey out.
  const deckEmpty = useMemo(() => {
    const nodesHaveContent = (nodes: RenderNode[]): boolean =>
      nodes.some((n) => {
        if (n.decoration) return false
        if (n.type === 'group') return nodesHaveContent(n.children)
        if (n.type === 'picture' || n.type === 'table' || n.type === 'chart') return true
        if (n.type === 'shape' || n.type === 'text') {
          const hasText = (n.text?.lines ?? []).some((line) =>
            line.runs.some((run) => run.text.trim() !== ''),
          )
          // A drawn shape counts even without text; an untouched placeholder doesn't.
          return hasText || (n.type === 'shape' && !n.placeholder)
        }
        return false
      })
    return slides.every((s) => !nodesHaveContent(s.nodes))
  }, [slides])

  /** Write the notes draft back to the main process (called on page switch / blur / before save). */
  const flushNotes = useCallback(async () => {
    const pending = notesDraftRef.current
    if (!pending) {
      setNotesDrafting(false)
      return
    }
    notesDraftRef.current = null
    const ok = await window.slidesApi.setNotes({ slideIndex: pending.index, text: pending.text })
    if (!notesDraftRef.current) setNotesDrafting(false)
    if (!ok) return
    setDirty(true)
    // read back: the document normalizes what it stores (trailing empty paragraphs), and the
    // baseline must match what a later getNotes returns
    const stored = await window.slidesApi.getNotes(pending.index)
    notesLoadedRef.current = notesBaselineAfterFlush(notesLoadedRef.current, pending.index, stored)
    // an equation whose reading was typed over is plain text now
    const maths = notesMathOf(await window.slidesApi.getNotesEquations(pending.index))
    if (notesLoadedRef.current?.index === pending.index) setNotesMaths(maths)
  }, [])

  // Uncapped proportional fit ratio from the stage container's measured size
  // (fall back to a window estimate before mount)
  const rawFit = useCallback(
    (s?: RenderSlide) => {
      if (!s) return 1
      const el = stageWrapRef.current
      const box = el ? fitViewport(el) : null
      const viewportW =
        box?.w || stageViewportSize.w || window.innerWidth - (showThumbs ? thumbsW : 0)
      const viewportH = box?.h || stageViewportSize.h || window.innerHeight - 150
      const availW = viewportW - 56
      // -72: vertical padding minus the same 8px slack as width
      const availH = viewportH - 72
      return Math.min(availW / s.widthPx, availH / s.heightPx)
    },
    [showThumbs, stageViewportSize.h, stageViewportSize.w, thumbsW],
  )
  /** Fit zoom for display: rawFit clamped to the 0.1–1.5 auto-fit range */
  const fitZoom = useCallback(
    (s?: RenderSlide) => Math.min(1.5, Math.max(0.1, rawFit(s))),
    [rawFit],
  )
  // The Konva stage includes a transparent bleed around the slide for editing
  // off-page objects. That bleed must not create scrollbars while the slide
  // itself still fits; once the nominal slide overflows, normal panning resumes.
  const stageFitsViewport = !slide || zoom <= rawFit(slide) + 0.001
  /** Fit-pending flag after open: consumed when the editor's first frame mounts (stage container measurable) */
  const needsFitRef = useRef(false)
  /** Last auto-fit value: if current zoom still equals it → treated as "fit mode", re-fit on size changes */
  const lastFitRef = useRef<number | null>(null)
  const zoomLiveRef = useRef(1)
  // Layout effect, not passive: committing a zoom step past fit makes scrollbars
  // appear, and the fit-keeper ResizeObserver fires BEFORE passive effects run.
  // With a stale ref it still reads the old fit value, decides "fit mode", and
  // snaps the fresh zoom straight back — a single +/− step from fit never sticks.
  useLayoutEffect(() => {
    zoomLiveRef.current = zoom
  }, [zoom])
  const slideLiveRef = useRef<RenderSlide | undefined>(undefined)
  useEffect(() => {
    slideLiveRef.current = slide
  }, [slide])
  // Live rawFit for the zoom-gesture code (previewZoom is dependency-free)
  const rawFitRef = useRef(rawFit)
  useEffect(() => {
    rawFitRef.current = rawFit
  }, [rawFit])

  /** While the slide fits the viewport, the centered position is the only valid one —
   * overflow is hidden, so the user cannot correct a stray scroll offset, and the
   * Konva bleed keeps scrollHeight above clientHeight so the browser never clamps
   * it back to 0 on its own. A zoom gesture's anchoring math can leave such an
   * offset behind (large Ctrl+wheel steps on Windows made the slide sit clipped
   * under the ribbon); zero it whenever the target zoom is at/below fit. */
  const resetFitScroll = useCallback((z: number) => {
    if (z > rawFitRef.current(slideLiveRef.current) + 0.001) return
    const wrap = stageWrapRef.current
    if (wrap && (wrap.scrollLeft !== 0 || wrap.scrollTop !== 0)) {
      wrap.scrollLeft = 0
      wrap.scrollTop = 0
    }
  }, [])

  // Non-gesture zoom paths (zoom-to-fit button, open-time fit, resize re-fit) land here
  useLayoutEffect(() => {
    if (stageFitsViewport) resetFitScroll(zoom)
  }, [stageFitsViewport, zoom, resetFitScroll])

  useLayoutEffect(() => {
    if (!slide || !needsFitRef.current) return
    needsFitRef.current = false
    const z = fitZoom(slide)
    lastFitRef.current = z
    setZoom(z)
  }, [slide, fitZoom])

  // measure the stage content's unscaled layout size (offsetWidth ignores the
  // transform); slide-size changes are the only thing that alters it
  useLayoutEffect(() => {
    const el = stageScaleRef.current
    if (!el) {
      setScaleBox(null)
      return
    }
    setScaleBox({ w: el.offsetWidth, h: el.offsetHeight })
  }, [slide?.widthPx, slide?.heightPx])

  // ── Stage rulers (PowerPoint-style fixed chrome outside the zoomed canvas) ──
  /** ruler unit: the app-wide measurement unit (Settings ▸ General) */
  const rulerUnit: RulerUnit = useMeasurementUnit()
  /** where slide coordinate 0 falls, in px relative to the stage viewport
   * (= ruler-local px, since each ruler strip is flush with .stage-wrap) */
  const [rulerOrigin, setRulerOrigin] = useState<{ x: number; y: number } | null>(null)
  useLayoutEffect(() => {
    if (!showRuler) return
    const wrap = stageWrapRef.current
    const rel = stageRelRef.current
    if (!wrap || !rel) return
    let raf = 0
    const measure = () => {
      raf = 0
      const w = wrap.getBoundingClientRect()
      const r = rel.getBoundingClientRect()
      const next = { x: r.left - w.left, y: r.top - w.top }
      setRulerOrigin((prev) =>
        prev && Math.abs(prev.x - next.x) < 0.5 && Math.abs(prev.y - next.y) < 0.5 ? prev : next,
      )
    }
    const queue = () => {
      if (!raf) raf = requestAnimationFrame(measure)
    }
    measure()
    wrap.addEventListener('scroll', queue, { passive: true })
    return () => {
      wrap.removeEventListener('scroll', queue)
      if (raf) cancelAnimationFrame(raf)
    }
    // stageViewportSize covers window/pane resizes; scaleBox covers slide-size changes
  }, [showRuler, zoom, stageViewportSize, scaleBox, viewMode, hasDoc])
  /** live guide being pulled off a ruler (slide fraction along its axis) */
  const [guidePreview, setGuidePreview] = useState<{ axis: 'v' | 'h'; pos: number } | null>(null)
  /** coordinate readout bubble during any guide drag (fixed viewport coords) */
  const [guideBubble, setGuideBubble] = useState<{ x: number; y: number; text: string } | null>(
    null,
  )
  /** pointer → slide fraction on the guide's cross axis ('h' guide ↔ y, 'v' guide ↔ x), unclamped */
  const guideFracAt = useCallback((axis: 'v' | 'h', client: { x: number; y: number }) => {
    const rect = stageRelRef.current?.getBoundingClientRect()
    if (!rect) return 0
    return axis === 'v' ? (client.x - rect.left) / rect.width : (client.y - rect.top) / rect.height
  }, [])

  // On container size changes (window/sidebar/thumbnail toggles): follow with a
  // re-fit while in fit mode, and clamp any manual zoom back down to fit whenever
  // the container gets too small — the canvas must never overflow the pane. A
  // manual zoom smaller than fit is left alone.
  const sidebarTransitionFrozenRef = useRef(false)
  const sidebarFitDirtyRef = useRef(false)
  const runSidebarFitRef = useRef<() => void>(() => {})

  useEffect(() => {
    const el = stageWrapRef.current
    if (!hasDoc || !el) return
    // Border-box size at the previous callback. Zooming past fit makes classic
    // scrollbars appear, which shrinks the observed content box without touching
    // the border box; treating that as "container got smaller" snapped every
    // zoom-in above fit straight back to fit. Only a border-box change is a real
    // window/pane resize allowed to clamp a manual zoom.
    let outerBox: { w: number; h: number } | null = null
    const handleStageResize = (): void => {
      if (sidebarTransitionFrozenRef.current) {
        sidebarFitDirtyRef.current = true
        return
      }
      const nextSize = { w: el.clientWidth, h: el.clientHeight }
      setStageViewportSize((previous) =>
        previous.w === nextSize.w && previous.h === nextSize.h ? previous : nextSize,
      )
      const prevOuter = outerBox
      outerBox = { w: el.offsetWidth, h: el.offsetHeight }
      const z = fitZoom(slideLiveRef.current)
      const lf = lastFitRef.current
      const inFitMode = lf != null && Math.abs(zoomLiveRef.current - lf) <= 0.001
      if (!inFitMode) {
        // The overflow test uses the uncapped ratio: on large windows a manual
        // zoom above the 1.5 fit cap can still fit and must not be wiped
        if (zoomLiveRef.current <= rawFit(slideLiveRef.current) + 0.001) return
        const outerResized =
          prevOuter != null && (outerBox.w !== prevOuter.w || outerBox.h !== prevOuter.h)
        if (!outerResized) return
      }
      lastFitRef.current = z
      setZoom(z)
    }
    runSidebarFitRef.current = handleStageResize
    const ro = new ResizeObserver(handleStageResize)
    ro.observe(el)
    return () => {
      ro.disconnect()
      if (runSidebarFitRef.current === handleStageResize) runSidebarFitRef.current = () => {}
    }
    // viewMode: reading/sorter unmount the editor, so the observer must re-bind
    // to the remounted .stage-wrap or window resizes stop re-fitting the canvas
  }, [hasDoc, fitZoom, rawFit, viewMode])

  // counts the files opened here: a rename keeps it, a second untitled deck does not
  const [openedDeck, setOpenedDeck] = useState(0)
  const [externalReloadedAt, setExternalReloadedAt] = useState<number | null>(null)
  const applyOpen = useCallback(
    (
      result: {
        path: string
        slides: RenderSlide[]
        defaultFont?: string
        encrypted?: boolean
        errorCode?: 'ENCRYPTED'
        fileName?: string
      } | null,
    ) => {
      if (!result) return
      if (result.errorCode === 'ENCRYPTED') {
        setPasswordPrompt({
          path: result.path,
          fileName: result.fileName || baseName(result.path),
          error: null,
          busy: false,
        })
        return
      }
      setPasswordPrompt(null)
      spellIgnoredRef.current.clear()
      setSpellingOpen(false)
      setSlides(result.slides)
      setDefaultFont(result.defaultFont ?? null)
      setPath(result.path)
      setOpenedDeck((n) => n + 1)
      animPaneShownRef.current = false
      setCurrent(0)
      setSelectedSlides([0])
      setSelectedIds([])
      setEditing(null)
      setDirty(false)
      setInkTool('select')
      setUngroupedSets([])
      // nothing of the previous deck's show setup survives; a show started before this arrives waits for it
      setShowSetup(null)
      setHandoutPerPage(null)
      loadShowSetup()
      loadReadOnly()
      loadEncryptionState()
      grid.reload()
      needsFitRef.current = true
      setStatus(
        result.path
          ? t('appStatusOpened', {
              name: baseName(result.path),
              count: result.slides.length,
            })
          : t('appStatusNewBlank'),
      )
      // Fetch the layout list asynchronously (doesn't block opening)
      void window.slidesApi.getLayouts().then((r) => setLayoutsResult(r))
    },
    [fitZoom, loadEncryptionState, loadReadOnly, loadShowSetup],
  )

  const setSelectedId = useCallback((id: string | null, additive = false) => {
    setSelectedIds((prev) => nextSelection(prev, id, additive))
  }, [])

  /** Group node being edited from inside (the group may no longer exist after page switch/undo; the effect exits as a fallback) */
  const enteredGroupNode = useMemo(() => {
    if (!enteredGroupId) return null
    const n = slides[current]?.nodes.find((x) => x.sourceId === enteredGroupId)
    return n?.type === 'group' ? (n as GroupRenderNode) : null
  }, [enteredGroupId, slides, current])
  useEffect(() => {
    if (enteredGroupId && !enteredGroupNode) setEnteredGroupId(null)
  }, [enteredGroupId, enteredGroupNode])

  /**
   * Find a node by id: top level, or during in-group editing a member of the group at any
   * depth. A member carries groupId (the top-level group, for commits) and the groups above it.
   */
  const findNodeCtx = useCallback(
    (id: string): { node: RenderNode; groupId?: string; groups?: GroupRenderNode[] } | null => {
      const top = slides[current]?.nodes.find((n) => n.sourceId === id)
      if (top) return { node: top }
      const m = enteredGroupNode && findMember(enteredGroupNode, id)
      return m ? { node: m.node, groupId: enteredGroupNode.sourceId, groups: m.groups } : null
    },
    [slides, current, enteredGroupNode],
  )

  /** When id is a member of the group being edited, provide groupId (format ops go through the in-group patch pipeline) */
  const groupIdOf = useCallback(
    (id: string): string | undefined =>
      enteredGroupNode && findMember(enteredGroupNode, id) ? enteredGroupNode.sourceId : undefined,
    [enteredGroupNode],
  )

  const openDialog = useCallback(async () => {
    const r = await window.slidesApi.openPptx(FIT_WIDTH)
    applyOpen(r)
  }, [applyOpen])

  const submitOpenPassword = useCallback(
    async (password: string) => {
      if (!passwordPrompt || passwordPrompt.busy) return
      const targetPath = passwordPrompt.path
      setPasswordPrompt((prev) => (prev ? { ...prev, busy: true, error: null } : null))
      try {
        const res = await window.slidesApi.openWithPassword({
          path: targetPath,
          password,
          fitWidthPx: FIT_WIDTH,
        })
        if (res.ok) {
          applyOpen(res)
        } else {
          const msg =
            res.errorCode === 'WRONG_PASSWORD'
              ? lang === 'zh'
                ? '密码错误，请重试'
                : lang === 'zh-TW'
                  ? '密碼錯誤，請重試'
                  : 'Incorrect password. Please try again.'
              : res.error ||
                (lang === 'zh'
                  ? '无法打开受密码保护的演示文稿'
                  : lang === 'zh-TW'
                    ? '無法開啟受密碼保護的簡報'
                    : 'Unable to open encrypted presentation.')
          setPasswordPrompt((prev) => (prev ? { ...prev, busy: false, error: msg } : null))
        }
      } catch (err) {
        setPasswordPrompt((prev) =>
          prev
            ? {
                ...prev,
                busy: false,
                error: err instanceof Error ? err.message : String(err),
              }
            : null,
        )
      }
    },
    [applyOpen, lang, passwordPrompt],
  )

  // Save/export flows live in file-actions.ts; the editing-active flag lets ⌘S wait for the edit overlay to commit
  const editingActiveRef = useRef(false)
  editingActiveRef.current = !!editing || !!editingCell

  const save = useCallback(
    (quiet = false): Promise<boolean> =>
      fileActions
        .save(() => ctxRef.current, quiet)
        .then((ok) => {
          if (ok) loadEncryptionState()
          return ok
        }),
    [loadEncryptionState],
  )

  // Close guard (closing tab/window) chose "Save": run the full save flow and report the result
  useEffect(() => {
    return window.slidesApi.onCloseSaveRequest?.(() => {
      void save().then(
        (ok) => window.slidesApi.reportCloseSaveResult(ok),
        () => window.slidesApi.reportCloseSaveResult(false),
      )
    })
  }, [save])

  // Undo/redo stack occupancy pushed by the main process: the QAT buttons grey out when empty
  const [histState, setHistState] = useState({ canUndo: false, canRedo: false })
  useEffect(() => window.slidesApi.onHistoryChanged?.(setHistState), [])

  // Shared session (a second window on the same file): apply the other window's
  // edits without touching local selection or an open editor — the ids are stable,
  // so the selection stays valid; a same-element conflict resolves last-write-wins.
  const refreshDeck = useCallback(() => {
    void window.slidesApi
      .getRenderSlides()
      .then((slides) => {
        if (slides) setSlides(slides)
      })
      .catch((error) => console.error('Failed to refresh deck:', error))
  }, [])
  useEffect(() => {
    setDeckRefresh(refreshDeck)
    return () => setDeckRefresh(null)
  }, [refreshDeck])
  useEffect(
    () =>
      window.slidesApi.onDeckChanged?.(({ slides: all, order }) => {
        setSlides((current) =>
          order
            ? (mergeBroadcastUpdate(current, { slides: all, order }, refreshDeck) ?? current)
            : all,
        )
        setCurrent((c) => Math.min(c, Math.max(0, (order?.length ?? all.length) - 1)))
        // The broadcast also fires for undo back to a clean state — ask the
        // session instead of assuming the change dirtied it
        void window.slidesApi.isDirty?.().then((d) => setDirty(!!d))
        setSharedEditNonce((n) => n + 1)
      }),
    [refreshDeck],
  )

  // Auto-save (off by default): when on and a file path exists, silently write back every 30s + on blur.
  // Saving rebuilds element ids; skipped during text editing/mouse-down (dragging) to avoid interrupting the current operation.
  const mouseDownRef = useRef(false)
  useEffect(() => {
    const down = () => {
      mouseDownRef.current = true
    }
    const up = () => {
      mouseDownRef.current = false
    }
    window.addEventListener('mousedown', down)
    window.addEventListener('mouseup', up)
    return () => {
      window.removeEventListener('mousedown', down)
      window.removeEventListener('mouseup', up)
    }
  }, [])
  // main must not swap in another program's change over input it has not received yet
  useEffect(() => {
    window.slidesApi.setUncommittedInput?.(
      Boolean(editing || editingCell || smartArtInline || notesDrafting),
    )
  }, [editing, editingCell, smartArtInline, notesDrafting])

  useEffect(() => {
    if (!autoSave || !path) return
    let saving = false
    const tick = () => {
      // an item being typed into in place is an edit in progress too
      if (saving || editing || editingCell || smartArtInline || mouseDownRef.current) return
      void window.slidesApi.isDirty().then((d) => {
        // notes typed into the pane reach the deck only when flushed, which save() does first
        if ((!d && !notesDraftRef.current) || saving) return
        saving = true
        void save(true).finally(() => {
          saving = false
        })
      })
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [autoSave, path, editing, editingCell, smartArtInline, save])

  const saveAs = useCallback(
    () => fileActions.saveAs(() => ctxRef.current).then(() => loadEncryptionState()),
    [loadEncryptionState],
  )
  const exportImages = useCallback(
    (format: 'png' | 'jpg' = 'png') => fileActions.exportImages(ctxRef.current, format),
    [],
  )
  const [pdfDlgOpen, setPdfDlgOpen] = useState(false)
  const exportPdf = useCallback(() => setPdfDlgOpen(true), [])
  const [videoDlgOpen, setVideoDlgOpen] = useState(false)

  // Headless export mode (--headless-export): this renderer lives in a hidden
  // window whose only job is to run the File menu's PDF export against a path
  // the CLI chose, then report back so the main process can quit.
  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const outPath = await window.slidesApi.consumeHeadlessExport()
      if (!outPath) return
      const report = await runHeadlessPdfExport(
        outPath,
        () => {
          // A failed open falls back to an untitled blank deck (path ''), and
          // exporting that would hand the CLI a blank PDF and call it success.
          const deck = ctxRef.current
          const fromFile = typeof deck?.path === 'string' && deck.path !== ''
          return {
            slideCount: fromFile ? deck.slides.length : 0,
            // no loader yet = the deck's image effect has not run; -1 keeps waiting
            pendingImages: imageLoaderRef.current?.pending() ?? -1,
            failed: deck?.path === '',
          }
        },
        (target) => fileActions.exportPdf(ctxRef.current, target),
      )
      window.slidesApi.headlessExportDone(report)
    })()
  }, [])

  const [printDlgOpen, setPrintDlgOpen] = useState(false)

  /** Whether focus is in a text input (input/textarea/contentEditable) — these cases use native undo/delete */
  const inTextField = () => {
    const el = document.activeElement as HTMLElement | null
    return !!el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable)
  }

  // Text dragged in plain DOM (e.g. AI panel) focuses body; canvas shape selection stays collapsed
  const hasDomTextSelection = () => {
    const sel = window.getSelection()
    return !!sel && !sel.isCollapsed
  }

  // Lightweight undo/redo history label stacks for QatBar's 20-step history dropdown
  const [undoHistoryLabels, setUndoHistoryLabels] = useState<string[]>([])
  const [redoHistoryLabels, setRedoHistoryLabels] = useState<string[]>([])
  const historyStepInFlightRef = useRef(false)
  const prevSlidesForHistoryRef = useRef<RenderSlide[]>([])

  useEffect(() => {
    if (!histState.canUndo) {
      setUndoHistoryLabels([])
    } else if (!historyStepInFlightRef.current && slides !== prevSlidesForHistoryRef.current) {
      const prev = prevSlidesForHistoryRef.current
      if (prev.length > 0) {
        const label =
          slides.length > prev.length
            ? 'Insert Slide'
            : slides.length < prev.length
              ? 'Delete Slide'
              : `Edit Slide ${current + 1}`
        setUndoHistoryLabels((stack) => [label, ...stack].slice(0, 20))
        setRedoHistoryLabels([])
      }
    }
    prevSlidesForHistoryRef.current = slides
  }, [slides, histState.canUndo, current])

  useEffect(() => {
    if (!histState.canRedo) setRedoHistoryLabels([])
  }, [histState.canRedo])

  /** Apply the full slides set after undo/redo, jumping to any off-screen modified slide and preserving surviving selection. */
  const applyHistoryResult = useCallback(
    (
      r: RenderSlide[] | null,
      prevCurrent: number,
      partPath: string | undefined,
      prevSlides: readonly RenderSlide[],
      prevSelectedIds: readonly string[],
    ) => {
      if (!r) return
      const { nextIndex, nextSelectedIds } = resolveHistoryNavigation(
        prevSlides,
        r,
        prevCurrent,
        partPath,
        prevSelectedIds,
      )
      setSlides(r)
      setCurrent(nextIndex)
      setSelectedSlides([nextIndex])
      setSelectedIds(nextSelectedIds)
      setEditing(null)
      setPasteFloater(null) // The paste the floater refers to may have just been undone
      notesDraftRef.current = null // Undo overrides the unsaved draft, avoiding writing an old draft back
      setAnnotationsNonce((n) => n + 1) // Notes/comments aren't in RenderSlide; re-fetch
      void window.slidesApi.isDirty().then(setDirty)
    },
    [],
  )

  const undoSteps = useCallback(
    async (steps = 1) => {
      // Preserve native undo while typing. The cleared AI composer explicitly yields to deck undo.
      const target = document.activeElement as HTMLElement | null
      const editor = target?.closest<HTMLElement>('.slide-text-editor') ?? null
      if (editor) {
        undoEditor(editor)
        return
      }
      if (editing || (isTextUndoTarget(target) && !shouldRouteHistoryToDeck(target))) {
        document.execCommand('undo')
        return
      }
      clipboardActions.resetStepRepeat()
      const count = Math.max(1, Math.floor(steps))
      const {
        current: prevCurrent,
        slide: prevSlide,
        slides: prevSlides,
        selectedIds: prevSel,
      } = ctxRef.current
      historyStepInFlightRef.current = true
      let latest: RenderSlide[] | null = null
      let appliedCount = 0
      try {
        for (let i = 0; i < count; i++) {
          const r = await window.slidesApi.undo()
          if (!r) break
          latest = r
          appliedCount++
        }
        if (latest) {
          applyHistoryResult(latest, prevCurrent, prevSlide?.partPath, prevSlides, prevSel)
          setUndoHistoryLabels((prev) => {
            const moved = prev.slice(0, appliedCount)
            setRedoHistoryLabels((redoPrev) => [...moved.reverse(), ...redoPrev].slice(0, 20))
            return prev.slice(appliedCount)
          })
        }
      } finally {
        historyStepInFlightRef.current = false
      }
    },
    [editing, applyHistoryResult],
  )

  const redoSteps = useCallback(
    async (steps = 1) => {
      const target = document.activeElement as HTMLElement | null
      const editor = target?.closest<HTMLElement>('.slide-text-editor') ?? null
      if (editor) {
        redoEditor(editor)
        return
      }
      if (editing || (isTextUndoTarget(target) && !shouldRouteHistoryToDeck(target))) {
        document.execCommand('redo')
        return
      }
      clipboardActions.resetStepRepeat()
      const count = Math.max(1, Math.floor(steps))
      const {
        current: prevCurrent,
        slide: prevSlide,
        slides: prevSlides,
        selectedIds: prevSel,
      } = ctxRef.current
      historyStepInFlightRef.current = true
      let latest: RenderSlide[] | null = null
      let appliedCount = 0
      try {
        for (let i = 0; i < count; i++) {
          const r = await window.slidesApi.redo()
          if (!r) break
          latest = r
          appliedCount++
        }
        if (latest) {
          applyHistoryResult(latest, prevCurrent, prevSlide?.partPath, prevSlides, prevSel)
          setRedoHistoryLabels((prev) => {
            const moved = prev.slice(0, appliedCount)
            setUndoHistoryLabels((undoPrev) => [...moved.reverse(), ...undoPrev].slice(0, 20))
            return prev.slice(appliedCount)
          })
        }
      } finally {
        historyStepInFlightRef.current = false
      }
    },
    [editing, applyHistoryResult],
  )

  const undo = useCallback(() => undoSteps(1), [undoSteps])
  const redo = useCallback(() => redoSteps(1), [redoSteps])

  useEffect(() => {
    clipboardActions.notifySelectionChanged(selectedIds)
  }, [selectedIds])

  // Global shortcuts (keyboard-actions.ts): the handler reads the latest state via ctxRef, so attach once
  useEffect(() => {
    const onKey = (e: KeyboardEvent) =>
      handleGlobalKeydown(ctxRef.current, e, navigator.platform, (id) =>
        runMenuCommand(id, ctxRef.current, commandHostRef.current),
      )
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  // Zoom preview shared by trackpad pinch and the status-bar slider: a setZoom per event
  // re-renders the whole App (thumbnails included) dozens of times per gesture and froze
  // the pinch for seconds; instead the gesture only touches the CSS transform (rAF-batched)
  // and the state commit is debounced to the gesture's end.
  const zoomGestureRef = useRef<{
    raf: number
    timer: number
    pending: number | null
    anchor: { x: number; y: number } | null
  }>({
    raf: 0,
    timer: 0,
    pending: null,
    anchor: null,
  })
  /** `next` may be a functional updater (based on the pending gesture value, so rapid
   * steps compound correctly). `anchor` (client coords) is the screen point the zoom
   * pivots around — the cursor for wheel/pinch; defaults to the viewport center. */
  const previewZoom = useCallback(
    (next: number | ((current: number) => number), anchor?: { x: number; y: number }) => {
      const g = zoomGestureRef.current
      const target = typeof next === 'function' ? next(g.pending ?? zoomLiveRef.current) : next
      g.pending = clampZoom(target)
      g.anchor = anchor ?? null
      if (!g.raf) {
        g.raf = requestAnimationFrame(() => {
          g.raf = 0
          const scaleEl = stageScaleRef.current
          if (g.pending == null || !scaleEl) return
          const wrap = stageWrapRef.current
          // Content point (unscaled coords) currently under the anchor, measured from the
          // applied transform itself so it stays correct regardless of commit timing
          let ax = 0
          let ay = 0
          let px = 0
          let py = 0
          if (wrap) {
            const wr = wrap.getBoundingClientRect()
            ax = anchorClamp(g.anchor?.x, wr.left, wr.right) ?? wr.left + wr.width / 2
            ay = anchorClamp(g.anchor?.y, wr.top, wr.bottom) ?? wr.top + wr.height / 2
            const r = scaleEl.getBoundingClientRect()
            const applied = scaleEl.offsetWidth ? r.width / scaleEl.offsetWidth : 1
            px = (ax - r.left) / applied
            py = (ay - r.top) / applied
          }
          scaleEl.style.transform = `scale(${g.pending})`
          const box = zoomBoxRef.current
          if (box) {
            // offsetWidth ignores the transform = unscaled layout size (same basis as scaleBox)
            box.style.width = `${scaleEl.offsetWidth * g.pending}px`
            box.style.height = `${scaleEl.offsetHeight * g.pending}px`
          }
          // Scroll so the anchored content point stays under the anchor (the browser
          // clamps at the scroll edges; while the content still fits it stays centered)
          if (wrap) {
            const r = scaleEl.getBoundingClientRect()
            wrap.scrollLeft += px * g.pending - (ax - r.left)
            wrap.scrollTop += py * g.pending - (ay - r.top)
            // At/below fit the anchoring must not win over centering: the bleed's
            // scroll range would keep the offset alive after overflow turns hidden
            resetFitScroll(g.pending)
          }
          // Selection chrome counter-scales per frame so it holds a constant on-screen size
          window.dispatchEvent(new CustomEvent(ZOOM_PREVIEW_EVENT, { detail: g.pending }))
        })
      }
      window.clearTimeout(g.timer)
      g.timer = window.setTimeout(() => {
        if (g.pending == null) return
        setZoom(g.pending)
        // The commit may not change `zoom` (gesture ended where it started), so the
        // layout-effect reset would not re-run; clear any residue here as well
        resetFitScroll(g.pending)
        g.pending = null
        g.anchor = null
      }, 150)
    },
    [resetFitScroll],
  )
  useEffect(() => {
    const g = zoomGestureRef.current
    return () => {
      cancelAnimationFrame(g.raf)
      window.clearTimeout(g.timer)
    }
  }, [])

  // Trackpad pinch zoom: Chromium synthesizes pinch gestures as ctrlKey+wheel events;
  // Ctrl/⌘ + wheel zoom also supported. Needs passive:false to preventDefault.
  // Plain wheel/trackpad scroll turns pages (PowerPoint/WPS behavior) — but only
  // while the slide fits the viewport; zoomed-in overflow keeps native panning.
  useEffect(() => {
    const el = stageWrapRef.current
    if (!el) return
    const pager = createWheelPager()
    const zoomWheel = createZoomWheelClassifier()
    const onWheel = (ev: WheelEvent) => {
      if (ev.ctrlKey || ev.metaKey) {
        ev.preventDefault()
        const intent = zoomWheel.feed(ev, ev.timeStamp)
        if (!intent) return
        const anchor = { x: ev.clientX, y: ev.clientY }
        if (intent === 'pinch') {
          const factor = Math.exp(-ev.deltaY * 0.01)
          previewZoom((z) => z * factor, anchor)
        } else {
          const dir = intent === 'zoom-in' ? 1 : -1
          previewZoom((z) => notchStep(z, dir), anchor)
        }
        return
      }
      // Never flip out from under a live text edit — the overlay's commit
      // must not depend on an unmount blur (same guard as autosave/⌘S).
      if (editingActiveRef.current) return
      const fits = zoomLiveRef.current <= rawFitRef.current(slideLiveRef.current) + 0.001
      if (!fits) return
      const flip = pager.feed(ev.deltaY, ev.timeStamp)
      if (flip) setCurrent((c) => Math.min(Math.max(c + flip, 0), slides.length - 1))
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  }, [hasDoc, viewMode, previewZoom, slides.length])

  const newBlank = useCallback(async () => {
    const r = await window.slidesApi.newBlank(
      FIT_WIDTH,
      defaultNewSlideSize() ?? undefined,
      defaultNewGrid() ?? undefined,
    )
    applyOpen(r)
    return r
  }, [applyOpen])

  // Files are pushed open by the main process (double-click/command line); with no pending file the
  // window lands directly in the editor on a fresh blank deck (the AI panel carries the generate-from-prompt flow).
  // StrictMode runs the mount effect twice, but the pending queue can only be consumed once, so the
  // consume Promise is stored in a shared ref and its result is processed only once.
  useEffect(() => {
    // newBlank itself can fail (IPC/main-process error); one retry for transient
    // hiccups, then surface the error — otherwise the tab silently sticks on
    // "Opening…" forever and the click that created it looks like a no-op
    const bootBlank = () =>
      newBlank().catch((err: unknown) => {
        void newBlank().catch(() => {
          showToast(err instanceof Error ? err.message : String(err), 'error')
        })
      })
    const off = window.slidesApi.onOpened((r) => applyOpen(r))
    consumePendingRef.current ??= window.slidesApi.consumePendingOpen(FIT_WIDTH)
    void consumePendingRef.current
      .then((r) => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        if (r) applyOpen(r)
        else void bootBlank()
      })
      // Open failures (corrupt file etc.) also land on a blank deck, or it stays at "Opening…" forever
      .catch(() => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        void bootBlank()
      })
    return off
  }, [applyOpen, newBlank])

  // Path changed outside this renderer (shell Home list rename, or an MCP save that
  // wrote the session to disk) → sync the title-bar path and ask the session
  // whether it is still dirty rather than assuming
  useEffect(
    () =>
      window.slidesApi.onRenamed((p) => {
        setPath(p)
        void window.slidesApi.isDirty().then(setDirty)
      }),
    [],
  )

  useEffect(
    () =>
      window.slidesApi.onExternalReloaded?.((result) => {
        const maxIdx = Math.max(0, result.slides.length - 1)
        setSlides(result.slides)
        setDefaultFont(result.defaultFont ?? null)
        setPath(result.path)
        setCurrent((prev) => Math.min(prev, maxIdx))
        setSelectedSlides((prev) => {
          const kept = prev.filter((i) => i <= maxIdx)
          return kept.length > 0 ? kept : [0]
        })
        setSelectedIds([])
        setEnteredGroupId(null)
        setEditing(null)
        setEditingCell(null)
        setMasterView('slide')
        setDirty(false)
        setUngroupedSets([])
        setExternalReloadedAt(Date.now())
        loadEncryptionState()
        void window.slidesApi.getLayouts().then((r) => setLayoutsResult(r))
      }),
    [],
  )

  useEffect(() => window.slidesApi.onReadOnly(setReadOnly), [])
  useEffect(
    () => window.slidesApi.onReadOnlyBlocked(() => showToast(t('appReadOnlyBlocked'), 'error')),
    [],
  )

  // Recent files for the start screen
  useEffect(() => {
    if (slides.length === 0) void window.slidesApi.getRecentFiles().then(setRecent)
  }, [slides.length])

  const applySlide = useCallback((slideIndex: number, updated: RenderSlide) => {
    setSlides((s) => s.map((sl, i) => (i === slideIndex ? updated : sl)))
    setDirty(true)
  }, [])

  // Effect sliders fire continuously while dragging; each tick costs an IPC round trip
  // (XML patch + full slide relayout). Keep exactly one request in flight and remember
  // only the LATEST pending value — without the gate, requests pile up faster than the
  // main process can serve them and the drag lags further and further behind.
  const effectsInFlight = useRef(false)
  const effectsPending = useRef<{
    slideIndex: number
    targets: ElementTarget[]
    effects: SetEffectsPatch
  } | null>(null)
  // every effects entry point ends here: one request, so one undo step, for all the targets
  const sendEffects = useCallback(
    (slideIndex: number, targets: ElementTarget[], effects: SetEffectsPatch): Promise<void> => {
      if (!targets.length) return Promise.resolve()
      if (effectsInFlight.current) {
        effectsPending.current = { slideIndex, targets, effects }
        return Promise.resolve()
      }
      effectsInFlight.current = true
      return window.slidesApi
        .setEffects({ slideIndex, sourceId: targets[0]!.sourceId, effects, targets })
        .then((r) => {
          if (r) applySlide(slideIndex, r)
        })
        .finally(() => {
          effectsInFlight.current = false
          const p = effectsPending.current
          effectsPending.current = null
          if (p) void sendEffects(p.slideIndex, p.targets, p.effects)
        })
    },
    [applySlide],
  )

  // Shape draw mode (PowerPoint/WPS parity): gallery pick arms the crosshair, the canvas commits the box.
  // The armed kind lives in a ref too: the commit side effect must stay out of the
  // setState updater (StrictMode double-invokes updaters → double insert).
  const drawKindRef = useRef<InsertKind | null>(null)
  const pickShape = useCallback((kind: InsertKind) => {
    setEditing(null)
    setEditingCell(null)
    setSelectedIds([])
    drawKindRef.current = kind
    setDrawKind(kind)
  }, [])
  const commitDraw = useCallback((rect: DrawRect) => {
    const kind = drawKindRef.current
    drawKindRef.current = null
    setDrawKind(null)
    if (kind === 'textbox') void insertActions.insertTextBoxAt(ctxRef.current, rect)
    else if (kind) void insertActions.insertShapeAt(ctxRef.current, kind, rect)
  }, [])

  const commitFreeform = useCallback(async (result: FreeformResult) => {
    drawKindRef.current = null
    setDrawKind(null)
    const ctx = ctxRef.current
    if (!ctx.slide) return
    const slideIndex = ctx.current
    const openedBatch = await window.slidesApi.beginHistoryBatch()
    try {
      const added = await window.slidesApi.addElement({
        slideIndex,
        kind: 'rect',
        xPx: Math.round(result.box.x),
        yPx: Math.round(result.box.y),
        wPx: Math.max(1, Math.round(result.box.w)),
        hPx: Math.max(1, Math.round(result.box.h)),
        fitWidthPx: FIT_WIDTH,
        ...(result.closed ? defaultShapeStyle() : { stroke: { color: '#000000', widthPt: 1.5 } }),
      })
      if (!added) return
      const sx = result.box.w / Math.max(1, result.custGeom.w)
      const sy = result.box.h / Math.max(1, result.custGeom.h)
      const shaped = await window.slidesApi.setShapeGeometry({
        slideIndex,
        sourceId: added.sourceId,
        pathPx: {
          w: Math.max(1, result.box.w),
          h: Math.max(1, result.box.h),
          cmds: result.custGeom.cmds.map((c) => ({
            op: c.op,
            pts: c.pts.map((v, idx) => (idx % 2 === 0 ? v * sx : v * sy)),
          })),
        },
        fitWidthPx: FIT_WIDTH,
      })
      ctx.applySlide(slideIndex, shaped ?? added.slide)
      ctx.setSelectedIds([added.sourceId])
    } finally {
      if (openedBatch) await window.slidesApi.endHistoryBatch()
    }
  }, [])

  const openThemeFonts = useCallback(async () => {
    if (!ctxRef.current.slide) return
    const cur = await window.slidesApi.getThemeFonts().catch(() => null)
    setThemeFonts(cur ?? OFFICE_THEME_FONT_PAIRS[0]!)
    setThemeFontsOpen(true)
  }, [])

  const applyThemeFonts = useCallback(async (fonts: ThemeFontPair) => {
    if (!ctxRef.current.slide) return
    const updated = await window.slidesApi.applyThemeFonts({
      ...fonts,
      fitWidthPx: FIT_WIDTH,
    })
    if (!updated) return
    setSlides(updated)
    setSelectedIds([])
    setEditing(null)
    setDirty(true)
    setThemeFonts(fonts)
    setStatus(`Theme fonts applied: ${fonts.name}`)
  }, [])

  const insertSvgIcons = useCallback(async (icons: SelectedSlideIconPayload[]) => {
    const ctx = ctxRef.current
    if (!ctx.slide || icons.length === 0) return
    const slideIndex = ctx.current
    const slideW = ctx.slide.widthPx
    const slideH = ctx.slide.heightPx
    const insertedIds: string[] = []
    let latestSlide = ctx.slide
    for (let i = 0; i < icons.length; i++) {
      const icon = icons[i]!
      try {
        const svgBytes = btoa(unescape(encodeURIComponent(icon.svg)))
        const img = new Image()
        await new Promise<void>((resolve, reject) => {
          img.onload = () => resolve()
          img.onerror = () => reject(new Error('svg decode failed'))
          img.src = `data:image/svg+xml;base64,${svgBytes}`
        })
        const canvas = document.createElement('canvas')
        canvas.width = 512
        canvas.height = 512
        canvas.getContext('2d')!.drawImage(img, 0, 0, 512, 512)
        const base64 = canvas.toDataURL('image/png').split(',')[1]!
        const offset = i * 20
        const r = await window.slidesApi.addImageBytes({
          slideIndex,
          base64,
          ext: 'png',
          xPx: Math.round((slideW - SLIDE_ICON_INSERT_PX) / 2) + offset,
          yPx: Math.round((slideH - SLIDE_ICON_INSERT_PX) / 2) + offset,
          wPx: SLIDE_ICON_INSERT_PX,
          hPx: SLIDE_ICON_INSERT_PX,
          fitWidthPx: FIT_WIDTH,
          name: `Icon ${icon.label}`,
        })
        if (r && !('error' in r)) {
          latestSlide = r.slide
          insertedIds.push(r.sourceId)
        }
      } catch {
        setStatus(`Failed to insert icon: ${icon.label}`)
      }
    }
    if (insertedIds.length > 0) {
      ctx.applySlide(slideIndex, latestSlide)
      ctx.setSelectedIds(insertedIds)
      setStatus(
        insertedIds.length === 1
          ? `Inserted icon: ${icons[0]!.label}`
          : `Inserted ${insertedIds.length} icons`,
      )
    }
  }, [])
  const insertImage = useCallback(() => insertActions.insertImage(ctxRef.current), [])

  const onBackground = useCallback((op: BgPaneOp, allSlides?: boolean) => {
    const cur = ctxRef.current.current
    return styleActions.onBackground(ctxRef.current, {
      ...op,
      slideIndex: allSlides ? -1 : cur,
      // Mode change / apply-to-all reuses the current slide's background image
      ...(op.kind === 'image' && op.pick === false ? { sourceSlideIndex: cur } : {}),
    })
  }, [])
  // any change of the deck can be a theme change (a variant, a theme, an undo of either)
  useEffect(() => {
    let live = true
    void window.slidesApi.getThemeColors().then((scheme) => {
      if (live) setThemeScheme(scheme)
    })
    return () => {
      live = false
    }
  }, [slides])
  const [themePalette, setThemePalette] = useState<ThemePaletteCell[][] | null>(null)
  useEffect(() => {
    let live = true
    void window.slidesApi.getThemePalette(current).then((grid) => {
      if (live) setThemePalette(grid)
    })
    return () => {
      live = false
    }
  }, [slides, current])
  const applyThemeVariant = useCallback(
    (scheme: ThemeScheme) => styleActions.applyThemeVariant(ctxRef.current, scheme),
    [],
  )
  const applyThemePreset = useCallback(
    (preset: SlideThemePreset) => styleActions.applyThemePreset(ctxRef.current, preset),
    [],
  )
  const onStroke = useCallback(
    (sourceId: string, stroke: EditStrokeOp['stroke']) =>
      styleActions.onStroke(ctxRef.current, sourceId, stroke),
    [],
  )

  const applyDeck = useCallback((all: RenderSlide[], goTo?: number) => {
    setSlides(all)
    if (goTo != null) setCurrent(goTo)
    setSelectedIds([])
    setEditing(null)
    setDirty(true)
    // Notes/comments aren't part of RenderSlide, so the re-fetch below reads them back. A
    // notes draft the user is typing survives unless the batch rewrote that slide's notes
    // (or removed the slide): park it while the stored text is compared, so the re-fetch's
    // flush can't write a stale draft over what the batch wrote via setNotes.
    const draft = notesDraftRef.current
    notesDraftRef.current = null
    if (!draft) {
      setAnnotationsNonce((n) => n + 1)
      return
    }
    const index = notesDraftIndex(draft, all)
    void (index < 0 ? Promise.resolve('') : window.slidesApi.getNotes(index)).then((stored) => {
      const kept = retargetNotesDraft(draft, all, stored)
      const typedSince = notesDraftRef.current
      if (kept && (!typedSince || typedSince.index === draft.index)) {
        notesDraftRef.current = typedSince ? { ...typedSince, index: kept.index } : kept
      }
      setAnnotationsNonce((n) => n + 1)
    })
  }, [])

  const addSlide = useCallback(() => slideActions.addSlide(ctxRef.current), [])
  const addSlideWithLayout = useCallback(
    (layoutPath: string) => slideActions.addSlideWithLayout(ctxRef.current, layoutPath),
    [],
  )

  const copySelected = useCallback(() => clipboardActions.copySelected(ctxRef.current), [])
  const cutSelected = useCallback(() => clipboardActions.cutSelected(ctxRef.current), [])

  /** Insert an external image at PowerPoint's dpi-aware size, centered on the page or drop point. */
  const insertExternalImage = useCallback(
    (base64: string, ext: string, atPx?: { x: number; y: number }) =>
      clipboardActions.insertExternalImage(ctxRef.current, base64, ext, atPx),
    [],
  )

  const insertDroppedMedia = useCallback(
    (file: File, kind: 'video' | 'audio', atPx: { x: number; y: number }) =>
      insertActions.insertDroppedMedia(ctxRef.current, file, kind, atPx),
    [],
  )

  // The clipboard lives in the main process, so a slide copied here can be pasted
  // into any other open deck.
  const [canPasteSlide, setCanPasteSlide] = useState(false)

  // Paste-options floater on the just-pasted slide's thumbnail (PowerPoint-style);
  // clicking an option undoes that paste and redoes it with the chosen mode
  const [pasteFloater, setPasteFloater] = useState<{
    index: number
    mode: PasteSlideMode
  } | null>(null)
  const repasteSlideAs = useCallback(
    (mode: PasteSlideMode) => void clipboardActions.repasteSlideAs(ctxRef.current, mode),
    [],
  )

  const pasteClipboard = useCallback(() => clipboardActions.pasteClipboard(ctxRef.current), [])
  const duplicateSelected = useCallback(
    (ids: string[], dxPx: number, dyPx: number) =>
      clipboardActions.duplicateSelected(ctxRef.current, ids, { dxPx, dyPx, dragged: true }),
    [],
  )

  // ── Format painter operations (clipboard-actions.ts) ────────────────────────
  const onFormatBrushClick = useCallback(
    () => clipboardActions.onFormatBrushClick(ctxRef.current),
    [],
  )
  const onFormatBrushDoubleClick = useCallback(
    () => clipboardActions.onFormatBrushDoubleClick(ctxRef.current),
    [],
  )
  const applyBrushToElement = useCallback(
    (targetId: string) => clipboardActions.applyBrushToElement(ctxRef.current, targetId),
    [],
  )

  /**
   * Format-painter-aware select handler: while the painter is active, intercept clicks →
   * applyBrushToElement, without changing the selection (existing selection preserved).
   */
  const handleCanvasSelect = useCallback(
    (id: string | null, additive = false) => {
      if (brushMode && id) {
        void applyBrushToElement(id)
        return
      }
      if (animPainter && id) animationActions.applyAnimPainter(ctxRef.current, id)
      // Clicking blank/an element outside the group during in-group editing = exit the group
      if (enteredGroupId && (id == null || !groupIdOf(id))) setEnteredGroupId(null)
      setSelAnims([])
      setSelectedId(id, additive)
    },
    [brushMode, animPainter, applyBrushToElement, setSelectedId, enteredGroupId, groupIdOf],
  )

  const handleEnterGroup = useCallback(
    (groupId: string, childId: string | null) => {
      // the format painter and the animation painter take the click for the object itself
      if (brushMode || animPainter) return handleCanvasSelect(groupId)
      setEnteredGroupId(groupId)
      setSelectedIds(childId ? [childId] : [])
    },
    [brushMode, animPainter, handleCanvasSelect],
  )

  const insertTable = useCallback(
    (rows: number, cols: number) => insertActions.insertTable(ctxRef.current, rows, cols),
    [],
  )

  // ── Insert tab extensions (insert-actions.ts): icons / charts / SmartArt / WordArt / fields / links / Zoom / footer / equations / media ──
  const insertIcon = useCallback(
    (def: IconDef, color: string) => insertActions.insertIcon(ctxRef.current, def, color),
    [],
  )
  const insertChart = useCallback(
    (kind: ChartPresetDef['kind']) => insertActions.insertChart(ctxRef.current, kind),
    [],
  )
  const insertSmartArt = useCallback(
    (def: SmartArtDef) => insertActions.insertSmartArt(ctxRef.current, def),
    [],
  )
  const insertWordArt = useCallback(
    (preset: WordArtPreset) => insertActions.insertWordArt(ctxRef.current, preset),
    [],
  )
  const insertField = useCallback(
    (type: 'datetime' | 'slidenum') => insertActions.insertField(ctxRef.current, type),
    [],
  )
  const openLinkDialog = useCallback(() => insertActions.openLinkDialog(ctxRef.current), [])
  const applyLink = useCallback(
    (target: LinkTargetOp | null) => insertActions.applyLink(ctxRef.current, target),
    [],
  )
  const insertZooms = useCallback((mode: zoomActions.ZoomMode, keys: number[]) => {
    setZoomDialog(null)
    if (mode === 'summary') return zoomActions.insertSummaryZoom(ctxRef.current, keys)
    if (mode === 'section') return zoomActions.insertSectionZooms(ctxRef.current, keys)
    return zoomActions.insertSlideZooms(ctxRef.current, keys)
  }, [])
  const openHeaderFooter = useCallback(() => insertActions.openHeaderFooter(ctxRef.current), [])
  const applyHf = useCallback(
    (opts: {
      footer: string | null
      slideNum: boolean
      date: string | null
      dateAuto: boolean
      hideOnTitle?: boolean
      scope?: 'current' | 'all'
    }) => insertActions.applyHf(ctxRef.current, opts),
    [],
  )
  const insertEquation = useCallback(
    (latex: string, target?: insertActions.EquationTarget) =>
      insertActions.insertEquation(ctxRef.current, latex, target),
    [],
  )
  const insertBuiltInEquation = useCallback(
    (latex: string) => {
      const target = eqTargetRef.current
      eqTargetRef.current = undefined
      void insertEquation(latex, target)
    },
    [insertEquation],
  )
  // a double-click on an equation in the open text: its formula, when it has one that can be written back
  const editEquation = useCallback(async (para: number, run: number) => {
    const ctx = ctxRef.current
    const cell = ctx.editingCell && { row: ctx.editingCell.row, col: ctx.editingCell.col }
    const sourceId = ctx.editingCell?.sourceId ?? ctx.editing?.sourceId
    if (!sourceId) return
    const groupId = cell ? undefined : ctx.editing?.groupId
    const latex = await window.slidesApi.equationLatex(ctx.current, sourceId, para, run, {
      ...(cell ? { cell } : {}),
      ...(groupId ? { groupId } : {}),
    })
    if (latex == null) return ctx.setStatus(t('appStatusEquationDisplayOnly'))
    setEqDialog({
      target: { sourceId, replace: { para, run }, ...(cell ? { cell } : {}) },
      latex,
    })
  }, [])
  const insertMediaFile = useCallback(
    (kind: 'video' | 'audio') => insertActions.insertMediaFile(ctxRef.current, kind),
    [],
  )
  const insertModel3dFile = useCallback(() => model3dActions.insertModel3dFile(ctxRef.current), [])
  const toggleScreenRecord = useCallback(() => insertActions.toggleScreenRecord(ctxRef.current), [])

  // Reflect the current page's transition on page/document changes and after edits (undo included)
  const refreshTransition = useCallback(async () => {
    const info = await window.slidesApi.getTransitionInfo(ctxRef.current.current)
    // nothing comes back once the document is gone
    if (!info) return
    setTransition(info.kind)
    setTransInfo(info)
  }, [])
  useEffect(() => {
    if (hasDoc) void refreshTransition()
  }, [hasDoc, current, path, slide, annotationsNonce, refreshTransition])

  const applyTransition = useCallback(
    (kind: TransitionKind, allSlides: boolean) =>
      animationActions.applyTransition(ctxRef.current, kind, allSlides).then(refreshTransition),
    [refreshTransition],
  )
  const setTransitionOptions = useCallback(
    async (patch: {
      variant?: TransitionVariant
      durationMs?: number
      advanceOnClick?: boolean
      advanceMs?: number | null
    }) => {
      const ok = await window.slidesApi.setTransitionOptions({
        slideIndex: ctxRef.current.current,
        ...patch,
      })
      if (!ok) return
      setDirty(true)
      await refreshTransition()
    },
    [refreshTransition],
  )
  const setTransitionSound = useCallback(
    async (choice: 'none' | 'stop' | 'other' | { loop: boolean }) => {
      const slideIndex = ctxRef.current.current
      const sound =
        typeof choice === 'object'
          ? undefined
          : choice === 'other'
            ? await window.slidesApi.pickSoundFile(t('ribbonTransSoundOther').replace(/…$/, ''))
            : choice
      const op = typeof choice === 'object' ? choice : sound ? { sound } : null
      if (!op || !(await window.slidesApi.setTransitionSound({ slideIndex, ...op }))) return
      setDirty(true)
      await refreshTransition()
    },
    [refreshTransition],
  )
  const applyTransitionToAll = useCallback(async () => {
    if (!(await window.slidesApi.applyTransitionToAll(ctxRef.current.current))) return
    setDirty(true)
    setStatus(t('appStatusTransitionAll'))
  }, [])

  // ── Transitions tab: one-shot canvas preview when an effect is clicked (PPT-style) ──
  const [transPreview, setTransPreview] = useState<{
    play: TransitionPlay
    nonce: number
    /** the slide before this one and this one, drawn off screen; left out for Morph */
    frames?: { prev: StageShot | null; next: StageShot }
    /** Morph from the slide before: the show's own tween, over the canvas */
    morph?: {
      from: RenderSlide
      to: RenderSlide
      fromKeys: ShapeKey[]
      toKeys: ShapeKey[]
      durationMs?: number
    }
  } | null>(null)
  const transPreviewRun = useRef(0)
  const previewTransitionOnCanvas = useCallback(async () => {
    const run = ++transPreviewRun.current
    const page = slides[current]
    // what the file has now: a kind or choice just applied is already there
    const info = await window.slidesApi.getTransitionInfo(current)
    const play = transitionPlay(info, Math.random())
    if (!play || !page || run !== transPreviewRun.current) return
    if (play.kind === 'morph') {
      const from = slides[current - 1]
      if (from) {
        const [fromKeys, toKeys] = await Promise.all([
          window.slidesApi.getShapeKeys(current - 1),
          window.slidesApi.getShapeKeys(current),
        ])
        if (run !== transPreviewRun.current) return
        setTransPreview({
          play,
          nonce: run,
          // unset, the tween runs for as long as the show's does
          morph: { from, to: page, fromKeys, toKeys, durationMs: info?.durationMs ?? undefined },
        })
        return
      }
      // the first slide has nothing to morph from
      // drop the class for one frame so previewing again restarts the animation
      setTransPreview(null)
      requestAnimationFrame(() => setTransPreview({ play, nonce: run }))
      return
    }
    // Loaded on demand: the Konva stages pull react-konva into every importer otherwise
    const { FrameRenderer } = await import('./video-export/frames')
    if (run !== transPreviewRun.current) return
    const ratio = window.devicePixelRatio || 1
    const renderer = new FrameRenderer(
      Math.round(page.widthPx * ratio),
      Math.round(page.heightPx * ratio),
      images,
    )
    try {
      const before = slides[current - 1]
      // a Dynamic Content transition needs each page's background and content apart
      const shot = (s: RenderSlide): StageShot =>
        Object.assign(
          renderer.slideFrame(s, new Map()),
          WHOLE_PAGE.includes(play.kind as TransitionKind) ? renderer.slideParts(s, new Map()) : {},
        )
      setTransPreview({
        play,
        nonce: run,
        frames: { prev: before ? shot(before) : null, next: shot(page) },
      })
    } finally {
      renderer.dispose()
    }
  }, [slides, current, images])

  // ── Animations tab: current page's animation list (refreshed after page switch/edit/undo; re-fetched whenever the slide identity changes) ──
  useEffect(() => {
    if (!hasDoc) {
      setAnimations([])
      return
    }
    let cancelled = false
    void window.slidesApi.getAnimations(current).then((items) => {
      if (!cancelled) setAnimations(items)
    })
    return () => {
      cancelled = true
    }
  }, [hasDoc, current, path, slide, annotationsNonce])

  // Clear pane selection and preview on page switch
  useEffect(() => {
    setSelAnims([])
    setAnimPreview(0)
    setHoverAnim(null)
  }, [current, path])

  // selecting on the slide lets go of the pane's effect: the next gallery pick adds
  const selectionKey = selectedIds.join('\n')
  // rows that arrive late, read back after a shape was picked, do not join that shape
  useEffect(() => {
    if (selectionKey && selAnims.length) setSelAnims([])
  }, [selectionKey, selAnims])

  // PowerPoint: rows picked in the pane are the selection, the shapes on the slide are let go of
  const selectAnimRows = useCallback(
    (rows: number[]) => {
      setSelAnims(rows)
      if (rows.length) setSelectedIds([])
    },
    [setSelectedIds],
  )

  // Effect Options > Sequence: how the next effect applied to a text shape is laid out
  const [animSequence, setAnimSequence] = useState<AnimSequence>('asOne')
  // Preview > AutoPreview: play an effect when it is applied (PowerPoint has it on)
  const [autoPreview, setAutoPreview] = useState(
    () => localStorage.getItem(AUTO_PREVIEW_KEY) !== '0',
  )
  // another Slides window's toggle applies here too
  useStorageFollow(AUTO_PREVIEW_KEY, () =>
    setAutoPreview(localStorage.getItem(AUTO_PREVIEW_KEY) !== '0'),
  )

  const applyAnimation = useCallback(
    (effect: AnimEffectKind) => animationActions.applyAnimation(ctxRef.current, effect),
    [],
  )
  const addAnimation = useCallback(
    (effect: AnimEffectKind) => animationActions.addAnimation(ctxRef.current, effect),
    [],
  )
  const applyMotionPath = useCallback(
    (path: string) => animationActions.applyMotionPath(ctxRef.current, path),
    [],
  )
  const setAnimMotionPath = useCallback(
    (path: string) => animationActions.setAnimMotionPath(ctxRef.current, path),
    [],
  )
  const setAnimPathLocked = useCallback(
    (locked: boolean) => animationActions.setAnimPathLocked(ctxRef.current, locked),
    [],
  )
  const startPathDraw = useCallback((kind: PathDrawKind) => {
    const draw = animationActions.pathDrawTargets(ctxRef.current)
    if (draw) setPathDraw({ ...draw, kind, fromCentre: animPaneShownRef.current })
  }, [])
  const pathDrawRef = useRef(pathDraw)
  pathDrawRef.current = pathDraw
  const endPathDraw = useCallback((paths: Record<string, string> | null) => {
    const draw = pathDrawRef.current
    setPathDraw(null)
    if (draw && paths) animationActions.applyDrawnMotionPath(ctxRef.current, paths)
  }, [])
  const reverseAnimMotionPath = useCallback(
    () => animationActions.reverseAnimMotionPath(ctxRef.current),
    [],
  )
  const reshapeAnimMotionPath = useCallback(
    (path: string) => animationActions.setAnimMotionPath(ctxRef.current, path, false),
    [],
  )

  // a selected member stands for its top-level group on the Animations tab
  const animSubjectIds = useMemo(
    () => animationActions.animSubjects({ slides, current, selectedIds }),
    [slides, current, selectedIds],
  )
  const animSubjectId = animSubjectIds[0]

  const timingIdx = useMemo(
    () => animationActions.timingRowOf({ animations, selAnims }, animSubjectId),
    [selAnims, animations, animSubjectId],
  )

  const canDrawPath = useMemo(
    () =>
      !!animationActions.pathDrawTargets({ slides, current, selectedIds, animations, selAnims }),
    [slides, current, selectedIds, animations, selAnims],
  )

  const timingMixed = useMemo(
    () => animationActions.mixedAnimTiming({ animations, selAnims }),
    [animations, selAnims],
  )

  // the path of the effect the Animations tab is on is drawn on the slide while that tab or the pane is open
  const timingAnim = timingIdx >= 0 ? animations[timingIdx] : undefined
  const canvasMotionPath = useMemo(
    () => canvasMotionPathOf(timingAnim, timingIdx, animTabOpen || showAnimPane, pathEdit),
    [timingAnim, timingIdx, animTabOpen, showAnimPane, pathEdit],
  )
  const pathEditing = !!canvasMotionPath?.editing
  useEffect(() => {
    if (!pathEditing) setPathEdit(null)
  }, [pathEditing])
  useEscOverlay(pathEditing, () => setPathEdit(null))
  // the drawing belongs to the object or the effects it was started for, on the slide it is on
  useEffect(() => {
    if (!pathDraw) return
    const kept = pathDraw.rows
      ? selectedIds.length === 0 &&
        pathDraw.rows.join() === animationActions.selectedAnimRows({ animations, selAnims }).join()
      : pathDraw.sourceIds.join('\n') === animSubjectIds.join('\n')
    if (!kept || editing) setPathDraw(null)
  }, [pathDraw, selectedIds, animations, selAnims, animSubjectIds, editing])
  useEffect(() => setPathDraw(null), [current, path, viewMode])
  useEscOverlay(!!pathDraw, () => setPathDraw(null))

  // a hidden object has no node to click in the show
  const listTriggerObjects = useCallback(
    async () => (await window.slidesApi.listObjects(current)).filter((row) => !row.hidden),
    [current],
  )

  const patchAnimTiming = useCallback(
    (patch: Parameters<typeof animationActions.patchAnimTiming>[1]) =>
      animationActions.patchAnimTiming(ctxRef.current, patch),
    [],
  )
  const moveAnimation = useCallback(
    (idx: number, dir: -1 | 1, lineOf?: animationActions.AnimLineOf) =>
      animationActions.moveAnimation(ctxRef.current, idx, dir, lineOf),
    [],
  )
  const deleteAnimation = useCallback(
    (idx: number, lineOf?: animationActions.AnimLineOf) =>
      animationActions.deleteAnimation(ctxRef.current, idx, lineOf),
    [],
  )
  const reorderAnimation = useCallback(async (fromIdx: number, toIdx: number) => {
    const slideIndex = ctxRef.current.current
    const updated = await window.slidesApi.reorderAnimation({
      slideIndex,
      fromIndex: fromIdx,
      toIndex: toIdx,
    })
    if (!updated) return
    setAnimations(updated)
    setSelAnims([toIdx])
    setDirty(true)
  }, [])
  const changeAnimationTiming = useCallback(
    async (idx: number, patch: { delayMs?: number; durationMs?: number }) => {
      const slideIndex = ctxRef.current.current
      const updated = await window.slidesApi.setAnimationOptions({
        slideIndex,
        animIndex: idx,
        patch,
      })
      if (!updated) return
      setAnimations(updated)
      setDirty(true)
    },
    [],
  )
  const saveAnimationEffectOptions = useCallback(
    async (idx: number, patch: AnimationEffectOptionsPatch) => {
      const slideIndex = ctxRef.current.current
      const { textSequence, ...ipcPatch } = patch
      const updated = await window.slidesApi.setAnimationOptions({
        slideIndex,
        animIndex: idx,
        patch: ipcPatch,
      })
      if (updated) {
        setAnimations(updated)
        setDirty(true)
      }
      if (textSequence) {
        setSelAnims([idx])
        await animationActions.setAnimSequence(ctxRef.current, textSequence)
      }
    },
    [],
  )

  /** Selected shape's current animation effect (gallery highlight: first match). */
  const selectedAnimEffect = useMemo(
    () => animationActions.galleryEffectOf({ animations, selAnims }, animSubjectId),
    [animSubjectId, animations, selAnims],
  )

  // with no shape selected the galleries list what the shapes of the selected rows can take
  const selectionAnimText = useMemo(
    () =>
      animationActions.animSelectionText({
        slides,
        current,
        selectedIds: selectedIds.length
          ? selectedIds
          : animationActions
              .selectedAnimRows({ animations, selAnims })
              .map((i) => animations[i]!.sourceId),
      }),
    [slides, current, selectedIds, animations, selAnims],
  )

  const toggleAnimPane = useCallback(() => {
    setShowAnimPane((v) => {
      if (!v) {
        setShowFormat(false)
        setShowBgFormat(false)
        setShowComments(false)
      }
      return !v
    })
  }, [])

  /** Open the format-background pane (Design tab button / canvas context menu) */
  const openBgFormat = useCallback(() => {
    setShowBgFormat(true)
    setShowFormat(false)
    setShowAnimPane(false)
    setShowComments(false)
  }, [])

  /** Open the format pane (Home ribbon toggle / element context menu); never auto-opens on selection */
  const openFormat = useCallback((section?: FormatSection) => {
    setShowFormat(true)
    setShowBgFormat(false)
    setShowAnimPane(false)
    setShowComments(false)
    if (section) setFormatSection((cur) => ({ section, nonce: (cur?.nonce ?? 0) + 1 }))
  }, [])

  // ── Slide show tab (show-actions.ts): start show / presenter view / hide slide ──
  const startSlideShow = useCallback(
    (fromStart: boolean) => showActions.startSlideShow(ctxRef.current, fromStart),
    [],
  )
  const exitSlideShow = useCallback(
    (lastIndex: number, ink?: ShowInk) => showActions.exitSlideShow(ctxRef.current, lastIndex, ink),
    [],
  )

  // ── Custom shows: the file's list, re-read when the deck, its history or its slide count changes ──
  const fileCustomShows = useRef('[]')
  const sharedShowsSeen = useRef(0)
  useEffect(() => {
    setCustomShowDlgOpen(false)
  }, [hasDoc, path, annotationsNonce, slides.length])
  useEffect(() => {
    if (!hasDoc) {
      setCustomShows([])
      return
    }
    let stale = false
    const shared = sharedShowsSeen.current !== sharedEditNonce
    sharedShowsSeen.current = sharedEditNonce
    void window.slidesApi.getCustomShows().then((answer) => {
      if (stale) return
      const stored = answer ?? []
      // this window's own write comes back too: the list on screen may already be ahead of it
      if (shared && JSON.stringify(stored) === fileCustomShows.current) return
      fileCustomShows.current = JSON.stringify(stored)
      if (stored.length > 0 || !path) {
        setCustomShows(fromStoredShows(stored))
        return
      }
      // shows made before they were kept in the file: shown here, written at the next change
      try {
        const parsed: unknown = JSON.parse(
          localStorage.getItem(`ai-slides-custom-shows:${path}`) ?? '[]',
        )
        setCustomShows(Array.isArray(parsed) ? (parsed as CustomShow[]) : [])
      } catch {
        setCustomShows([])
      }
    })
    return () => {
      stale = true
    }
  }, [hasDoc, path, annotationsNonce, sharedEditNonce, slides.length])

  const commitCustomShows = useCallback(
    () => void showActions.commitCustomShows(ctxRef.current, fileCustomShows),
    [],
  )
  const playCustomShow = useCallback(
    (show: CustomShow) => {
      commitCustomShows()
      showActions.playCustomShow(ctxRef.current, show)
    },
    [commitCustomShows],
  )
  const startRehearseShow = useCallback(() => showActions.startRehearseShow(ctxRef.current), [])
  const onRehearseDone = useCallback(
    (perPageSec: number[]) => showActions.onRehearseDone(ctxRef.current, perPageSec),
    [],
  )
  const saveRehearseTimings = useCallback(() => showActions.saveRehearseTimings(ctxRef.current), [])
  const startRecordShow = useCallback(
    (fromStart: boolean) => showActions.startRecordShow(ctxRef.current, fromStart),
    [],
  )
  const onRecordDone = useCallback(
    (take: Promise<NarrationTake | null>) => showActions.onRecordDone(ctxRef.current, take),
    [],
  )
  const saveRecording = useCallback(() => showActions.saveRecording(ctxRef.current), [])
  const clearNarration = useCallback(
    (all: boolean) => void showActions.clearNarration(ctxRef.current, all),
    [],
  )
  const startPresenterView = useCallback(
    (fromStart: boolean) => showActions.startPresenterView(ctxRef.current, fromStart),
    [],
  )
  const exitPresenterView = useCallback(
    (lastIndex: number, ink?: ShowInk) =>
      showActions.exitPresenterView(ctxRef.current, lastIndex, ink),
    [],
  )
  const switchShowToPresenter = useCallback(
    (lastIndex: number, ink?: ShowInk, linked?: LinkedShow, sequence?: ShowSeqState) =>
      showActions.switchShowToPresenter(ctxRef.current, lastIndex, ink, linked, sequence),
    [],
  )
  const switchPresenterToShow = useCallback(
    (lastIndex: number, sequence?: ShowSeqState) =>
      showActions.switchPresenterToShow(ctxRef.current, lastIndex, sequence),
    [],
  )
  const toggleHidden = useCallback(
    () =>
      showActions.setSlidesHidden(
        ctxRef.current,
        ctxRef.current.selectedSlides,
        !ctxRef.current.slide?.hidden,
      ),
    [],
  )

  // Picture crop / cutout (picture-edit-actions.ts)
  const startCrop = useCallback(() => pictureEditActions.startCrop(ctxRef.current), [])
  const commitCrop = useCallback(
    (
      rect: { l: number; t: number; r: number; b: number } | null,
      frame: { x: number; y: number; w: number; h: number },
    ) => pictureEditActions.commitCrop(ctxRef.current, rect, frame),
    [],
  )
  const cancelCrop = useCallback(() => pictureEditActions.cancelCrop(ctxRef.current), [])
  const startCutout = useCallback(() => pictureEditActions.startCutout(ctxRef.current), [])
  const replacePicture = useCallback(() => pictureEditActions.replacePicture(ctxRef.current), [])
  const applyCutout = useCallback(
    (pngDataUrl: string) => pictureEditActions.applyCutout(ctxRef.current, pngDataUrl),
    [],
  )

  // Grouping / alignment (arrange-actions.ts)
  const alignSelected = useCallback(
    (op: Parameters<typeof arrangeActions.alignSelected>[1]) =>
      arrangeActions.alignSelected(ctxRef.current, op),
    [],
  )
  const flipSelected = useCallback(
    (axis: 'h' | 'v') => arrangeActions.flipSelected(ctxRef.current, axis),
    [],
  )
  const rotateSelected = useCallback(
    (deltaDeg: number) => arrangeActions.rotateSelected(ctxRef.current, deltaDeg),
    [],
  )

  // Loaded on every slide switch (not just while the pane is open): the
  // collapsed add-notes bar shows the current slide's first note line
  useEffect(() => {
    if (!hasDoc) return
    let cancelled = false
    void flushNotes()
      .then(() =>
        Promise.all([
          window.slidesApi.getNotes(current),
          window.slidesApi.getNotesEquations(current),
        ]),
      )
      .then(([t, equations]) => {
        if (cancelled) return
        notesLoadedRef.current = { index: current, text: t }
        setNotesText(t)
        setNotesMaths(notesMathOf(equations))
        setNotesFor(current)
      })
    return () => {
      cancelled = true
    }
  }, [hasDoc, current, path, annotationsNonce, flushNotes])

  // Set Up Show is not in RenderSlide either: read it with the deck, and again after undo/redo
  useEffect(() => {
    if (hasDoc) loadShowSetup()
  }, [hasDoc, path, annotationsNonce, sharedEditNonce, loadShowSetup])
  // an undo, a redo or another window of the deck can take Always Open Read-Only back or put it on again
  useEffect(() => {
    if (!hasDoc || annotationsNonce + sharedEditNonce === 0) return
    void Promise.resolve(window.slidesApi.getReadOnly?.())
      .catch(() => null)
      .then((state) => state && setReadOnlyRecommended(state.recommended))
  }, [hasDoc, annotationsNonce, sharedEditNonce])
  const reloadGrid = grid.reload
  useEffect(() => {
    if (hasDoc) reloadGrid()
  }, [hasDoc, path, reloadGrid])

  const onNotesChange = useCallback(
    (text: string) => {
      // the box still shows the slide just left: what is typed now would be stored against this one
      if (!notesLoadedFor(notesLoadedRef.current, current)) return
      setNotesText(text)
      setNotesDrafting(true)
      notesDraftRef.current = startNotesDraft(
        notesDraftRef.current,
        notesLoadedRef.current,
        current,
        text,
        ctxRef.current.slides[current]?.partPath,
      )
    },
    [current],
  )

  // ── Comments: fetch the current page's list on page switch/document change/undo (the ribbon badge uses it too) ──────────
  useEffect(() => {
    if (!hasDoc) {
      setComments([])
      return
    }
    let cancelled = false
    void window.slidesApi.getComments(current).then((c) => {
      if (!cancelled) setComments(c)
    })
    return () => {
      cancelled = true
    }
  }, [hasDoc, current, path, annotationsNonce])

  const addComment = useCallback(
    async (text: string) => {
      const r = await window.slidesApi.addComment({ slideIndex: current, text })
      if (r) {
        setComments(r)
        setDirty(true)
        setStatus(t('appStatusCommentAdded'))
      }
    },
    [current],
  )

  const deleteComment = useCallback(
    async (c: SlideComment) => {
      const r = await window.slidesApi.deleteComment({
        slideIndex: current,
        authorId: c.authorId,
        idx: c.idx,
      })
      if (r) {
        setComments(r)
        setDirty(true)
      }
    },
    [current],
  )

  const openComments = useCallback((focus: boolean) => {
    setShowComments(true)
    setShowFormat(false)
    setShowBgFormat(false)
    setShowAnimPane(false)
    if (focus) setCommentsFocusNonce((n) => n + 1)
  }, [])

  // The pane's rows follow the slide: any edit that redraws it may have added, removed or reordered objects
  useEffect(() => {
    if (!showSelPane || !slide) {
      setObjectRows([])
      return
    }
    let stale = false
    void window.slidesApi.listObjects(current).then((rows) => {
      if (!stale) setObjectRows(rows)
    })
    return () => {
      stale = true
    }
  }, [showSelPane, slide, current])

  // Hiding, showing and renaming reparse the slide, which renews every element id on it
  const setObjectsHidden = async (sourceIds: string[], hidden: boolean): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const r = await window.slidesApi.setObjectsHidden({ slideIndex: current, sourceIds, hidden })
    if (!r) return
    setSelectedIds([])
    applySlide(current, r)
  }
  const renameObject = async (sourceId: string, name: string): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const wasSelected = selectedIds.includes(sourceId)
    const r = await window.slidesApi.renameObject({ slideIndex: current, sourceId, name })
    if (!r) return
    setSelectedIds(wasSelected ? [r.sourceId] : [])
    applySlide(current, r.slide)
  }

  const setObjectsLocked = async (sourceIds: string[], locked: boolean): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    await arrangeActions.setObjectsLocked(ctxRef.current, sourceIds, locked)
  }
  // a group member's lock list is in its group's bytes: the pane keeps its tick for the session
  const setAspectLocked = async (sourceId: string, locked: boolean): Promise<void> => {
    if (!slide?.nodes.some((n) => n.sourceId === sourceId)) return
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    await arrangeActions.setObjectsLocked(ctxRef.current, [sourceId], locked, true)
  }
  const editGroupMember = async (
    groupId: string,
    nvId: string,
    edit: EditGroupMemberOp['edit'],
  ): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    await arrangeActions.editGroupMembers(ctxRef.current, groupId, [nvId], edit)
  }
  const moveObject = async (sourceId: string, toIndex: number): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const r = await window.slidesApi.moveObject({ slideIndex: current, sourceId, toIndex })
    if (!r) return
    applySlide(current, r)
    setDirty(true)
  }

  // Reorder Objects: the visible top-level objects back to front, or only those overlapping the picked one
  const reorderLayers = useMemo(() => {
    if (!reorderView || !slide) return []
    const nodes = slide.nodes.filter((n) => !n.decoration)
    if (!reorderView.overlapOnly) return nodes
    const around = selectedIds[0] ? arrangeActions.overlappingIds(slide, selectedIds[0]) : []
    return nodes.filter((n) => around.includes(n.sourceId))
  }, [reorderView, slide, selectedIds])
  const applyLayerOrder = async (order: string[]): Promise<void> => {
    // the pane lists frontmost first and includes the hidden objects, which keep their places
    const all = objectRows.map((row) => row.sourceId).reverse()
    const r = await window.slidesApi.setObjectOrder({
      slideIndex: current,
      sourceIds: mergeLayerOrder(all, order),
    })
    if (!r) return
    applySlide(current, r)
    setDirty(true)
  }
  const canvasSnap = useMemo<SnapOptions>(() => {
    const shown = showGuides ? [...guides, ...inherited.layout, ...inherited.master] : []
    const w = slide?.widthPx ?? 0
    const h = slide?.heightPx ?? 0
    return {
      smart: grid.smartGuides,
      gridStep: grid.snapToGrid ? grid.gridSpacing * w : null,
      guideV: shown.filter((g) => g.axis === 'v').map((g) => g.pos * w),
      guideH: shown.filter((g) => g.axis === 'h').map((g) => g.pos * h),
    }
  }, [
    showGuides,
    guides,
    inherited,
    slide?.widthPx,
    slide?.heightPx,
    grid.smartGuides,
    grid.snapToGrid,
    grid.gridSpacing,
  ])
  const arrangeState: ArrangeState = {
    hasDoc,
    editing: !!editing || !!editingCell,
    hasSelection: selectedIds.length > 0,
    picked: selectedIds.length,
    alignTo: effectiveAlignTarget(alignPref, selectedIds.length),
    canDistribute:
      selectedIds.length >= 3 ||
      (selectedIds.length > 0 && effectiveAlignTarget(alignPref, selectedIds.length) === 'slide'),
    canReorder: (slide?.nodes.filter((n) => !n.decoration).length ?? 0) >= 2,
    canReorderOverlap:
      !!slide &&
      selectedIds.length === 1 &&
      arrangeActions.overlappingIds(slide, selectedIds[0]!).length >= 2,
  }

  // the source deck is dropped with the pane
  const closeReusePane = useCallback(() => {
    setReuseSource(null)
    void window.slidesApi.reuseClose()
  }, [])
  const reuseOpenRef = useRef(false)
  reuseOpenRef.current = !!reuseSource
  // another pane opened beside the slide, or the deck went away: Reuse Slides gives way
  const reuseOpen = !!reuseSource
  useEffect(() => {
    if (!reuseOpen) return
    if (!hasDoc || showFormat || showBgFormat || showAnimPane || showComments || showSelPane)
      closeReusePane()
  }, [
    reuseOpen,
    hasDoc,
    showFormat,
    showBgFormat,
    showAnimPane,
    showComments,
    showSelPane,
    closeReusePane,
  ])
  const otherPaneOpen =
    reuseOpen || showFormat || showBgFormat || showAnimPane || showComments || showSelPane
  useEffect(() => {
    if (otherPaneOpen || !hasDoc) setThesaurus(null)
  }, [otherPaneOpen, hasDoc])

  const toggleSelPane = useCallback(() => {
    setShowSelPane((v) => {
      if (!v) {
        setShowFormat(false)
        setShowBgFormat(false)
        setShowAnimPane(false)
        setShowComments(false)
      }
      return !v
    })
  }, [])

  // ── View modes ──────────────────────────────────────────────────────────
  const onViewMode = useCallback((mode: SlidesViewMode) => {
    setViewMode(mode)
    setEditing(null)
    setSelectedIds([])
    setCtxMenu(null)
  }, [])

  // ── Master editing view (full-screen overlay; edits go through slides:master-* IPC) ────────────
  const enterMasterView = useCallback(
    async (view: MasterViewKind = 'slide') => {
      if (!hasDoc) return
      // text being typed is kept: the master view opens over a committed slide
      await flushActiveEdit(ctxRef.current)
      await editCommitted(ctxRef.current)
      // switching from another master: text being typed there commits as its editor loses the focus
      if (ctxRef.current.masterItems && document.activeElement instanceof HTMLElement)
        document.activeElement.blur()
      setEditing(null)
      setEditingCell(null)
      setSelectedIds([])
      setCtxMenu(null)
      const r = await window.slidesApi.masterEnter(masterFitWidth(view), view)
      if (!r?.items.length) return
      setMasterView(r.view)
      setMasterItems(r.items)
    },
    [hasDoc],
  )

  // The Notes Page view follows the notes master; undo and redo can change it under the view
  useEffect(() => {
    if (!hasDoc || viewMode !== 'notes') return
    let cancelled = false
    void window.slidesApi.notesPageFrames().then((info) => {
      if (!cancelled) setNotesFrames(info?.frames ?? null)
    })
    void window.slidesApi.notesPageTexts([current]).then(([texts]) => {
      if (!cancelled) setNotesTexts({ index: current, texts: texts ?? [] })
    })
    return () => {
      cancelled = true
    }
  }, [hasDoc, viewMode, slides, current, annotationsNonce])

  // Cell Text Layout's OK: the same commands the ribbon runs, as one undo step
  const applyCellTextLayout = async (change: CellTextLayoutChange): Promise<void> => {
    const steps = [
      change.margins && (() => tableActions.marginsTarget(ctxRef.current, change.margins!)),
      change.anchor &&
        (() => tableActions.anchorTarget(ctxRef.current, change.anchor!, change.centered)),
      change.vert && (() => applyTextDirection(() => ctxRef.current, change.vert!)),
    ].filter((step): step is () => Promise<void> => !!step)
    if (!steps.length) return
    await flushActiveEdit(ctxRef.current)
    const batch = steps.length > 1 && (await window.slidesApi.beginHistoryBatch())
    try {
      for (const step of steps) {
        const before = ctxRef.current.slide
        await step()
        // the next command reads the table as this one left it
        for (let i = 0; i < 40 && ctxRef.current.slide === before; i++) {
          await new Promise((r) => setTimeout(r, 25))
        }
      }
    } finally {
      if (batch) await window.slidesApi.endHistoryBatch()
    }
  }

  // the guides the slide shows from its layout and master; read again when the slide changes
  // (another layout) and when Slide Master view closes
  const masterOpen = !!masterItems
  useEffect(() => {
    if (!slide || !showGuides || masterOpen) {
      setInherited(NO_INHERITED_GUIDES)
      return
    }
    let live = true
    void window.slidesApi
      .inheritedGuides(current)
      .catch(() => NO_INHERITED_GUIDES)
      .then((found) => live && setInherited(found))
    return () => {
      live = false
    }
  }, [slide, current, showGuides, masterOpen])

  // what a printout is made from: a new value whenever an edit has landed in the slides or in
  // what RenderSlide does not carry (notes, the notes and handout headers and footers)
  const printContent = useMemo(
    () => ({ slides, pages: annotationsNonce }),
    [slides, annotationsNonce],
  )

  const closeMasterView = useCallback(async () => {
    const all = await window.slidesApi.masterClose()
    setMasterItems(null)
    if (all) {
      // The inheritance chain changed: replace the whole render tree (all-new element ids)
      setSlides(all)
      setSelectedIds([])
    }
    void window.slidesApi.isDirty().then(setDirty)
    void window.slidesApi.notesPageFrames().then((info) => setNotesFrames(info?.frames ?? null))
  }, [])

  const zoomToFit = useCallback(() => {
    const z = fitZoom(slide)
    lastFitRef.current = z
    setZoom(z)
  }, [fitZoom, slide])

  // Reading view: ←/→/↑/↓/space page turn, Esc exit (capture beats the generic shortcuts)
  useEffect(() => {
    if (viewMode !== 'reading') return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault()
        setViewMode('normal')
      } else if (
        e.key === 'ArrowRight' ||
        e.key === 'ArrowDown' ||
        e.key === ' ' ||
        e.key === 'PageDown' ||
        e.key === 'Enter'
      ) {
        e.preventDefault()
        setCurrent((c) => Math.min(c + 1, slides.length - 1))
      } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp' || e.key === 'PageUp') {
        e.preventDefault()
        setCurrent((c) => Math.max(c - 1, 0))
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [viewMode, slides.length])

  // ── Section management ─────────────────────────────────────────────────
  // Section data follows document refreshes: open/edit/undo/save all swap the slides array reference; re-fetch here in one place
  useEffect(() => {
    if (!hasDoc) {
      setSections([])
      return
    }
    let alive = true
    void window.slidesApi.getSections().then((r) => {
      if (alive) setSections(r ?? [])
    })
    return () => {
      alive = false
    }
  }, [hasDoc, slides])

  const addSectionAt = useCallback(
    (index: number) => slideActions.addSectionAt(ctxRef.current, index),
    [],
  )

  // ── Thumbnail drag reorder ────────────────────────────────────────────────
  const [dragThumb, setDragThumb] = useState<number | null>(null)
  /** Insert position: 0..slides.length, value k means insert before page k */
  const [dropPos, setDropPos] = useState<number | null>(null)

  const moveSlidesTo = useCallback(
    (indexes: number[], insertAt: number) =>
      slideActions.moveSlidesTo(ctxRef.current, indexes, insertAt),
    [],
  )

  /** Click / Shift-click / Ctrl-click on a thumbnail (PowerPoint selection model) */
  const selectThumb = (i: number, e?: React.MouseEvent) => {
    const next = clickSelection({ selected: selectedSlides, current }, i, {
      shift: !!e?.shiftKey,
      toggle: !!e && (e.metaKey || e.ctrlKey),
    })
    setCurrent(next.current)
    setSelectedSlides(next.selected)
    setSelectedIds([])
    setEditing(null)
  }

  /** Right-click inside the selection keeps it; elsewhere it selects the clicked slide alone */
  const openThumbMenu = (i: number, e: React.MouseEvent) => {
    e.preventDefault()
    if (!selectedSlides.includes(i)) selectThumb(i)
    else {
      setSelectedIds([])
      setEditing(null)
    }
    void window.slidesApi.hasSlideClipboard().then(setCanPasteSlide)
    setCtxMenu({ kind: 'thumb', x: e.clientX, y: e.clientY, index: i })
  }

  /** Grabbing a selected thumbnail drags the whole selection */
  const dragBlock = (grabbed: number) =>
    selectedSlides.includes(grabbed) ? selectedSlides : [grabbed]

  /** Drag props shared by the thumbnail list / sorter view; horizontal = sorter grid (front/back half decided by X) */
  const thumbDragProps = (i: number, horizontal = false) => ({
    draggable: true,
    onDragStart: (e: React.DragEvent) => {
      e.dataTransfer.effectAllowed = 'move'
      if (!selectedSlides.includes(i)) selectThumb(i)
      setDragThumb(i)
    },
    onDragOver: (e: React.DragEvent) => {
      if (dragThumb == null) return
      e.preventDefault()
      e.dataTransfer.dropEffect = 'move'
      const r = e.currentTarget.getBoundingClientRect()
      const before = horizontal
        ? e.clientX < r.left + r.width / 2
        : e.clientY < r.top + r.height / 2
      setDropPos(before ? i : i + 1)
    },
    onDrop: (e: React.DragEvent) => {
      // no reorder in flight: an OS file drop — leave it to the drop-open bridge
      if (dragThumb == null) return
      e.preventDefault()
      // Recompute at the drop point (don't read dropPos state: the last dragover's setState may not have committed yet)
      const r = e.currentTarget.getBoundingClientRect()
      const before = horizontal
        ? e.clientX < r.left + r.width / 2
        : e.clientY < r.top + r.height / 2
      void moveSlidesTo(dragBlock(dragThumb), before ? i : i + 1)
      setDragThumb(null)
      setDropPos(null)
    },
    onDragEnd: () => {
      setDragThumb(null)
      setDropPos(null)
    },
  })

  const gapPos = ctxMenu?.kind === 'gap' ? ctxMenu.pos : null

  /** Drag visual state classes: source page dragging; drop point k draws a line on page k's top edge, the end drop point on the last page's bottom edge */
  const thumbDragCls = (i: number) => {
    const mark = dropPos ?? gapPos
    const dragging = dragThumb != null && dragBlock(dragThumb).includes(i)
    return `${dragging ? ' dragging' : ''}${
      mark === i ? ' drop-before' : mark === i + 1 && i === slides.length - 1 ? ' drop-after' : ''
    }`
  }

  /** Right-click on the rail / sorter blank space: insertion point = first page whose centre lies past the pointer (reading order) */
  const onGapContextMenu = (e: React.MouseEvent<HTMLDivElement>, horizontal = false) => {
    if ((e.target as Element).closest('.thumb, .sorter-item, .section-header')) return
    e.preventDefault()
    let pos = -1
    let last = -1
    for (const el of e.currentTarget.querySelectorAll<HTMLElement>('[data-index]')) {
      const i = Number(el.dataset.index)
      last = Math.max(last, i)
      if (pos >= 0) continue
      const r = el.getBoundingClientRect()
      const after = horizontal
        ? r.top > e.clientY || (e.clientY <= r.bottom && e.clientX < r.left + r.width / 2)
        : e.clientY < r.top + r.height / 2
      if (after) pos = i
    }
    if (pos < 0) pos = last + 1
    void window.slidesApi.hasSlideClipboard().then(setCanPasteSlide)
    setCtxMenu({ kind: 'gap', x: e.clientX, y: e.clientY, pos })
  }
  const commitRenameSection = useCallback(
    () => slideActions.commitRenameSection(ctxRef.current),
    [],
  )

  const toggleSection = useCallback((id: string) => {
    setCollapsedSecs((prev) => {
      const next = new Set(prev)
      if (next.has(id)) next.delete(id)
      else next.add(id)
      return next
    })
  }, [])

  const sectionGroups = useMemo(
    () => groupSections(sections, slides.length),
    [sections, slides.length],
  )
  const sorterViewRef = useRef<HTMLDivElement | null>(null)
  const visibleThumbs = useVisibleThumbs(thumbsListRef, '.thumb', [
    slides.length,
    sectionGroups,
    collapsedSecs,
    showThumbs,
    viewMode,
  ])
  const visibleSorterItems = useVisibleThumbs(sorterViewRef, '.sorter-item', [
    slides.length,
    viewMode,
  ])

  /** Canvas right-click: select the hit element first (replace the selection if it isn't in it), clear selection on blank */
  const onCanvasContextMenu = useCallback(
    (sourceId: string | null, x: number, y: number, cell?: { row: number; col: number }) => {
      if (editing) return
      // The clipboard may have been filled from another window (or externally) since our last copy
      void window.slidesApi.clipboardProbe().then(setHasClipboard)
      if (sourceId) {
        setSelectedIds((prev) => (prev.includes(sourceId) ? prev : [sourceId]))
        if (cell) {
          setTableRange((prev) => {
            const node = ctxRef.current.slide?.nodes.find((n) => n.sourceId === sourceId)
            const inside =
              prev?.sourceId === sourceId &&
              node?.type === 'table' &&
              cellsInRange(node.cells, prev).some((c) => c.row === cell.row && c.col === cell.col)
            return inside ? prev : { sourceId, anchor: cell, focus: cell }
          })
        }
        setCtxMenu({ kind: 'element', x, y, targetId: sourceId, ...(cell ? { cell } : {}) })
      } else {
        setSelectedIds([])
        setCtxMenu({ kind: 'canvas', x, y })
      }
    },
    [editing],
  )

  const onTextContextMenu = useCallback((x: number, y: number, collapsed: boolean) => {
    void window.slidesApi.clipboardProbe().then(setHasClipboard)
    setCtxMenu({ kind: 'text', x, y, collapsed })
  }, [])

  // Load images (dataUrl → HTMLImageElement): picture elements + picture fills + background images
  // (recursing into group children and decoration nodes). Walk all pages so thumbnails get
  // background images/pictures of non-current pages (otherwise unvisited pages' thumbnails are blank).
  useEffect(() => {
    if (slides.length === 0) return
    const urls = collectSlideImageUrls(slides)
    if (!imageLoaderRef.current) {
      imageLoaderRef.current = createImageLoader((entries) => {
        setImages((prev) => {
          const m = new Map(prev)
          for (const [k, v] of entries) m.set(k, v)
          return m
        })
      })
    }
    imageLoaderRef.current.load(urls)
  }, [slides])
  // Dispose on unmount and clear the ref so a remount (e.g. React Strict Mode's
  // dev double-mount) lazily recreates a fresh loader instead of reusing a disposed one.
  useEffect(
    () => () => {
      imageLoaderRef.current?.dispose()
      imageLoaderRef.current = null
    },
    [],
  )

  const canvasRef = useRef<SlideCanvasHandle>(null)
  const editNode = useMemo(() => {
    if (!editing || !slide) return null
    // A member of the entered group: its box as it stands on the slide (the canvas only
    // lets a member be typed in when no group above it is flipped)
    if (editing.groupId) {
      const g = slide.nodes.find((n) => n.sourceId === editing.groupId)
      const m = g?.type === 'group' ? findMember(g, editing.sourceId) : null
      return m ? memberSlideBox(m.node as ShapeRenderNode, m.groups) : null
    }
    return slide.nodes.find((n) => n.sourceId === editing.sourceId) as ShapeRenderNode | undefined
  }, [editing, slide])

  const startEdit = useCallback(
    (sourceId: string, caret?: EditCaret) => {
      if (brushMode || animPainter) return // the click already applied the brush or the painter
      const groupId = groupIdOf(sourceId)
      setEditing({ sourceId, caret, ...(groupId ? { groupId } : {}) })
    },
    [groupIdOf, brushMode, animPainter],
  )

  // Audio/video playback overlay: triggered by double-clicking a media element, closed on page switch/Escape
  const [mediaPlay, setMediaPlay] = useState<{
    sourceId: string
    kind: 'video' | 'audio'
    dataUrl: string
  } | null>(null)
  useEffect(() => setMediaPlay(null), [current])
  const startMediaPlayback = useCallback(
    async (sourceId: string) => {
      const r = await window.slidesApi.getMediaData(current, sourceId)
      if (r) setMediaPlay({ sourceId, ...r })
    },
    [current],
  )
  const mediaPlayNode = useMemo(() => {
    const at = mediaPlay && slide ? findOnSlide(slide.nodes, mediaPlay.sourceId) : null
    return at && memberOnSlide(at.node, at.groups)
  }, [mediaPlay, slide])
  useEffect(() => {
    if (!mediaPlay) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setMediaPlay(null)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [mediaPlay])
  // Picture viewer overlay: the picture's right-click menu, closed on page switch/Escape
  const [viewImage, setViewImage] = useState<{ sourceId: string; dataUrl: string } | null>(null)
  useEffect(() => setViewImage(null), [current])
  useEffect(() => {
    if (!viewImage) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setViewImage(null)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [viewImage])
  useEscOverlay(!!mediaPlay || !!viewImage || !!drawKind || viewMode === 'reading')
  // what the format pane showed before a double-click's first press selected anything
  const paneSubject = useRef<string | null>(null)
  const paneSubjectAtPress = useRef<string | null>(null)
  paneSubject.current = showFormat && selectedIds.length === 1 ? selectedIds[0]! : null
  useEffect(() => {
    const onDown = (e: MouseEvent) => {
      if (e.detail <= 1) paneSubjectAtPress.current = paneSubject.current
    }
    window.addEventListener('mousedown', onDown, true)
    return () => window.removeEventListener('mousedown', onDown, true)
  }, [])
  const overlayOpen = useEscOverlayOpen()
  const thesaurusPane = thesaurus && (
    <ThesaurusPane
      key={thesaurus.seq}
      word={thesaurus.word}
      canInsert={!!(editing || editingCell)}
      onInsert={(synonym) => insertAtEditSelection(matchCase(editSelectionText(), synonym))}
      onCollapse={() => {
        setThesaurus(null)
        restoreEditSelection()
      }}
    />
  )

  const startEditCell = useCallback((sourceId: string, row: number, col: number) => {
    setEditing(null)
    setEditingCell({ sourceId, row, col })
  }, [])
  // the cell being edited is also the picked one, so the table tabs keep their
  // target when the edit ends (a click on a ribbon field takes the focus)
  useEffect(() => {
    if (!editingCell) return
    const ref = { row: editingCell.row, col: editingCell.col }
    setTableRange((prev) =>
      prev?.sourceId === editingCell.sourceId &&
      prev.anchor.row === ref.row &&
      prev.anchor.col === ref.col &&
      prev.focus.row === ref.row &&
      prev.focus.col === ref.col
        ? prev
        : { sourceId: editingCell.sourceId, anchor: ref, focus: ref },
    )
  }, [editingCell])

  /** Pseudo-node for the cell edit overlay: table box + cell local box → absolute page box */
  const cellEditNode = useMemo(() => {
    if (!editingCell || !slide) return null
    const tbl = slide.nodes.find((n) => n.sourceId === editingCell.sourceId)
    if (!tbl || tbl.type !== 'table') return null
    const cell = tbl.cells.find((c) => c.row === editingCell.row && c.col === editingCell.col)
    if (!cell) return null
    return {
      id: `cellEdit_${tbl.sourceId}_${cell.row}_${cell.col}`,
      type: 'shape',
      sourceId: tbl.sourceId,
      box: {
        ...tableCellOverlayBox(tbl.box, cell),
      },
      fill: { kind: 'none' },
      ...(cell.text ? { text: cell.text } : {}),
    } as unknown as ShapeRenderNode
  }, [editingCell, slide])

  // Table editing (table-actions.ts)
  const onTableColResize = useCallback(
    (sourceId: string, col: number, wPx: number) =>
      tableActions.onTableColResize(ctxRef.current, sourceId, col, wPx),
    [],
  )
  const onTableRowResize = useCallback(
    (sourceId: string, row: number, hPx: number) =>
      tableActions.onTableRowResize(ctxRef.current, sourceId, row, hPx),
    [],
  )
  const commitCellEdit = useCallback(
    (paragraphs: EditParagraph[]) => tableActions.commitCellEdit(ctxRef.current, paragraphs),
    [],
  )
  const navigateCell = useCallback(
    (paragraphs: EditParagraph[] | null, dir: 1 | -1) =>
      tableActions.navigateCell(ctxRef.current, paragraphs, dir),
    [],
  )
  const nextPlaceholder = useCallback(
    (paragraphs: EditParagraph[] | null) =>
      placeholderNav.nextPlaceholder(ctxRef.current, paragraphs),
    [],
  )

  // PowerPoint drops a click-to-type text box the user leaves without typing
  const discardEmptyTextBox = useCallback(async () => {
    if (!editing) return
    const updated = await window.slidesApi.deleteElement({
      slideIndex: current,
      sourceId: editing.sourceId,
    })
    if (updated) applySlide(current, updated)
    setEditing(null)
    setSelectedIds([])
  }, [editing, current, applySlide])

  const commitEdit = useCallback(
    async (paragraphs: EditParagraph[]) => {
      if (!editing) return
      if (editing.discardIfEmpty && paragraphsBlank(paragraphs)) return discardEmptyTextBox()
      const updated = await window.slidesApi.editText({
        slideIndex: current,
        sourceId: editing.sourceId,
        paragraphs,
        ...(editing.groupId ? { groupId: editing.groupId } : {}),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
      setEditing(null)
      setSelectedIds([editing.sourceId]) // Back to shape-selected state after committing
    },
    [editing, current, discardEmptyTextBox],
  )

  // ⌘+click on a linked run while editing: jump in the editor / open externally (same routing as the show)
  const followRunLink = useCallback(
    (target: LinkTargetOp) => {
      if (target.kind === 'slide') {
        if (target.slideIndex >= 0 && target.slideIndex < slides.length) {
          setCurrent(target.slideIndex)
        }
        return
      }
      if (target.kind === 'action') {
        // Show-only actions (last viewed / end show) have no editor meaning
        const last = slides.length - 1
        const to = {
          nextslide: Math.min(current + 1, last),
          previousslide: Math.max(current - 1, 0),
          firstslide: 0,
          lastslide: last,
          lastslideviewed: null,
          endshow: null,
        }[target.action]
        if (to != null) setCurrent(to)
        return
      }
      window.open(target.url, '_blank', 'noreferrer')
    },
    [slides.length, current],
  )

  const onTransform = useCallback(
    async (
      sourceId: string,
      box: { x: number; y: number; w: number; h: number; rotationDeg: number },
      preview?: boolean,
      groupId?: string,
    ) => {
      const updated = await window.slidesApi.editTransform({
        slideIndex: current,
        sourceId,
        xPx: box.x,
        yPx: box.y,
        wPx: box.w,
        hPx: box.h,
        rotationDeg: box.rotationDeg,
        fitWidthPx: FIT_WIDTH,
        ...(preview ? { preview: true } : {}),
        ...(groupId ? { groupId } : {}),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
    },
    [current],
  )

  const onTransformMulti = useCallback(
    async (
      items: Array<{
        sourceId: string
        groupId?: string
        box: { x: number; y: number; w: number; h: number; rotationDeg: number }
      }>,
    ) => {
      const updated = await window.slidesApi.editTransformMulti({
        slideIndex: current,
        fitWidthPx: FIT_WIDTH,
        items: items.map((it) => ({
          sourceId: it.sourceId,
          ...(it.groupId ? { groupId: it.groupId } : {}),
          xPx: it.box.x,
          yPx: it.box.y,
          wPx: it.box.w,
          hPx: it.box.h,
          rotationDeg: it.box.rotationDeg,
        })),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
    },
    [current],
  )

  const onTransformCancel = useCallback(async () => {
    const updated = await window.slidesApi.cancelTransformPreview({ slideIndex: current })
    if (updated) setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
    // Preview frames marked the deck dirty; the rollback may have made it clean again
    void window.slidesApi.isDirty().then(setDirty)
  }, [current])

  // Yellow adjust-handle drag: throttled preview commits keep the geometry live,
  // the release commit is never dropped (edit-transform gesture undo semantics)
  const adjustLastSent = useRef(0)
  const onAdjust = useCallback(
    (sourceId: string, adjust: Record<string, number>, preview: boolean, groupId?: string) => {
      const now = performance.now()
      if (preview && now - adjustLastSent.current < 80) return
      adjustLastSent.current = now
      void window.slidesApi
        .setShapeAdjust({
          slideIndex: current,
          sourceId,
          adjust,
          ...(groupId ? { groupId } : {}),
          ...(preview ? { preview: true } : {}),
        })
        .then((r) => {
          if (r) {
            setSlides((s) => s.map((sl, i) => (i === current ? r : sl)))
            setDirty(true)
          }
        })
    },
    [current],
  )

  // Edit Points drag: same throttled preview / final commit contract as the adjust handles
  const editPointsLastSent = useRef(0)
  const editPointsPreview = useRef(createPreviewTracker())
  const sendEditPoints = useCallback((commit: EditPointsCommit, preview: boolean) => {
    editPointsPreview.current.note(commit, preview)
    const { slideIndex } = commit
    void window.slidesApi
      .setShapeGeometry({
        slideIndex,
        sourceId: commit.sourceId,
        pathPx: commit.path,
        fitWidthPx: FIT_WIDTH,
        ...(preview ? { preview: true } : {}),
      })
      .then((r) => {
        if (r) {
          setSlides((s) => s.map((sl, i) => (i === slideIndex ? r : sl)))
          setDirty(true)
        }
      })
  }, [])
  const commitEditPoints = useCallback(
    (sourceId: string, path: { w: number; h: number; cmds: PathCmd[] }, preview: boolean) => {
      const now = performance.now()
      if (preview && now - editPointsLastSent.current < 80) return
      editPointsLastSent.current = now
      sendEditPoints({ slideIndex: current, sourceId, path }, preview)
    },
    [current, sendEditPoints],
  )

  // Edit Points mode ends with the selection: click-away, another element, a page switch or text editing
  useEffect(() => {
    if (!editPointsTarget) return
    const alive =
      !editing &&
      selectedIds.length === 1 &&
      selectedIds[0] === editPointsTarget.sourceId &&
      slides[current]?.nodes.some((n) => n.sourceId === editPointsTarget.sourceId)
    if (!alive) setEditPointsTarget(null)
  }, [editPointsTarget, selectedIds, slides, current, editing])

  // Leaving the mode mid-drag (Esc, click-away, page switch) unmounts the handles before
  // their release commit: close the open gesture so later edits get their own undo step
  useEffect(() => {
    if (editPointsTarget) return
    const open = editPointsPreview.current.flush()
    if (open) sendEditPoints(open, false)
  }, [editPointsTarget, sendEditPoints])

  // Connector endpoint drag: new endpoints + attach/detach for the dragged end
  const onEditConnectorEndpoints = useCallback(
    async (
      sourceId: string,
      ep: {
        x1: number
        y1: number
        x2: number
        y2: number
        start?: { targetId: string; idx: number } | null
        end?: { targetId: string; idx: number } | null
      },
    ) => {
      const updated = await window.slidesApi.editConnectorEndpoints({
        slideIndex: current,
        sourceId,
        x1Px: ep.x1,
        y1Px: ep.y1,
        x2Px: ep.x2,
        y2Px: ep.y2,
        fitWidthPx: FIT_WIDTH,
        ...(ep.start !== undefined ? { start: ep.start } : {}),
        ...(ep.end !== undefined ? { end: ep.end } : {}),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
    },
    [current],
  )

  // Text / element styling (style-actions.ts)
  const onFormat = useCallback((cmd: FormatCmd) => styleActions.onFormat(cmd), [])
  const onFontFamily = useCallback(
    (family: string) => styleActions.onFontFamily(ctxRef.current, family),
    [],
  )
  const onFontSize = useCallback((pt: number) => styleActions.onFontSize(ctxRef.current, pt), [])

  // While editing, track font and size at the caret/selection (ribbon font group display)
  const [selFont, setSelFont] = useState<{ family: string; sizePt: number } | null>(null)
  // Paragraph alignment at the editing caret/selection (overlay DOM); null outside editing
  const [selAlign, setSelAlign] = useState<ParaAlign | null>(null)
  // Effective base direction at the editing caret/selection; null outside editing / mixed
  const [selRtl, setSelRtl] = useState<boolean | null>(null)
  const inTextEdit = !!editing || !!editingCell
  useEffect(() => {
    if (!inTextEdit) {
      setSelFont(null)
      setSelAlign(null)
      setSelRtl(null)
      return
    }
    const update = () => {
      const focus = window.getSelection()?.focusNode
      const el = focus instanceof HTMLElement ? focus : focus?.parentElement
      if (!el?.isContentEditable) return
      setSelAlign(liveAlign() ?? null)
      setSelRtl(liveRtl() ?? null)
      const cs = window.getComputedStyle(el)
      // Prefer the model font name baked into the run container (data-font) when the display font
      // is unchanged; the computed style may be a fallback/substitution product (e.g. Arial for DengXian)
      const container = el.closest('[data-display-font]') as HTMLElement | null
      const displayed = firstFontFamily(cs.fontFamily)
      const family =
        container?.dataset.font &&
        container.dataset.displayFont?.toLowerCase() === displayed.toLowerCase()
          ? container.dataset.font
          : displayed
      // The editor DOM is in viewport px (including scale/autofit fontScale); divide by norm to get model pt
      const root = el.closest('[contenteditable="true"]') as HTMLElement | null
      const norm = parseFloat(root?.dataset.norm ?? '') || 1
      const sizePt = Math.round(((parseFloat(cs.fontSize) * 72) / (96 * norm)) * 2) / 2
      setSelFont((v) => (v && v.family === family && v.sizePt === sizePt ? v : { family, sizePt }))
    }
    update()
    document.addEventListener('selectionchange', update)
    return () => document.removeEventListener('selectionchange', update)
  }, [inTextEdit])

  const onTextColor = useCallback((hex: string, theme?: ThemeColorPick) => {
    document.execCommand('styleWithCSS', false, 'true')
    document.execCommand('foreColor', false, hex)
    if (theme) markSelectionColorScheme(hex, theme)
  }, [])

  const onAlign = useCallback((align: ParaAlign) => {
    styleActions.onAlign(ctxRef.current, align)
    // execCommand mutates only the overlay DOM (no state change, selectionchange isn't
    // guaranteed) — re-read so the ribbon highlight follows the click immediately
    if (ctxRef.current.editing || ctxRef.current.editingCell) setSelAlign(liveAlign() ?? null)
  }, [])
  const onTextToggle = useCallback(
    (kind: 'bold' | 'italic' | 'underline' | 'strike') =>
      styleActions.onTextToggle(ctxRef.current, kind),
    [],
  )
  const onStrike = useCallback(() => onTextToggle('strike'), [onTextToggle])
  const onElementTextColor = useCallback(
    (hex: string, theme?: ThemeColorPick) =>
      styleActions.onElementTextColor(ctxRef.current, hex, theme),
    [],
  )
  // In-edit paragraph formats mutate the overlay DOM without a state change; the tick
  // re-runs curBulletChar so the gallery highlight follows the live marks
  const [paraFmtTick, setParaFmtTick] = useState(0)
  const onParagraphFormat = useCallback(
    (patch: Parameters<typeof styleActions.onParagraphFormat>[1]) => {
      styleActions.onParagraphFormat(ctxRef.current, patch)
      if (ctxRef.current.editing || ctxRef.current.editingCell) setParaFmtTick((n) => n + 1)
    },
    [],
  )
  const onDirection = useCallback((rtl: boolean) => {
    styleActions.onParagraphFormat(ctxRef.current, { rtl })
    // The in-edit path mutates only the overlay DOM — re-read so the ribbon toggle follows the click
    if (ctxRef.current.editing || ctxRef.current.editingCell) setSelRtl(liveRtl() ?? null)
  }, [])
  const onFill = useCallback(
    (sourceId: string, fill: string | GradientFillSpec | SchemeFillSpec) =>
      styleActions.onFill(ctxRef.current, sourceId, fill),
    [],
  )

  const selectedNode = useMemo(
    () => (selectedIds.length === 1 ? (findNodeCtx(selectedIds[0]!)?.node ?? null) : null),
    [selectedIds, findNodeCtx],
  )

  /** What the format pane's Effects show for a group or a multiple selection: its first member that takes them */
  const effectsStandIn = useMemo(() => {
    if (selectedNode && selectedNode.type !== 'group') return null
    const first = selectionTargets({ selectedIds, findNodeCtx }, takesEffects)[0]
    const within = (nodes: RenderNode[]): RenderNode | null => {
      for (const n of nodes) {
        if (n.sourceId === first?.sourceId) return n
        const inner = n.type === 'group' ? within(n.children) : null
        if (inner) return inner
      }
      return null
    }
    return first ? within(selectedIds.flatMap((id) => findNodeCtx(id)?.node ?? [])) : null
  }, [selectedNode, selectedIds, findNodeCtx])

  const model3dNode = useMemo(
    () =>
      // the model tools reach top-level models only: one read inside a group is its picture there
      selectedNode?.type === 'picture' && selectedNode.model3d && !enteredGroupId
        ? (selectedNode as PictureRenderNode & { model3d: Model3dRotation })
        : null,
    [selectedNode, enteredGroupId],
  )

  const [selectedChartData, setSelectedChartData] = useState<Awaited<
    ReturnType<typeof window.slidesApi.getChartData>
  > | null>(null)
  useEffect(() => {
    if (selectedNode?.type !== 'chart') {
      setSelectedChartData(null)
      return
    }
    let alive = true
    const { sourceId } = selectedNode
    void window.slidesApi.getChartData(current, sourceId, groupIdOf(sourceId)).then((d) => {
      if (alive) setSelectedChartData(d)
    })
    return () => {
      alive = false
    }
  }, [selectedNode, current, slides, groupIdOf])

  // Contextual tabs: expose the element type to the Ribbon for single selection
  const contextElementType = useMemo((): ContextElementType => {
    if (selectedNode) {
      const type = contextElementTypeForNode(selectedNode)
      return type === 'model3d' && enteredGroupId ? null : type
    }
    return contextElementTypeForNodes(selectedIds.map((id) => findNodeCtx(id)?.node))
  }, [selectedNode, selectedIds, findNodeCtx, enteredGroupId])

  /** Whether the selected picture supports background removal (audio/video poster frames / no data don't) */
  const contextPictureCanCutout = useMemo(() => {
    if (selectedNode?.type !== 'picture') return false
    const pic = selectedNode as PictureRenderNode
    return !pic.media && !!pic.dataUrl
  }, [selectedNode])

  /** The one selected top-level picture the Picture Format galleries and size fields act on */
  const mergeable = useMemo(
    () => !!effectsActions.mergeTargets({ selectedIds, findNodeCtx }),
    [selectedIds, findNodeCtx],
  )
  const reroutable = useMemo(
    () => effectsActions.rerouteTargets({ selectedIds, findNodeCtx }).length > 0,
    [selectedIds, findNodeCtx],
  )
  /** what a Shape Effects or Picture Effects pick reaches */
  const effectTargets = useMemo(
    () => selectionTargets({ selectedIds, findNodeCtx }, takesEffects),
    [selectedIds, findNodeCtx],
  )

  /** every picture a Picture Format pick reaches: the selected ones and those inside selected groups */
  const pictureTargets = useMemo(
    () => pictureFormatActions.pictureTargets({ selectedIds, findNodeCtx }),
    [selectedIds, findNodeCtx],
  )
  const contextPicture = useMemo(() => {
    const first = pictureTargets[0]
    const pic = first ? pictureFormatActions.pictureNode(slide, first) : null
    if (!pic) return null
    // what the crop commands reach: pictures on the slide, or members of the entered group
    const crops = pictureFormatActions.cropPictures({
      slide,
      selectedIds,
      enteredGroupId,
    } as ActionCtx)
    return {
      sourceId: pic.sourceId,
      ...(pic.dataUrl ? { url: pic.dataUrl } : {}),
      ...(pic.lum ? { lum: pic.lum } : {}),
      ...(pic.opacity != null ? { opacity: pic.opacity } : {}),
      ...(pic.imgEffects ? { imgEffects: pic.imgEffects } : {}),
      cropped: enteredGroupId
        ? crops.some((x) => !!x.srcRect)
        : pictureTargets.some(
            (x) => !x.groupId && !!pictureFormatActions.pictureNode(slide, x)?.srcRect,
          ),
      single: selectedIds.length === 1 && !first!.groupId && selectedIds[0] === pic.sourceId,
      cropSingle: selectedIds.length === 1 && crops.length === 1,
      croppable: crops.length > 0,
      box: pic.box,
      scale: slide?.scale ?? 1,
      aspectLocked: !!pic.aspectLocked,
    }
  }, [pictureTargets, slide, selectedIds, enteredGroupId])

  // This reparses the slide, so the object comes back under a new id: an open
  // crop would be left holding the old one
  const reparsePicture = async (
    edit: (sourceId: string) => Promise<{ slide: RenderSlide; sourceId: string } | null>,
    sourceId = contextPicture?.sourceId,
  ): Promise<void> => {
    if (!sourceId) return
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const r = await edit(sourceId)
    if (!r) return
    if (cropTarget) cancelCrop()
    setSelectedIds([r.sourceId])
    applySlide(current, r.slide)
  }
  const formatPicture = (patch: PictureFormatPatch, sizeFromImage = false): Promise<boolean> =>
    pictureFormatActions.formatSelectedPictures(() => ctxRef.current, patch, { sizeFromImage })
  const resetPictureSize = async (): Promise<void> => {
    if (!contextPicture?.single) return
    const { url, box, scale } = contextPicture
    const emu = (px: number) => (px / scale) * 9525
    const natural = await naturalSize(url, url ? images.get(url) : undefined)
    // an image the canvas cannot measure (a metafile not yet drawn) is measured from its part
    await formatPicture(
      { reset: true, size: resetSize({ cx: emu(box.w), cy: emu(box.h) }, natural) },
      !natural,
    )
  }
  const pictureEffectHost = useMemo(
    () => ({
      loadBase: () => {
        const first = pictureFormatActions.pictureTargets(ctxRef.current)[0]
        return first
          ? pictureFormatActions.loadEffectBase(ctxRef.current.current, first)
          : Promise.resolve(null)
      },
      onPick: (change: Parameters<typeof pictureFormatActions.mergeEffects>[1]) =>
        void pictureFormatActions.setImageEffects(() => ctxRef.current, change),
      onPreview: (change: Parameters<typeof pictureFormatActions.mergeEffects>[1] | null) =>
        void pictureFormatActions.previewImageEffects(ctxRef.current, change),
    }),
    [],
  )
  /** Transparency ▾ on every selected picture on the slide itself (the op does not reach into groups) */
  const setPictureOpacity = async (opacity: number): Promise<void> => {
    const targets = pictureTargets.filter((x) => !x.groupId)
    let last: RenderSlide | null = null
    // several pictures are one step to undo
    const batch = targets.length > 1 && (await window.slidesApi.beginHistoryBatch())
    try {
      for (const target of targets) {
        last =
          (await window.slidesApi.editPictureOpacity({
            slideIndex: current,
            sourceId: target.sourceId,
            opacity,
          })) ?? last
      }
    } finally {
      if (batch) await window.slidesApi.endHistoryBatch()
    }
    if (last) applySlide(current, last)
  }
  const pickTransparentColor = async (fx: number, fy: number): Promise<void> => {
    const pic = pictureFormatActions.cropPicture(ctxRef.current)
    setTransparentPick(null)
    const img = pic?.dataUrl ? images.get(pic.dataUrl) : undefined
    const color = pic && img ? pictureFormatActions.pictureColorAt(pic, img, fx, fy) : null
    if (!color) {
      setStatus(t('appStatusTransparentNone'))
      return
    }
    await formatPicture({ transparent: color })
  }
  /** Set Transparent Color: armed until the next click on the picture, or Esc */
  const [transparentPick, setTransparentPick] = useState<string | null>(null)
  useEffect(() => {
    if (transparentPick && !selectedIds.includes(transparentPick)) setTransparentPick(null)
  }, [transparentPick, selectedIds])
  const [compressOpen, setCompressOpen] = useState(false)
  const compressTargets = useMemo(
    () => pictureFormatActions.compressTargets({ selectedIds, findNodeCtx }),
    [selectedIds, findNodeCtx],
  )
  const compressPictures = async (choice: {
    ppi: number | null
    deleteCropped: boolean
    selectedOnly: boolean
    original?: true
  }): Promise<void> => {
    setCompressOpen(false)
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const r = await window.slidesApi.compressPictures({
      slideIndex: current,
      ppi: choice.ppi,
      deleteCropped: choice.deleteCropped,
      ...(choice.original ? { original: true } : {}),
      ...(choice.selectedOnly ? { sourceIds: compressTargets.map((x) => x.sourceId) } : {}),
    })
    if (!r) return
    if (!r.slides) {
      setStatus(t('appStatusPicturesCompressNone'))
      return
    }
    if (cropTarget) cancelCrop()
    setSlides(r.slides)
    if (r.reparsed) setSelectedIds([])
    setDirty(true)
    const mb = r.savedBytes / 1048576
    setStatus(
      t('appStatusPicturesCompressed', {
        n: String(r.changed),
        size:
          mb >= 1 ? `${mb.toFixed(1)} MB` : `${Math.max(1, Math.round(r.savedBytes / 1024))} KB`,
      }),
    )
  }
  /** The one selected top-level object the Shape Format size fields and Alt Text act on */
  const contextObject = useMemo(() => {
    if (!selectedNode || selectedIds.length !== 1 || enteredGroupId) return null
    return {
      sourceId: selectedNode.sourceId,
      box: selectedNode.box,
      scale: slide?.scale ?? 1,
      aspectLocked: !!selectedNode.aspectLocked,
    }
  }, [selectedNode, selectedIds.length, enteredGroupId, slide?.scale])
  const [altText, setAltText] = useState<{ sourceId: string; text: string } | null>(null)
  // the Text Pane of a real diagram, opened on one of its items
  const openSmartArtText = useCallback(
    (sourceId: string, path?: number[], point?: { x: number; y: number }) => {
      const node = slide?.nodes.find((n) => n.sourceId === sourceId)
      const diagram = diagramOf(node)
      if (!diagram) return
      setSelectedIds([sourceId])
      const at = path ?? (smartArtPickRaw?.sourceId === sourceId ? smartArtPickRaw.path : [0])
      setSmartArtPick({ sourceId, path: at })
      // a double-click on an item's own shape edits its text there, as in PowerPoint (the
      // line under the pointer, in a shape that lists several); with the Text Pane already
      // open the pane takes it
      const inline = path && !smartArtPaneOpen ? smartArtInlineTarget(diagram, path, point) : null
      if (inline) {
        setSmartArtPick({ sourceId, path: inline.path })
        setSmartArtInline({ ...inline, slideIndex: current })
        return
      }
      setSmartArtPaneOpen(true)
      setSmartArtFocus({ key: `${current}:${sourceId}`, path: at })
    },
    [slide, smartArtPickRaw, current, smartArtPaneOpen],
  )
  const openAltText = async (sourceId = contextObject?.sourceId): Promise<void> => {
    if (!sourceId) return
    const text = await window.slidesApi.getAltText({ slideIndex: current, sourceId })
    setAltText({ sourceId, text })
  }

  const contextPictureStroke = useMemo(() => {
    // Multi-select shows the first shape/picture's current outline as the panel state
    // (for a group, the first strokeable child stands in)
    const strokeable = (n: RenderNode | undefined): PictureRenderNode | undefined => {
      if (!n) return undefined
      if (n.type === 'picture' || isShapeNode(n)) return n as PictureRenderNode
      if (n.type === 'group')
        return (n as GroupRenderNode).children.find(
          (c) => c.type === 'picture' || isShapeNode(c),
        ) as PictureRenderNode | undefined
      return undefined
    }
    let s: PictureRenderNode['stroke']
    for (const id of selectedIds) {
      s = strokeable(findNodeCtx(id)?.node)?.stroke
      if (s) break
    }
    return s ? { color: s.color, widthPt: s.widthPt, dashPreset: s.dashPreset } : null
  }, [selectedIds, findNodeCtx])

  const contextChartStyle = useMemo(
    () =>
      selectedNode?.type === 'chart' ? ((selectedNode as ChartRenderNode).styleInfo ?? null) : null,
    [selectedNode],
  )

  const tableStyleFlags = useMemo(() => {
    if (selectedNode?.type !== 'table') return null
    const tbl = selectedNode as TableRenderNode
    const flags = tbl.styleFlags ?? { firstRow: false, bandRow: false }
    return { ...flags, rtl: tbl.rtl === true }
  }, [selectedNode])

  // a pick inside a chart only counts while that chart is the one selected object
  const chartPick =
    chartPickRaw &&
    selectedNode?.type === 'chart' &&
    selectedNode.sourceId === chartPickRaw.sourceId
      ? chartPickRaw
      : null
  useEffect(() => {
    if (chartPickRaw && !chartPick) setChartPick(null)
  }, [chartPickRaw, chartPick])
  // an item picked inside a diagram only counts while that diagram is the one selected object
  const smartArtNode = diagramOf(selectedNode)
  const smartArtPick =
    smartArtPickRaw && smartArtNode?.sourceId === smartArtPickRaw.sourceId ? smartArtPickRaw : null
  useEffect(() => {
    if (smartArtPickRaw && !smartArtPick) setSmartArtPick(null)
  }, [smartArtPickRaw, smartArtPick])
  const chartPickFills =
    !!chartPick && selectedNode?.type === 'chart' && pickTakesFill(selectedNode, chartPick)
  // the picked cells only count while their table is the one selected object
  const tableRange =
    tableRangeRaw &&
    selectedNode?.type === 'table' &&
    selectedNode.sourceId === tableRangeRaw.sourceId
      ? tableRangeRaw
      : null
  // a pick left behind on a table that is no longer the selection must not come back with it
  useEffect(() => {
    if (tableRangeRaw && !tableRange) setTableRange(null)
  }, [tableRangeRaw, tableRange])
  const tableTargetRange = useMemo<TableRange | null>(() => {
    if (selectedNode?.type !== 'table') return null
    if (editingCell?.sourceId === selectedNode.sourceId) {
      const ref = { row: editingCell.row, col: editingCell.col }
      return { sourceId: editingCell.sourceId, anchor: ref, focus: ref }
    }
    return tableRange
  }, [editingCell, selectedNode, tableRange])
  const tableActiveCell = tableTargetRange?.anchor ?? null
  const tableInfo = useMemo(() => {
    if (selectedNode?.type !== 'table') return null
    const tbl = selectedNode as TableRenderNode
    const range = tableTargetRange ?? wholeTable(tbl.sourceId, tbl.cells)
    return {
      cells: tableTargetRange
        ? cellsInRange(tbl.cells, tableTargetRange).map((c) => ({ row: c.row, col: c.col }))
        : null,
      canMerge: !!tableTargetRange && canMergeRange(tbl.cells, tableTargetRange),
      ...tableActions.targetSize(tbl, range),
      cellMargins: tableActions.cellMarginPresetOf(
        cellsInRange(tbl.cells, range),
        slide?.scale ?? 1,
      ),
      cellMarginsEmu: tableActions.cellMarginsOf(cellsInRange(tbl.cells, range), slide?.scale ?? 1),
    }
  }, [selectedNode, tableTargetRange, slide?.scale])

  // Theme-derived chart colors (fetched when a chart is selected; re-selecting after applying a theme refreshes)
  const [chartColorSchemes, setChartColorSchemes] = useState<Array<{
    key: string
    label: string
    colors: string[]
  }> | null>(null)
  useEffect(() => {
    if (selectedNode?.type !== 'chart') return
    let stale = false
    // Optional call: degrade to the fixed palette when the preload build is too old, no blank screen
    void window.slidesApi.getChartColorSchemes?.().then((r) => {
      if (!stale && r) setChartColorSchemes(r)
    })
    return () => {
      stale = true
    }
  }, [selectedNode])

  const onEditTableStyle = useCallback(
    (op: Omit<EditTableStyleOp, 'slideIndex' | 'sourceId'>) =>
      styleActions.onEditTableStyle(ctxRef.current, op),
    [],
  )
  const onEditChart = useCallback(
    (op: Omit<EditChartOp, 'slideIndex' | 'sourceId'>) =>
      styleActions.onEditChart(ctxRef.current, op),
    [],
  )
  /** Fill the picked series or point; the chart is reparsed under a new id, which the pick follows */
  const recolorChartPick = async (pick: ChartSelection, color: string) => {
    if (!selectedChartData) return
    const sourceId = await onEditChart(recolorPickOp(pick, selectedChartData, color))
    if (sourceId) setChartPick({ ...pick, sourceId })
  }

  /** Open the chart data edit dialog */
  const [chartDataDialogOpen, setChartDataDialogOpen] = useState(false)
  const [chartDataDialogInit, setChartDataDialogInit] = useState<{
    kind: string
    title: string
    categories: string[]
    series: Array<{ name: string; values: number[] }>
  } | null>(null)

  const openChartDataDialog = useCallback(
    () => styleActions.openChartDataDialog(ctxRef.current),
    [],
  )
  // While editing, measure from the selection; with elements selected (incl. multi-select/groups/tables), aggregate all runs —
  // mixed fonts show empty, mixed sizes show the minimum plus "+"; elements without text (pictures/charts etc.) keep the last display;
  // final fallback is the theme body default font.
  // Whether the selection contains text-capable elements (text boxes/shapes/tables) — font group availability (pictures/charts etc. grayed)
  const hasTextSelection = useMemo(
    () =>
      selectedIds.some((id) => {
        const n = slide?.nodes.find((x) => x.sourceId === id)
        return !!n && (n.type === 'shape' || n.type === 'text' || n.type === 'table')
      }),
    [selectedIds, slide],
  )

  const lastFontRef = useRef<{ family: string; sizePt: number; sizeMixed?: boolean } | null>(null)
  const fontStatus = useMemo(() => {
    let st: { family: string; sizePt: number; sizeMixed?: boolean } | null = null
    if (inTextEdit) {
      st = selFont
    } else if (selectedIds.length) {
      const runs: Array<{ family: string; sizePt: number }> = []
      for (const n of slide?.nodes ?? []) {
        if (selectedIds.includes(n.sourceId)) collectFontRuns(n, slide?.scale ?? 1, runs)
      }
      if (runs.length) {
        const families = new Set(runs.map((r) => r.family))
        const sizes = runs.map((r) => r.sizePt)
        const minSize = Math.min(...sizes)
        st = {
          family: families.size === 1 ? runs[0]!.family : '',
          sizePt: minSize,
          sizeMixed: sizes.some((s) => s !== minSize),
        }
      } else {
        st = lastFontRef.current // Textless elements like pictures/charts: keep the last value
      }
    }
    if (!st && defaultFont) st = { family: defaultFont, sizePt: 18 }
    if (st) lastFontRef.current = st
    return st
  }, [inTextEdit, selFont, selectedIds, slide, defaultFont])

  // Current bullet char for the ribbon bullet gallery highlight: '' = no bullet
  // (None tile), a glyph = its preset tile, null = mixed/unknown (no highlight)
  const curBulletChar = useMemo(() => {
    void paraFmtTick // re-read the overlay DOM after an in-edit paragraph format
    if (inTextEdit) {
      // Uncommitted paragraph formats exist only in the overlay DOM, not the slide tree
      const live = liveBulletChar()
      if (live !== undefined) return live
    }
    if (editingCell) {
      // Cell edits scope to the one cell — the whole table would read as mixed
      const tbl = findNodeCtx(editingCell.sourceId)?.node
      if (tbl?.type !== 'table') return null
      const cell = tbl.cells.find((c) => c.row === editingCell.row && c.col === editingCell.col)
      if (!cell) return null
      const cellFound = new Set<string>()
      collectBodyBulletChars(cell.text, cellFound)
      return cellFound.size === 1 ? [...cellFound][0]! : null
    }
    const ids = selectedIds.length ? selectedIds : editing ? [editing.sourceId] : []
    if (!ids.length) return null
    const found = new Set<string>()
    // findNodeCtx also resolves children of the group being edited, not just top-level nodes
    for (const id of ids) {
      const node = findNodeCtx(id)?.node
      if (node) collectBulletChars(node, found)
    }
    if (found.size !== 1) return null
    return [...found][0]!
  }, [selectedIds, editing, editingCell, inTextEdit, findNodeCtx, paraFmtTick])

  // Current paragraph alignment for the ribbon highlight: unset text defaults to 'left',
  // so text always has exactly one alignment current; null = mixed/no text (no highlight)
  const curAlign = useMemo((): ParaAlign | null => {
    if (inTextEdit) return selAlign
    if (!selectedIds.length) return null
    const found = new Set<ParaAlign>()
    for (const id of selectedIds) {
      const node = findNodeCtx(id)?.node
      if (node) collectAligns(node, found)
    }
    return found.size === 1 ? [...found][0]! : null
  }, [inTextEdit, selAlign, selectedIds, findNodeCtx])

  // Effective base direction for the ribbon LTR/RTL toggle; null = mixed/no text
  const curRtl = useMemo((): boolean | null => {
    if (inTextEdit) return selRtl
    if (!selectedIds.length) return null
    const found = new Set<boolean>()
    for (const id of selectedIds) {
      const node = findNodeCtx(id)?.node
      if (node) collectRtls(node, found)
    }
    return found.size === 1 ? [...found][0]! : null
  }, [inTextEdit, selRtl, selectedIds, findNodeCtx])

  // Refresh the action-module context every render so extracted actions never see stale state
  ctxRef.current = {
    latest: () => ctxRef.current,
    slides,
    setSlides,
    current,
    setCurrent,
    selectedSlides,
    setSelectedSlides,
    slide,
    path,
    setPath,
    setDirty,
    setStatus,
    images,
    selectedIds,
    setSelectedIds,
    editing,
    setEditing,
    editingCell,
    setEditingCell,
    tableRange,
    setTableRange,
    chartPick,
    setChartPick,
    smartArtPick,
    setSmartArtPick,
    smartArtPaneOpen,
    setSmartArtPaneOpen,
    enteredGroupId,
    setEnteredGroupId,
    enteredGroupNode,
    selectedNode,
    ungroupedSets,
    setUngroupedSets,
    hasClipboard,
    setHasClipboard,
    canPasteSlide,
    setCanPasteSlide,
    pasteFloater,
    setPasteFloater,
    brushFormat,
    setBrushFormat,
    brushMode,
    setBrushMode,
    canRedo: histState.canRedo,
    inkTool,
    setInkTool,
    viewMode,
    showSetup,
    setShowSetup,
    showSetupLoadRef,
    animations,
    setAnimations,
    selAnims,
    setSelAnims,
    animSelectionShown: animTabOpen || showAnimPane,
    selAnim,
    setSelAnim,
    setHoverAnim,
    setTransition,
    animPainter,
    setAnimPainter,
    animSequence,
    setAnimSequence,
    autoPreview,
    themeColors: themeScheme?.colors ?? null,
    timingIdx,
    slideShow,
    setSlideShow,
    presenter,
    setPresenter,
    customShows,
    setCustomShows,
    setCustomShowDlgOpen,
    pendingRehearse,
    setPendingRehearse,
    pendingRecording,
    setPendingRecording,
    sections,
    setSections,
    renamingSec,
    setRenamingSec,
    setCollapsedSecs,
    ctxMenu,
    setCtxMenu,
    cropTarget,
    setCropTarget,
    overlayOpen,
    readOnly,
    readOnlyRecommended,
    cutoutTarget,
    setCutoutTarget,
    editPointsTarget,
    setEditPointsTarget,
    commitEditPoints,
    setActionDialog,
    linkDialog,
    setLinkDialog,
    redactDialog: null,
    setRedactDialog: () => {},
    setHfDialog,
    setEqDialogOpen,
    setChartDataDialogInit,
    setChartDataDialogOpen,
    setFindOpen,
    setPrintDlgOpen,
    openAskPopover: () => {},
    zoom,
    setZoom,
    masterItems,
    masterView,
    layouts: layoutsResult?.layouts ?? null,
    showRuler,
    showGrid,
    showGuides,
    toggleRuler: () => setShowRuler((v) => !v),
    toggleGrid: grid.toggleGrid,
    toggleGuides: grid.toggleGuides,
    smartGuides: grid.smartGuides,
    snapToGrid: grid.snapToGrid,
    gridStepPx: canvasSnap.gridStep,
    toggleSmartGuides: grid.toggleSmartGuides,
    toggleSnapToGrid: grid.toggleSnapToGrid,
    // in Slide Master view the guides are the open master's or layout's own
    addGuide: (axis) => {
      // the grid keeps its spacing both in EMU and as a fraction of the slide's width
      const widthEmu = grid.gridSpacing > 0 ? grid.gridSpacingEmu / grid.gridSpacing : 0
      const sideEmu =
        axis === 'v' || !slide ? widthEmu : (widthEmu * slide.heightPx) / slide.widthPx
      const step = sideEmu > 0 ? GUIDE_STEP_EMU / sideEmu : 0
      if (!masterGuides.current) return grid.addGuide(axis, undefined, step)
      masterGuides.current.add(axis, step)
      grid.revealGuides()
    },
    deleteGuide: (index) => (masterGuides.current ?? grid).deleteGuide(index),
    setGuideColor: (index, color) => (masterGuides.current ?? grid).setGuideColor(index, color),
    alignTo: effectiveAlignTarget(alignPref, selectedIds.length),
    setAlignPref,
    recorderRef,
    setRecording,
    editingActiveRef,
    applySlide,
    applyDeck,
    flushNotes,
    findNodeCtx,
    groupIdOf,
    startEdit,
    undo,
    redo,
    onTransform,
    openBgFormat,
    openFormat,
    newComment: () => openComments(true),
    openChangeShape: (targetId, x, y) => setShapeGalleryAt({ targetId, x, y }),
    openAltText: (sourceId) => void openAltText(sourceId),
    openPictureViewer: (sourceId, dataUrl) => setViewImage({ sourceId, dataUrl }),
    openSmartArtText,
  }

  const getActionCtx = () => ctxRef.current
  const textBody = readTextBody(ctxRef.current)

  // Menu commands. Cut/copy/paste dispatch by context: text mode goes back to the native clipboard, canvas mode uses the element clipboard
  const commandHostRef = useRef<CommandHost>(null as unknown as CommandHost)
  commandHostRef.current = {
    open: () => void openDialog(),
    save: () => void save(),
    saveAs: () => void saveAs(),
    nameWithAi: () => {},
    exportPdf: () => void exportPdf(),
    exportImages: (format) => void exportImages(format),
    openVideoExport: () => setVideoDlgOpen(true),
    openPrint: () => setPrintDlgOpen(true),
    // Through the preview path so the zoom pivots on the viewport center, not the scroll origin
    zoomIn: () => previewZoom(nextPreset),
    zoomOut: () => previewZoom(prevPreset),
    zoomReset: () => previewZoom(1),
    cut: () => {
      if (editing || inTextField() || hasDomTextSelection())
        void window.slidesApi.nativeClipboard('cut')
      else void cutSelected()
    },
    copy: () => {
      if (editing || inTextField() || hasDomTextSelection())
        void window.slidesApi.nativeClipboard('copy')
      else void copySelected()
    },
    paste: () => {
      if (editing || inTextField()) void window.slidesApi.nativeClipboard('paste')
      else void pasteClipboard()
    },
    // on the slide every paste already takes the destination's formatting
    pasteMatchFormatting: () => {
      if (editing || inTextField()) void window.slidesApi.nativeClipboard('pasteAndMatchStyle')
      else void pasteClipboard()
    },
    openPasteSpecial: () => {
      const inText = (!!editing || !!editingCell) && inEditorOverlay()
      if (!inText && inTextField()) return
      if (inText) saveEditSelection()
      void window.slidesApi.clipboardContents().then((clip) => {
        const formats = pasteFormats(clip, inText)
        if (formats.length > 0) setPasteSpecial(formats)
      })
    },
    previewTransition: () => void previewTransitionOnCanvas(),
    openPageSetup: () =>
      void window.slidesApi.getSlideSize().then((size) => {
        if (size) setSlideSizeDialog(size)
      }),
    setViewMode: onViewMode,
    enterMasterView: (view) => void enterMasterView(view),
    zoomToFit,
    pickShape,
    openTableDialog: () => setTableDialogOpen(true),
    openInsertZoom: setZoomDialog,
    alignText: onAlign,
    spelling: () => {
      void flushActiveEdit(ctxRef.current)
        .then(() => ctxRef.current.flushNotes())
        .then(() => setSpellingOpen(true))
    },
    toggleSelectionPane: toggleSelPane,
    openViewZoom: () => setViewZoomOpen(true),
    openGridOptions: () => setGridDlgOpen(true),
    openActionSettings: () => void insertActions.openActionSettings(ctxRef.current),
    openInsertObject: () => setInsertObjectOpen(true),
    openRecordAudio: () => setRecordAudioOpen(true),
    openScreenshot: () => setScreenshotOpen(true),
    setEraser: (kind) => {
      setInkEraser(kind)
      onInkTool('eraser')
    },
    toggleLasso: () => onInkTool(ctxRef.current.inkTool === 'lasso' ? 'select' : 'lasso'),
    toggleHideInk: () => {
      setInkHidden((hidden) => !hidden)
      setInkTool('select')
      // hidden ink cannot stay selected: a Delete would remove what is not shown
      const ink = new Set(
        (ctxRef.current.slide ? inkNodesOf(ctxRef.current.slide) : []).map((e) => e.node.sourceId),
      )
      setSelectedIds((ids) => ids.filter((id) => !ink.has(id)))
    },
    actionCtx: getActionCtx,
    openReorder: (overlapOnly) => {
      // the layers are named from the Selection Pane's rows
      void window.slidesApi.listObjects(ctxRef.current.current).then((rows) => {
        setObjectRows(rows)
        setReorderView({ overlapOnly })
      })
    },
    openSetUpShow: () =>
      void window.slidesApi.getShowSetup().then((setup) => setup && setShowSetupDialog(setup)),
    // PowerPoint for Mac opens the system Character Viewer, which types at the caret
    openSymbol: () => {
      const dialog = () => {
        saveEditSelection()
        setSymbolOpen(true)
      }
      if (!isMac) dialog()
      else void window.slidesApi.showCharacterViewer().then((shown) => shown || dialog())
    },
    openReplaceFonts: () => setReplaceFontsOpen(true),
    openThemeColors: () => setThemeColorsOpen(true),
    saveAsTemplate: () => void fileActions.saveAsTemplate(() => ctxRef.current),
    newFromTemplate: () => setTemplateGalleryOpen(true),
    moveFile: () =>
      void fileActions
        .afterSaves(() => window.slidesApi.moveFile())
        .then((r) => {
          const error = r && fileMoveError(r)
          if (error) showToast(t(error), 'error')
        }),
    openRename: () => setRenameOpen(true),
    toggleReadOnlyRecommended: () =>
      void window.slidesApi.setReadOnlyRecommended(!readOnlyRecommended).then((ok) => {
        if (!ok) return
        setReadOnlyRecommended((on) => !on)
        setDirty(true)
      }),
    openProperties: () =>
      void window.slidesApi.getProperties().then((props) => props && setPropsDialog(props)),
    // the word looked up is the editor's selection (a caret: the word it is in), kept for Insert
    openThesaurus: () => {
      const editingText = !!(ctxRef.current.editing || ctxRef.current.editingCell)
      const word = editingText ? lookupWordAtSelection() : ''
      // one pane beside the slide at a time
      setShowFormat(false)
      setShowBgFormat(false)
      setShowAnimPane(false)
      setShowComments(false)
      setShowSelPane(false)
      if (reuseOpenRef.current) closeReusePane()
      setThesaurus((open) => ({ word, seq: (open?.seq ?? 0) + 1 }))
    },
    openTranslate: () => {},
    openProofingLanguage: () => {
      saveEditSelection()
      setLanguageDialog(readProofingScopes(ctxRef.current))
    },
    openAutoCorrect: () => setAutoCorrectOpen(true),
    // the dialog takes the focus: the text selection it acts on is kept aside first
    openFontDialog: () => {
      saveEditSelection()
      setFontDialog(readFontValues(ctxRef.current, fontStatus))
    },
    openParagraphDialog: () => {
      saveEditSelection()
      setParagraphDialog(readParagraphValues(ctxRef.current, curAlign ?? ''))
    },
    openCellMarginsDialog: () => {
      if (!tableInfo) return
      const body = readTextBody(ctxRef.current)
      setCellMarginsDialog({
        margins: tableInfo.cellMarginsEmu,
        anchor: body.anchor,
        centered: body.centered,
        vert: body.vert,
      })
    },
    openSplitCells: () => setSplitCellsOpen(true),
    toggleTableGridlines: () => setTableGridlines((v) => !v),
    setTextDirection: (vert) => {
      restoreEditSelection()
      applyTextDirection(getActionCtx, vert)
    },
    setTextAnchor: (anchor) => {
      restoreEditSelection()
      applyTextAnchor(getActionCtx, anchor)
    },
    openTextBoxOptions: () => openFormat('textbox'),
    openColumnsDialog: () => {
      if (!columnTargets(ctxRef.current).length) return
      saveEditSelection()
      setColumnsDialog(readColumns(ctxRef.current))
    },
    setColumns: (count) => {
      // the Paragraph panel holds the focus: back to the text being typed, which is committed first
      restoreEditSelection()
      applyColumns(getActionCtx, { count })
    },
    openPath: (path) => void window.slidesApi.openPptxPath(path, FIT_WIDTH).then(applyOpen),
    openReuseSlides: () =>
      void reuseSlides.pickReuseSource(ctxRef.current, reuseOpenRef.current).then((source) => {
        if (!source) return
        // one pane beside the slide at a time
        setShowFormat(false)
        setShowBgFormat(false)
        setShowAnimPane(false)
        setShowComments(false)
        setShowSelPane(false)
        setReuseSource(source)
      }),
  }
  useEffect(
    () =>
      window.slidesApi.onMenuCommand((cmd, payload, viaKey) =>
        runMenuCommand(cmd, ctxRef.current, commandHostRef.current, payload, viaKey),
      ),
    [],
  )

  useEffect(
    () =>
      window.slidesApi.onExternalPicture?.((request) => {
        void (async () => {
          // a tab opened for this picture is still loading its blank deck
          for (let tries = 0; !ctxRef.current.slide && tries < 100; tries++) {
            await new Promise((resolve) => setTimeout(resolve, 50))
          }
          const ctx = ctxRef.current
          return canEditDeck(ctx) && (await insertActions.insertFittedPicture(ctx, request))
        })()
          .catch(() => false)
          .then((ok) => window.slidesApi.reportExternalPicture(request.requestId, ok))
      }),
    [],
  )

  const checkedCommands = checkedMenuCommands(ctxRef.current).join(' ')
  const disabledCommands = disabledMenuCommands(ctxRef.current).join(' ')
  useEffect(() => {
    window.slidesApi.reportCommandState?.({
      checked: checkedCommands.split(' ').filter(isCommandId),
      disabled: disabledCommands.split(' ').filter(Boolean),
    })
  }, [checkedCommands, disabledCommands])

  // Context menu items (context-menu-items.ts); the deps list covers all state the builder reads
  const ctxItems = useMemo(
    () =>
      buildCtxItems(ctxRef.current, (id, payload) =>
        runRibbonCommand(id, ctxRef.current, commandHostRef.current, payload),
      ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [
      ctxMenu,
      slides,
      sections,
      hasClipboard,
      canPasteSlide,
      selectedIds,
      slide,
      lang,
      layoutsResult,
      showRuler,
      showGrid,
      showGuides,
      grid.smartGuides,
      grid.snapToGrid,
      guides,
    ],
  )

  // ---- Draw (freehand ink): one stroke = one transparent PNG picture element; undo/save use the existing pipeline ----

  const onInkTool = useCallback((tool: InkTool) => {
    setInkTool(tool)
    if (tool !== 'select') {
      setSelectedIds([])
      setEditing(null)
      // ink being drawn or erased has to be seen
      setInkHidden(false)
    }
  }, [])

  const commitInk = useCallback(
    (stroke: InkStroke) => arrangeActions.commitInk(ctxRef.current, stroke),
    [],
  )
  const eraseInk = useCallback(
    (sourceIds: string[], keep: InkStroke[]) =>
      arrangeActions.eraseInk(ctxRef.current, sourceIds, keep),
    [],
  )
  const eraseInkPath = useCallback((path: InkPoint[]) => {
    const kind = inkEraserRef.current
    if (kind !== 'stroke') void arrangeActions.eraseInkPath(ctxRef.current, kind, path)
  }, [])
  const lassoInk = useCallback(
    (loop: InkPoint[]) => arrangeActions.lassoInk(ctxRef.current, loop),
    [],
  )
  const inkCount = useMemo(() => (slide ? inkNodesOf(slide).length : 0), [slide])
  const inkTotal = useMemo(() => slides.reduce((n, s) => n + inkNodesOf(s).length, 0), [slides])
  // what the canvas, the thumbnails and the shows draw while Hide Ink is on
  const shownSlides = useMemo(
    () =>
      inkHidden
        ? slides.map((s) => ({ ...s, nodes: s.nodes.filter((n) => !isInkNode(n)) }))
        : slides,
    [slides, inkHidden],
  )
  const shownSlide = shownSlides[current]

  // Media playback settings cache across all slides (used by RibbonMediaTab, SlideShowView, and PresenterView)
  const [playbackByKey, setPlaybackByKey] = useState<Record<string, MediaPlaybackSettings>>({})
  useEffect(() => {
    let cancelled = false
    const jobs: Array<Promise<[string, MediaPlaybackSettings | null]>> = []
    for (let si = 0; si < slides.length; si++) {
      const mediaNodes = mediaOnSlide(slides[si]!.nodes)
      for (const n of mediaNodes) {
        const key = `${si}:${n.sourceId}`
        jobs.push(
          window.slidesApi
            .getMediaPlayback(si, n.sourceId)
            .then((pb): [string, MediaPlaybackSettings | null] => [key, pb])
            .catch((): [string, MediaPlaybackSettings | null] => [key, null]),
        )
      }
    }
    if (jobs.length === 0) {
      setPlaybackByKey({})
      return
    }
    void Promise.all(jobs).then((entries) => {
      if (cancelled) return
      const map: Record<string, MediaPlaybackSettings> = {}
      for (const [k, pb] of entries) {
        if (pb) map[k] = pb
      }
      setPlaybackByKey(map)
    })
    return () => {
      cancelled = true
    }
  }, [slides])

  const playbackBySlide = useMemo(() => playbackMapBySlide(playbackByKey), [playbackByKey])

  const selectedMediaNode =
    selectedNode?.type === 'picture' && (selectedNode as PictureRenderNode).media
      ? (selectedNode as PictureRenderNode)
      : null
  const selectedMediaKind = selectedMediaNode?.media ?? null
  const selectedMediaPlayback: MediaPlaybackConfig | null = selectedMediaNode
    ? (playbackByKey[`${current}:${selectedMediaNode.sourceId}`] ?? DEFAULT_MEDIA_PLAYBACK_CONFIG)
    : null

  const onMediaPlaybackChange = useCallback(
    (patch: Partial<MediaPlaybackConfig>) => {
      if (!selectedMediaNode || readOnly) return
      const targetId = selectedMediaNode.sourceId
      void window.slidesApi
        .setMediaPlayback({ slideIndex: current, sourceId: targetId, patch })
        .then((res) => {
          if (!res) return
          applySlide(current, res.slide)
          setPlaybackByKey((prev) => ({ ...prev, [`${current}:${targetId}`]: res.playback }))
        })
    },
    [selectedMediaNode, readOnly, current, applySlide],
  )

  const onToggleMediaPreview = useCallback(() => {
    if (!selectedMediaNode) return
    if (mediaPlay?.sourceId === selectedMediaNode.sourceId) {
      setMediaPlay(null)
    } else {
      void startMediaPlayback(selectedMediaNode.sourceId)
    }
  }, [selectedMediaNode, mediaPlay, startMediaPlayback])

  // Office-style floating formatting MiniToolbar (shown above text selection or right-click on text/shape)
  const [miniToolbarAnchor, setMiniToolbarAnchor] = useState<MiniToolbarAnchorRect | null>(null)
  const [miniColorMenu, setMiniColorMenu] = useState<'text' | 'fill' | 'outline' | null>(null)
  const dismissedMiniSelectionRef = useRef<SelectionSnapshot | null>(null)
  const dismissMiniToolbar = useCallback(() => {
    setMiniToolbarAnchor(null)
    setMiniColorMenu(null)
  }, [])
  const handleMiniToolbarDismiss = useCallback(() => {
    dismissedMiniSelectionRef.current = captureSelectionSnapshot(window.getSelection())
    dismissMiniToolbar()
  }, [dismissMiniToolbar])

  useEffect(() => {
    dismissedMiniSelectionRef.current = null
    dismissMiniToolbar()
  }, [current, dismissMiniToolbar])

  // Show MiniToolbar above right-click on text or shape
  useEffect(() => {
    if (ctxMenu && (ctxMenu.kind === 'text' || ctxMenu.kind === 'element')) {
      dismissedMiniSelectionRef.current = null
      setMiniColorMenu(null)
      setMiniToolbarAnchor({
        left: ctxMenu.x - 20,
        top: ctxMenu.y - 6,
        right: ctxMenu.x + 20,
        bottom: ctxMenu.y + 6,
        width: 40,
        height: 12,
      })
    } else if (!editing) {
      dismissedMiniSelectionRef.current = null
      setMiniToolbarAnchor(null)
      setMiniColorMenu(null)
    }
  }, [ctxMenu, editing])

  // Show MiniToolbar above non-collapsed text selections inside the inline text editor
  useEffect(() => {
    if (!editing || readOnly) return
    const updateSelectionAnchor = () => {
      const sel = window.getSelection()
      if (!sel || sel.isCollapsed || sel.rangeCount === 0) {
        dismissedMiniSelectionRef.current = null
        if (!ctxMenu) dismissMiniToolbar()
        return
      }
      const range = sel.getRangeAt(0)
      const ancestor =
        range.commonAncestorContainer instanceof HTMLElement
          ? range.commonAncestorContainer
          : range.commonAncestorContainer.parentElement
      if (!ancestor?.closest('.slide-text-editor')) return
      const snap = captureSelectionSnapshot(sel)
      if (isSameSelectionSnapshot(snap, dismissedMiniSelectionRef.current)) return
      const rect = range.getBoundingClientRect()
      if (rect.width <= 0 && rect.height <= 0) return
      dismissedMiniSelectionRef.current = null
      setMiniColorMenu(null)
      setMiniToolbarAnchor({
        left: rect.left,
        top: rect.top,
        right: rect.right,
        bottom: rect.bottom,
        width: rect.width,
        height: rect.height,
      })
    }
    const onKeyUp = (e: KeyboardEvent) => {
      if (shouldIgnoreMiniToolbarKeyup(e.key)) return
      updateSelectionAnchor()
    }
    document.addEventListener('mouseup', updateSelectionAnchor)
    document.addEventListener('keyup', onKeyUp)
    return () => {
      document.removeEventListener('mouseup', updateSelectionAnchor)
      document.removeEventListener('keyup', onKeyUp)
    }
  }, [editing, readOnly, ctxMenu, dismissMiniToolbar])

  const MINI_SWATCHES = [
    '#000000',
    '#595959',
    '#FFFFFF',
    '#C43E1C',
    '#E97132',
    '#FFC000',
    '#4EA72E',
    '#0F9ED5',
    '#0A50A1',
    '#7030A0',
  ]

  const miniToolbarRows: ReadonlyArray<readonly MiniToolbarAction[]> = (() => {
    const canText = (!!editing || selectedIds.length > 0) && !readOnly
    const canShape = selectedIds.length > 0 && !readOnly
    const firstShapeId = selectedIds[0]
    const renderColorPopover = (
      kind: 'text' | 'fill' | 'outline',
      onPick: (hex: string | null) => void,
    ) => (
      <div
        className="mini-color-pop"
        onMouseDown={(e) => {
          e.preventDefault()
          e.stopPropagation()
        }}
      >
        {kind !== 'text' && (
          <button
            type="button"
            className="mini-color-none"
            onClick={() => {
              onPick(null)
              setMiniColorMenu(null)
            }}
          >
            {kind === 'fill' ? t('paneFormatNoFill') : t('ribbonNone')}
          </button>
        )}
        <div className="mini-color-grid">
          {MINI_SWATCHES.map((hex) => (
            <button
              key={hex}
              type="button"
              className="mini-color-swatch"
              style={{ background: hex }}
              aria-label={hex}
              onClick={() => {
                onPick(hex)
                setMiniColorMenu(null)
              }}
            />
          ))}
        </div>
      </div>
    )
    const row1: MiniToolbarAction[] = [
      {
        id: 'mini-grow',
        label: t('ribbonGrowFont'),
        icon: <IconGrowFont size={14} />,
        disabled: !canText,
        onClick: () => onFormat('fontSizeUp'),
      },
      {
        id: 'mini-shrink',
        label: t('ribbonShrinkFont'),
        icon: <IconShrinkFont size={14} />,
        disabled: !canText,
        onClick: () => onFormat('fontSizeDown'),
      },
      { kind: 'separator', id: 'mini-sep-1' },
      {
        id: 'mini-bold',
        label: 'Bold',
        text: 'B',
        disabled: !canText,
        onClick: () => (editing ? onFormat('bold') : onTextToggle('bold')),
      },
      {
        id: 'mini-italic',
        label: 'Italic',
        text: 'I',
        disabled: !canText,
        onClick: () => (editing ? onFormat('italic') : onTextToggle('italic')),
      },
      {
        id: 'mini-underline',
        label: 'Underline',
        text: 'U',
        disabled: !canText,
        onClick: () => (editing ? onFormat('underline') : onTextToggle('underline')),
      },
      {
        kind: 'color',
        id: 'mini-font-color',
        label: t('ribbonFontColor'),
        text: 'A',
        swatchColor: '#C43E1C',
        disabled: !canText,
        expanded: miniColorMenu === 'text',
        onClick: () => setMiniColorMenu((m) => (m === 'text' ? null : 'text')),
        renderPopover: () =>
          renderColorPopover('text', (hex) => {
            if (!hex) return
            if (editing) onTextColor(hex)
            else onElementTextColor(hex)
          }),
      },
      { kind: 'separator', id: 'mini-sep-2' },
      {
        id: 'mini-bullets',
        label: t('ribbonBullets'),
        icon: <IconBullets size={14} />,
        active: !!curBulletChar,
        disabled: !canText,
        onClick: () => onParagraphFormat({ bullet: curBulletChar ? 'none' : 'char' }),
      },
      {
        id: 'mini-align-left',
        label: t('ribbonAlignLeft'),
        icon: <IconAlignLeft size={14} />,
        active: curAlign === 'left',
        disabled: !canText,
        onClick: () => onAlign('left'),
      },
      {
        id: 'mini-align-center',
        label: t('ribbonAlignCenter'),
        icon: <IconAlignCenter size={14} />,
        active: curAlign === 'center',
        disabled: !canText,
        onClick: () => onAlign('center'),
      },
      {
        id: 'mini-align-right',
        label: t('ribbonAlignRight'),
        icon: <IconAlignRight size={14} />,
        active: curAlign === 'right',
        disabled: !canText,
        onClick: () => onAlign('right'),
      },
    ]
    const row2: MiniToolbarAction[] = [
      {
        kind: 'color',
        id: 'mini-shape-fill',
        label: t('ribbonShapeFill'),
        icon: <IconFillColor size={14} />,
        swatchColor: '#4472C4',
        disabled: !canShape || !firstShapeId,
        expanded: miniColorMenu === 'fill',
        onClick: () => setMiniColorMenu((m) => (m === 'fill' ? null : 'fill')),
        renderPopover: () =>
          renderColorPopover('fill', (hex) => {
            if (!firstShapeId) return
            void onFill(firstShapeId, hex ?? 'none')
          }),
      },
      {
        kind: 'color',
        id: 'mini-shape-outline',
        label: t('ribbonShapeOutline'),
        icon: <IconPageBorders size={14} />,
        swatchColor: '#0A50A1',
        disabled: !canShape || !firstShapeId,
        expanded: miniColorMenu === 'outline',
        onClick: () => setMiniColorMenu((m) => (m === 'outline' ? null : 'outline')),
        renderPopover: () =>
          renderColorPopover('outline', (hex) => {
            if (!firstShapeId) return
            void onStroke(firstShapeId, hex ? { color: hex, widthPt: 1.5 } : null)
          }),
      },
      { kind: 'separator', id: 'mini-sep-3' },
      {
        id: 'mini-format-painter',
        label: t('ribbonBrushTipDefault'),
        icon: <IconFormatPainter size={14} />,
        active: brushMode !== null,
        disabled: !canShape && brushMode === null,
        onClick: onFormatBrushClick,
      },
    ]
    return [row1, row2]
  })()

  // Office-style F6 / Shift+F6 landmark pane cycling across Ribbon, Filmstrip, Canvas, Notes, Right Dock, Status Bar
  const paneZones = useMemo<PaneCycleZone[]>(
    () => [
      { id: 'ribbon', selector: '.ribbon' },
      { id: 'thumbs', selector: '.slide-list, .outline-pane, .sorter-view' },
      {
        id: 'canvas',
        ref: stageWrapRef,
        focus: (el) => {
          if (el.tabIndex < 0) el.tabIndex = -1
          el.focus()
        },
      },
      { id: 'notes', selector: '.notes-pane' },
      {
        id: 'right-dock',
        selector:
          '.format-pane, .anim-pane, .comments-pane, .selection-pane, .ai-panel, .reuse-pane',
      },
      { id: 'statusbar', selector: '.status-bar' },
    ],
    [],
  )
  usePaneCycle({
    zones: paneZones,
    enabled: !slideShow && !presenter && !masterItems && !overlayOpen,
  })

  const _fileName = slide ? path?.split('/').pop() || t('appUntitledPresentation') : undefined

  // mifolio CLI (`open --slide/--el`, `selection`): the shell evaluates this hook
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__mifolioControl = (req: ControlRequest) =>
      handleSlidesControl(req, {
        slides,
        path,
        current,
        selectedIds,
        setCurrent,
        setSelectedIds,
        clearEditing: () => setEditing(null),
      })
  })

  // reading position kept across tab sleep (shell/src/main/tab-view-state.ts)
  useEffect(() => {
    publishViewState<{ index: number; zoom: number | null }>({
      capture: () => {
        if (!slides.length) return null
        const fit = lastFitRef.current
        // null = fitted to the window, which the reopened deck does by itself
        return { index: current, zoom: fit !== null && Math.abs(zoom - fit) < 0.001 ? null : zoom }
      },
      apply: (state) => {
        // the fit that follows opening would undo a zoom set before it
        if (!slides.length || needsFitRef.current) return null
        const index = Math.min(state.index, slides.length - 1)
        if (index !== current) {
          setCurrent(index)
          setSelectedSlides([index])
        }
        if (state.zoom !== null) setZoom(state.zoom)
        return `${current}:${zoom}`
      },
    })
  })

  // App-owned stage FLIP target for workspace sidebar native transitions.
  // Freezes Konva fit-keeper re-renders during the glide so the slide stays
  // crisp and monotonic, then refits once on settle if viewport bounds changed.
  useEffect(() => {
    return registerSidebarMotionTarget({
      getElements: () => {
        const el = stageWrapRef.current?.querySelector<HTMLElement>('.stage-zoom-box')
        return el ? [el] : []
      },
      onTransitionActive: (active) => {
        sidebarTransitionFrozenRef.current = active
        if (!active && sidebarFitDirtyRef.current) {
          sidebarFitDirtyRef.current = false
          runSidebarFitRef.current()
        }
      },
    })
  }, [])

  const applySlideSize = (cx: number, cy: number, scaleMode?: SlideSizeScaleMode) =>
    void window.slidesApi
      .setSlideSize({ cx, cy, ...(scaleMode ? { scaleMode } : {}) })
      .then((all) => {
        if (all) {
          setSlides(all)
          // Every slide re-materializes with fresh element ids
          setSelectedIds([])
          setEditing(null)
          setDirty(true)
        }
      })

  const pasteFloaterPresence = usePresenceValue(pasteFloater)
  const guideBubblePresence = usePresenceValue(guideBubble)
  const smartArtPresence = usePresenceValue(
    smartArtPaneOpen && smartArtNode && !slideShow && !presenter && !masterItems
      ? smartArtNode
      : null,
  )
  const findPresence = usePresence(findOpen)
  const spellingPresence = usePresence(spellingOpen)
  const ctxPresence = usePresenceValue(ctxMenu)
  const shapeGalleryPresence = usePresenceValue(shapeGalleryAt)

  const leftPaneOpen = viewMode === 'outline' || showThumbs
  const leftPaneWidth = viewMode === 'outline' ? 280 : thumbsW

  type RightPaneKind = 'reuse' | 'thesaurus' | 'bg' | 'format' | 'anim' | 'comments' | 'selection'
  const activeRightPaneKind: RightPaneKind | null = reuseSource
    ? 'reuse'
    : thesaurus
      ? 'thesaurus'
      : showBgFormat
        ? 'bg'
        : showFormat
          ? 'format'
          : showAnimPane
            ? 'anim'
            : showComments
              ? 'comments'
              : showSelPane
                ? 'selection'
                : null
  const activeRightPaneWidth =
    activeRightPaneKind === 'format' || activeRightPaneKind === 'bg' ? 260 : 300
  const rightPanePresence = usePresence(activeRightPaneKind !== null, 200)
  const lastRightPaneRef = useRef<{
    kind: RightPaneKind
    width: number
    node: React.ReactNode
  } | null>(null)
  const activeRightPaneNode: React.ReactNode = reuseSource ? (
    <ReuseSlidesPane
      key={reuseSource.path}
      path={reuseSource.path}
      slides={reuseSource.slides}
      onInsert={async (indexes, keepSource) => {
        await flushActiveEdit(ctxRef.current)
        await editCommitted(ctxRef.current)
        await reuseSlides.insertReusedSlides(ctxRef.current, indexes, keepSource)
      }}
      onClose={closeReusePane}
    />
  ) : thesaurus ? (
    thesaurusPane
  ) : showBgFormat ? (
    <FormatBackgroundPane
      key={current}
      slide={slide}
      onApply={(op, all) => void onBackground(op, all)}
      onCollapse={() => setShowBgFormat(false)}
    />
  ) : showFormat ? (
    <FormatPane
      node={selectedNode ?? effectsStandIn}
      effectsOnly={!selectedNode && !!effectsStandIn}
      effectsNode={effectsStandIn}
      viewScale={slide?.scale}
      slideSizePx={slide ? { w: slide.widthPx, h: slide.heightPx } : undefined}
      onTransform={onTransform}
      onAspectLock={(id, locked) => void setAspectLocked(id, locked)}
      sectionRequest={formatSection}
      onSectionRequestDone={() => setFormatSection(null)}
      accents={accentColors(themeScheme)}
      onTextEffects={afterActiveEdit(getActionCtx, (id, effects) =>
        // read after the open text edit has been committed
        effectsActions.applyTextEffects(
          ctxRef.current,
          effects,
          effectsActions.textEffectTargets({
            selectedIds: [id],
            findNodeCtx: ctxRef.current.findNodeCtx,
          }),
        ),
      )}
      onTextFillOutline={(id, patch) => {
        const groupId = groupIdOf(id)
        void window.slidesApi
          .setElementFont({
            slideIndex: current,
            sourceIds: groupId ? [] : [id],
            ...(groupId ? { members: [{ sourceId: id, groupId }] } : {}),
            ...patch,
          })
          .then((r) => r && applySlide(current, r))
      }}
      onFill={(id, fill) => void onFill(id, fill)}
      onImageFill={(id) =>
        void window.slidesApi
          .editImageFill({
            slideIndex: current,
            targets: [{ sourceId: id }],
            mode: 'stretch',
          })
          .then((r) => r && applySlide(current, r))
      }
      onTextAnchor={(id, anchor) => {
        const groupId = groupIdOf(id)
        void window.slidesApi
          .setTextAnchor({
            slideIndex: current,
            sourceId: id,
            ...(groupId ? { sourceIds: [], members: [{ sourceId: id, groupId }] } : {}),
            anchor,
          })
          .then((r) => r && applySlide(current, r))
      }}
      onTextBodyProps={(id, props) =>
        void window.slidesApi
          .setTextBodyProps({ slideIndex: current, sourceId: id, props })
          .then((r) => r && applySlide(current, r))
      }
      onEffects={(id, effects) =>
        void sendEffects(
          current,
          selectionTargets(
            { selectedIds: selectedIds.length > 1 ? selectedIds : [id], findNodeCtx },
            takesEffects,
          ),
          effects,
        )
      }
      onStroke={(id, stroke) => void onStroke(id, stroke)}
      onCollapse={() => setShowFormat(false)}
      onPictureCrop={startCrop}
      pictureAdjust={{
        onOpacity: (opacity) => void setPictureOpacity(opacity),
        onEffects: pictureEffectHost.onPick,
      }}
      onPictureCutout={startCutout}
      pictureCanCutout={contextPictureCanCutout}
      chartData={selectedChartData}
      chartPick={chartPick}
      onChartPointColor={(si, pi, color) =>
        void (chartPick
          ? recolorChartPick(chartPick, color)
          : onEditChart({ pointColors: { [si]: { [pi]: color } } }))
      }
      onChartSeriesShape={(si, shape) =>
        void onEditChart({ seriesShapes: { [si]: shape } }).then((sourceId) => {
          if (sourceId && chartPick) setChartPick({ ...chartPick, sourceId })
        })
      }
    />
  ) : showAnimPane ? (
    <AnimationPane
      // each slide of each file starts with its effects closed
      key={`${openedDeck}/${current}`}
      slideIndex={current}
      items={animations}
      selected={selAnims}
      onSelect={selectAnimRows}
      onMove={moveAnimation}
      onDelete={deleteAnimation}
      onReorder={(from, to) => void reorderAnimation(from, to)}
      onTimingChange={(idx, patch) => void changeAnimationTiming(idx, patch)}
      onEffectOptions={(idx, patch) => void saveAnimationEffectOptions(idx, patch)}
      onPreview={() => setAnimPreview((n) => n + 1)}
      onCollapse={() => setShowAnimPane(false)}
    />
  ) : showComments ? (
    <CommentsPane
      slideIndex={current}
      comments={comments}
      focusNonce={commentsFocusNonce}
      onAdd={(text) => void addComment(text)}
      onDelete={(c) => void deleteComment(c)}
      onCollapse={() => setShowComments(false)}
    />
  ) : showSelPane ? (
    <SelectionPane
      rows={objectRows}
      selectedIds={selectedIds}
      enteredGroupId={enteredGroupId}
      onSelectMember={(groupId, memberId) => {
        const top = slide?.nodes.find((n) => n.sourceId === groupId)
        // a member inside a hidden group has nothing on the slide to select
        if (top?.type !== 'group' || !findMember(top, memberId)) return
        setEditing(null)
        setEditingCell(null)
        setEnteredGroupId(groupId)
        setSelectedIds([memberId])
      }}
      onSetLocked={(sourceIds, locked) => void setObjectsLocked(sourceIds, locked)}
      onMove={(sourceId, toIndex) => void moveObject(sourceId, toIndex)}
      onEditMember={(groupId, nvId, edit) => void editGroupMember(groupId, nvId, edit)}
      onSelect={(ids) => {
        setEditing(null)
        setEditingCell(null)
        setEnteredGroupId(null)
        setSelectedIds(ids)
      }}
      onSetHidden={(sourceIds, hidden) => void setObjectsHidden(sourceIds, hidden)}
      onRename={(sourceId, name) => void renameObject(sourceId, name)}
      onReorder={(dir) =>
        runRibbonCommand(
          dir === 'forward' ? 'bring-forward' : 'send-backward',
          ctxRef.current,
          commandHostRef.current,
        )
      }
      onCollapse={() => setShowSelPane(false)}
    />
  ) : null
  if (activeRightPaneKind) {
    lastRightPaneRef.current = {
      kind: activeRightPaneKind,
      width: activeRightPaneWidth,
      node: activeRightPaneNode,
    }
  }
  const shownRightPane = activeRightPaneKind
    ? { kind: activeRightPaneKind, width: activeRightPaneWidth, node: activeRightPaneNode }
    : rightPanePresence.present
      ? lastRightPaneRef.current
      : null

  const sorterThesaurusOpen = Boolean(thesaurus && (viewMode === 'sorter' || viewMode === 'notes'))
  const sorterThesaurusPresence = usePresence(sorterThesaurusOpen, 200)
  const lastSorterThesaurusRef = useRef<React.ReactNode>(null)
  if (sorterThesaurusOpen) lastSorterThesaurusRef.current = thesaurusPane

  const ui = (
    <div className="app">
      <ExternalReloadToast reloadedAt={externalReloadedAt} lang={lang} />
      <ToastHost />
      <Ribbon
        readOnlyRecommended={readOnlyRecommended}
        deckEncrypted={encryptionState.encrypted}
        onOpenPasswordDialog={() => setChangePasswordOpen(true)}
        locked={readOnly}
        hasDoc={!!slide}
        deckEmpty={deckEmpty}
        canUndo={histState.canUndo}
        canRedo={histState.canRedo}
        undoStack={undoHistoryLabels}
        redoStack={redoHistoryLabels}
        onUndoSteps={(steps) => void undoSteps(steps)}
        onRedoSteps={(steps) => void redoSteps(steps)}
        mediaKind={selectedMediaKind}
        mediaPlayback={selectedMediaPlayback}
        mediaPreviewPlaying={
          !!selectedMediaNode && mediaPlay?.sourceId === selectedMediaNode.sourceId
        }
        onToggleMediaPreview={onToggleMediaPreview}
        onMediaPlaybackChange={onMediaPlaybackChange}
        dirty={dirty}
        editing={!!editing || !!editingCell}
        autoSave={autoSave}
        onAutoSaveChange={setAutoSave}
        onOpen={() => void openDialog()}
        onSave={() => void save()}
        onUndo={() => void undo()}
        onRedo={() => void redo()}
        onSaveAs={() => void saveAs()}
        onExportPdf={exportPdf}
        onPrint={() => setPrintDlgOpen(true)}
        onExportImages={() => void exportImages('png')}
        onExportImagesJpg={() => void exportImages('jpg')}
        onExportVideo={() => setVideoDlgOpen(true)}
        onFormat={onFormat}
        zoom={zoom}
        onZoom={previewZoom}
        showThumbs={showThumbs}
        onToggleThumbs={() => setShowThumbs((v) => !v)}
        onPickShape={pickShape}
        onInsertImage={() => void insertImage()}
        onFormatBackground={openBgFormat}
        onApplyTheme={(preset) => void applyThemePreset(preset)}
        themeScheme={themeScheme}
        onApplyVariant={(scheme) => void applyThemeVariant(scheme)}
        onOpenThemeColors={() => setThemeColorsOpen(true)}
        onOpenThemeFonts={() => void openThemeFonts()}
        onAddSlide={() => void addSlide()}
        onAddSection={() => void addSectionAt(current)}
        onAddSlideWithLayout={(lp) => void addSlideWithLayout(lp)}
        layouts={layoutsResult?.layouts ?? null}
        layoutSize={layoutsResult?.size ?? null}
        formatOpen={showFormat}
        onToggleFormat={() =>
          setShowFormat((v) => {
            if (!v) {
              setShowAnimPane(false)
              setShowBgFormat(false)
            }
            return !v
          })
        }
        hasSelection={selectedIds.length > 0}
        hasTextSelection={hasTextSelection}
        canPaste={hasClipboard}
        onCopy={() => void copySelected()}
        onCut={() => void cutSelected()}
        onPaste={() => void pasteClipboard()}
        hasBrushFormat={brushFormat !== null}
        brushMode={brushMode}
        onFormatBrushClick={onFormatBrushClick}
        onFormatBrushDoubleClick={onFormatBrushDoubleClick}
        onTextColor={onTextColor}
        onAlign={onAlign}
        onStrike={onStrike}
        onTextToggle={onTextToggle}
        onElementTextColor={onElementTextColor}
        onFindReplace={() => setFindOpen(true)}
        animSequence={animationActions.shownAnimSequence({ animations, timingIdx, animSequence })}
        onAnimSequence={(mode) => animationActions.setAnimSequence(ctxRef.current, mode)}
        animHasText={
          animationActions.paraCountOf(
            ctxRef.current,
            animations[timingIdx]?.sourceId ?? animSubjectId ?? '',
          ) > 0
        }
        autoPreview={autoPreview}
        onToggleAutoPreview={() =>
          setAutoPreview((on) => {
            localStorage.setItem(AUTO_PREVIEW_KEY, on ? '0' : '1')
            return !on
          })
        }
        onSetLayout={(layoutPath) =>
          void slideActions.setSlideLayoutAt(ctxRef.current, current, layoutPath)
        }
        onSlideSize={applySlideSize}
        getSlideSize={() => window.slidesApi.getSlideSize()}
        onCustomSlideSize={() =>
          void window.slidesApi.getSlideSize().then((size) => {
            if (size) setSlideSizeDialog(size)
          })
        }
        onParagraphFormat={onParagraphFormat}
        onDirection={onDirection}
        curBulletChar={curBulletChar}
        curAlign={curAlign}
        curRtl={curRtl}
        curFontFamily={fontStatus?.family ?? null}
        curFontSizePt={fontStatus?.sizePt ?? null}
        curFontSizeMixed={fontStatus?.sizeMixed ?? false}
        onFontFamily={onFontFamily}
        onFontSize={onFontSize}
        onInsertTable={(rows, cols) => void insertTable(rows, cols)}
        transition={transition}
        onTransition={(kind, all) => {
          void applyTransition(kind, all).then(() => {
            if (!all) void previewTransitionOnCanvas()
          })
        }}
        transitionInfo={transInfo}
        onTransitionSound={(choice) => void setTransitionSound(choice)}
        onTransitionOptions={(patch) =>
          void setTransitionOptions(patch).then(() => {
            if (patch.variant || patch.durationMs != null) void previewTransitionOnCanvas()
          })
        }
        onTransitionApplyAll={() => void applyTransitionToAll()}
        selectedAnimEffect={selectedAnimEffect}
        animRowsSelected={animationActions.selectedAnimRows({ animations, selAnims }).length > 0}
        selectionIsMedia={
          selectedNode?.type === 'picture' &&
          !!(selectedNode as PictureRenderNode).media &&
          selectedNode.sourceId === animSubjectId
        }
        selectionAnimText={selectionAnimText}
        timingAnim={timingIdx >= 0 ? animations[timingIdx]! : null}
        timingMixed={timingMixed}
        onApplyAnimation={applyAnimation}
        onAddAnimation={addAnimation}
        onApplyMotionPath={applyMotionPath}
        onAnimMotionPath={setAnimMotionPath}
        onAnimReversePath={reverseAnimMotionPath}
        onAnimPathLocked={setAnimPathLocked}
        onDrawMotionPath={canDrawPath ? startPathDraw : undefined}
        pathDrawing={pathDraw?.kind ?? null}
        animPathEditing={!!canvasMotionPath?.editing}
        onAnimEditPath={() => setPathEdit((on) => (on === timingIdx ? null : timingIdx))}
        onActiveTab={onRibbonTab}
        onAnimTiming={patchAnimTiming}
        animPaneOpen={showAnimPane}
        onToggleAnimPane={toggleAnimPane}
        onAnimTrigger={(id) => animationActions.setAnimTrigger(ctxRef.current, id)}
        onListObjects={listTriggerObjects}
        animCount={animations.length}
        animPainterOn={animPainter !== null}
        canPaintAnimation={canPaintAnimation(ctxRef.current)}
        onAnimPreview={() => setAnimPreview((n) => n + 1)}
        onSlideShow={startSlideShow}
        onPresenterView={startPresenterView}
        onCustomShow={() => setCustomShowDlgOpen(true)}
        onRehearse={startRehearseShow}
        onRecord={startRecordShow}
        onClearNarration={clearNarration}
        currentHidden={!!slide?.hidden}
        onToggleHidden={() => void toggleHidden()}
        inkTool={inkTool}
        onInkTool={onInkTool}
        inkPresets={inkPresets}
        inkActiveId={inkActive.id}
        onInkPresets={onInkPresets}
        onInkActivate={setInkActiveId}
        inkCount={inkCount}
        inkTotal={inkTotal}
        inkEraser={inkEraser}
        inkHidden={inkHidden}
        viewMode={viewMode}
        onViewMode={onViewMode}
        onSlideMaster={() => void enterMasterView()}
        onPageMaster={(kind) => void enterMasterView(kind)}
        onZoomFit={zoomToFit}
        showRuler={showRuler}
        onToggleRuler={() => setShowRuler((v) => !v)}
        showGrid={showGrid}
        onToggleGrid={grid.toggleGrid}
        showGuides={showGuides}
        onToggleGuides={grid.toggleGuides}
        showNotes={showNotes}
        onToggleNotes={() => setShowNotes((v) => !v)}
        commentsOpen={showComments}
        onToggleComments={() => (showComments ? setShowComments(false) : openComments(false))}
        onNewComment={() => openComments(true)}
        commentCount={comments.length}
        onInsertIcon={(def, color) => void insertIcon(def, color)}
        onOpenIconsDialog={() => setIconsDialogOpen(true)}
        onInsertChart={(kind) => void insertChart(kind)}
        onInsertSmartArt={(def) => void insertSmartArt(def)}
        onInsertWordArt={(preset) => void insertWordArt(preset)}
        onInsertField={(type) => void insertField(type)}
        onOpenLink={() => void openLinkDialog()}
        onOpenZoom={setZoomDialog}
        hasSections={sections.length > 0}
        currentInSection={sectionOfSlide(sections, slides.length, current)?.id != null}
        slideCount={slides.length}
        currentSlide={current}
        onOpenHeaderFooter={() => void openHeaderFooter()}
        onOpenEquation={() => setEqDialogOpen(true)}
        onInsertEquation={insertBuiltInEquation}
        onEquationPress={noteEquationTarget}
        onInsertMedia={(kind) => void insertMediaFile(kind)}
        onInsertModel3d={() => void insertModel3dFile()}
        recording={recording}
        onToggleScreenRecord={() => void toggleScreenRecord()}
        contextElementType={contextElementType}
        smartArt={smartArtNode}
        smartArtPick={smartArtPick}
        smartArtPaneOpen={smartArtPaneOpen}
        chartPickActive={chartPickFills}
        onModel3dView={
          model3dNode
            ? (rot) =>
                void model3dActions.storeModel3dView(
                  ctxRef.current,
                  model3dNode.sourceId,
                  model3dNode.box,
                  rot,
                )
            : undefined
        }
        tabRequest={contextTabRequest}
        contextElementId={selectedNode?.sourceId}
        contextSlideIndex={current}
        contextChartStyle={contextChartStyle}
        chartColorSchemes={chartColorSchemes}
        contextPictureCanCutout={contextPictureCanCutout}
        contextPictureStroke={contextPictureStroke}
        onPictureStroke={afterActiveEdit(getActionCtx, (stroke) => {
          // applies to every selected shape/picture; a selected group passes it on to its
          // shape/picture members, through the groups inside it (PowerPoint semantics)
          const jobs: Promise<unknown>[] = []
          for (const id of selectedIds) {
            const n = findNodeCtx(id)?.node
            if (!n) continue
            // a diagram takes the pick on its own parts, for every step
            if (n.type === 'picture' || isShapeNode(n) || isDiagramNode(n)) {
              jobs.push(onStroke(id, stroke))
            } else if (n.type === 'group') {
              for (const c of leafMembers(n)) {
                if (c.type === 'picture' || isShapeNode(c))
                  jobs.push(
                    window.slidesApi
                      .editStroke({
                        slideIndex: current,
                        sourceId: c.sourceId,
                        stroke,
                        groupId: groupIdOf(id) ?? id,
                      })
                      .then((r) => r && applySlide(current, r)),
                  )
              }
            }
          }
          return Promise.all(jobs)
        })}
        onChangeShape={
          selectedNode?.type === 'shape' && !selectedNode.line
            ? (prst) => {
                void window.slidesApi
                  .changeShape({
                    slideIndex: current,
                    sourceId: selectedNode.sourceId,
                    prst,
                    groupId: groupIdOf(selectedNode.sourceId),
                  })
                  .then((r) => r && applySlide(current, r))
              }
            : undefined
        }
        onShapeStyle={afterActiveEdit(getActionCtx, (s) => {
          // fill + outline together, applied to every selected shape (sequentially: both
          // edits rewrite the same slide XML in the main process); a selected group passes
          // it on to its shape members, through the groups inside it (PowerPoint semantics)
          return (async () => {
            const applyTo = async (shape: ShapeRenderNode, groupId?: string) => {
              const st = shape.stroke
              const stroke = { color: s.stroke, widthPt: st?.widthPt ?? 1, dash: s.dash ?? 'solid' }
              if (groupId) {
                const r1 = await window.slidesApi.editFill({
                  slideIndex: current,
                  sourceId: shape.sourceId,
                  fill: s.fill,
                  groupId,
                })
                if (r1) applySlide(current, r1)
                const r2 = await window.slidesApi.editStroke({
                  slideIndex: current,
                  sourceId: shape.sourceId,
                  stroke,
                  groupId,
                })
                if (r2) applySlide(current, r2)
              } else {
                await onFill(shape.sourceId, s.fill)
                await onStroke(shape.sourceId, stroke)
              }
            }
            for (const id of selectedIds) {
              const n = findNodeCtx(id)?.node
              if (isShapeNode(n)) {
                await applyTo(n as ShapeRenderNode)
              } else if (isDiagramNode(n)) {
                await onFill(id, s.fill)
                await onStroke(id, { color: s.stroke, widthPt: 1, dash: s.dash ?? 'solid' })
              } else if (n?.type === 'group') {
                for (const c of leafMembers(n)) {
                  if (isShapeNode(c)) await applyTo(c as ShapeRenderNode, groupIdOf(id) ?? id)
                }
              }
            }
          })()
        })}
        onShapeFill={afterActiveEdit(getActionCtx, (fill) => {
          return (async () => {
            if (chartPick) {
              const hex = typeof fill === 'object' && 'scheme' in fill ? fill.hex : fill
              if (chartPickFills && typeof hex === 'string' && hex !== 'none')
                await recolorChartPick(chartPick, hex)
              return
            }
            for (const id of selectedIds) {
              const n = findNodeCtx(id)?.node
              if (isShapeNode(n) || isDiagramNode(n)) {
                await onFill(id, fill)
              } else if (n?.type === 'group') {
                for (const c of leafMembers(n)) {
                  if (!isShapeNode(c)) continue
                  const r = await window.slidesApi.editFill({
                    slideIndex: current,
                    sourceId: c.sourceId,
                    fill,
                    groupId: groupIdOf(id) ?? id,
                  })
                  if (r) applySlide(current, r)
                }
              }
            }
          })()
        })}
        onShapeFillImage={afterActiveEdit(getActionCtx, (mode, source) => {
          return (async () => {
            const targets: Array<{ sourceId: string; groupId?: string }> = []
            for (const id of selectedIds) {
              const n = findNodeCtx(id)?.node
              if (isShapeNode(n)) {
                targets.push({ sourceId: id })
              } else if (n?.type === 'group' && !isDiagramNode(n)) {
                // (a diagram's steps take a colour, not a picture: nothing is asked for it)
                for (const c of leafMembers(n)) {
                  if (isShapeNode(c))
                    targets.push({ sourceId: c.sourceId, groupId: groupIdOf(id) ?? id })
                }
              }
            }
            if (targets.length === 0) return
            const r = await window.slidesApi.editImageFill({
              slideIndex: current,
              targets,
              mode,
              ...(source ? { source } : {}),
            })
            if (r) applySlide(current, r)
          })()
        })}
        contextShapeFill={
          isShapeNode(selectedNode)
            ? (selectedNode as ShapeRenderNode).fill.kind === 'solid'
              ? toPickerHex(
                  (selectedNode as ShapeRenderNode & { fill: { color: string } }).fill.color,
                )
              : (selectedNode as ShapeRenderNode).fill.kind === 'none'
                ? 'none'
                : null
            : null
        }
        onPictureCropCommand={(cmd) =>
          void pictureFormatActions.runCropCommand(() => ctxRef.current, cmd)
        }
        onPictureTransparentColor={() => {
          if (!contextPicture?.single) return
          setTransparentPick(contextPicture.sourceId)
          setStatus(t('appStatusTransparentPick'))
        }}
        onPictureOptions={() => openFormat('size')}
        onPictureCompress={hasDoc ? () => setCompressOpen(true) : undefined}
        pictureFillSelected={compressTargets.length > pictureTargets.length}
        pictureEffectHost={pictureEffectHost}
        cropActive={cropTarget != null}
        onPictureCutout={startCutout}
        onPictureReplace={(from) =>
          void (from === 'file'
            ? replacePicture()
            : pictureFormatActions.replacePictureFromClipboard(ctxRef.current))
        }
        onPictureRotate={(delta) => void rotateSelected(delta)}
        contextPicture={contextPicture}
        onPictureFormat={(patch) => void formatPicture(patch)}
        onPictureResetSize={() => void resetPictureSize()}
        hasEffectTargets={effectTargets.length > 0}
        onPictureEffects={afterActiveEdit(getActionCtx, (effects) =>
          // read after the open text edit has been committed
          sendEffects(
            ctxRef.current.current,
            selectionTargets(ctxRef.current, takesEffects),
            effects,
          ),
        )}
        onPictureAltText={() => void openAltText()}
        contextObject={contextObject}
        onAspectLock={(id, locked) => void setAspectLocked(id, locked)}
        onEditPoints={
          selectedIds.length === 1 &&
          isShapeNode(selectedNode) &&
          canEditPoints(selectedNode ?? undefined)
            ? () => setEditPointsTarget({ sourceId: selectedNode!.sourceId, vertex: null })
            : undefined
        }
        onObjectAltText={() => void openAltText()}
        onObjectSize={(size) =>
          contextObject &&
          void onTransform(contextObject.sourceId, { ...contextObject.box, ...size })
        }
        onShapeEffects={afterActiveEdit(getActionCtx, (effects) =>
          // read after the open text edit has been committed
          sendEffects(
            ctxRef.current.current,
            selectionTargets(ctxRef.current, takesEffects),
            effects,
          ),
        )}
        onTextOutline={afterActiveEdit(getActionCtx, (outline) =>
          styleActions.onElementTextOutline(ctxRef.current, outline),
        )}
        onTextEffects={afterActiveEdit(getActionCtx, (effects) =>
          effectsActions.applyTextEffects(ctxRef.current, effects),
        )}
        onEffectOptions={(pane, text) => openFormat(text ? `text-${pane}` : pane)}
        onMergeShapes={
          mergeable
            ? afterActiveEdit(getActionCtx, (mode) =>
                effectsActions.mergeShapes(ctxRef.current, mode),
              )
            : undefined
        }
        onRerouteConnectors={
          reroutable ? () => void effectsActions.rerouteConnectors(ctxRef.current) : undefined
        }
        onPictureSize={(size) =>
          contextPicture &&
          void onTransform(contextPicture.sourceId, { ...contextPicture.box, ...size })
        }
        onPictureOpacity={(opacity) => void setPictureOpacity(opacity)}
        onEditTableStyle={(op) => void onEditTableStyle(op)}
        tableStyleFlags={tableStyleFlags}
        tableActiveCell={tableActiveCell}
        tableInfo={tableInfo}
        tableGridlines={tableGridlines}
        textBody={textBody}
        canConvertSmartArt={!!convertSource(ctxRef.current)}
        viewScale={slide?.scale ?? 1}
        onTableSize={(axis, px) => void tableActions.sizeTarget(ctxRef.current, axis, px)}
        onEditChart={(op) => void onEditChart(op)}
        onOpenChartDataDialog={() => void openChartDataDialog()}
        onArrange={(op) => void alignSelected(op)}
        onCommand={(id, payload) =>
          runRibbonCommand(id, ctxRef.current, commandHostRef.current, payload)
        }
        onFlip={(axis) => void flipSelected(axis)}
        arrange={arrangeState}
      />
      {readOnly && (
        <div className="read-only-bar" role="status">
          <span>{t('appReadOnlyBanner')}</span>
          <button
            name="edit-anyway"
            onClick={() => {
              setReadOnly(false)
              void window.slidesApi.setReadOnly(false)
            }}
          >
            {t('appReadOnlyEditAnyway')}
          </button>
        </div>
      )}

      <div className="app-main">
        <div className="app-content">
          {missingFonts.length > 0 && (
            <div className="font-missing-banner">
              <span className="fmb-text">
                {t('fontMissingBanner')}
                <span className="fmb-fonts">{missingFonts.join(', ')}</span>
              </span>
              <button
                className="fmb-download"
                disabled={fontBannerBusy}
                onClick={() => void downloadMissingFonts()}
              >
                {fontBannerBusy ? t('ribbonFontDownloading') : t('fontMissingDownloadAll')}
              </button>
              <button
                className="fmb-dismiss"
                onClick={() => {
                  missingFontsDismissed.current = true
                  setMissingFonts([])
                }}
              >
                {t('fontMissingDismiss')}
              </button>
            </div>
          )}
          <div className="workspace">
            {!slide ? (
              <div className="start-screen start-booting">{t('appStartOpening')}</div>
            ) : viewMode === 'reading' ? (
              <div className="reading-view reading-view-live">
                <SlideShowView
                  slides={shownSlides}
                  images={images}
                  startAt={current}
                  customShows={customShows}
                  playbackBySlide={playbackBySlide}
                  setup={{
                    loop: showSetup?.loop ?? false,
                    showNarration: showSetup?.showNarration ?? true,
                    showAnimation: showSetup?.showAnimation ?? true,
                    useTimings: showSetup?.useTimings ?? false,
                    range: null,
                    customShow: null,
                    type: 'window',
                  }}
                  onExit={(lastIndex) => {
                    setCurrent(Math.max(0, Math.min(lastIndex, slides.length - 1)))
                    onViewMode('normal')
                  }}
                />
                <button type="button" className="reading-exit" onClick={() => onViewMode('normal')}>
                  {t('appReadingExit')}
                </button>
              </div>
            ) : viewMode === 'notes' ? (
              <NotesPageView
                slide={slide}
                frames={notesFrames}
                texts={notesTexts?.index === current ? notesTexts.texts : []}
                images={images}
                notes={notesFor === current ? notesText : null}
                notesMaths={notesMaths}
                onNotesChange={onNotesChange}
                onNotesBlur={() => void flushNotes()}
                overlayOpen={overlayOpen}
                onStep={(delta) =>
                  setCurrent((c) => Math.max(0, Math.min(c + delta, slides.length - 1)))
                }
              />
            ) : viewMode === 'sorter' ? (
              <div
                className="sorter-view"
                role="listbox"
                tabIndex={0}
                ref={sorterViewRef}
                onContextMenu={(e) => onGapContextMenu(e, true)}
              >
                {slides.map((s, i) => (
                  <div
                    key={i}
                    data-index={i}
                    role="option"
                    aria-selected={selectedSlides.includes(i)}
                    className={`sorter-item ${i === current ? 'active' : selectedSlides.includes(i) ? 'selected' : ''} ${s.hidden ? 'thumb-hidden' : ''}${thumbDragCls(i)}`}
                    data-tip={s.hidden ? t('appSorterHiddenTitle') : t('appSorterItemTitle')}
                    {...thumbDragProps(i, true)}
                    onClick={(e) => selectThumb(i, e)}
                    onDoubleClick={() => {
                      selectThumb(i)
                      onViewMode('normal')
                    }}
                    onContextMenu={(e) => openThumbMenu(i, e)}
                  >
                    {visibleSorterItems.has(i) ? (
                      <SlideThumb slide={shownSlides[i] ?? s} images={images} width={208} />
                    ) : (
                      <div className="thumb-placeholder" style={thumbBox(s, 208)} />
                    )}
                    <span className="sorter-num">{i + 1}</span>
                    {pasteFloaterPresence.present && pasteFloaterPresence.value?.index === i && (
                      <PasteOptionsFloater
                        mode={pasteFloaterPresence.value.mode}
                        dataState={pasteFloaterPresence.dataState}
                        onSelect={repasteSlideAs}
                        onDismiss={() => setPasteFloater(null)}
                      />
                    )}
                  </div>
                ))}
              </div>
            ) : (
              <>
                <div
                  className="slides-left-drawer ui-motion-drawer ui-motion-drawer--left"
                  data-open={leftPaneOpen ? 'true' : 'false'}
                  data-resizing={resizingThumbs ? 'true' : undefined}
                  aria-hidden={!leftPaneOpen || undefined}
                  inert={!leftPaneOpen ? true : undefined}
                  style={{ '--ui-drawer-width': `${leftPaneWidth}px` } as React.CSSProperties}
                >
                  <div className="ui-motion-drawer-inner slides-left-drawer-inner">
                    {viewMode === 'outline' ? (
                      <div key="outline" className="slides-pane-fade slides-pane-fill">
                        <EditableOutlineView
                          slides={slides}
                          current={current}
                          readOnly={readOnly}
                          noTextLabel={t('appOutlineNoText')}
                          onSelectSlide={(si) => selectThumb(si)}
                          onCommitText={async (slideIndex, sourceId, paragraphs, groupId) => {
                            const updated = await window.slidesApi.editText({
                              slideIndex,
                              sourceId,
                              paragraphs,
                              ...(groupId ? { groupId } : {}),
                            })
                            if (updated) applySlide(slideIndex, updated)
                          }}
                          onAddSlideAfter={async (slideIndex) => {
                            const res = await window.slidesApi.addBlankSlide({
                              sourceIndex: slideIndex,
                              fitWidthPx: FIT_WIDTH,
                            })
                            if (res) {
                              setSlides((cur) => mergeSlideUpdate(cur, res))
                              setCurrent(res.index)
                              setSelectedSlides([res.index])
                              setDirty(true)
                            }
                          }}
                          onMoveSlide={async (fromIndex, toIndex) => {
                            const res = await window.slidesApi.moveSlide({ fromIndex, toIndex })
                            if (res) {
                              setSlides((cur) => mergeSlideUpdate(cur, res))
                              setSections(res.sections)
                              setCurrent(toIndex)
                              setSelectedSlides([toIndex])
                              setDirty(true)
                            }
                          }}
                        />
                      </div>
                    ) : (
                      <div key="thumbs" className="slides-pane-fade slides-pane-fill">
                        <div
                          className="slide-list"
                          role="listbox"
                          tabIndex={0}
                          ref={thumbsListRef}
                          style={{ width: '100%' }}
                          onContextMenu={(e) => onGapContextMenu(e)}
                        >
                          {(() => {
                            // width = sidebar minus horizontal padding (20) and .thumb border (4)
                            const thumbW = Math.max(60, thumbsW - 24)
                            const thumbItem = (s: RenderSlide, i: number) => (
                              <div
                                key={i}
                                data-index={i}
                                role="option"
                                aria-selected={selectedSlides.includes(i)}
                                className={`thumb ${i === current ? 'active' : selectedSlides.includes(i) ? 'selected' : ''} ${s.hidden ? 'thumb-hidden' : ''}${thumbDragCls(i)}`}
                                data-tip={s.hidden ? t('appThumbHiddenTitle') : undefined}
                                {...thumbDragProps(i)}
                                onClick={(e) => selectThumb(i, e)}
                                onContextMenu={(e) => openThumbMenu(i, e)}
                              >
                                {visibleThumbs.has(i) ? (
                                  <SlideThumb
                                    slide={shownSlides[i] ?? s}
                                    images={images}
                                    width={thumbW}
                                  />
                                ) : (
                                  <div className="thumb-placeholder" style={thumbBox(s, thumbW)} />
                                )}
                                <span className="thumb-num">{i + 1}</span>
                                {pasteFloaterPresence.present &&
                                  pasteFloaterPresence.value?.index === i && (
                                    <PasteOptionsFloater
                                      mode={pasteFloaterPresence.value.mode}
                                      dataState={pasteFloaterPresence.dataState}
                                      onSelect={repasteSlideAs}
                                      onDismiss={() => setPasteFloater(null)}
                                    />
                                  )}
                              </div>
                            )
                            if (!sectionGroups) return slides.map((s, i) => thumbItem(s, i))
                            return sectionGroups.map((g, gi) => {
                              const collapsed = g.id != null && collapsedSecs.has(g.id)
                              return (
                                <div key={g.id ?? `lead-${gi}`} className="section-group">
                                  <div
                                    className={`section-header${g.id == null ? ' section-header-none' : ''}`}
                                    aria-expanded={g.id != null ? !collapsed : undefined}
                                    onClick={g.id != null ? () => toggleSection(g.id!) : undefined}
                                    onContextMenu={(e) => {
                                      e.preventDefault()
                                      setCtxMenu({
                                        kind: 'section',
                                        x: e.clientX,
                                        y: e.clientY,
                                        sectionId: g.id,
                                      })
                                    }}
                                    title={g.id != null ? t('appSectionHeaderTitle') : undefined}
                                  >
                                    {g.id != null && (
                                      <span
                                        className={`section-arrow${collapsed ? '' : ' open'}`}
                                        aria-hidden="true"
                                      >
                                        <CollapseChevron size={10} />
                                      </span>
                                    )}
                                    {renamingSec && g.id != null && renamingSec.id === g.id ? (
                                      <input
                                        className="section-rename-input"
                                        autoFocus
                                        value={renamingSec.value}
                                        onClick={(e) => e.stopPropagation()}
                                        onChange={(e) =>
                                          setRenamingSec({ id: g.id!, value: e.target.value })
                                        }
                                        onKeyDown={(e) => {
                                          if (e.key === 'Enter') commitRenameSection()
                                          else if (e.key === 'Escape') setRenamingSec(null)
                                        }}
                                        onBlur={commitRenameSection}
                                      />
                                    ) : (
                                      <span
                                        className="section-name"
                                        onDoubleClick={
                                          g.id != null
                                            ? () => setRenamingSec({ id: g.id!, value: g.name })
                                            : undefined
                                        }
                                      >
                                        {g.id == null ? t('appSectionDefault') : g.name}
                                      </span>
                                    )}
                                    <span className="section-count">{g.end - g.start}</span>
                                  </div>
                                  <div
                                    className="section-body ui-motion-collapse"
                                    data-open={!collapsed ? 'true' : 'false'}
                                    aria-hidden={collapsed || undefined}
                                    inert={collapsed ? true : undefined}
                                  >
                                    <div className="ui-motion-collapse-inner">
                                      {slides
                                        .slice(g.start, g.end)
                                        .map((s, k) => thumbItem(s, g.start + k))}
                                    </div>
                                  </div>
                                </div>
                              )
                            })
                          })()}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
                {viewMode !== 'outline' && showThumbs && (
                  <div
                    className={`thumb-resizer${resizingThumbs ? ' dragging' : ''}`}
                    onPointerDown={startThumbsResize}
                  />
                )}
                <div className="stage-col">
                  {showRuler && (
                    <div className="ruler-row" inert={readOnly}>
                      <div className="ruler-corner" />
                      <StageRuler
                        unit={rulerUnit}
                        zoom={zoom}
                        slideLen={slide.widthPx}
                        origin={rulerOrigin?.x ?? 0}
                        wrapRef={stageWrapRef}
                        onGuidePreview={(client) => {
                          const pos = Math.min(1, Math.max(0, guideFracAt('h', client)))
                          setGuidePreview({ axis: 'h', pos })
                          setGuideBubble({
                            x: client.x,
                            y: client.y,
                            text: formatRulerValue(pos, slide.heightPx, rulerUnit),
                          })
                        }}
                        onGuideCommit={(client) => {
                          setGuidePreview(null)
                          setGuideBubble(null)
                          // released back over the chrome (outside the slide) = cancel
                          const raw = guideFracAt('h', client)
                          if (raw < -0.02 || raw > 1.02) return
                          grid.addGuide('h', Math.min(1, Math.max(0, raw)))
                        }}
                      />
                    </div>
                  )}
                  <div className="ruler-track">
                    {showRuler && (
                      <StageRuler
                        vertical
                        locked={readOnly}
                        unit={rulerUnit}
                        zoom={zoom}
                        slideLen={slide.heightPx}
                        origin={rulerOrigin?.y ?? 0}
                        wrapRef={stageWrapRef}
                        onGuidePreview={(client) => {
                          const pos = Math.min(1, Math.max(0, guideFracAt('v', client)))
                          setGuidePreview({ axis: 'v', pos })
                          setGuideBubble({
                            x: client.x,
                            y: client.y,
                            text: formatRulerValue(pos, slide.widthPx, rulerUnit),
                          })
                        }}
                        onGuideCommit={(client) => {
                          setGuidePreview(null)
                          setGuideBubble(null)
                          // released back over the chrome (outside the slide) = cancel
                          const raw = guideFracAt('v', client)
                          if (raw < -0.02 || raw > 1.02) return
                          grid.addGuide('v', Math.min(1, Math.max(0, raw)))
                        }}
                      />
                    )}
                    <div
                      className={`stage-wrap${stageFitsViewport ? ' stage-fits-viewport' : ''}${brushMode || animPainter ? ' format-brush-mode' : ''}`}
                      ref={stageWrapRef}
                      onMouseDownCapture={() => {
                        // Focus leaves the rail so slide-level Delete/cut/copy stop applying
                        if (slideRailHasFocus()) (document.activeElement as HTMLElement).blur()
                      }}
                    >
                      {/* transform: scale() doesn't grow layout, so the scroll range ignores the
                    zoomed size and the left/top overflow becomes unreachable; the zoom-box
                    is sized to the scaled dimensions to give the scroller the real extent */}
                      <div
                        ref={zoomBoxRef}
                        className="stage-zoom-box"
                        inert={readOnly}
                        style={
                          scaleBox
                            ? { width: scaleBox.w * zoom, height: scaleBox.h * zoom }
                            : undefined
                        }
                      >
                        <div
                          ref={stageScaleRef}
                          className="stage-scale"
                          style={{ transform: `scale(${zoom})`, transformOrigin: 'top left' }}
                        >
                          <div
                            ref={stageRelRef}
                            className={`stage-rel${transPreview && !transPreview.frames && !transPreview.morph ? ' tp-morph' : ''}`}
                            data-transition-preview={transPreview?.play.kind}
                            data-chart-pick={
                              chartPick &&
                              [chartPick.row, chartPick.pt].filter((v) => v != null).join(':')
                            }
                            data-variant={transPreview?.play.variant ?? undefined}
                            onAnimationEnd={(e) => {
                              if (e.target === e.currentTarget) setTransPreview(null)
                            }}
                            style={{
                              position: 'relative',
                              width: slide.widthPx,
                              height: slide.heightPx,
                            }}
                            onDragOver={(e) => {
                              if (e.dataTransfer.types.includes('Files')) e.preventDefault()
                            }}
                            onDrop={(e) => {
                              // Images and media land on the slide; anything else falls
                              // through to the shell's drop-open bridge
                              const files = Array.from(e.dataTransfer.files)
                                .map((f) => ({ f, kind: classifyDroppedFile(f.name, f.type) }))
                                .filter(
                                  (x): x is { f: File; kind: 'image' | 'video' | 'audio' } =>
                                    x.kind !== 'other',
                                )
                              if (!files.length) return
                              e.preventDefault()
                              const rect = e.currentTarget.getBoundingClientRect()
                              const at = {
                                x: ((e.clientX - rect.left) / rect.width) * slide.widthPx,
                                y: ((e.clientY - rect.top) / rect.height) * slide.heightPx,
                              }
                              for (const { f, kind } of files) {
                                if (kind !== 'image') {
                                  void insertDroppedMedia(f, kind, at)
                                  continue
                                }
                                void f.arrayBuffer().then((buf) => {
                                  const ext = fileExt(f.name) || 'png'
                                  void insertExternalImage(
                                    bytesToBase64(new Uint8Array(buf)),
                                    ext === 'jpeg' ? 'jpg' : ext,
                                    at,
                                  )
                                })
                              }
                            }}
                          >
                            <SlideCanvas
                              ref={canvasRef}
                              slide={shownSlide ?? slide}
                              selectedIds={selectedIds}
                              onSelect={handleCanvasSelect}
                              onEditText={startEdit}
                              onTransform={onTransform}
                              onEditTableCell={startEditCell}
                              tableRange={editingCell ? null : tableRange}
                              tableGridlines={tableGridlines}
                              onTableRange={setTableRange}
                              chartPick={chartPick}
                              onChartPick={setChartPick}
                              smartArtPick={smartArtPick}
                              onSmartArtPick={setSmartArtPick}
                              onSmartArtPicture={(sourceId, path) =>
                                void fillSmartArtPicture(ctxRef.current, sourceId, path)
                              }
                              onTableColResize={onTableColResize}
                              onTableRowResize={(id, row, hPx) =>
                                void onTableRowResize(id, row, hPx)
                              }
                              onPlayMedia={(id) => void startMediaPlayback(id)}
                              onOpenObject={(id) =>
                                void insertActions.openEmbeddedObject(ctxRef.current, id)
                              }
                              onEditSmartArt={openSmartArtText}
                              onOpenContextTab={(tab, formatPane, sourceId) => {
                                // as in WPS: double-clicking a picture whose pane is already open shows it large
                                const pic =
                                  formatPane && sourceId && paneSubjectAtPress.current === sourceId
                                    ? viewablePicture(ctxRef.current.findNodeCtx(sourceId)?.node)
                                    : null
                                openContextTab(tab)
                                if (formatPane) openFormat()
                                if (pic) setViewImage(pic)
                              }}
                              onContextMenu={onCanvasContextMenu}
                              onMarqueeSelect={setSelectedIds}
                              onDuplicateTo={(ids, dx, dy) => void duplicateSelected(ids, dx, dy)}
                              onTransformMulti={onTransformMulti}
                              onTransformCancel={onTransformCancel}
                              images={images}
                              zoom={zoom}
                              enteredGroupId={enteredGroupId}
                              snap={canvasSnap}
                              onEnterGroup={handleEnterGroup}
                              onEditConnectorEndpoints={onEditConnectorEndpoints}
                              drawMode={
                                drawKind && !isFreeformDrawKind(drawKind)
                                  ? { kind: drawKind }
                                  : null
                              }
                              onDrawCommit={commitDraw}
                              onDrawCancel={() => {
                                drawKindRef.current = null
                                setDrawKind(null)
                              }}
                              onAdjust={onAdjust}
                              editPoints={editPointsTarget}
                              onEditPoints={commitEditPoints}
                              motionPath={canvasMotionPath}
                              onMotionPath={reshapeAnimMotionPath}
                              onMotionPathMenu={(rows, x, y) =>
                                setCtxMenu({
                                  kind: 'pathPoint',
                                  x,
                                  y,
                                  rows,
                                  exit: () => setPathEdit(null),
                                })
                              }
                              pathDraw={pathDraw}
                              onPathDraw={endPathDraw}
                              onEditPointsVertex={(vertex) =>
                                setEditPointsTarget((prev) => (prev ? { ...prev, vertex } : prev))
                              }
                              onEditPointsDragging={(dragging) =>
                                setEditPointsTarget((prev) => (prev ? { ...prev, dragging } : prev))
                              }
                              editingText={
                                editing
                                  ? { sourceId: editing.sourceId }
                                  : editingCell
                                    ? {
                                        sourceId: editingCell.sourceId,
                                        cell: { row: editingCell.row, col: editingCell.col },
                                      }
                                    : null
                              }
                            />
                            {showGrid && (
                              <div
                                className="grid-overlay"
                                style={
                                  {
                                    '--slides-grid-step': `${gridDrawStep(grid.gridSpacing * slide.widthPx, zoom)}px`,
                                  } as React.CSSProperties
                                }
                              />
                            )}
                            {showGuides && (
                              <>
                                <GuideLines guides={inherited.master} kind="master" />
                                <GuideLines guides={inherited.layout} kind="layout" />
                                <GuideLines
                                  guides={guides}
                                  kind="slide"
                                  edit={{
                                    tip: t('appGuideDragTip'),
                                    preview: grid.previewGuides,
                                    commit: grid.commitGuides,
                                    remove: grid.deleteGuide,
                                    menu: (guide, x, y) =>
                                      setCtxMenu({ kind: 'canvas', x, y, guide }),
                                    readout: (at) =>
                                      setGuideBubble(
                                        at && {
                                          x: at.x,
                                          y: at.y,
                                          text: formatRulerValue(
                                            at.pos,
                                            at.axis === 'v' ? slide.widthPx : slide.heightPx,
                                            rulerUnit,
                                          ),
                                        },
                                      ),
                                  }}
                                />
                              </>
                            )}
                            {guidePreview && (
                              <div
                                className={`guide-line guide-${guidePreview.axis}`}
                                style={
                                  guidePreview.axis === 'v'
                                    ? { left: `${guidePreview.pos * 100}%` }
                                    : { top: `${guidePreview.pos * 100}%` }
                                }
                              />
                            )}
                            {editing && editNode && (
                              <TextEditOverlay
                                node={editNode}
                                scale={slide.scale}
                                caretPoint={editing.caret}
                                replaceWith={editing.replaceWith}
                                selectAll={editing.selectAll}
                                onCommit={commitEdit}
                                onCancel={() => {
                                  if (editing.discardIfEmpty) void discardEmptyTextBox()
                                  else setEditing(null)
                                }}
                                onNextPlaceholder={
                                  isMac
                                    ? undefined
                                    : (paragraphs) => void nextPlaceholder(paragraphs)
                                }
                                onFollowLink={followRunLink}
                                frameColor={selectionChromeColor(slide, images, editNode.box)}
                                zoom={zoom}
                                onContextMenu={onTextContextMenu}
                                onEditEquation={(para, run) => void editEquation(para, run)}
                                onFrameDrag={(ev) => {
                                  // Drop the overlay now; the text commit above lands via setSlides on its own
                                  setEditing(null)
                                  canvasRef.current?.startNodeDrag(editing.sourceId, ev)
                                }}
                              />
                            )}
                            {editingCell && cellEditNode && (
                              <TextEditOverlay
                                node={cellEditNode}
                                scale={slide.scale}
                                replaceWith={editingCell.replaceWith}
                                onCommit={commitCellEdit}
                                onCancel={() => setEditingCell(null)}
                                onTabNav={(paragraphs, dir) => void navigateCell(paragraphs, dir)}
                                onEditEquation={(para, run) => void editEquation(para, run)}
                                onFollowLink={followRunLink}
                                frameColor={selectionChromeColor(slide, images, cellEditNode.box)}
                                zoom={zoom}
                                onContextMenu={onTextContextMenu}
                              />
                            )}
                            {model3dNode && !mediaPlay && !cropTarget && (
                              <Model3dTurnHandle
                                key={model3dNode.sourceId}
                                node={model3dNode}
                                slideIndex={current}
                                onTurn={(rot, view) =>
                                  model3dActions.storeModel3dView(
                                    ctxRef.current,
                                    model3dNode.sourceId,
                                    model3dNode.box,
                                    rot,
                                    view,
                                  )
                                }
                              />
                            )}
                            {mediaPlay && mediaPlayNode && (
                              <div
                                style={{
                                  position: 'absolute',
                                  left: mediaPlayNode.box.x,
                                  top: mediaPlayNode.box.y,
                                  width: mediaPlayNode.box.w,
                                  height:
                                    mediaPlay.kind === 'video'
                                      ? mediaPlayNode.box.h
                                      : Math.max(mediaPlayNode.box.h, 40),
                                  zIndex: 20,
                                  background: mediaPlay.kind === 'video' ? '#000' : 'transparent',
                                  borderRadius: 4,
                                  overflow: 'hidden',
                                  boxShadow: '0 2px 12px rgba(0,0,0,.35)',
                                }}
                              >
                                {mediaPlay.kind === 'video' ? (
                                  <video
                                    src={mediaPlay.dataUrl}
                                    controls
                                    autoPlay
                                    style={{ width: '100%', height: '100%', objectFit: 'contain' }}
                                  />
                                ) : (
                                  <audio
                                    src={mediaPlay.dataUrl}
                                    controls
                                    autoPlay
                                    style={{ width: '100%' }}
                                  />
                                )}
                                <button
                                  onClick={() => setMediaPlay(null)}
                                  data-tip={t('appMediaCloseTitle')}
                                  aria-label={t('appMediaCloseTitle')}
                                  style={{
                                    position: 'absolute',
                                    top: 4,
                                    right: 4,
                                    width: 22,
                                    height: 22,
                                    lineHeight: '20px',
                                    padding: 0,
                                    border: 'none',
                                    borderRadius: '50%',
                                    background: 'rgba(0,0,0,.55)',
                                    color: '#fff',
                                    cursor: 'pointer',
                                  }}
                                >
                                  ×
                                </button>
                              </div>
                            )}
                            {transPreview?.frames && (
                              <TransitionCanvas
                                key={transPreview.nonce}
                                play={transPreview.play}
                                prev={transPreview.frames.prev}
                                nextFrame={() => transPreview.frames!.next}
                                width={slide.widthPx}
                                height={slide.heightPx}
                                onDone={() => setTransPreview(null)}
                              />
                            )}
                            {transPreview?.morph && (
                              <div className="ss-transition">
                                <MorphStage
                                  key={transPreview.nonce}
                                  from={transPreview.morph.from}
                                  to={transPreview.morph.to}
                                  fromKeys={transPreview.morph.fromKeys}
                                  toKeys={transPreview.morph.toKeys}
                                  images={images}
                                  width={slide.widthPx}
                                  durationMs={transPreview.morph.durationMs}
                                  option={morphOption(transPreview.play.variant)}
                                  onDone={() => setTransPreview(null)}
                                />
                              </div>
                            )}
                            {animPreview > 0 && (
                              <AnimPreviewOverlay
                                key={animPreview}
                                slide={slide}
                                images={images}
                                items={animations}
                                onDone={() => setAnimPreview(0)}
                              />
                            )}
                            {hoverAnim && animPreview === 0 && (
                              <AnimPreviewOverlay
                                key={`hover-${hoverAnim.nonce}`}
                                slide={slide}
                                images={images}
                                items={hoverAnim.items}
                                passive={hoverAnim.applied}
                                onDone={() => setHoverAnim(null)}
                              />
                            )}
                            {transparentPick && selectedNode?.sourceId === transparentPick && (
                              <TransparentColorOverlay
                                box={selectedNode.box}
                                onPick={(fx, fy) => void pickTransparentColor(fx, fy)}
                                onCancel={() => setTransparentPick(null)}
                              />
                            )}
                            {smartArtInline && (
                              <SmartArtInlineEdit
                                key={`${smartArtInline.sourceId}:${smartArtInline.path.join('.')}`}
                                target={smartArtInline}
                                onCancel={() => setSmartArtInline(null)}
                                onCommit={(text) => {
                                  const {
                                    sourceId,
                                    path,
                                    id,
                                    text: was,
                                    slideIndex,
                                  } = smartArtInline
                                  setSmartArtInline(null)
                                  if (text === was) return
                                  trackInlineCommit(
                                    smartArtEdit(
                                      ctxRef.current,
                                      sourceId,
                                      {
                                        kind: 'node',
                                        action: 'setText',
                                        node: path,
                                        ...(id ? { id } : {}),
                                        text,
                                      },
                                      slideIndex,
                                    ),
                                  )
                                }}
                              />
                            )}
                            {cropTarget && (
                              <CropOverlay
                                box={cropTarget.box}
                                fullBox={cropTarget.fullBox}
                                imgSrc={cropTarget.dataUrl}
                                {...(cropTarget.matrix ? { matrix: cropTarget.matrix } : {})}
                                zoom={zoom}
                                onConfirm={(rect, frame) => void commitCrop(rect, frame)}
                                onCancel={cancelCrop}
                              />
                            )}
                            {drawKind && isFreeformDrawKind(drawKind) && !editing && (
                              <FreeformDrawOverlay
                                widthPx={slide.widthPx}
                                heightPx={slide.heightPx}
                                mode={isFreeformScribbleKind(drawKind) ? 'scribble' : 'shape'}
                                onCommit={(res) => void commitFreeform(res)}
                                onCancel={() => {
                                  drawKindRef.current = null
                                  setDrawKind(null)
                                }}
                              />
                            )}
                            {inkTool !== 'select' && !editing && (
                              <InkOverlay
                                slide={slide}
                                tool={inkTool}
                                color={inkActive.color}
                                width={inkActive.width}
                                palmRejection={true}
                                onCommit={(stroke) => void commitInk(stroke)}
                                onErase={(ids, keep) => void eraseInk(ids, keep)}
                                eraser={inkEraser}
                                onErasePath={eraseInkPath}
                                onLasso={lassoInk}
                              />
                            )}
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>
                  {guideBubblePresence.present && guideBubblePresence.value && (
                    <div
                      className="ruler-bubble"
                      data-state={guideBubblePresence.dataState}
                      style={{
                        left: guideBubblePresence.value.x + 14,
                        top: guideBubblePresence.value.y + 16,
                      }}
                    >
                      {guideBubblePresence.value.text}
                    </div>
                  )}
                  {/* Notes pane, PowerPoint-style: shown by default at a few
                      lines tall, typed into directly; drag the top edge to any
                      height (dragging to the very bottom hides it); the
                      ribbon/status Notes buttons hide/show it entirely. When
                      hidden, an invisible strip along the bottom edge stays
                      grabbable to pull the pane back out, like PPT's splitter. */}
                  {!showNotes && (
                    <div
                      className="notes-pull-zone"
                      inert={readOnly}
                      onMouseDown={(e) => startNotesDrag(e, 0)}
                    />
                  )}
                  <div
                    className="notes-drawer ui-motion-drawer-y"
                    data-open={showNotes ? 'true' : 'false'}
                    data-resizing={resizingNotes ? 'true' : undefined}
                    aria-hidden={!showNotes || undefined}
                    inert={!showNotes ? true : undefined}
                    style={{ '--ui-drawer-height': `${notesHeight}px` } as React.CSSProperties}
                  >
                    <div className="ui-motion-drawer-y-inner">
                      <div
                        className={`notes-pane${notesHeight < 60 ? ' notes-thin' : ''}`}
                        style={{ height: '100%' }}
                        inert={readOnly}
                      >
                        <div
                          className={`notes-resize-handle${resizingNotes ? ' dragging' : ''}`}
                          onMouseDown={(e) => startNotesDrag(e, notesHeight)}
                        />
                        <NotesText
                          text={notesText}
                          maths={notesMaths}
                          placeholder={
                            notesHeight < 60 ? t('appNotesClickToAdd') : t('appNotesPlaceholder')
                          }
                          label={t('appNotesLabel')}
                          readOnly={readOnly}
                          onChange={onNotesChange}
                          onBlur={() => void flushNotes()}
                        />
                      </div>
                    </div>
                  </div>
                </div>
                <div
                  className="slides-right-drawer ui-motion-drawer"
                  data-open={activeRightPaneKind !== null ? 'true' : 'false'}
                  aria-hidden={activeRightPaneKind === null || undefined}
                  inert={activeRightPaneKind === null ? true : undefined}
                  style={
                    {
                      '--ui-drawer-width': `${shownRightPane?.width ?? activeRightPaneWidth}px`,
                    } as React.CSSProperties
                  }
                >
                  <div className="ui-motion-drawer-inner slides-right-drawer-inner">
                    {shownRightPane && (
                      <div key={shownRightPane.kind} className="slides-pane-fade slides-pane-fill">
                        {shownRightPane.node}
                      </div>
                    )}
                  </div>
                </div>
              </>
            )}
            {(viewMode === 'sorter' || viewMode === 'notes') && (
              <div
                className="slides-right-drawer ui-motion-drawer"
                data-open={sorterThesaurusOpen ? 'true' : 'false'}
                aria-hidden={!sorterThesaurusOpen || undefined}
                inert={!sorterThesaurusOpen ? true : undefined}
                style={{ '--ui-drawer-width': '300px' } as React.CSSProperties}
              >
                <div className="ui-motion-drawer-inner slides-right-drawer-inner">
                  {sorterThesaurusPresence.present && (
                    <div className="slides-pane-fade slides-pane-fill">
                      {sorterThesaurusOpen ? thesaurusPane : lastSorterThesaurusRef.current}
                    </div>
                  )}
                </div>
              </div>
            )}
          </div>

          <footer className="status-bar">
            <div className="status-left">
              {slide ? (
                <span className="status-item">
                  {t('appStatusBarSlide', { current: current + 1, total: slides.length })}
                </span>
              ) : (
                t('appStatusBarReady')
              )}
              {status && <span className="status-msg"> — {status}</span>}
            </div>
            <div className="status-right">
              {hasDoc && (
                <button
                  className={`status-notes-btn${showNotes ? ' on' : ''}`}
                  data-tip={showNotes ? t('appNotesHide') : t('appNotesShow')}
                  onClick={() => setShowNotes((v) => !v)}
                >
                  <IconNotes size={18} />
                  <span>{t('appNotesLabel')}</span>
                </button>
              )}
              {hasDoc && (
                <div className="status-view-switcher" role="group" aria-label={t('ribbonTabView')}>
                  <SpringTrack
                    className="status-view-pill-track"
                    activeKey={
                      viewMode === 'normal' || viewMode === 'sorter' || viewMode === 'reading'
                        ? viewMode
                        : null
                    }
                    preset="segmented"
                    hoverPreset="tabHover"
                    itemSelector=".status-view-btn"
                    skipSelector=".on"
                  >
                    <button
                      className={`status-view-btn${viewMode === 'normal' ? ' on' : ''}`}
                      data-spring-key="normal"
                      data-tip={t('ribbonViewNormal')}
                      aria-label={t('ribbonViewNormal')}
                      aria-pressed={viewMode === 'normal'}
                      onClick={() => setViewMode('normal')}
                    >
                      <IconPrintLayout size={16} />
                    </button>
                    <button
                      className={`status-view-btn${viewMode === 'sorter' ? ' on' : ''}`}
                      data-spring-key="sorter"
                      data-tip={t('ribbonViewSorter')}
                      aria-label={t('ribbonViewSorter')}
                      aria-pressed={viewMode === 'sorter'}
                      onClick={() => setViewMode('sorter')}
                    >
                      <IconArrangeAll size={16} />
                    </button>
                    <button
                      className={`status-view-btn${viewMode === 'reading' ? ' on' : ''}`}
                      data-spring-key="reading"
                      data-tip={t('ribbonViewReading')}
                      aria-label={t('ribbonViewReading')}
                      aria-pressed={viewMode === 'reading'}
                      onClick={() => setViewMode('reading')}
                    >
                      <IconReadMode size={16} />
                    </button>
                  </SpringTrack>
                  <button
                    className="status-play-btn status-view-btn"
                    data-tip={t('ribbonFromCurrentTip')}
                    aria-label={t('ribbonFromCurrentTip')}
                    onClick={() => startSlideShow(false)}
                  >
                    <IconPlayBoxed size={16} />
                  </button>
                </div>
              )}
              <ZoomControls
                zoom={zoom}
                onPreview={previewZoom}
                onOpenZoomDialog={() => setViewZoomOpen(true)}
              />
              {hasDoc && (
                <button
                  className="status-fit-btn"
                  data-tip={t('ribbonFitWindowTip')}
                  aria-label={t('ribbonFitWindow')}
                  onClick={zoomToFit}
                >
                  <IconFitWindow size={16} />
                </button>
              )}
            </div>
          </footer>
        </div>
      </div>

      {masterItems && (
        <MasterView
          key={masterItems[0]?.partPath}
          view={masterView}
          slideRatio={slide ? slide.widthPx / slide.heightPx : 16 / 9}
          slidesPerPage={handoutPerPage ?? 6}
          onSlidesPerPage={setHandoutPerPage}
          initialItems={masterItems}
          showGuides={showGuides}
          guideActions={masterGuides}
          runCommand={(id, payload) =>
            runRibbonCommand(id, ctxRef.current, commandHostRef.current, payload)
          }
          onClose={() => void closeMasterView()}
          onSwitch={isMac ? undefined : (view) => void enterMasterView(view)}
          onInsertLayout={(masterPartPath, name) =>
            window.slidesApi.masterInsertLayout({
              masterPartPath,
              ...(name ? { name } : {}),
            })
          }
          onDuplicateLayout={(layoutPartPath) =>
            window.slidesApi.masterDuplicateLayout({ layoutPartPath })
          }
          onRenameLayout={(layoutPartPath, newName) =>
            window.slidesApi.masterRenameLayout({ layoutPartPath, newName })
          }
          onDeleteLayout={(layoutPartPath) =>
            window.slidesApi.masterDeleteLayout({ layoutPartPath })
          }
          onInsertPlaceholder={(layoutPartPath, kind) =>
            window.slidesApi.masterInsertPlaceholder({ layoutPartPath, kind })
          }
          onEditMasterTextStyle={(masterPartPath, role, level, patch) =>
            window.slidesApi.masterEditTextStyle({ masterPartPath, role, level, patch })
          }
        />
      )}

      {slideShow && slides.length > 0 && (
        <SlideShowView
          slides={shownSlides}
          images={images}
          startAt={slideShow.startAt}
          customOrder={slideShow.customOrder}
          customShows={customShows}
          rehearseMode={slideShow.rehearse}
          onRehearseDone={onRehearseDone}
          recordMode={slideShow.record}
          onRecordDone={onRecordDone}
          setup={slideShow.setup}
          resumeSequence={slideShow.sequence}
          playbackBySlide={playbackBySlide}
          onExit={exitSlideShow}
          onUsePresenterView={switchShowToPresenter}
        />
      )}

      {presenter && slides.length > 0 && (
        <PresenterView
          slides={shownSlides}
          images={images}
          startAt={presenter.startAt}
          customOrder={presenter.customOrder}
          customShows={customShows}
          setup={presenter.setup}
          resumeLinked={presenter.linked}
          resumeSequence={presenter.sequence}
          playbackBySlide={playbackBySlide}
          onExit={exitPresenterView}
          onUseSlideShow={switchPresenterToShow}
        />
      )}

      <PresenceWrap
        open={Boolean(chartDataDialogOpen && chartDataDialogInit)}
        className="slides-modal-presence"
      >
        {chartDataDialogInit && (
          <ChartDataDialog
            init={chartDataDialogInit}
            fixedSeries={readsColumnsByPosition(contextChartStyle?.presetKind)}
            onClose={() => setChartDataDialogOpen(false)}
            onConfirm={(categories, series) => {
              setChartDataDialogOpen(false)
              void onEditChart({ categories, series })
            }}
          />
        )}
      </PresenceWrap>

      <PresenceWrap open={!!linkDialog} className="slides-modal-presence">
        {linkDialog && (
          <LinkDialog
            initial={linkDialog.initial}
            slideCount={slides.length}
            currentSlide={current}
            onApply={(target) => void applyLink(target)}
            onClose={() => setLinkDialog(null)}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={!!hfDialog} className="slides-modal-presence">
        {hfDialog && (
          <HeaderFooterDialog
            initial={hfDialog}
            onApply={(opts) => void applyHf(opts)}
            onApplyPages={(settings) =>
              // the notes page's header and footer are not in RenderSlide: read them again
              void insertActions
                .applyPageHf(ctxRef.current, settings)
                .then(() => setAnnotationsNonce((n) => n + 1))
            }
            onClose={() => setHfDialog(null)}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={tableDialogOpen} className="slides-modal-presence">
        <TableInsertDialog
          onInsert={(rows, cols) => {
            setTableDialogOpen(false)
            void insertTable(rows, cols)
          }}
          onClose={() => setTableDialogOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap open={!!actionDialog} className="slides-modal-presence">
        {actionDialog && (
          <ActionSettingsDialog
            initial={actionDialog.initial}
            slideCount={slides.length}
            customShows={customShows}
            currentSlide={current}
            onApply={(op) =>
              void insertActions.applyActions(
                ctxRef.current,
                actionDialog.sourceId,
                op,
                actionDialog.groupId,
              )
            }
            onClose={() => setActionDialog(null)}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={insertObjectOpen} className="slides-modal-presence">
        <InsertObjectDialog
          onCreate={(type, displayAsIcon) => {
            setInsertObjectOpen(false)
            void insertActions.insertObject(ctxRef.current, displayAsIcon, type)
          }}
          onFromFile={(displayAsIcon) => {
            setInsertObjectOpen(false)
            void insertActions.insertObject(ctxRef.current, displayAsIcon)
          }}
          onClose={() => setInsertObjectOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap open={recordAudioOpen} className="slides-modal-presence">
        <RecordAudioDialog
          onInsert={(name, wav) => {
            setRecordAudioOpen(false)
            void insertActions.insertRecordedAudio(ctxRef.current, name, wav)
          }}
          onClose={() => setRecordAudioOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap open={screenshotOpen} className="slides-modal-presence">
        <ScreenshotDialog
          onInsert={(shot) => void insertActions.insertScreenshot(ctxRef.current, shot)}
          onClose={() => setScreenshotOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap open={!!eqDialog} className="slides-modal-presence">
        {eqDialog && (
          <EquationDialog
            {...(eqDialog.latex != null ? { initial: eqDialog.latex } : {})}
            onInsert={(latex) => void insertEquation(latex, eqDialog.target)}
            onClose={() => setEqDialog(null)}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={!!showSetupDialog} className="slides-modal-presence">
        {showSetupDialog && (
          <SetUpShowDialog
            initial={showSetupDialog}
            slideCount={slides.length}
            customShows={customShows}
            onClose={() => setShowSetupDialog(null)}
            onApply={(setup) => {
              setShowSetupDialog(null)
              // held at once: a show started right after OK already follows it
              setShowSetup(setup)
              void window.slidesApi.setShowSetup(setup).then((ok) => ok && setDirty(true))
            }}
          />
        )}
      </PresenceWrap>

      <PresenceWrap open={gridDlgOpen} className="slides-modal-presence">
        <GridOptionsDialog
          options={{
            snapToGrid: grid.snapToGrid,
            gridSpacingEmu: grid.gridSpacingEmu,
            showGrid,
            showGuides,
            smartGuides: grid.smartGuides,
          }}
          onApply={(options) => {
            setGridDlgOpen(false)
            grid.applyOptions(options)
          }}
          onClose={() => setGridDlgOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap
        open={Boolean(reorderView && slide && reorderLayers.length >= 2)}
        className="slides-modal-presence"
      >
        {reorderView && slide && reorderLayers.length >= 2 && (
          <ReorderObjectsView
            slide={slide}
            images={images}
            layers={reorderLayers}
            names={new Map(objectRows.map((row) => [row.sourceId, row.name]))}
            focusId={selectedIds[0]}
            onClose={() => setReorderView(null)}
            onApply={(order) => {
              setReorderView(null)
              void applyLayerOrder(order)
            }}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={viewZoomOpen} className="slides-modal-presence">
        <ViewZoomDialog
          zoom={zoom}
          fitted={lastFitRef.current != null && Math.abs(zoom - lastFitRef.current) <= 0.001}
          onApply={(choice) => {
            setViewZoomOpen(false)
            if (choice === 'fit') zoomToFit()
            else previewZoom(choice / 100)
          }}
          onClose={() => setViewZoomOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap
        open={Boolean(symbolOpen && (editing || editingCell))}
        className="slides-modal-presence"
      >
        <SymbolDialog onInsert={insertAtEditSelection} onClose={() => setSymbolOpen(false)} />
      </PresenceWrap>

      <PresenceWrap
        open={Boolean(themeColorsOpen && themeScheme)}
        className="slides-modal-presence"
      >
        {themeScheme && (
          <ThemeColorsDialog
            current={themeScheme}
            schemes={variantsFor(themeScheme)}
            onApply={(scheme) => {
              setThemeColorsOpen(false)
              void applyThemeVariant(scheme)
            }}
            onClose={() => setThemeColorsOpen(false)}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={themeFontsOpen} className="slides-modal-presence">
        <ThemeFontsDialog
          current={themeFonts ?? OFFICE_THEME_FONT_PAIRS[0]!}
          onApply={(fonts) => {
            setThemeFontsOpen(false)
            void applyThemeFonts(fonts)
          }}
          onClose={() => setThemeFontsOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap open={iconsDialogOpen} className="slides-modal-presence">
        <IconsDialog
          onInsert={async (icons) => {
            await insertSvgIcons(icons)
            setIconsDialogOpen(false)
          }}
          onClose={() => setIconsDialogOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap open={replaceFontsOpen} className="slides-modal-presence">
        <ReplaceFontsDialog
          onReplace={(from, to) => styleActions.replaceFont(ctxRef.current, from, to)}
          onClose={() => setReplaceFontsOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap open={!!zoomDialog} className="slides-modal-presence">
        {zoomDialog && (
          <ZoomDialog
            mode={zoomDialog}
            slides={slides}
            images={images}
            sections={sections}
            currentSlide={current}
            onInsert={(keys) => void insertZooms(zoomDialog, keys)}
            onClose={() => setZoomDialog(null)}
          />
        )}
      </PresenceWrap>

      <PresenceWrap open={!!pasteSpecial} className="slides-modal-presence">
        {pasteSpecial && (
          <PasteSpecialDialog
            formats={pasteSpecial}
            onPaste={(format) => {
              setPasteSpecial(null)
              void clipboardActions.pasteAs(ctxRef.current, format)
            }}
            onClose={() => {
              setPasteSpecial(null)
              restoreEditSelection()
            }}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={Boolean(renameOpen && path)} className="slides-modal-presence">
        {path && (
          <RenameDialog
            name={baseName(path).replace(/\.[^.]+$/, '')}
            onRename={(name) => fileActions.afterSaves(() => window.slidesApi.renameFile(name))}
            onClose={() => setRenameOpen(false)}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={!!propsDialog} className="slides-modal-presence">
        {propsDialog && (
          <PropertiesDialog
            props={propsDialog}
            fileName={path ? baseName(path) : t('appStatusNewBlank')}
            slideCount={slides.length}
            onClose={() => setPropsDialog(null)}
            onApply={(changes) => {
              setPropsDialog(null)
              if (!Object.keys(changes).length) return
              void window.slidesApi.setProperties(changes).then((ok) => ok && setDirty(true))
            }}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={templateGalleryOpen} className="slides-modal-presence">
        <TemplateGalleryDialog
          onClose={() => setTemplateGalleryOpen(false)}
          onCreate={(name) =>
            window.slidesApi.newFromTemplate(FIT_WIDTH, name).then((r) => (applyOpen(r), !!r))
          }
          onBrowse={() =>
            window.slidesApi.newFromTemplate(FIT_WIDTH).then((r) => (applyOpen(r), !!r))
          }
        />
      </PresenceWrap>
      <PresenceWrap open={readOnlyPrompt} className="slides-modal-presence">
        <ReadOnlyPrompt
          name={path ? baseName(path) : ''}
          onAnswer={(yes) => {
            setReadOnlyPrompt(false)
            setReadOnly(yes)
            if (yes) {
              setSelectedIds([])
              setEditing(null)
            }
            void window.slidesApi.setReadOnly(yes)
          }}
        />
      </PresenceWrap>
      <PresenceWrap open={!!languageDialog} className="slides-modal-presence">
        {languageDialog && (
          <LanguageDialog
            initial={languageDialog}
            onApply={(scope, lang, noProof) => {
              setLanguageDialog(null)
              void applyProofingScope(getActionCtx, scope, lang, noProof)
            }}
            onClose={() => {
              setLanguageDialog(null)
              restoreEditSelection()
            }}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={autoCorrectOpen} className="slides-modal-presence">
        <AutoCorrectDialog
          prefs={autocorrectPrefs()}
          entries={replaceEntries()}
          exceptions={autocorrectExceptions()}
          onClose={() => setAutoCorrectOpen(false)}
          onApply={(prefs, entries, exceptions) => {
            setAutoCorrectOpen(false)
            setAutocorrectPrefs(prefs)
            setReplaceEntries(entries)
            setAutocorrectExceptions(exceptions)
          }}
        />
      </PresenceWrap>
      <PresenceWrap open={!!fontDialog} className="slides-modal-presence">
        {fontDialog && (
          <FontDialog
            initial={fontDialog}
            onApply={(patch) => {
              applyFontPatch(ctxRef.current, patch)
              setFontDialog(null)
            }}
            onClose={() => {
              setFontDialog(null)
              restoreEditSelection()
            }}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={!!cellMarginsDialog} className="slides-modal-presence">
        {cellMarginsDialog && (
          <CellMarginsDialog
            initial={cellMarginsDialog}
            onApply={(change) => {
              setCellMarginsDialog(null)
              void applyCellTextLayout(change)
            }}
            onClose={() => setCellMarginsDialog(null)}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={splitCellsOpen} className="slides-modal-presence">
        <SplitCellsDialog
          onApply={(cols, rows) => {
            setSplitCellsOpen(false)
            void flushActiveEdit(ctxRef.current).then(() =>
              tableActions.splitTarget(ctxRef.current, cols, rows),
            )
          }}
          onClose={() => setSplitCellsOpen(false)}
        />
      </PresenceWrap>
      <PresenceWrap open={!!paragraphDialog} className="slides-modal-presence">
        {paragraphDialog && (
          <ParagraphDialog
            initial={paragraphDialog}
            onApply={(patch) => {
              applyParagraphPatch(ctxRef.current, patch)
              setParagraphDialog(null)
            }}
            onClose={() => {
              setParagraphDialog(null)
              restoreEditSelection()
            }}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={!!columnsDialog} className="slides-modal-presence">
        {columnsDialog && (
          <ColumnsDialog
            initial={columnsDialog}
            onApply={(cols) => {
              setColumnsDialog(null)
              // back in the text being typed, so it is committed before the columns change
              restoreEditSelection()
              applyColumns(getActionCtx, cols)
            }}
            onClose={() => {
              setColumnsDialog(null)
              restoreEditSelection()
            }}
          />
        )}
      </PresenceWrap>

      <PresenceWrap open={compressOpen} className="slides-modal-presence">
        <CompressPicturesDialog
          hasSelection={compressTargets.length > 0}
          onApply={(choice) => void compressPictures(choice)}
          onClose={() => setCompressOpen(false)}
        />
      </PresenceWrap>
      {smartArtPresence.present && smartArtPresence.value && (
        <SmartArtTextPane
          key={`${current}:${smartArtPresence.value.sourceId}`}
          queueKey={`${current}:${smartArtPresence.value.sourceId}`}
          node={smartArtPresence.value}
          dataState={smartArtPresence.dataState}
          pick={smartArtPick}
          focusRequest={smartArtFocus}
          onFocusHandled={() => setSmartArtFocus(null)}
          frameRect={() => {
            const rel = stageRelRef.current?.getBoundingClientRect()
            if (!rel || !slide || !smartArtPresence.value) return null
            const k = rel.width / slide.widthPx
            const { x, y, w, h } = smartArtPresence.value.box
            return new DOMRect(rel.left + x * k, rel.top + y * k, w * k, h * k)
          }}
          onPick={(path) =>
            setSmartArtPick(
              path && smartArtPresence.value
                ? { sourceId: smartArtPresence.value.sourceId, path }
                : null,
            )
          }
          edit={(edit) =>
            smartArtEdit(ctxRef.current, smartArtPresence.value!.sourceId, edit, current)
          }
          onClose={() => setSmartArtPaneOpen(false)}
        />
      )}
      <PresenceWrap open={!!altText} className="slides-modal-presence">
        {altText && (
          <AltTextDialog
            initial={altText.text}
            onClose={() => setAltText(null)}
            onSave={(text) => {
              const { sourceId } = altText
              setAltText(null)
              void reparsePicture(
                (id) => window.slidesApi.setAltText({ slideIndex: current, sourceId: id, text }),
                sourceId,
              )
            }}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={!!slideSizeDialog} className="slides-modal-presence">
        {slideSizeDialog && (
          <SlideSizeDialog
            initial={slideSizeDialog}
            defaultUnit={rulerUnit}
            onApply={(cx, cy, scaleMode) => {
              setSlideSizeDialog(null)
              applySlideSize(cx, cy, scaleMode)
            }}
            onClose={() => setSlideSizeDialog(null)}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={!!passwordPrompt} className="slides-modal-presence">
        {passwordPrompt && (
          <EncryptedDeckPasswordDialog
            fileName={passwordPrompt.fileName}
            error={passwordPrompt.error}
            busy={passwordPrompt.busy}
            onSubmit={(password) => void submitOpenPassword(password)}
            onClose={() => {
              setPasswordPrompt(null)
              if (slides.length === 0) void newBlank()
            }}
          />
        )}
      </PresenceWrap>
      <PresenceWrap open={changePasswordOpen} className="slides-modal-presence">
        <ChangeDeckPasswordDialog
          encrypted={encryptionState.encrypted}
          onSubmit={async (password) => {
            const res = await window.slidesApi.setPassword({ password, saveNow: false })
            if (!res.ok) {
              return (
                res.error ||
                (lang === 'zh'
                  ? '密码更新失败，请重试'
                  : lang === 'zh-TW'
                    ? '密碼更新失敗，請重試'
                    : 'Could not update password. Please try again.')
              )
            }
            if (res.state) setEncryptionState(res.state)
            else loadEncryptionState()
            setDirty(true)
            const notice = password
              ? lang === 'zh'
                ? '已设置打开密码（保存后生效）'
                : lang === 'zh-TW'
                  ? '已設定開啟密碼（儲存後生效）'
                  : 'Open password set (takes effect on Save)'
              : lang === 'zh'
                ? '已移除打开密码（保存后生效）'
                : lang === 'zh-TW'
                  ? '已移除開啟密碼（儲存後生效）'
                  : 'Open password removed (takes effect on Save)'
            setStatus(notice)
            showToast(notice)
            return null
          }}
          onClose={() => setChangePasswordOpen(false)}
        />
      </PresenceWrap>

      <PresenceWrap open={!!cutoutTarget} className="slides-modal-presence">
        {cutoutTarget && (
          <CutoutDialog
            dataUrl={cutoutTarget.dataUrl}
            onApply={(png) => void applyCutout(png)}
            onCancel={() => setCutoutTarget(null)}
          />
        )}
      </PresenceWrap>

      <PresenceWrap open={!!viewImage} className="slides-modal-presence">
        {viewImage && (
          <ImageViewer
            src={viewImage.dataUrl}
            lang={lang}
            labels={{
              zoomIn: t('appImageZoomIn'),
              zoomOut: t('appImageZoomOut'),
              actualSize: t('appImageActualSize'),
              fitToWindow: t('appImageFitWindow'),
              save: '',
              close: t('appImageCloseEsc'),
            }}
            onClose={() => setViewImage(null)}
          />
        )}
      </PresenceWrap>

      <PresenceWrap open={customShowDlgOpen} className="slides-modal-presence">
        <CustomShowDialog
          shows={customShows}
          slideCount={slides.length}
          onChange={setCustomShows}
          onPlay={playCustomShow}
          onClose={() => {
            setCustomShowDlgOpen(false)
            commitCustomShows()
          }}
        />
      </PresenceWrap>

      <PresenceWrap open={printDlgOpen} className="slides-modal-presence">
        <PrintDialog
          slides={slides}
          images={images}
          current={current}
          selectedSlides={selectedSlides}
          customShows={customShows}
          handoutPerPage={handoutPerPage}
          content={printContent}
          covered={!!hfDialog}
          onHeaderFooter={() => void insertActions.openHeaderFooter(ctxRef.current)}
          onClose={() => setPrintDlgOpen(false)}
          setStatus={setStatus}
        />
      </PresenceWrap>

      {findPresence.present && (
        <FindReplaceDialog
          slides={slides}
          dataState={findPresence.dataState}
          onNavigate={(si, id) => {
            setCurrent(si)
            setSelectedIds([id])
          }}
          onReplaced={(update) => {
            setSlides((current) => mergeSlideUpdate(current, update))
            setDirty(true)
          }}
          onClose={() => setFindOpen(false)}
        />
      )}

      {spellingPresence.present && (
        <SpellingDialog
          slides={slides}
          dataState={spellingPresence.dataState}
          sessionIgnoredRef={spellIgnoredRef}
          onNavigate={(si, id, kind) => {
            setCurrent(si)
            setSelectedSlides([si])
            if (kind === 'notes') {
              setSelectedIds([])
              setShowNotes(true)
            } else if (id) {
              setSelectedIds([id])
            }
          }}
          onSlideUpdate={(update) => {
            setSlides((cur) => mergeSlideUpdate(cur, update))
            setDirty(true)
          }}
          onNotesUpdated={(si, nextText) => {
            setDirty(true)
            if (si === current) {
              notesDraftRef.current = null
              notesLoadedRef.current = { index: si, text: nextText }
              setNotesText(nextText)
              setNotesFor(si)
            }
          }}
          onStatus={setStatus}
          onClose={() => setSpellingOpen(false)}
        />
      )}

      <PresenceWrap open={pdfDlgOpen} className="slides-modal-presence">
        <ExportPdfDialog
          slides={slides}
          images={images}
          current={current}
          defaultName={fileActions.exportBaseName(ctxRef.current)}
          onClose={() => setPdfDlgOpen(false)}
          setStatus={setStatus}
        />
      </PresenceWrap>

      <PresenceWrap open={videoDlgOpen} className="slides-modal-presence">
        <ExportVideoDialog
          slideCount={slides.length}
          run={(opts, onProgress, signal) =>
            fileActions.exportVideoFile(ctxRef.current, opts, onProgress, signal)
          }
          onClose={() => setVideoDlgOpen(false)}
        />
      </PresenceWrap>

      <PresenceWrap open={!!pendingRehearse} className="slides-modal-presence">
        {pendingRehearse && (
          <div className="modal-backdrop">
            <div className="modal">
              <h2>{t('appRehearseTitle')}</h2>
              <p className="rehearse-summary">
                {t('appRehearseSummary', {
                  duration: formatClock(pendingRehearse.reduce((a, b) => a + b, 0) * 1000),
                })}
              </p>
              <div className="modal-actions">
                <button onClick={() => setPendingRehearse(null)}>{t('appRehearseDiscard')}</button>
                <button className="primary" onClick={() => void saveRehearseTimings()}>
                  {t('appRehearseSave')}
                </button>
              </div>
            </div>
          </div>
        )}
      </PresenceWrap>

      <PresenceWrap open={!!pendingRecording} className="slides-modal-presence">
        {pendingRecording && (
          <div className="modal-backdrop">
            <div className="modal">
              <h2>{t('appRecordTitle')}</h2>
              <p className="rehearse-summary">
                {t('appRecordSummary', { duration: formatClock(pendingRecording.endMs) })}
              </p>
              <div className="modal-actions">
                <button onClick={() => setPendingRecording(null)}>{t('appRecordDiscard')}</button>
                <button className="primary" onClick={() => void saveRecording()}>
                  {t('appRecordSave')}
                </button>
              </div>
            </div>
          </div>
        )}
      </PresenceWrap>

      <MiniToolbar
        open={miniToolbarAnchor !== null && !readOnly && !slideShow && !presenter}
        anchorRect={miniToolbarAnchor}
        rows={miniToolbarRows}
        onDismiss={handleMiniToolbarDismiss}
      />

      {ctxPresence.present && ctxPresence.value && (
        <ContextMenu
          x={ctxPresence.value.x}
          y={ctxPresence.value.y}
          items={ctxItems}
          dataState={ctxPresence.dataState}
          onClose={() => setCtxMenu(null)}
          keepEdit={ctxPresence.value.kind === 'text'}
        />
      )}

      {shapeGalleryPresence.present && shapeGalleryPresence.value && (
        <ShapeGalleryPopover
          x={shapeGalleryPresence.value.x}
          y={shapeGalleryPresence.value.y}
          dataState={shapeGalleryPresence.dataState}
          onPick={(prst) => {
            const { targetId } = shapeGalleryPresence.value!
            void window.slidesApi
              .changeShape({
                slideIndex: current,
                sourceId: targetId,
                prst,
                groupId: groupIdOf(targetId),
              })
              .then((r) => r && applySlide(current, r))
          }}
          onClose={() => setShapeGalleryAt(null)}
        />
      )}
    </div>
  )
  return (
    <ColorPickerThemeContext.Provider value={themePalette}>{ui}</ColorPickerThemeContext.Provider>
  )
}

/** Clamp a zoom-anchor coordinate into the viewport span; undefined passes through (→ center). */
function anchorClamp(v: number | undefined, min: number, max: number): number | undefined {
  return v == null ? undefined : Math.min(Math.max(v, min), max)
}

/** Status-bar zoom controls. The slider keeps a local live value so the thumb and the %
 * label track mid-drag while only this tiny component re-renders per tick; the drag goes
 * through the shared preview path (CSS transform now, debounced App-level commit at the
 * gesture's end) — a setZoom per tick re-renders the whole App and stutters. */
function ZoomControls({
  zoom,
  onPreview,
  onOpenZoomDialog,
}: {
  readonly zoom: number
  readonly onPreview: (z: number | ((current: number) => number)) => void
  readonly onOpenZoomDialog: () => void
}) {
  const [live, setLive] = useState(() => Math.round(zoom * 100))
  // adopt outside commits (fit, pinch, menu) once they land
  useEffect(() => setLive(Math.round(zoom * 100)), [zoom])
  // Buttons go through the preview path too: the zoom pivots on the viewport center and
  // rapid clicks compound on the pending value; `live` mirrors it so the % keeps up
  const step = (dir: 1 | -1) => {
    setLive((v) => Math.round(notchStep(v / 100, dir) * 100))
    onPreview((z) => notchStep(z, dir))
  }
  const zoomMinPct = ZOOM_MIN * 100
  const zoomMaxPct = ZOOM_MAX * 100
  const zoomPct = ((live - zoomMinPct) / (zoomMaxPct - zoomMinPct)) * 100
  const tick100Ratio = (100 - zoomMinPct) / (zoomMaxPct - zoomMinPct)
  return (
    <>
      <button
        type="button"
        className="zoom-btn"
        aria-label={t('ribbonZoomOut')}
        data-tip={t('ribbonZoomOut')}
        onClick={() => step(-1)}
      >
        <svg width="12" height="12" viewBox="0 0 12 12" fill="none" aria-hidden="true">
          <path d="M2.5 6h7" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
        </svg>
      </button>
      <div
        className="zoom-slider-wrap"
        style={
          {
            '--zoom-pct': `${zoomPct}%`,
            '--zoom-100-ratio': `${tick100Ratio}`,
          } as React.CSSProperties
        }
      >
        <span className="zoom-slider-tick" aria-hidden="true" />
        <input
          className="zoom-slider"
          type="range"
          min={zoomMinPct}
          max={zoomMaxPct}
          step={1}
          value={live}
          onChange={(e) => {
            const v = Number(e.target.value)
            setLive(v)
            onPreview(v / 100)
          }}
        />
      </div>
      <button
        type="button"
        className="zoom-btn"
        aria-label={t('ribbonZoomIn')}
        data-tip={t('ribbonZoomIn')}
        onClick={() => step(1)}
      >
        <svg width="12" height="12" viewBox="0 0 12 12" fill="none" aria-hidden="true">
          <path
            d="M6 2.5v7M2.5 6h7"
            stroke="currentColor"
            strokeWidth="1.5"
            strokeLinecap="round"
          />
        </svg>
      </button>
      <button
        type="button"
        className="zoom-value"
        data-tip={t('ribbonGroupZoom')}
        aria-label={`${live}%`}
        onClick={onOpenZoomDialog}
      >
        {live}%
      </button>
    </>
  )
}

/**
 * Interactive overlay for Freeform: Shape (click vertices + drag curves) and
 * Freeform: Scribble (continuous RDP-smoothed stroke) mounted inside `.stage-rel`.
 */
export function FreeformDrawOverlay({
  widthPx,
  heightPx,
  mode,
  onCommit,
  onCancel,
}: {
  widthPx: number
  heightPx: number
  mode: 'shape' | 'scribble'
  onCommit: (result: FreeformResult) => void
  onCancel: () => void
}) {
  const [draft, setDraft] = useState<FreeformShapeDraft | null>(null)
  const [hoverPt, setHoverPt] = useState<FreeformPoint | null>(null)
  const [scribblePts, setScribblePts] = useState<FreeformPoint[]>([])
  const draftRef = useRef<FreeformShapeDraft | null>(null)
  const draggingRef = useRef<FreeformPoint[] | null>(null)
  const overlayRef = useRef<HTMLDivElement>(null)

  const toSlidePoint = useCallback(
    (clientX: number, clientY: number): FreeformPoint => {
      const rect = overlayRef.current?.getBoundingClientRect()
      if (!rect || rect.width <= 0 || rect.height <= 0) return { x: 0, y: 0 }
      return {
        x: ((clientX - rect.left) / rect.width) * widthPx,
        y: ((clientY - rect.top) / rect.height) * heightPx,
      }
    },
    [widthPx, heightPx],
  )

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault()
        onCancel()
      } else if (e.key === 'Enter' && mode === 'shape' && draftRef.current) {
        e.preventDefault()
        const res = finishFreeformShape(draftRef.current)
        if (res) onCommit(res)
        else onCancel()
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [mode, onCommit, onCancel])

  const previewPath = useMemo(() => {
    if (mode === 'scribble') {
      if (scribblePts.length < 2) return ''
      return scribblePts
        .map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`)
        .join(' ')
    }
    if (!draft) return ''
    const parts: string[] = [`M ${draft.start.x.toFixed(1)} ${draft.start.y.toFixed(1)}`]
    for (const seg of draft.segments) {
      if (seg.kind === 'line') {
        parts.push(`L ${seg.to.x.toFixed(1)} ${seg.to.y.toFixed(1)}`)
      } else {
        for (const p of seg.points) parts.push(`L ${p.x.toFixed(1)} ${p.y.toFixed(1)}`)
      }
    }
    if (hoverPt && !draft.closed) {
      parts.push(`L ${hoverPt.x.toFixed(1)} ${hoverPt.y.toFixed(1)}`)
    }
    if (draft.closed) parts.push('Z')
    return parts.join(' ')
  }, [mode, draft, hoverPt, scribblePts])

  const handlePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return
    e.stopPropagation()
    const pt = toSlidePoint(e.clientX, e.clientY)
    if (mode === 'scribble') {
      draggingRef.current = [pt]
      setScribblePts([pt])
      return
    }
    if (!draftRef.current) {
      const next = startFreeformShape(pt)
      draftRef.current = next
      setDraft(next)
      draggingRef.current = [pt]
    } else {
      draggingRef.current = [pt]
    }
  }

  const handlePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const pt = toSlidePoint(e.clientX, e.clientY)
    if (mode === 'scribble') {
      if (!draggingRef.current) return
      draggingRef.current.push(pt)
      setScribblePts([...draggingRef.current])
      return
    }
    setHoverPt(pt)
    if (draggingRef.current) {
      draggingRef.current.push(pt)
    }
  }

  const handlePointerUp = (e: React.PointerEvent<HTMLDivElement>) => {
    if (!draggingRef.current) return
    e.stopPropagation()
    const pts = draggingRef.current
    draggingRef.current = null
    if (mode === 'scribble') {
      setScribblePts([])
      const res = finalizeFreeformScribble(pts)
      if (res) onCommit(res)
      else onCancel()
      return
    }
    const cur = draftRef.current
    if (!cur) return
    const endPt = toSlidePoint(e.clientX, e.clientY)
    const moved = Math.hypot(endPt.x - pts[0]!.x, endPt.y - pts[0]!.y)
    // First point down/up without drag only starts the draft.
    if (
      cur.segments.length === 0 &&
      moved <= 4 &&
      Math.hypot(endPt.x - cur.start.x, endPt.y - cur.start.y) <= 4
    ) {
      return
    }
    const next =
      pts.length >= 4 && moved > 8 ? addFreeformDragCurve(cur, pts) : addFreeformVertex(cur, endPt)
    draftRef.current = next
    setDraft(next)
    if (next.closed) {
      const res = finishFreeformShape(next, true)
      if (res) onCommit(res)
      else onCancel()
    }
  }

  const handleDoubleClick = (e: React.MouseEvent<HTMLDivElement>) => {
    if (mode !== 'shape' || !draftRef.current) return
    e.stopPropagation()
    const res = finishFreeformShape(draftRef.current)
    if (res) onCommit(res)
    else onCancel()
  }

  return (
    <div
      ref={overlayRef}
      data-testid="freeform-draw-overlay"
      data-mode={mode}
      style={{
        position: 'absolute',
        inset: 0,
        zIndex: 25,
        cursor: 'crosshair',
        touchAction: 'none',
      }}
      onPointerDown={handlePointerDown}
      onPointerMove={handlePointerMove}
      onPointerUp={handlePointerUp}
      onDoubleClick={handleDoubleClick}
    >
      <svg
        viewBox={`0 0 ${widthPx} ${heightPx}`}
        width="100%"
        height="100%"
        style={{ display: 'block', pointerEvents: 'none' }}
      >
        {previewPath && (
          <path
            d={previewPath}
            fill="none"
            stroke="var(--accent, currentColor)"
            strokeWidth={2}
            strokeLinejoin="round"
            strokeLinecap="round"
          />
        )}
        {mode === 'shape' && draft && (
          <circle cx={draft.start.x} cy={draft.start.y} r={4} fill="var(--accent, currentColor)" />
        )}
      </svg>
    </div>
  )
}
