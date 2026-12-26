import './motion.css'

export { shortFileError } from './file-error'
export {
  DEFAULT_EXIT_MS,
  usePresence,
  type PresenceResult,
  type PresenceState,
} from './use-presence'
export { publishViewState, type ViewStateHook } from './view-state'
export {
  SIDEBAR_MOTION_KEY,
  registerSidebarMotionTarget,
  type SidebarMotionRuntime,
  type SidebarMotionTarget,
} from './sidebar-motion'
export {
  SPRING_PRESETS,
  createAccentBarState,
  createEdgeState,
  edgeStateToRect,
  measureElementInContainer,
  prefersReducedMotion,
  retargetEdgeState,
  stepAsymmetricEdges,
  stepSpring1D,
  useSpringActiveGlide,
  useSpringHoverTrack,
  type AccentBarState,
  type AsymmetricEdgeState,
  type IndicatorRect,
  type Spring1DState,
  type SpringParams,
  type SpringPreset,
  type SpringPresetName,
  type UseSpringActiveGlideOptions,
  type UseSpringHoverTrackOptions,
} from './spring-indicator'
export {
  AI_CUSTOM_FONT_MAX_PX,
  AI_CUSTOM_FONT_MIN_PX,
  AI_FONT_BASE_PX,
  AI_FONT_SIZES,
  DEFAULT_AI_PANEL_PREFS,
  aiPanelFontPx,
  clampAiCustomFontSize,
  isAiFontSize,
  normalizeAiPanelPrefs,
  type AiFontSize,
  type AiPanelPrefs,
  type AiPanelSide,
} from './ai-panel-prefs'
export {
  ColorPicker,
  ColorPickerThemeContext,
  THEME_COLORS,
  THEME_COLOR_SHADES,
  STANDARD_COLORS,
  type ColorPickerProps,
  type ColorPickerStrings,
  type ColorSwatch,
  type ThemeColorPick,
  type ThemePaletteCell,
} from './color-picker'
export { installScreenTips } from './screentip'
export {
  installPopoverDismiss,
  pushEscapeLayer,
  useDismissablePopover,
  useEscapeLayer,
  useEscapeToClose,
  type PopoverDismissOptions,
} from './popover-dismiss'
export { Dropdown, type DropdownOption } from './dropdown'
export {
  FindPanel,
  type FindFocusRequest,
  type FindPanelStrings,
  type FindTarget,
} from './find-panel'
export { findInText, foldCase, isWordChar, type FindOptions } from './find-text'
export {
  useRibbonCollapse,
  RibbonCollapseButton,
  RibbonExpandButton,
  RibbonToggleButton,
  isRibbonCompactShortcut,
  isRibbonToggleShortcut,
  readRibbonCollapsed,
  readRibbonDensity,
  RIBBON_COMPACT_SHORTCUT,
  RIBBON_TOGGLE_SHORTCUT,
  type RibbonCollapse,
  type RibbonCollapseLabels,
  type RibbonDensity,
} from './ribbon-collapse'
export { RibbonEdgeScroll, ribbonEdges, type RibbonEdges } from './ribbon-edge-scroll'
export { ribbonMotionRunning, withRibbonMotion, type RibbonMotionSpec } from './ribbon-fit-motion'
export { IconSidebarCollapse, type IconProps } from './icons'
export { InkPenGlyph, type InkPenGlyphKind } from './ink-pen-glyph'
export { Markdown, type MarkdownNav } from './Markdown'
export {
  FILE_NAV_SCHEME,
  createFileNav,
  fileNavHref,
  parseFileNavHref,
  type FileNavTarget,
} from './file-nav'
export { isSymbolFontFamily } from './symbol-fonts'
export { suggestFileName, type SuggestFileNameOptions } from './ai-naming-client'
export {
  BUILTIN_FONT_FAMILIES,
  fontFamiliesFor,
  partitionFontFamilies,
  systemFamiliesBesidesCandidates,
} from './font-list'
export {
  WORDART_PRESETS,
  wordArtSolidColor,
  wordArtStrokePx,
  type WordArtPreset,
} from './wordart-presets'
export {
  SHAPE_GALLERY_GROUPS,
  ShapePreview,
  shapeClipCss,
  shapePreviewBox,
  shapePreviewPath,
  type ShapeGalleryGroup,
  type ShapeGalleryShape,
} from './shape-gallery'
export {
  CropDialog,
  CutoutDialog,
  cropEdgeArrowDelta,
  cropEdgeValue,
  cropImagePng,
  DEFAULT_CUTOUT_TOLERANCE,
  nudgeCropEdge,
  CROP_EDGES,
  CROP_EDGE_STEP,
  CROP_EDGE_STEP_COARSE,
  type CropEdge,
  type CropFractions,
  type ImageDialogLabels,
} from './image-dialogs'
export { CROP_EDGE_LABELS } from './strings-crop-edges'
export { ImageViewer, type ImageViewerLabels } from './image-viewer'
export { trapTab, useModalKeys } from './modal-keys'
export {
  removeBackground,
  sampleBackgroundColors,
  type CutoutResult,
  type PixelImage,
  type RGB,
} from './cutout'
export {
  encodeAutoSaveOverride,
  isAutoSaveDefault,
  NO_AUTO_SAVE_DEFAULT,
  resolveAutoSave,
  useAutoSavePref,
  type AutoSaveDefault,
  type AutoSaveDefaultApi,
} from './auto-save-pref'
export { useStorageFollow } from './storage-follow'
export {
  NOTCH,
  clampZoom,
  createWheelPager,
  createZoomWheelClassifier,
  notchStep,
  officeZoomStep,
  officeZoomStepPct,
  type ZoomWheelIntent,
} from './wheel-zoom'
export { useScrollWindow } from './scroll-window'
export { createImeEnterGuard, useImeEnterGuard, type ImeEnterGuard } from './ime-enter'
export { IS_MAC_PLATFORM, isCommandKey } from './command-key'
export {
  ExternalReloadToast,
  resolveExternalReloadLabel,
  type ExternalReloadToastProps,
} from './ExternalReloadToast'
export {
  diffBlockSnapshots,
  diffInlineText,
  tokenizeForDiff,
  type BlockChange,
  type BlockDiffResult,
  type InlineDeletion,
  type InlineRange,
  type RemovedBlockAnchor,
  type TextBlockSnapshot,
} from './external-change-diff'
export { BUILTIN_AI_ENABLED } from './builtin-ai'
export {
  MiniToolbar,
  computeMiniToolbarOpacity,
  computeMiniToolbarPosition,
  distanceToRect,
  type MiniToolbarAction,
  type MiniToolbarAnchorRect,
  type MiniToolbarButtonAction,
  type MiniToolbarCustomAction,
  type MiniToolbarDropdownAction,
  type MiniToolbarFadeOptions,
  type MiniToolbarPosition,
  type MiniToolbarPositionOptions,
  type MiniToolbarProps,
  type MiniToolbarSeparatorAction,
} from './MiniToolbar'
export {
  KeyTipBadge,
  useKeyTips,
  type KeyTipBadgeProps,
  type KeyTipItem,
  type KeyTipLevel,
  type UseKeyTipsOptions,
  type UseKeyTipsResult,
} from './KeyTips'
export {
  cyclePaneFocus,
  findFirstFocusable,
  isZoneVisible,
  usePaneCycle,
  type PaneCycleZone,
  type UsePaneCycleOptions,
  type UsePaneCycleResult,
} from './pane-cycle'
export {
  QAT_HISTORY_MAX_ITEMS,
  QatBar,
  readQatPinnedIds,
  useQatPrefs,
  writeQatPinnedIds,
  type QatBarLabels,
  type QatBarProps,
  type QatCommand,
  type QatPrefs,
} from './QatBar'
export {
  CommandSearchBox,
  searchCommands,
  type CommandSearchBoxProps,
  type CommandSearchItem,
  type CommandSearchMatch,
} from './CommandSearchBox'
