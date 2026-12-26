import { SheetsSelectionsService, type ISelectionWithStyle } from '@univerjs/sheets'
import { focusWorksheet } from './sheet-focus'
import { SHEET_ZOOM_BASE, clampZoomPercent, percentFromRatio, ratioFromPercent } from './zoom-range'
import {
  activateFormulaClosure,
  applyDefinedNames,
  applyWorkbookNotes,
  cellValueBounds,
  clearLazyState,
  columnLetter,
  disposeVisuals,
  ensureLazyRangeLoaded,
  formulaClosureStatus,
  journalRangeSnapshot,
  loadSnapshotIntoUniver,
  loadVisibleRange,
  getScrollAnchor,
  loadWorkbookSkeleton,
  matrixBounds,
  modelCellValue,
  navigateToAnchor,
  workbookStructureLocked,
  queueFormulaRecalc,
  queueSparklineInstall,
  resolveRenderedSheetId,
  recalcOverBudgetAtOpen,
  RECALC_MAX_FAILURES,
  queueVisualInstall,
  sheetOutline,
  univerDefinedNames,
  installFindRevealFix,
  installInjectorResolutionGuard,
  installWrapMeasureLifecycle,
  noteSidecarCrash,
} from './univer-sync'
import { readViewAnchor, resolveViewAnchor, showViewAnchor, type ViewAnchor } from './view-anchor'
import { installEditorScrollFollow } from './editor-scroll-follow'
import { installCellModeWatch, type CellMode } from './cell-mode'
import { installHeaderEcho } from './header-echo'
import { installGridGrowth } from './grid-growth'
import {
  HELD_FREEZE_MUTATION,
  installSplit,
  isViewSplit,
  type SplitController,
} from './sheet-split'
import {
  panesOfFreeze,
  pinnedColumnBand,
  pinnedPanes,
  pinnedRowBand,
  setSplitPanes,
} from './pinned-panes'
import { installVirtualScrollbar } from './virtual-scrollbar'
import { installFloatDomScrollbarClip } from './float-dom-scrollbar-clip'
// Excel's scrollbar rail; patched at import, before the first sheet renders
import './scrollbar-track'
import { installCanvasResize } from './canvas-resize'
import { pollUntilReady, runHeadlessRendererExport } from '@mifolio/electron-utils/headless-export'
import {
  commitActiveCellEditor,
  installJournalSuppressionUndoFilter,
  installLoadAutoHeightGate,
  journalSuppression,
  lazySheetMeta,
  lazySheetScreenExtent,
  pendingEditsForClose,
  type ActiveCellEditor,
  type ActiveWorkbook,
  type LazyWorkbookState,
  type UniverRuntime,
} from './univer-state'
import {
  hashSheetPassword,
  type SheetPasswordHash,
} from '@mifolio/xlsx-gateway/gateway/xlsx-protection-hash'
import { applyChangePlan, planFromOps, type OpExecutorContext } from './op-executor'
import { installSheetsMcpBridge, type McpSheetHandlers } from './mcp-bridge'
import { renameChartRefsForSheet } from './workbook-ops'
import {
  registerCellFontAliases,
  untilCellFontsLoaded,
  workbookFontFamilies,
} from './cell-font-fallback'
import { isNumericIdentifierText } from './cell-warning'
import { consumePendingUndoCarry } from './undo-carry'
import { createSaveGate, shouldRunSaveTick } from './save-scheduler'
import { useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import {
  ExternalReloadToast,
  publishViewState,
  useAutoSavePref,
  usePresence,
  useStorageFollow,
  ImageViewer,
} from '@mifolio/ui'
import { SheetsRightDrawer, useLastValue } from './SheetsMotion'

import {
  CellValueType,
  getNumfmtParseValueFilter,
  BooleanNumber,
  ICommandService,
  InterceptorEffectEnum,
  isRealNum,
  IUndoRedoService,
  IUniverInstanceService,
  LocaleType,
  mergeLocales,
  RANGE_TYPE,
  ThemeService,
  UniverInstanceType,
  type ICellData,
  type IRange,
  type IStyleData,
  type Workbook,
} from '@univerjs/core'
import { FormulaExecutedStateType, LexerTreeBuilder } from '@univerjs/engine-formula'
import { FindReplaceController, IFindReplaceService } from '@univerjs/find-replace'
import { ILayoutService } from '@univerjs/ui'
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting'
import UniverPresetSheetsConditionalFormattingEnUS from '@univerjs/preset-sheets-conditional-formatting/locales/en-US'
import '@univerjs/preset-sheets-conditional-formatting/lib/index.css'
import {
  INTERCEPTOR_POINT,
  SheetInterceptorService,
  SheetPermissionCheckController,
  UniverSheetsCorePreset,
} from '@univerjs/preset-sheets-core'
import UniverPresetSheetsCoreEnUS from '@univerjs/preset-sheets-core/locales/en-US'
import { UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation'
import UniverPresetSheetsDataValidationEnUS from '@univerjs/preset-sheets-data-validation/locales/en-US'
import '@univerjs/preset-sheets-data-validation/lib/index.css'
import { UniverSheetsDrawingPreset } from '@univerjs/preset-sheets-drawing'
import '@univerjs/preset-sheets-drawing/lib/index.css'
import { UniverSheetsFindReplacePreset } from '@univerjs/preset-sheets-find-replace'
import UniverPresetSheetsFindReplaceEnUS from '@univerjs/preset-sheets-find-replace/locales/en-US'
import '@univerjs/preset-sheets-find-replace/lib/index.css'
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter'
import UniverPresetSheetsFilterEnUS from '@univerjs/preset-sheets-filter/locales/en-US'
import '@univerjs/preset-sheets-filter/lib/index.css'
import { UniverSheetsNotePreset } from '@univerjs/preset-sheets-note'
import UniverPresetSheetsNoteEnUS from '@univerjs/preset-sheets-note/locales/en-US'
import '@univerjs/preset-sheets-note/lib/index.css'
import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort'
import UniverPresetSheetsSortEnUS from '@univerjs/preset-sheets-sort/locales/en-US'
import '@univerjs/preset-sheets-sort/lib/index.css'
import { UniverSheetsTablePreset, UniverSheetsTableUIPlugin } from '@univerjs/preset-sheets-table'
import UniverPresetSheetsTableEnUS from '@univerjs/preset-sheets-table/locales/en-US'
import '@univerjs/preset-sheets-table/lib/index.css'
import { greenTheme } from '@univerjs/themes'
import { createUniver } from './create-univer'
import { planFileTableRegistrations } from './file-tables'
import {
  createTableDefaultRange,
  handleTableDesignCommand,
  installTableAutoExpand,
  selectedTableEcho,
  selectedTableEquals,
  type SelectedTableRibbon,
  type TableDesignContext,
} from './table-design-actions'
import {
  areaToA1,
  fileTableArea,
  liveFileTables,
  optionsOfFileTable,
  optionsOfTableAdd,
  type AutoExpandTableDescriptor,
} from './table-design'

import { type WorkbookOperation } from '@mifolio/xlsx-gateway/domain/workbook-dsl'
import {
  ScrollToCellOperation,
  SelectionMoveType,
  ReorderRangeCommand,
  SetRangeValuesCommand,
  SetSelectionsOperation,
} from '@univerjs/sheets'
import {
  columnLabel,
  parseAddress,
  type RangeBounds,
} from '@mifolio/xlsx-gateway/domain/cell-address'
import { aggregateWorkbookRange } from './ai/aggregate-range'
import { collectCellFormulaTexts, quadraticFormulaError } from './formula-cost'
import {
  applyChartStateEdit,
  chartSupportsDataLabels,
  chartSupportsSeriesReplace,
  withDefaultBarLabels,
  type CellBounds,
} from '@mifolio/xlsx-gateway/domain/chart-visual'
import { InMemoryWorkbookAdapter } from '@mifolio/xlsx-gateway/domain/in-memory-workbook'
import { cfRuleUnsaveableReason, iconSetSaveable } from '@mifolio/xlsx-gateway/gateway/xlsx-cf'
import type { SheetRedactionState } from '@mifolio/xlsx-gateway/gateway/xlsx-redaction'
import { statesOnScreen } from './redact-marks-shift'
import { installLazyFindBridge } from './lazy-find'
import { startFullLoad, startProgressiveFullLoad } from './full-load'
import {
  autoFullLoadsAtOpen,
  opensInFormulaMode,
  progressiveFullLoadMode,
  workbookCellCounts,
} from './load-budget'
import { installReplaceAutoSearch } from './replace-autosearch'
import { FindReplacePanel } from './FindReplacePanel'
import { buildFormatReplacePatch, type CellFormatFilter } from './find-replace-session'
import {
  applyCustomSort,
  computeCustomSortOrder,
  type CustomSortAxisOption,
  type CustomSortSpec,
  type SortableCell,
} from './CustomSortDialog'
import {
  evaluateGoToSpecial,
  type GoToSpecialCriteria,
  type SpecialCellInfo,
  type SpecialSheetSnapshot,
} from './GoToDialog'
import { installBorderDragOps } from './border-drag-ops'
import { exportWorkbookPdf } from './pdf-export'
import { SpellingDialog } from './SpellingDialog'
import { SPELLCHECK_KEY, spellcheckEnabled, storeSpellcheckEnabled } from './spellcheck-pref'
import {
  installCrossHighlight,
  CROSS_HIGHLIGHT_STORAGE_KEY,
  loadCrossHighlightPreference,
  storeCrossHighlightPreference,
  type CrossHighlightHandle,
} from './cross-highlight'
import { installOutlineGutter, type OutlineGutterHandle } from './outline-gutter'
import {
  loadRowOutlines,
  outlineSummarySettings,
  showOutlineLevel,
  toggleOutlineGroup,
} from './outline-actions'
import { moveOutlineEntries, shiftOutlineEntries } from './outline-model'
import type { ApplyOutcome, ChangePlan } from '@mifolio/xlsx-gateway/domain/workbook.types'
import type { ActiveSheetInfo } from './ai/tools'
import { selectWorkbookRange } from './ai/workbook-search'
import { ImportProgressCard } from './ImportProgressCard'
import { useImportProgress } from './import-progress'
import {
  a1RangeToTarget,
  planTableRefresh,
} from '@mifolio/xlsx-gateway/gateway/xlsx-connection-refresh'
import type {
  WorkbookConnection as QueryConnection,
  ExternalLinkOps,
  ExternalLinkRow,
  MenuAction,
  RecoveryPromptPayload,
  WorkbookFile,
  WorkbookVisualObject,
} from '../shared/desktop-api'
import type { StructuralJournalOp } from './edit-journal'
import {
  AUTO_FILL_COMMAND,
  AUTO_FULL_LOAD_DELAY_MS,
  AXIS_ATTR_MUTATIONS,
  BLOCKED_COMMAND_PATTERN,
  CF_MUTATIONS,
  CF_RULE_COMMAND_PATTERN,
  COPY_SHEET_COMMAND,
  DEFINED_NAME_MUTATIONS,
  DV_EDIT_COMMAND_PATTERN,
  DV_MUTATIONS,
  EMPTY_CHART_EDITS,
  FILTER_COMMAND_PATTERN,
  FILTER_MUTATIONS,
  initialSnapshot,
  MERGE_MUTATIONS,
  MOVE_RANGE_COMMAND,
  RANGE_SHIFT_COMMAND_PATTERN,
  MOVE_ROWS_COMMAND,
  MOVE_ROWS_MUTATION,
  MOVE_RANGE_MUTATION,
  NOTE_MUTATIONS,
  pixelsToCharacterWidth,
  REMOVE_NUMFMT_MUTATION,
  REORDER_RANGE_MUTATION,
  ROW_COLUMN_MUTATIONS,
  SET_FROZEN_MUTATION,
  SET_NUMFMT_MUTATION,
  SET_RIGHT_TO_LEFT_MUTATION,
  TOGGLE_GRIDLINES_MUTATION,
  SET_ZOOM_OPERATION,
  SET_ZOOM_COMMAND,
  OPEN_FILTER_PANEL_OPERATION,
  SET_RANGE_VALUES_MUTATION,
  SET_RANGE_VALUES_COMMAND,
  SHEET_LIFECYCLE_MUTATIONS,
  SORT_COMMAND_PATTERN,
  STRUCTURAL_EDIT_COMMAND_PATTERN,
  STRUCTURE_LOCK_COMMANDS,
} from './app-constants'
import {
  fullLoadGate,
  largestRangeCells,
  rangeHasStreamedFormulas,
  reorderCommandRanges,
  reorderGate,
} from './reorder-gate'
import {
  getActiveSheetInfo as getActiveSheetInfoImpl,
  readCells as readCellsImpl,
  type WorkbookReadContext,
} from './ai/workbook-readers'
import { NO_REDACTIONS, type RedactionIndex } from './ai/redact'
import { redactionSessionFor } from './ai/redact-load'
import { hasPendingRedactionChange, indexFor } from './redact-actions'
import {
  getSourceRange as getSourceRangeImpl,
  handleCreatePivot as handleCreatePivotImpl,
  handleCreateSlicer as handleCreateSlicerImpl,
  handleEditPivotApply as handleEditPivotApplyImpl,
  handlePivotDrillDown as handlePivotDrillDownImpl,
  handleRefreshPivot as handleRefreshPivotImpl,
  handleCreateTimeline as handleCreateTimelineImpl,
  handleRemoveSlicer as handleRemoveSlicerImpl,
  handleRemoveTimeline as handleRemoveTimelineImpl,
  handleSlicerSelectAll as handleSlicerSelectAllImpl,
  handleSlicerToggle as handleSlicerToggleImpl,
  handleTimelineRange as handleTimelineRangeImpl,
  isSelectionInPivot as isSelectionInPivotImpl,
  pivotEditInitial as pivotEditInitialImpl,
  pivotFieldMembers as pivotFieldMembersImpl,
  pivotFieldOptions as pivotFieldOptionsImpl,
  pivotSelectionKey as pivotSelectionKeyImpl,
  restoreSlicerPanels,
  syncPivotRegistryForSheet as syncPivotRegistryForSheetImpl,
  type PivotActionContext,
  type PivotEditContext,
  type SlicerPickerState,
  type TimelinePickerState,
} from './pivot-actions'
import { clearRegisteredPivotTables } from './pivot-engine'
import type { ChartRecommendations } from '@mifolio/xlsx-gateway/domain/chart-recommend'
import {
  cellAtClientPoint,
  handleInsertChart as handleInsertChartImpl,
  handleInsertEquation as handleInsertEquationImpl,
  handleInsertIcon as handleInsertIconImpl,
  handleInsertPictureFile,
  handleInsertScreenshot,
  handleRecommendedCharts as handleRecommendedChartsImpl,
  type VisualActionContext,
} from './visual-actions'
import {
  activeCellLabel as activeCellLabelImpl,
  consolidateDefaultReference as consolidateDefaultReferenceImpl,
  goToReference as goToReferenceImpl,
  handleApplyAdvancedFilter as handleApplyAdvancedFilterImpl,
  handleCreateConsolidate as handleCreateConsolidateImpl,
  handleCreateSubtotal as handleCreateSubtotalImpl,
  handleInsertSymbol as handleInsertSymbolImpl,
  listDefinedNames as listDefinedNamesImpl,
  type DataToolsContext,
} from './data-tools-actions'
import { installTsvClipboardFix } from './clipboard-tsv'
import { installFilteredCopyHook } from './filtered-copy'
import { installSortFormulaRefs } from './sort-formula-refs'
import { installFilterRangeOutlineSuppression } from './filter-range-outline'
import { createSheetTabActions, installSheetGroupEditing } from './sheet-tab-actions'
import { installVeryHiddenSheetGuard } from './very-hidden-sheets'
import { installFormulaBarAutosize } from './formula-bar-autosize'
import { installFormulaBarSurface } from './formula-bar-surface'
import {
  createFunctionArgumentsHost,
  installFxButtonHook,
  installWorkbookPickRelay,
} from './function-arguments-runtime'
import {
  applyShowFormulasView,
  formulaViewSheets,
  installFormulaTextInterceptor,
  installFormulaViewInterceptor,
} from './formula-view'
import { installCachedValueFallbackInterceptor } from './formula-cached-fallback'
import { readLiveFunctionInfos } from './function-catalog'
import { installSupportedFunctionProbe } from './function-registry-probe'
import { installCellFilenameFunction } from './cell-function'
import { installRightToLeftCommand, refreshSheetRender, sheetIsRightToLeft } from './sheet-rtl-view'
import { installFormulaLexerFix } from './formula-lexer-fix'
import { installErrorValueAlignment } from './error-value-align'
import { installFormulaNewlineDisplay } from './formula-newline-display'
import { installCfDisplayKeyCompare } from './cf-duplicate-key'
import { installCfFormulaFold } from './cf-formula-fold'
import { installSheetRenameFix } from './sheet-rename-fix'
import { installArrowCollapse } from './arrow-collapse-fix'
import {
  effectiveSheetProtection,
  fileSheetProtection,
  installSheetProtectionGuard,
  setProgressivePreviewEditable,
} from './sheet-protection'
import type { SheetProtectionAllow } from '@mifolio/xlsx-gateway/gateway/xlsx-protection'
import { installCtrlDragFill } from './ctrl-drag-fill'
import { installContextSubmenuReopenFix } from './context-submenu-reopen-fix'
import { installContextSubmenuSwitch } from './context-submenu-switch'
import { installMenuInputEnter } from './menu-input-enter'
import { installCellContextMenu, registerInsertClipboardCellsOpener } from './cell-context-menu'
import { applyInsertClipboardCells } from './insert-clipboard-cells'
import { installClipboardAnchorTile } from './clipboard-anchor-tile'
import { installSelectionWrapGuard } from './selection-wrap-fix'
import { sharedFormulaResolverFor } from './shared-formula-journal'
import { installCellClipAnchorFix } from './cell-clip-anchor-fix'
import { installBorderOverflowExclusionFix } from './border-overflow-exclusion'
import { installCfEmptySheetFastPath } from './cf-empty-fast-path'
import { installOtherFormulaAnchor } from './other-formula-anchor'
import { installMergeBorderFix } from './merge-border-fix'
import { installThickBorderFix } from './thick-border-fix'
import { installCenterContinuousRender } from './center-continuous'
import { installExcelFilterButton } from './filter-button-excel-style'
import {
  extendLargeFilterRange,
  filterModelFor,
  setLargeFilterCriteria,
  isLargeFilterSheet,
  largeFilterAction,
} from './large-filter'
import { resetLargeFilter } from './large-filter-state'
import { prepareLargeFilterPanel, streamedFilterTarget } from './LargeFilterPanel'
import { installForceStringMarkGate, installLongTextRender } from './long-text-render'
import { installAutofitWrapBudget } from './autofit-wrap-budget'
import { installAutofitLinePitch } from './autofit-line-pitch'
import {
  installHeaderUnhideDebounce,
  installRangeThemeVisibilityGate,
  installSparseRowGeometry,
} from './load-perf-patches'
import { installSparseSheetRender } from './sparse-sheet-render'
import { installCopyAnimationIdle } from './copy-animation-idle'
import { installNumberAsTextAlertSeverity } from './number-as-text-alert'
import { installFormulaStreamHold } from './formula-stream-hold'
import { installRichTextBidiFix } from './rich-text-bidi-fix'
import { installRtlTextDirectionFix } from './rtl-text-fix'
import { installRtlGridMirror } from './rtl-grid-mirror'
import { installGridlinePrecision } from './gridline-precision'
import { installExcelSelectionBorder } from './selection-border'
import { installDeferredVerticalThumb } from './vertical-thumb-scroll'
import { installVertAlignRender } from './vert-align-render'
import { installMultiRowAutofit } from './autofit-multi-row'
import { registerExcelJumpNav } from './excel-jump-nav'
import { registerEditorWordJump } from './editor-word-jump'
import { registerExcelShortcuts } from './excel-shortcuts'
import { InsertDeleteCellsDialog } from './InsertDeleteCellsDialog'
import { runCellsChoice } from './insert-delete-cells'
import type { CellsMode } from './insert-delete-cells'
import { installFormatPainter } from './format-painter'
import { installCopyMaterialize } from './copy-materialize'
import {
  applyPasteSpecial,
  installPastePopupShortcuts,
  readPasteSpecialSource,
  type PasteSpecialOptions,
  type PasteSpecialSource,
} from './paste-special'
import { installStatusBarFileStats } from './statusbar-file-stats'
import { installStreamedColumnWidth } from './streamed-column-width'
import {
  installStatusBarStatsFilter,
  STATUS_BAR_STATS_STORAGE_KEY,
  readStatusBarFuncs,
  toggleStatusBarFunc,
  writeStatusBarFuncs,
  type StatusBarFunc,
  type StatusBarStatsFilter,
} from './status-bar-stats'
import {
  applyUniverLocale,
  hideFromAiLocale,
  insertRowsBelowLocale,
  numberAsTextAlertLocale,
} from './univer-locales'
import { installRuleDetail } from './univer-rule-detail'
import { installActiveCellDataValidationChrome } from './data-validation-dropdown'
import { installInvalidDataMarkerSuppression } from './data-validation-marker'
import { installThreadedCommentAffordances, type ThreadHover } from './threaded-comment-marker'
import { threadPane, threadStore } from './threaded-comments'
import { ThreadHoverCard, ThreadedCommentsPane } from './ThreadedCommentsPane'
import { NotePictureHoverCard, NotePicturesPane } from './NotePicturesPane'
import { installNotePopupCard, type NotePopupCard } from './note-hover-card'
import { collectNotePictures, type NotePicture, type PendingNotePicture } from './note-pictures'
import { handleRemoveNotePicture } from './note-picture-actions'
import { installFormulaNullResultFix } from './formula-null-result'
import { installFormulaParity } from './excel-parity'
import { installExcelSortOrder } from './excel-parity/sort-order'
import { installLoadBaseline } from './excel-parity/load-baseline'
import { installExcelInputParity } from './excel-input-parity'
import { installExcelAutoComplete } from './excel-autocomplete'
import { installSelectionModes, type SelectionExtensionMode } from './selection-modes'
import { installExcelAutofillParity } from './excel-parity/autofill-parity'
import { regionalCurrency, regionalLongDatePattern } from './regional-format'
import { installDayFirstDateEntry } from './date-entry-runtime'
import { onNumberSeparatorsChange } from './number-separators'
import { installNumberSeparators } from './number-separators-runtime'
import { installLeadingSignFormula } from './leading-sign-formula-runtime'
import { installGraphemeDelete } from './delete-grapheme'
import { repaintCellText } from './display-repaint'
import { installNumberFormatFix } from './numfmt-fix'
import { installIfsEmptySetFix } from './ifs-empty-set'
import { installExcel365Aggregators } from './excel-365-aggregators'
import { installExcel365Functions } from './excel-365-functions'
import { installFormulaLocaleCoercion } from './formula-locale-coercion'
import { installCriteriaCompareCacheFix } from './criteria-compare-cache'
import { installRateFallback } from './rate-function'
import { installLookupArrayVectorFix } from './lookup-vector'
import {
  handleRibbonCommand as handleRibbonCommandImpl,
  type RibbonCommandContext,
} from './ribbon-actions'
import {
  handleApplyHeaderFooter as handleApplyHeaderFooterImpl,
  handleExportPdf as handleExportPdfImpl,
  handlePageLayoutCommand as handlePageLayoutCommandImpl,
  openPrintPreviewHost,
  type PrintPreviewHost,
  type PageLayoutContext,
} from './page-layout-actions'
import {
  DeviceInputEventType,
  IRenderManagerService as PageLayoutRenderManager,
} from '@univerjs/engine-render'
import { assemblePrintHtml, PrintError } from './print-html'
import type {
  HeaderFooterSection,
  HeaderFooterZone,
  PageLayoutHeaderFooter,
  PageLayoutResult,
} from './PageLayoutView'
import { usePageLayout } from './use-page-layout'
import {
  csvNeutralizeFormulasEnabled,
  handleExportCsv as handleExportCsvImpl,
  type CsvExportContext,
} from './csv-export'
import { effectivePageBreaks, installPageBreakPreview } from './page-break-preview'
import { mapProtectedRanges } from './protected-ranges'
import { handleSave as handleSaveImpl, type SaveContext, type SaveOutcome } from './save-actions'
import {
  applyChartEdit as applyChartEditImpl,
  applyShapeEdit as applyShapeEditImpl,
  flushPendingChartDataSync,
  queueChartDataSync as queueChartDataSyncImpl,
  queueChartRefResync,
  readChartVector as readChartVectorImpl,
  type VisualSyncContext,
} from './visual-edit-sync'
import { formulaResultSyncBounds } from './chart-sync-pending'
import {
  frameChangeEdit,
  handleVisualCommand,
  liveVisual,
  visualFrameInfo,
  type VisualArrangeContext,
  type VisualDialogKind,
} from './visual-arrange-actions'
import { VisualDialog, type SizeDialogResult } from './VisualDialogs'

import {
  cellImageAddAt,
  createEditJournal,
  fileCellImageAt,
  isSheetRemoved,
  hyperlinkEditAt,
  journalHasEdits,
  journalSize,
  recordCfChange,
  recordPageSetup,
  recordDefinedNamesChange,
  recordDvChange,
  recordNoteChange,
  recordProtectedRangesChange,
  recordFilterChange,
  recordRemoveNumfmt,
  recordSetNumfmt,
  recordSetRangeValues,
  recordSheetHidden,
  recordSheetTabColor,
  recordSheetDuplicate,
  recordSheetInsert,
  recordSheetOrderChange,
  recordSheetRemove,
  recordSheetRename,
  recordStructuralOp,
  shiftVisualForStructuralOp,
} from './edit-journal'
import { shiftPinnedCells } from './formula-closure'
import { getLang, t } from './i18n/locale'
import { lastSurvivingScreenLine, netAxisDelta, screenToFile } from './view-transform'
import { selectionFormatEquals, toSelectionFormat, type SelectionFormat } from './selection-format'
import { ExcelShell, type SelectedShapeRibbon } from './ExcelShell'
import { RecoveryDialog } from './RecoveryDialog'
import { EncryptedWorkbookPasswordDialog } from './EncryptedWorkbookPasswordDialog'
import { ChangeWorkbookPasswordDialog } from './ChangeWorkbookPasswordDialog'
import { ToastHost } from './toast'
import { showToast } from './toast-bus'
import { AdvancedFilterDialog, type AdvancedFilterColumn } from './AdvancedFilterDialog'
import { EquationDialog } from './EquationDialog'
import { IconsDialog } from './IconsDialog'
import { RecommendedChartsDialog } from './RecommendedChartsDialog'
import { installPictureTransfer } from './picture-paste'
import { installCellImageClear } from './cell-image-clear'
import { installCellImageEditGuard, installCellImagePreview } from './cell-image-preview'
import { installWheelZoomSteps } from './wheel-zoom'
import { ScreenshotDialog } from './ScreenshotDialog'
import { SymbolDialog } from './SymbolDialog'
import {
  applyWorkbookCalcOptions,
  calculateFullRebuild,
  calculateNow,
  calculateSheet,
  DEFAULT_ITERATIVE_CALC,
  getCalculationMode,
  getIterativeCalcSettings,
  getWorkbookCalcOptionsForSave,
  normalizeIterativeCalcSettings,
  setCalculationMode,
  setIterativeCalcSettings,
  type CalcMode,
  type IterativeCalcSettings,
} from './calc-options'
import {
  makeFormulaError,
  type EvaluateFormulaResolver,
  type FormulaValue,
} from './evaluate-formula'
import {
  collectDependentsMultiLevel,
  collectPrecedentsMultiLevel,
  CrossSheetTracePicker,
  installTraceArrows,
  type CrossSheetTraceRef,
} from './trace-arrows'
import { applyFillSeries, fillSeriesContext } from './fill-series-apply'
import { solveGoalSeek } from './goal-seek'
import { applyDataTable } from './data-table'
import {
  awaitFormulaValues,
  clearVerifiedFormulaValues,
  formulaTargetsFromOps,
  rememberFormulaValue,
} from './formula-values'
import { SlicerFieldPicker, SlicerPanels, type SlicerUiState } from './SlicerPanel'
import { WatchWindowPanel, watchKey, type WatchCell, type WatchRowValue } from './WatchWindowPanel'
import { ExternalLinksPanel } from './ExternalLinksPanel'
import { breakExternalLinkFlow, updateExternalLinksFlow } from './external-links-flow'
import { externalFileTarget } from './external-link-target'
import { applyExternalLinkValues, journalExternalLinkLiterals } from './univer-sync'
import { TimelineFieldPicker, TimelinePanels, type TimelineUiState } from './TimelinePanel'
import type { DefinedNameAction, DefinedNameRow } from './NameManagerDialog'
import { workbookMediaDataUrl } from './workbook-media'
import {
  clearVisualSelection,
  convertibleType,
  getChartElementSelection,
  installWorkbookVisuals,
  isVisualDragActive,
  setChartDialogListener,
  setVisualCommandListener,
  setVisualSelectionListener,
  subscribeChartElementSelection,
  type ChartDialogKind,
  type ChartEditData,
  type ChartVectorRead,
  type ShapeEditChanges,
  isEditableFileVisual,
  isEditableShape,
} from './WorkbookVisuals'
import { ChartFormatPane, SelectDataDialog } from './ChartPanels'
import { handleSheetsControl, type ControlRequest } from './control'

// Source sheet id of an in-flight copy-sheet command; the next insert-sheet
// mutation is that copy and must journal as a duplicate, not a blank add.
let pendingCopySource: string | undefined

/// Plain text of a rich-text cell: neither the raw model nor the view model
/// materializes a v for those — the text lives in the p document. The
/// document-terminating \r\n is stripped (it would break wholeCell matches)
/// and in-document paragraph breaks (\r) become \n, matching extractRichText
/// and the text users actually type.
/// Interceptors run on every cell read (each frame per visible cell, plus
/// every streamed chunk), and numfmt's date/time parser is slow on long
/// strings, so classify each distinct string once. No date, time or number
/// literal is longer than 64 characters.
const dateTextKinds = new Map<string, 'date-like' | 'text'>()
function dateTextKind(value: string): 'date-like' | 'text' {
  if (value.length > 64) return 'text'
  const cached = dateTextKinds.get(value)
  if (cached) return cached
  let kind: 'date-like' | 'text' = 'text'
  if (isNumericIdentifierText(value)) kind = 'date-like'
  else if (!isRealNum(value)) {
    const parsed = getNumfmtParseValueFilter(value)
    if (parsed?.z && /[ymdhs]/i.test(parsed.z)) kind = 'date-like'
  }
  if (dateTextKinds.size >= 50_000) dateTextKinds.clear()
  dateTextKinds.set(value, kind)
  return kind
}

export function App({
  queuedWorkbookAtBoot = false,
}: {
  queuedWorkbookAtBoot?: boolean
}): React.JSX.Element {
  const adapterRef = useRef(new InMemoryWorkbookAdapter(initialSnapshot))
  const univerRef = useRef<UniverRuntime | null>(null)
  const lazyWorkbookRef = useRef<LazyWorkbookState | null>(null)
  /**
   * The cells the reader withheld from the model, read once per open (see the
   * `readWorkbookRedactions` call in openLazyWorkbook). A ref rather than
   * state: the readers ask about it per cell and nothing renders from it, and
   * the marks the user adds later replace it through the same ref.
   */
  const redactionIndexRef = useRef<RedactionIndex | null>(null)
  /**
   * The same marks, in the shape the save takes (keyed by sheet name, as the
   * package part is). Held here so a save can carry them even when nothing
   * else in the journal is dirty — a workbook whose only pending change is a
   * newly withheld cell is still a workbook that must be saved.
   */
  const redactionStatesRef = useRef<readonly SheetRedactionState[]>([])
  /**
   * What the part held when this workbook was opened. A mark added or cleared
   * since then is a pending change the edit journal never sees, and the save
   * ticks below decide whether there is anything to write from that journal
   * alone — so without this a workbook whose only edit is a withheld cell
   * would never autosave, and closing the tab would drop the mark silently.
   */
  const loadedRedactionStatesRef = useRef<readonly SheetRedactionState[] | null>(null)
  /**
   * True when the reader's marks differ from what the file was opened with.
   *
   * Compares the two shapes as text: the marks are a handful of rectangles, and
   * a stable serialization is both simpler and stricter than a field-by-field
   * walk — a mark that moved by one row is a change, and both sides serialize
   * in the same order, so the comparison is exact.
   */
  function redactionsPendingSave(): boolean {
    const loaded = loadedRedactionStatesRef.current
    return loaded !== null && hasPendingRedactionChange(redactionStatesRef.current, loaded)
  }
  /// Univer undo/redo stack occupancy (subscribed at mount): drives the QAT buttons & history dropdown
  const [univerHist, setUniverHist] = useState<{
    canUndo: boolean
    canRedo: boolean
    undoStack: readonly string[]
    redoStack: readonly string[]
  }>({ canUndo: false, canRedo: false, undoStack: [], redoStack: [] })
  /// Set once Univer boots; mounts the app's Excel-style Find & Replace panel.
  const [findReplaceService, setFindReplaceService] = useState<IFindReplaceService | null>(null)
  const [threadHover, setThreadHover] = useState<ThreadHover | null>(null)
  /// The note popup that is up and carries a picture (see note-hover-card.ts).
  const [notePopupCard, setNotePopupCard] = useState<NotePopupCard | null>(null)
  const getRuntime = useCallback(() => univerRef.current, [])
  /// True while Univer's in-cell editor is open (AutoSave must not save-reload then).
  const editingCellRef = useRef(false)
  const visualDisposablesRef = useRef<{ dispose(): void }[]>([])
  const traceArrowsRef = useRef<{ disposables: { dispose(): void }[]; nextId: number }>({
    disposables: [],
    nextId: 0,
  })
  const traceDepthRef = useRef<{
    sheetId: string
    row: number
    column: number
    kind: 'precedents' | 'dependents'
    depth: number
  } | null>(null)
  const [crossSheetTraceRefs, setCrossSheetTraceRefs] = useState<
    readonly CrossSheetTraceRef[] | null
  >(null)
  const groupedSheetIdsRef = useRef<readonly string[]>([])
  /// Page Break Preview overlay layers per sheet; the sheet-id set drives the
  /// ribbon echo, the ref owns the float DOM disposables.
  const [pageBreakPreviewSheets, setPageBreakPreviewSheets] = useState<ReadonlySet<string>>(
    new Set(),
  )
  const [printHost, setPrintHost] = useState<PrintPreviewHost | null>(null)
  const pageBreakLayersRef = useRef<Map<string, { dispose(): void }[]>>(new Map())
  const pageBreakIdRef = useRef(0)
  /// App-level setting, Excel-style: not stored in the file, kept across
  /// workbook switches.
  const [formulaBarVisible, setFormulaBarVisible] = useState(true)
  /// Cross-highlight ("reading mode") of the active row/column, persisted in
  /// localStorage like the auto-save flag; off until the user opts in.
  const [crossHighlightVisible, setCrossHighlightVisible] = useState(loadCrossHighlightPreference)
  // another Sheets window's toggle applies here too
  useStorageFollow(CROSS_HIGHLIGHT_STORAGE_KEY, () =>
    setCrossHighlightVisible(loadCrossHighlightPreference()),
  )
  /// Spelling preference (Review ▸ Proofing / F7), docs' spellcheck-pref shape:
  /// localStorage-backed, default on. Session Ignore-All words ride along and
  /// live for the app session — docs scopes them to the open document, sheets
  /// keeps one renderer session, the white-list is harmless across files.
  const [spellcheckOn, setSpellcheckOn] = useState(spellcheckEnabled)
  // another Sheets tab's toggle: follow it now. The threaded-comment composer
  // reads the key on every render, so a stale copy here made the two disagree
  // until the composer flipped mid-typing.
  useStorageFollow(SPELLCHECK_KEY, () => setSpellcheckOn(spellcheckEnabled()))
  const [spellDialogOpen, setSpellDialogOpen] = useState(false)
  const spellSessionIgnoredRef = useRef<Set<string>>(new Set())
  const crossHighlightRef = useRef<CrossHighlightHandle | null>(null)
  const outlineGutterRef = useRef<OutlineGutterHandle | null>(null)
  const visualInstallTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const sparklineDisposablesRef = useRef<{ dispose(): void }[]>([])
  const sparklineTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const visualViewportKeyRef = useRef('')
  const demoVisualDisposablesRef = useRef<{ dispose(): void }[]>([])
  const demoVisualInstallTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const [_revision, setRevision] = useState(0)
  const [workbookFile, setWorkbookFile] = useState<WorkbookFile | null>(null)
  /// The workbook's refreshable data connections (web queries for now).
  const [queryConnections, setQueryConnections] = useState<QueryConnection[]>([])
  const [pendingEdits, setPendingEdits] = useState(0)
  const pendingEditsRef = useRef(0)
  pendingEditsRef.current = pendingEdits
  const [externalReloadedAt, setExternalReloadedAt] = useState<number | null>(null)
  /// The note-picture lookup reads the file through a ref: the hover-card
  /// install lives once per runtime while the file changes across loads.
  const workbookFileRef = useRef<WorkbookFile | null>(null)
  useEffect(() => {
    workbookFileRef.current = workbookFile
  }, [workbookFile])
  // The card follows the note it belongs to: a file reload that drops the
  // picture (or drops the note) takes the card with it.
  useEffect(() => {
    setNotePopupCard((card) => {
      if (!card) return null
      const fresh = notePictureAt(card.sheetId, card.row, card.column)
      return fresh ? { ...card, picture: fresh } : null
    })
  }, [workbookFile, pendingEdits])
  const [activeSheetId, setActiveSheetId] = useState<string | null>(null)
  // The close guard lives in the main process; keep it fed with the badge count.
  useEffect(() => {
    window.desktopApi?.notifyPendingEdits?.(
      pendingEditsForClose(pendingEdits, editingCellRef.current),
    )
  }, [pendingEdits])
  const [autoSave, setAutoSave] = useAutoSavePref('ai-sheets-auto-save', window.desktopApi)
  // Ref mirror for callbacks captured when an AI run starts
  const autoSaveRef = useRef(autoSave)
  autoSaveRef.current = autoSave
  const saveGateRef = useRef(createSaveGate())
  // AutoSave tick (docs/slides parity): every 30 s and on window blur, flush
  // pending edits of the open workbook. The journal is read at tick time so
  // the interval stays stable; demo mode has no backing file and is skipped.
  useEffect(() => {
    if (!autoSave) return
    const tick = () => {
      const state = lazyWorkbookRef.current
      // Never while the in-cell editor is open (saving reloads the workbook
      // and would wipe the edit), never for converted .xls imports whose
      // first save opens a Save As dialog (a new unsaved workbook saves its
      // backing file quietly instead), and never for CSV sessions —
      // AutoSave would silently flatten the user's file.
      if (
        !state ||
        !shouldRunSaveTick({
          saveInFlight: saveGateRef.current.busy,
          hasWorkbook: true,
          journalEmpty: journalSize(state.editJournal) === 0,
          redactionsPendingSave: redactionsPendingSave(),
          editingCell: editingCellRef.current,
          needsSaveAsNotUnsavedNew: Boolean(state.file.needsSaveAs) && !state.file.unsavedNew,
          isCsv: state.file.csvPath !== undefined,
          kind: 'save',
          restoredFromRecovery: false,
          automaticRecoveryDisabled: false,
        })
      )
        return
      void handleSaveRef.current('save', true, undefined, undefined, 'keep')
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [autoSave])

  // Crash-recovery copy: independent of the AutoSave pill — a dirty
  // workbook gets a real .xlsx copy under userData every 30 s, so a force-quit or a
  // renderer crash no longer costs everything since the last manual save. A normal
  // save removes the copy; reopening a file whose copy is newer offers Restore.
  useEffect(() => {
    const tick = () => {
      const state = lazyWorkbookRef.current
      // The in-cell editor's pending text is not in the journal yet, a
      // converted import has no original file to recover into, and a restored
      // recovery session is backed by the recovery copy itself.
      if (
        !state ||
        !shouldRunSaveTick({
          saveInFlight: saveGateRef.current.busy,
          hasWorkbook: true,
          journalEmpty: journalSize(state.editJournal) === 0,
          redactionsPendingSave: redactionsPendingSave(),
          editingCell: editingCellRef.current,
          needsSaveAsNotUnsavedNew: Boolean(state.file.needsSaveAs) && !state.file.unsavedNew,
          isCsv: state.file.csvPath !== undefined,
          kind: 'recovery',
          restoredFromRecovery: state.file.restoredFromRecovery === true,
          automaticRecoveryDisabled: state.file.automaticRecoveryDisabled === true,
        })
      )
        return
      void handleSaveRef.current('recovery')
    }
    const id = window.setInterval(tick, 30_000)
    return () => window.clearInterval(id)
  }, [])
  const [recoveryPrompt, setRecoveryPrompt] = useState<RecoveryPromptPayload | null>(null)
  useEffect(
    () => window.desktopApi?.onRecoveryPrompt?.((prompt) => setRecoveryPrompt(prompt)) ?? undefined,
    [],
  )
  /// Streaming-mode filter gate: the filter panel builds
  /// value counts from whatever happens to be loaded and the apply command is
  /// cancelled, so instead of a silent no-op the user gets an explicit offer
  /// to fully load the workbook first.
  const [fullLoadPrompt, setFullLoadPrompt] = useState<'ask' | 'tooLarge' | null>(null)
  const [encryptedPasswordPrompt, setEncryptedPasswordPrompt] = useState<{
    readonly error: string | null
    readonly resolve: (password: string | null) => void
  } | null>(null)
  const requestEncryptedWorkbookPassword = (error: string | null): Promise<string | null> =>
    new Promise((resolve) => setEncryptedPasswordPrompt({ error, resolve }))
  const answerEncryptedWorkbookPassword = (password: string | null): void => {
    const prompt = encryptedPasswordPrompt
    setEncryptedPasswordPrompt(null)
    prompt?.resolve(password)
  }
  const [changeWorkbookPasswordOpen, setChangeWorkbookPasswordOpen] = useState(false)
  const [message, setMessage] = useState(t('appReadyInitial'))
  const [cellMode, setCellMode] = useState<CellMode>('ready')
  const [selectionMode, setSelectionMode] = useState<SelectionExtensionMode>('none')
  const sheetTabActions = useMemo(
    () => createSheetTabActions({ univerRef, lazyWorkbookRef, notify: setMessage }),
    [],
  )
  /// how far a delimited import (a .csv/.tsv opened as a workbook) is; null
  /// when no import is running
  const importProgress = useImportProgress()
  const [openingWorkbook, setOpeningWorkbook] = useState(
    () =>
      queuedWorkbookAtBoot ||
      new URLSearchParams(window.location.search).get('openingWorkbook') === '1',
  )
  const [emptyCsvNotice, setEmptyCsvNotice] = useState(false)
  const [progressivePreview, setProgressivePreview] = useState<
    'appReadOnlyIndexing' | 'appReadOnlyMetadataFailed' | null
  >(null)
  const previewLock = useRef<string | null>(null)
  const lastPreviewToast = useRef(0)
  const installingFileSkeleton = useRef(false)
  /// Zoom of the active sheet in percent, echoed by the status-bar slider.
  const [zoomPercent, setZoomPercent] = useState(100)
  const [statusBarFuncs, setStatusBarFuncs] = useState<readonly StatusBarFunc[]>(() =>
    readStatusBarFuncs(localStorage),
  )
  const statusBarFuncsRef = useRef(statusBarFuncs)
  const statusBarStatsFilterRef = useRef<StatusBarStatsFilter | null>(null)
  const toggleStatusBarStat = (func: StatusBarFunc): void => {
    const next = toggleStatusBarFunc(statusBarFuncsRef.current, func)
    statusBarFuncsRef.current = next
    setStatusBarFuncs(next)
    writeStatusBarFuncs(localStorage, next)
    statusBarStatsFilterRef.current?.refresh()
  }
  // another Sheets tab's pick: follow it, so a toggle here never saves this
  // tab's stale list over it
  useStorageFollow(STATUS_BAR_STATS_STORAGE_KEY, () => {
    const next = readStatusBarFuncs(localStorage)
    statusBarFuncsRef.current = next
    setStatusBarFuncs(next)
    statusBarStatsFilterRef.current?.refresh()
  })
  const [selectionFormat, setSelectionFormat] = useState<SelectionFormat | null>(null)
  const [formatPainterActive, setFormatPainterActive] = useState(false)
  /// A1 label of the active cell, echoed live by the Name Box. Updated from
  /// the same SelectionChanged refresh that keeps selectionFormat current.
  const [activeCellA1, setActiveCellA1] = useState('')
  /// Non-null while the Advanced Filter dialog is open: the column choices
  /// sampled from the active filter range's header row.
  const [advancedFilterColumns, setAdvancedFilterColumns] = useState<
    readonly AdvancedFilterColumn[] | null
  >(null)
  /// True while the Insert → Symbol dialog is open.
  const [symbolDialogOpen, setSymbolDialogOpen] = useState(false)
  const [cellsDialog, setCellsDialog] = useState<CellsMode | null>(null)
  const [screenshotDialogOpen, setScreenshotDialogOpen] = useState(false)
  const [iconsDialogOpen, setIconsDialogOpen] = useState(false)
  const [equationDialogOpen, setEquationDialogOpen] = useState(false)
  const [recommendedCharts, setRecommendedCharts] = useState<ChartRecommendations | null>(null)
  /// The focused floating visual (chart/shape/image); charts surface a
  /// contextual Chart Design ribbon tab while selected.
  const [selectedVisual, setSelectedVisual] = useState<WorkbookVisualObject | null>(null)
  const [visualDialog, setVisualDialog] = useState<{
    kind: VisualDialogKind
    visualId: string
  } | null>(null)
  /// Data URL of the cell picture opened in the full-size viewer, if any.
  const [viewImage, setViewImage] = useState<string | null>(null)
  const visualCommandRef = useRef<(command: string, visualId: string) => void>(() => undefined)
  const [selectedTable, setSelectedTable] = useState<SelectedTableRibbon | null>(null)
  const [tableCreatedSeq, setTableCreatedSeq] = useState(0)
  /// Chart panels (Select Data dialog / format task pane), opened from the
  /// ribbon or the chart context menu, keyed like chart edits.
  const [chartDialog, setChartDialog] = useState<{ kind: ChartDialogKind; editKey: string } | null>(
    null,
  )
  const chartElement = useSyncExternalStore(
    subscribeChartElementSelection,
    getChartElementSelection,
  )
  /// Bumped on every visual/chart edit: journal edits merge in place, so the
  /// journal size (pendingEdits) alone misses same-target re-edits and the
  /// ribbon echo would go stale.
  const [, setVisualEditTick] = useState(0)
  /// In-session slicers (persisted on save through the gateway's slicer
  /// parts; restored from the file after each open — see restoreSlicerPanels).
  const [slicers, setSlicers] = useState<readonly SlicerUiState[]>([])
  const [watchOpen, setWatchOpen] = useState(false)
  const [splitActive, setSplitActive] = useState(false)
  // View ▸ Page Layout: the active sheet as printed pages over the grid
  const [pageLayoutView, setPageLayoutView] = useState(false)
  const [showRuler, setShowRuler] = useState(true)
  // Page Layout follows the sheet: a change to cells, rows or page setup lays
  // the pages out again, and the selection is outlined where it prints
  const {
    result: pageLayoutResult,
    setResult: setPageLayoutResult,
    activeCell: pageLayoutActiveCell,
    setActiveCell: setPageLayoutActiveCell,
  } = usePageLayout({
    active: pageLayoutView,
    getRuntime: () => univerRef.current,
    sheetId: activeSheetId,
    journalSize: pendingEdits,
    build: buildPageLayout,
  })
  const splitRef = useRef<SplitController | null>(null)
  const [linksOpen, setLinksOpen] = useState(false)
  const [linkStatuses, setLinkStatuses] = useState<ExternalLinkRow[]>([])
  const [linksBusy, setLinksBusy] = useState(false)
  const [linksNotice, setLinksNotice] = useState<'unsaved' | null>(null)
  // Load the workbook's links when the panel opens: the listing carries
  // identity fields only and never probes the sources on disk, so it is cheap
  // and reachability stays unknown (the panel's "—") until Update answers it.
  useEffect(() => {
    if (!linksOpen) return
    const file = lazyWorkbookRef.current?.file
    if (file === undefined || file.needsSaveAs) {
      // a never-saved workbook has no file for the sidecar to list
      setLinkStatuses([])
      setLinksNotice('unsaved')
      return
    }
    setLinksNotice(null)
    let cancelled = false
    void (async () => {
      try {
        const result = await window.desktopApi.listExternalLinks({ sessionId: file.sessionId })
        if (!cancelled) setLinkStatuses(result.links)
      } catch {
        // an unreadable workbook keeps the panel empty instead of throwing
        if (!cancelled) setLinkStatuses([])
      }
    })()
    return () => {
      cancelled = true
    }
  }, [linksOpen])
  /// Re-reads the panel's rows from the session that is open *now*: a save
  /// reopens the workbook, so the session id captured before it is gone.
  function refreshLinkStatuses(): void {
    const sessionId = lazyWorkbookRef.current?.file.sessionId
    if (sessionId === undefined) {
      setLinkStatuses([])
      return
    }
    void window.desktopApi
      .listExternalLinks({ sessionId })
      .then((fresh) => {
        setLinksNotice(null)
        setLinkStatuses(fresh.links)
      })
      .catch(() => setLinkStatuses([]))
  }
  /// External-link breaks/retargets the links panel queued for the next save;
  /// cleared once the save settles (see saveContext).
  const pendingExternalLinkOpsRef = useRef<ExternalLinkOps | null>(null)
  const [watchCells, setWatchCells] = useState<readonly WatchCell[]>([])
  const [calcMode, setCalcMode] = useState<CalcMode>('auto')
  const [iterativeCalc, setIterativeCalc] = useState<IterativeCalcSettings>({
    ...DEFAULT_ITERATIVE_CALC,
  })
  const [calcOptionsDirty, setCalcOptionsDirty] = useState(false)
  const calcOptionsDirtyRef = useRef(false)
  calcOptionsDirtyRef.current = calcOptionsDirty
  const calcManual = calcMode === 'manual'
  /// Non-null while the "Insert Slicer" field picker is open.
  const [slicerPicker, setSlicerPicker] = useState<SlicerPickerState | null>(null)
  /// In-session timelines (session-only: timeline parts are not persisted yet).
  const [timelines, setTimelines] = useState<readonly TimelineUiState[]>([])
  /// Non-null while the "Insert Timeline" field picker is open.
  const [timelinePicker, setTimelinePicker] = useState<TimelinePickerState | null>(null)
  /// True while slicer panels changed since the last restore (open) and the
  /// next save should persist the slicers as OOXML parts. Timelines are
  /// session-only, so they never contribute here.
  const slicersDirtyRef = useRef(false)
  /// File-restored controls deleted this session: their parts and references
  /// are removed on save (nothing else may ever be listed here).
  const removedSlicerPartsRef = useRef<{ partPath: string; cachePath: string }[]>([])
  const menuActionRef = useRef<(action: MenuAction) => void>(() => {})
  /// Where the user was when a save started: the post-save session swap
  /// reinstalls the workbook, and the install consumes this instead of
  /// resetting the view to the first sheet's A1.
  const viewRestoreRef = useRef<ViewAnchor | null>(null)
  const openLazyWorkbookRef = useRef<
    (
      opened: WorkbookFile,
      opts?: { continueChat?: boolean; force?: boolean; onInitialRangeLoaded?: () => void },
    ) => Promise<boolean>
  >(() => Promise.resolve(false))
  /// Fresh handleSave for the AutoSave tick (assigned each render, like
  /// menuActionRef, so the interval closure never goes stale).
  const handleSaveRef = useRef<
    (
      mode: 'save' | 'save-as' | 'recovery',
      quiet?: boolean,
      explicitTarget?: { path: string; overwrite: boolean },
      defaultName?: string,
      session?: 'keep' | 'reopen',
    ) => Promise<SaveOutcome>
  >(() => Promise.resolve({ ok: false }))
  /// Latest MCP bridge handlers (assigned each render; see the install below).
  const mcpSheetHandlersRef = useRef<McpSheetHandlers | null>(null)
  const closeSaveRef = useRef<() => Promise<void>>(() => Promise.resolve())
  const commitActiveEditor = useCallback(async (): Promise<boolean> => {
    const editor = univerRef.current?.univerAPI.getActiveWorkbook() as
      ActiveCellEditor | null | undefined
    return commitActiveCellEditor(editor).catch(() => false)
  }, [])
  const refreshSelectionFormatRef = useRef<() => void>(() => {})
  /// Every zoom entry point (Ctrl+wheel, the status-bar slider, the +/- buttons)
  /// goes through the one function the grid installs, so all of them keep
  /// working while a cell is being edited. It takes the percent the user sees
  /// (zoom-range.ts).
  const applyZoomRef = useRef<(percent: number) => Promise<unknown>>(() => Promise.resolve())
  const chartEditRef = useRef<(chartPath: string, edit: ChartEditData) => void>(() => {})
  const chartVectorRef = useRef<(chartPath: string, range: string) => Promise<ChartVectorRead>>(
    () => Promise.reject(new Error('Workbook not ready.')),
  )
  const shapeEditRef = useRef<(visualId: string, changes: ShapeEditChanges) => void>(() => {})
  /// A3 editing of an existing pivot: context locked when the dialog opens, used
  /// on Apply.
  const pivotEditContextRef = useRef<PivotEditContext | null>(null)
  const [pivotSelectionKey, setPivotSelectionKey] = useState<string | null>(null)

  /** App-scope refs/state bundle for the extracted pivot actions (pivot-actions.ts). */
  function pivotContext(): PivotActionContext {
    return {
      univerRef,
      lazyWorkbookRef,
      pivotEditContextRef,
      slicers,
      slicerPicker,
      setSlicers,
      setSlicerPicker,
      timelines,
      timelinePicker,
      setTimelines,
      setTimelinePicker,
      markSlicersChanged: () => {
        slicersDirtyRef.current = true
      },
      recordSlicerRemoval: (control) => {
        if (control.partPath === undefined || control.cachePath === undefined) return
        removedSlicerPartsRef.current.push({
          partPath: control.partPath,
          cachePath: control.cachePath,
        })
      },
      setMessage,
      setPendingEdits,
    }
  }

  /** App-scope refs/state bundle for the extracted visual-insert actions (visual-actions.ts). */
  function visualContext(): VisualActionContext {
    return {
      adapterRef,
      univerRef,
      lazyWorkbookRef,
      visualDisposablesRef,
      visualInstallTimerRef,
      chartEditRef,
      chartVectorRef,
      shapeEditRef,
      setMessage,
      setRevision,
      setPreview: () => {},
      setPendingEdits,
      pivotContext,
      queueDemoVisualInstall,
      refreshLazyVisuals,
      refreshCellImages,
    }
  }

  /** App-scope refs/state bundle for the extracted data-tool actions (data-tools-actions.ts). */
  function dataToolsContext(): DataToolsContext {
    return { univerRef, lazyWorkbookRef, setMessage, setPendingEdits, setAdvancedFilterColumns }
  }

  function tableDesignContext(): TableDesignContext {
    return {
      univerRef,
      lazyWorkbookRef,
      setMessage,
      setPendingEdits,
      refreshSelection: () => refreshSelectionFormatRef.current(),
      onTableCreated: () => setTableCreatedSeq((seq) => seq + 1),
    }
  }
  const tableDesignContextRef = useRef<() => TableDesignContext>(tableDesignContext)
  tableDesignContextRef.current = tableDesignContext
  const pivotContextRef = useRef<() => PivotActionContext>(pivotContext)
  pivotContextRef.current = pivotContext

  function pageLayoutContext(): PageLayoutContext {
    return {
      univerRef,
      lazyWorkbookRef,
      setMessage,
      setPendingEdits,
      refreshPageBreakPreview,
      requestVisualInstall: () => {
        const runtime = univerRef.current
        if (!runtime) return
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
      },
      runOps: runUiOps,
    }
  }

  // Headless export mode (--headless-export): this renderer lives in a hidden
  // window whose only job is to run the ribbon's own PDF export against a path
  // the CLI chose, then report back so the main process can quit.
  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    const allSheets = new URLSearchParams(window.location.search).get('allSheets') === '1'
    void (async () => {
      const outPath = (await window.desktopApi?.consumeHeadlessExport?.()) ?? null
      if (!outPath) return
      const report = await runHeadlessRendererExport(
        outPath,
        async () => {
          await pollUntilReady(() => lazyWorkbookRef.current !== null, 'no workbook opened', {
            timeoutMs: 300_000,
          })
          // The PDF layout needs every cell in the grid. Workbooks small enough
          // for formula mode preload themselves; a larger one waits for the
          // user's "Full Load" click, which headless has to make itself.
          await pollUntilReady(
            () => {
              const state = lazyWorkbookRef.current
              if (!state) return false
              if (state.flags.preloadComplete) return true
              const runtime = univerRef.current
              if (runtime && !state.flags.preloadRunning) {
                void startFullLoad(runtime, lazyWorkbookRef, setMessage)
              }
              return false
            },
            'workbook never finished loading',
            { timeoutMs: 540_000, pollMs: 500 },
          )
        },
        (target) =>
          allSheets
            ? exportWorkbookPdf(pageLayoutContext(), { allSheets: true, outPath: target }).then(
                (result) => !result.canceled,
              )
            : handleExportPdfImpl(pageLayoutContext(), target),
      )
      window.desktopApi?.headlessExportDone?.(report)
    })()
    // eslint-disable-next-line react-hooks/exhaustive-deps -- runs once per renderer; reads the latest state through refs
  }, [])

  function csvExportContext(): CsvExportContext {
    return {
      univerRef,
      lazyWorkbookRef,
      setMessage,
      requestSaveAs: () => void handleSaveRef.current('save-as'),
    }
  }

  function saveContext(): SaveContext {
    return {
      univerRef,
      lazyWorkbookRef,
      setMessage,
      openLazyWorkbook,
      setPendingEdits,
      exportPdfToPath: (outPath) => handleExportPdfImpl(pageLayoutContext(), outPath),
      readCells: (addresses, sheetId) => readCellsImpl(readContext(), addresses, sheetId),
      // null until the file's own part has been read: an empty array means
      // "clear the part" to the gateway, and a save that lands before the read
      // would wipe the withheld-cell marks the file already carries.
      redactionStates: () =>
        loadedRedactionStatesRef.current === null ? null : redactionStatesRef.current,
      redactionsPending: redactionsPendingSave,
      slicerState: () => {
        // Only a session that changed its slicers rides them on the save:
        // untouched panels keep their parts byte-identical (raw-copied), and
        // a file without slicers never gains any.
        if (!slicersDirtyRef.current) return null
        if (slicers.length === 0 && removedSlicerPartsRef.current.length === 0) {
          return null
        }
        return {
          slicers: slicers.map((slicer) => ({
            sheetId: slicer.sheetId,
            pivotPath: slicer.pivotPath,
            sourceName: slicer.fieldName,
            caption: slicer.caption ?? slicer.fieldName,
            ...(slicer.name === undefined ? {} : { name: slicer.name }),
            ...(slicer.partPath === undefined ? {} : { partPath: slicer.partPath }),
            ...(slicer.cachePath === undefined ? {} : { cachePath: slicer.cachePath }),
            ...(slicer.cacheName === undefined ? {} : { cacheName: slicer.cacheName }),
            items: slicer.members.map((member) => ({
              x: member.x,
              selected: slicer.selected.includes(member.member),
            })),
          })),
          removals: removedSlicerPartsRef.current.map((removal) => ({ ...removal })),
        }
      },
      externalLinkOps: () => pendingExternalLinkOpsRef.current,
      stashViewRestore: (view) => {
        viewRestoreRef.current = view
      },
    }
  }

  function refreshCellImages(): void {
    const runtime = univerRef.current
    if (runtime) {
      queueSparklineInstall(runtime, lazyWorkbookRef, sparklineDisposablesRef, sparklineTimerRef)
    }
  }

  function visualSyncContext(): VisualSyncContext {
    return {
      adapterRef,
      univerRef,
      lazyWorkbookRef,
      chartSyncRef,
      setMessage,
      refreshLazyVisuals,
      refreshDemoVisuals,
    }
  }

  function visualArrangeContext(): VisualArrangeContext {
    return {
      univerRef,
      lazyWorkbookRef,
      shapeEditRef,
      setMessage,
      refreshLazyVisuals,
      setPendingEdits,
      openDialog: (kind, visualId) => setVisualDialog({ kind, visualId }),
      resyncChart: (state, editKey) => queueChartRefResync(visualSyncContext(), state, editKey),
      refreshCellImages,
      viewImage: setViewImage,
    }
  }
  visualCommandRef.current = (command, visualId) =>
    handleVisualCommand(visualArrangeContext(), command, visualId)

  /** The shell can repeat its queued-open nudge while the renderer starts.
   * Only one picker/open request may own the workbook session at a time. */
  const workbookOpeningRef = useRef(false)
  /** The user stopped the delimited import rather than the file selection:
   *  the open ends with nothing opened, but it is not a failed open. */
  const importCancelledRef = useRef(false)

  // File renamed externally (in the shell Home list) → sync the title-bar file
  // name (the save path is synced by the main process)
  useEffect(
    () =>
      window.desktopApi?.onWorkbookRenamed?.((newName) => {
        setWorkbookFile((prev) => (prev ? { ...prev, name: newName } : prev))
      }) ?? (() => undefined),
    [],
  )

  // The sidecar process died, so every session id this tab holds is unknown
  // to the replacement. Record the crash: the next range read re-opens the
  // workbook through the normal open path and adopts a live session. Only an
  // actual process death reaches here — a session the app closed or swapped
  // on purpose is not a crash and must not re-open anything.
  useEffect(
    () =>
      window.desktopApi?.onSidecarCrashed?.(() => {
        noteSidecarCrash()
      }) ?? (() => undefined),
    [],
  )

  useEffect(
    () =>
      window.desktopApi?.onExternalFileChanged?.((payload) => {
        const { path, force, requestId } = payload
        const report = (ok: boolean) => {
          window.desktopApi?.reportExternalReloadResult?.({
            ...(requestId ? { requestId } : {}),
            ok,
            path,
          })
        }
        // a cell still being typed is a local edit too: reloading would drop it
        if (!force && (pendingEditsRef.current > 0 || editingCellRef.current)) {
          report(false)
          return
        }
        void (async () => {
          const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
          const anchor = workbook ? readViewAnchor(workbook) : null
          if (anchor) viewRestoreRef.current = anchor
          try {
            const reopened = await window.desktopApi.reopenWorkbook(path)
            if (!reopened || 'passwordRequired' in reopened) {
              viewRestoreRef.current = null
              report(false)
              return
            }
            const ok = await openLazyWorkbookRef.current(reopened, {
              continueChat: true,
              force,
            })
            if (ok) setExternalReloadedAt(Date.now())
            report(ok)
          } catch {
            viewRestoreRef.current = null
            report(false)
          }
        })()
      }) ?? (() => undefined),
    [],
  )

  useEffect(() => {
    setVisualSelectionListener({
      select: (visual) =>
        setSelectedVisual((current) => (current?.id === visual.id ? current : visual)),
      deselect: () => setSelectedVisual(null),
    })
    setChartDialogListener((editKey, dialog) => setChartDialog({ kind: dialog, editKey }))
    setVisualCommandListener((command, visualId) => visualCommandRef.current(command, visualId))
    return () => {
      setVisualSelectionListener(null)
      setChartDialogListener(null)
      setVisualCommandListener(null)
    }
  }, [])

  // The format pane follows the chart selection; deselecting closes it.
  useEffect(() => {
    if (!selectedVisual) setChartDialog(null)
  }, [selectedVisual])

  /** App-scope refs bundle for the extracted workbook readers (ai/workbook-readers.ts). */
  function readContext(): WorkbookReadContext {
    return { univerRef, lazyWorkbookRef, adapterRef, redactionIndexRef }
  }

  /**
   * The index the grid and the tint read.
   *
   * `redactionStatesRef` holds the marks in file coordinates — where the
   * reader put them, and where a save writes them. The grid is somewhere else
   * after this session's row and column edits, so the index is derived by
   * replaying the journal's structural ops rather than by moving the marks and
   * trying to move them back on undo.
   */
  function rebuildRedactionIndex(): void {
    const journal = lazyWorkbookRef.current?.editJournal
    if (!journal) return
    const sheets = getActiveSheetInfo().sheets
    const idByName = new Map(sheets.map((sheet) => [sheet.name, sheet.id]))
    const onScreen = statesOnScreen(redactionStatesRef.current, (name) => {
      const id = idByName.get(name)
      return id === undefined ? [] : (journal.structuralOps.get(id) ?? [])
    })
    redactionIndexRef.current = indexFor(onScreen, sheets)
  }

  function getActiveSheetInfo(): ActiveSheetInfo {
    return getActiveSheetInfoImpl(readContext(), undefined)
  }

  /** Re-derive the index whenever the grid's structure changes. */
  const watchStructuralEditsForMarks = (): void => {
    const api = univerRef.current?.univerAPI
    if (!api) return
    api.onCommandExecuted((command: { id?: string }) => {
      if (!command?.id || !STRUCTURAL_EDIT_COMMAND_PATTERN.test(command.id)) return
      rebuildRedactionIndex()
    })
  }

  useEffect(() => {
    // Univer paints the grid on canvas, so it can't follow the CSS tokens —
    // mirror the canvas state into its official darkMode flag: an explicit
    // <html data-doc-theme> pin (mifolio#1811) wins, otherwise the <html data-theme>
    // state as before
    const prefersDark = window.matchMedia('(prefers-color-scheme: dark)')
    const isDarkTheme = () => {
      const docAttr = document.documentElement.getAttribute('data-doc-theme')
      if (docAttr === 'dark') return true
      if (docAttr === 'light') return false
      return (
        document.documentElement.getAttribute('data-theme') === 'dark' ||
        (!document.documentElement.hasAttribute('data-theme') && prefersDark.matches)
      )
    }
    const runtime = createUniver({
      // green selection/highlight instead of Univer's default blue
      theme: greenTheme,
      darkMode: isDarkTheme(),
      locale: LocaleType.EN_US,
      locales: {
        [LocaleType.EN_US]: mergeLocales(
          UniverPresetSheetsCoreEnUS,
          UniverPresetSheetsConditionalFormattingEnUS,
          UniverPresetSheetsFilterEnUS,
          UniverPresetSheetsDataValidationEnUS,
          UniverPresetSheetsNoteEnUS,
          UniverPresetSheetsFindReplaceEnUS,
          UniverPresetSheetsSortEnUS,
          UniverPresetSheetsTableEnUS,
          numberAsTextAlertLocale(UniverPresetSheetsCoreEnUS),
          // last wins per namespace: feed the alert-patched pack through so
          // both sheets-ui patches survive the shallow merge
          hideFromAiLocale(
            insertRowsBelowLocale(numberAsTextAlertLocale(UniverPresetSheetsCoreEnUS)),
            'en',
          ),
        ),
      },
      presets: [
        UniverSheetsCorePreset({
          container: 'univer-container',
          // header: true + toolbar: false renders only the name box + formula
          // bar (the Univer ribbon needs both flags).
          header: true,
          toolbar: false,
          contextMenu: true,
          formulaBar: true,
          footer: {
            sheetBar: true,
            statisticBar: true,
            menus: true,
            // zoom lives in the custom full-width status bar (unified with docs/slides)
            zoomSlider: false,
          },
          statusBarStatistic: true,
          // OOXML resolves style defaults as cell over row over column; the
          // render skeleton defaults to column-wins unless this flag is set.
          sheets: { isRowStylePrecedeColumnStyle: true },
        }),
        UniverSheetsDrawingPreset(),
        UniverSheetsConditionalFormattingPreset(),
        UniverSheetsFilterPreset(),
        UniverSheetsDataValidationPreset(),
        UniverSheetsNotePreset(),
        UniverSheetsFindReplacePreset(),
        UniverSheetsSortPreset(),
        UniverSheetsTablePreset(),
        // No floating table-name chip: its 32px gap above row-0 tables shifts
        // the grid vs Excel and strands the filter overlay at pre-gap coords.
        { plugins: [[UniverSheetsTableUIPlugin, { hideAnchor: true }]] },
      ],
    })
    // must precede the first render: the filter render module registers at
    // lifecycle Rendered, and Excel draws no outline around a filtered range
    installFilterRangeOutlineSuppression(runtime)
    installVeryHiddenSheetGuard(runtime, lazyWorkbookRef)
    loadSnapshotIntoUniver(runtime, initialSnapshot, 'new-workbook', 'Untitled')
    univerRef.current = runtime
    // The hidden spare can have a canvas/editor before Univer finishes booting.
    // Expose its lifecycle readiness only to explicitly enabled e2e drivers.
    if ((window as unknown as Record<string, unknown>).__mifolioDebugHooks === true) {
      ;(window as unknown as Record<string, unknown>).__mifolioSpareViewReady = () =>
        runtime.univerAPI.getCurrentLifecycleStage() ===
        runtime.univerAPI.Enum.LifecycleStages.Steady
    }
    // a throwing construction must not poison the injector's depth counter
    installInjectorResolutionGuard(runtime)
    // find-bar reveals share scrollToCell's broken freeze offset (r135)
    const findRevealDispose = installFindRevealFix(runtime)
    // the grid is sized to the data, so a blank sheet stops scrolling a few
    // columns past its last cell; this extends it ahead of the viewport
    const gridGrowthDispose = installGridGrowth(runtime)
    // View ▸ Split: panes drawn as a freeze that stays out of the journal
    const split = installSplit(runtime, setSplitActive)
    splitRef.current = split
    // Excel-style automatic table expansion & calculated-column fill-down
    const tableAutoExpandDispose = installTableAutoExpand(
      runtime.univerAPI,
      (sheetId) => {
        const state = lazyWorkbookRef.current
        if (!state) return []
        const tables: AutoExpandTableDescriptor[] = []
        for (const add of state.editJournal.tableAdds) {
          if (add.sheetId !== sheetId) continue
          const opts = optionsOfTableAdd(add)
          tables.push({
            id: `session:${sheetId}:${add.name}`,
            name: add.name,
            area: add.area,
            headerRow: opts.headerRow,
            totalsRow: opts.totalsRow,
          })
        }
        for (const live of liveFileTables(state, sheetId)) {
          const opts = optionsOfFileTable(live.table, live.edit)
          tables.push({
            id: `file:${sheetId}:${live.index}`,
            name: live.table.name ?? live.originalName,
            area: fileTableArea(live.table),
            headerRow: opts.headerRow,
            totalsRow: opts.totalsRow,
          })
        }
        return tables
      },
      (table, nextArea) => {
        const workbook = runtime.univerAPI.getActiveWorkbook()
        const worksheet = workbook?.getActiveSheet()
        const prevRange = workbook?.getActiveRange()?.getRange() ?? null
        if (!worksheet) return
        worksheet.getRange(table.area.startRow, table.area.startColumn, 1, 1).activate()
        handleTableDesignCommand(
          tableDesignContextRef.current(),
          `table-resize:${areaToA1(nextArea)}`,
        )
        if (prevRange) {
          worksheet
            .getRange(
              prevRange.startRow,
              prevRange.startColumn,
              prevRange.endRow - prevRange.startRow + 1,
              prevRange.endColumn - prevRange.startColumn + 1,
            )
            .activate()
        }
      },
    )
    // Sheet Group Editing: mirrors cell edits across Ctrl/Shift-grouped tabs
    const sheetGroupEditingDispose = installSheetGroupEditing(
      runtime.univerAPI,
      () => groupedSheetIdsRef.current,
    )
    // Excel's scroll thumbs: sized by the used range and the view, not the sheet
    const virtualScrollbarDispose = installVirtualScrollbar(runtime)
    // pictures, charts and shapes stop at the scrollbars instead of covering them
    const floatClipDispose = installFloatDomScrollbarClip(runtime)
    // the canvas follows its host even while the page is too busy for Univer's
    // idle-time resize
    const canvasResizeDispose = installCanvasResize(runtime)
    // Univer places the open cell editor once; keep it on its cell while the
    // grid scrolls (the bridge refresh is a no-op when no editor is open)
    const editorScrollFollow = installEditorScrollFollow(runtime)
    /// Zoom with a cell editor open. `worksheet.zoom()` runs
    /// SetZoomRatioCommand, whose handler returns false while the editor is
    /// visible (Excel zooms anyway); the operation it delegates to is the same
    /// call without that guard, so every entry point uses it to stay one path.
    /// Two things the command did for us have to be done here: the facade's
    /// SheetZoomChanged event only fires for the command, and the editor
    /// overlay sits wherever Univer last placed it — on open, or on the last
    /// scroll — so it is re-placed on the next frame. It takes the percent the
    /// user sees and draws it at the platform's ratio (zoom-range.ts). Unlike
    /// `worksheet.zoom()` the operation has no 0.1 floor, so 10% on a Mac
    /// draws at 0.075 and is still 10% in the status bar and the file.
    const applyZoom = (percent: number): Promise<unknown> => {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const sheet = workbook?.getActiveSheet()
      if (!workbook || !sheet) return Promise.resolve()
      const landed = runtime.univer
        .__getInjector()
        .get(ICommandService)
        .executeCommand(SET_ZOOM_OPERATION, {
          unitId: workbook.getId(),
          subUnitId: sheet.getSheetId(),
          zoomRatio: ratioFromPercent(percent),
        })
      setZoomPercent(clampZoomPercent(percent))
      editorScrollFollow.refresh()
      return landed
    }
    applyZoomRef.current = applyZoom
    // Excel's Ready / Enter / Edit indicator in the status bar
    const cellModeDispose = installCellModeWatch(runtime, setCellMode)
    // Load-time wrap-row measures queue until Univer's auto-height
    // interceptor exists (lifecycle Rendered).
    const wrapMeasureDisposable = installWrapMeasureLifecycle(runtime)
    // live theme switching: main.tsx updates data-theme first (its listener
    // registered at bootstrap), so reading the attribute here is safe; the
    // matchMedia listener covers OS appearance flips while in system mode
    const themeService = runtime.univer.__getInjector().get(ThemeService)
    const applyUniverDark = () => {
      themeService.setDarkMode(isDarkTheme())
      crossHighlightRef.current?.refresh()
    }
    const offThemeChanged = window.desktopApi?.onThemeChanged?.(applyUniverDark)
    const offDocThemeChanged = window.desktopApi?.onDocumentThemeChanged?.(applyUniverDark)
    prefersDark.addEventListener('change', applyUniverDark)
    // Undo/redo stack occupancy: the QAT buttons and multi-step dropdown reflect real history
    const undoRedoService = runtime.univer.__getInjector().get(IUndoRedoService)
    const formatHistoryLabel = (rawId: string | undefined, fallbackIndex: number): string => {
      if (!rawId) return `Action ${fallbackIndex}`
      const leaf = rawId.split('.').pop() ?? rawId
      return leaf.replace(/[-_]+/g, ' ').replace(/\b\w/g, (ch) => ch.toUpperCase())
    }
    const readStackLabels = (kind: 'undo' | 'redo', count: number): readonly string[] => {
      const limit = Math.min(count, 20)
      if (limit <= 0) return []
      const internal = undoRedoService as unknown as {
        _undoStacks?: Map<string, readonly { id?: string }[]>
        _redoStacks?: Map<string, readonly { id?: string }[]>
      }
      const unitId = runtime.univerAPI.getActiveWorkbook()?.getId()
      const map = kind === 'undo' ? internal._undoStacks : internal._redoStacks
      const items = unitId ? map?.get(unitId) : undefined
      if (items && items.length > 0) {
        return items
          .slice(-limit)
          .reverse()
          .map((item, idx) => formatHistoryLabel(item.id, idx + 1))
      }
      return Array.from({ length: limit }, (_, idx) => `Action ${idx + 1}`)
    }
    const undoRedoSub = undoRedoService.undoRedoStatus$.subscribe(
      ({ undos, redos }: { undos: number; redos: number }) =>
        setUniverHist({
          canUndo: undos > 0,
          canRedo: redos > 0,
          undoStack: readStackLabels('undo', undos),
          redoStack: readStackLabels('redo', redos),
        }),
    )
    // Programmatic installs (viewport streaming, file loads, merges, row
    // heights, notes, CF/filter rules) run through the same undoable commands
    // as user edits; they all raise journalSuppression, so drop their undo
    // entries there too — a freshly opened workbook starts with an empty
    // stack and undo can never strip loaded file content or layout.
    // The patch must live on the class prototype: the injector hands out a
    // lazy redi proxy, so assigning onto the resolved instance only shadows
    // the proxy — Univer-internal callers keep hitting the real method.
    installJournalSuppressionUndoFilter()
    // Opening a file must not re-measure row heights (Excel renders stored
    // heights verbatim), and clipped multi-line cells must show their FIRST
    // line like Excel does.
    installLoadAutoHeightGate()
    installBorderOverflowExclusionFix()
    installCfEmptySheetFastPath()
    installOtherFormulaAnchor()
    installCellClipAnchorFix()
    // Borders stored on a merged range's main cell must render their edge
    // segments like Excel; stock Univer drops them entirely.
    installMergeBorderFix()
    // Thick borders must read visibly heavier than medium ones like Excel;
    // stock Univer's 3px thick shares the footprint of its smeared 2px medium.
    installThickBorderFix()
    // Mixed-direction cell text (e.g. Arabic year suffixes) must follow
    // Excel's context reading order instead of always rendering ltr.
    installRtlTextDirectionFix()
    // sheetView rightToLeft="1": mirror the grid geometry (column A on the
    // right, headers on the right) while keeping logical indices.
    installSparseSheetRender()
    installGridlinePrecision()
    // Excel's two-pixel selection outline
    installExcelSelectionBorder()
    installRtlGridMirror()
    installDeferredVerticalThumb()
    // Univer defines the right-to-left command/mutation pair but never
    // registers it; without this the View tab's toggle would silently no-op.
    installRightToLeftCommand(runtime)
    installRichTextBidiFix()
    // Excel's "Center Across Selection": center anchor text over its run of
    // blank same-format neighbors instead of folding it inside one cell.
    installCenterContinuousRender()
    installExcelFilterButton()
    // Paragraph-sized plain text cells: draw only the slice that can reach the
    // clip box instead of shaping the whole string every frame.
    installLongTextRender()
    // A whole-cell superscript/subscript (Home ribbon, or <vertAlign> in the
    // file) must draw raised/lowered; Univer's plain painter ignores `va`.
    installVertAlignRender()
    installAutofitWrapBudget()
    // Wrapped auto rows must stack Excel's per-font row height, not the
    // canvas line box (Calibri 10: 12.75 pt per line, not ~10 pt).
    installAutofitLinePitch()
    installHeaderUnhideDebounce()
    installSparseRowGeometry()
    installRangeThemeVisibilityGate(runtime)
    // The dashed border on a copied range is a per-frame animation. It must
    // not keep repainting the scene while nobody is looking at it.
    installCopyAnimationIdle()
    installNumberAsTextAlertSeverity()
    installForceStringMarkGate(runtime.univer.__getInjector().get(SheetInterceptorService))
    // Hold the formula engine's per-chunk recalculation while file data streams
    // in; one merged cycle follows once the chunks stop.
    installFormulaStreamHold(runtime)
    // The window always starts blank now; still consume the one-shot
    // new-blank flag so it doesn't leak into the next workbook open.
    void window.desktopApi?.consumeNewBlankWorkbook?.()
    // Pull any shell-queued workbook ourselves: the shell's 'open' nudge loop
    // gives up after 30s, and on slow dev cold starts Univer mounts later than
    // that — the tab would strand as a blank in-memory workbook (no save, no
    // shapes) with the queued file silently never opened.
    void window.desktopApi?.hasQueuedWorkbook?.().then((queued) => {
      if (queued) void handleInspectWorkbook()
    })
    // Univer 0.25.1 also badges text parseable as date/time, phone numbers, and
    // other long numeric identifiers with "Number stored as text". Those values
    // should remain text, so clear the view type before the built-in marker
    // interceptor (priority 10). Short numeric text ("007", "20%") keeps its
    // warning.
    const dateTextDisposable = runtime.univer
      .__getInjector()
      .get(SheetInterceptorService)
      .intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
        priority: 11,
        effect: InterceptorEffectEnum.Style,
        handler: (cell, _position, next) => {
          if (cell?.t === CellValueType.STRING && typeof cell.v === 'string') {
            if (dateTextKind(cell.v) === 'date-like') return next({ ...cell, t: undefined })
          }
          return next(cell)
        },
      })
    // Copying in a filtered sheet must skip hidden rows;
    // see filtered-copy.ts for why the built-in hook is not enough.
    const filteredCopyDisposable = installFilteredCopyHook(runtime)
    // A sort that cuts a shared formula group keeps the rest of the group (sort-formula-refs.ts).
    const sortFormulaRefsDisposable = installSortFormulaRefs(runtime)
    const cellImageClearDisposable = installCellImageClear(runtime, {
      state: () => lazyWorkbookRef.current,
      changed: (state) => {
        setPendingEdits(journalSize(state.editJournal))
        refreshCellImages()
      },
    })
    // Excel-compatible TSV plain text (TRUE/FALSE, quoted newlines).
    const tsvClipboardDisposable = installTsvClipboardFix(runtime)
    // Formula view: swap formula cells to their formula text per sheet.
    const formulaViewDisposable = installFormulaViewInterceptor(runtime, lazyWorkbookRef)
    // Formula bar shows harvested formula text on streamed workbooks whose
    // closure gave up; display-only, the engine never sees it.
    const formulaTextDisposable = installFormulaTextInterceptor(runtime, lazyWorkbookRef)
    // The fx bar grows to fit a wrapped formula instead of clipping it.
    const formulaBarAutosizeDisposable = installFormulaBarAutosize(runtime)
    const formulaBarSurfaceDisposable = installFormulaBarSurface(runtime)
    const fxButtonDisposable = installFxButtonHook(runtime)
    // The picking side of the cross-workbook range picker (mifolio#2109): another
    // tab's dialog can arm a pick against this workbook's grid.
    const pickRelayDisposable = installWorkbookPickRelay(runtime)
    // A file formula the engine re-computes into an error shows the file's
    // cached result instead; display-only.
    const cachedValueDisposable = installCachedValueFallbackInterceptor(runtime, lazyWorkbookRef)
    // A wrapped formula result with CR/LF renders its line breaks.
    const formulaNewlineDisposable = installFormulaNewlineDisplay(runtime)
    // A file formula calling a function the engine lacks keeps its cached
    // value at install time — even when IFERROR/ISERROR would otherwise
    // swallow the #NAME? into the fallback literal.
    const functionProbeDisposable = installSupportedFunctionProbe(runtime)
    // Excel-parity number-format display: empty sections, text section,
    // _/* padding, General digit fitting, 1904 date-system serial shift.
    const numberFormatFixDisposable = installNumberFormatFix(
      runtime,
      () => lazyWorkbookRef.current?.file.date1904 === true,
    )
    // Decimal-comma regions: the grid, the editors and the formula bar speak
    // the region's notation; the model stays canonical.
    const numberSeparatorsDisposable = installNumberSeparators(runtime)
    // a language switch with the workbook open: the cells take the new names
    const stopDisplayRepaint = onNumberSeparatorsChange(() => repaintCellText(runtime))
    // Day-first regions: typed dates commit day-first, format in that order.
    const dayFirstDateDisposable = installDayFirstDateEntry(runtime)
    const leadingSignFormulaDisposable = installLeadingSignFormula(runtime)
    // Backspace/Delete remove one character in connected scripts too (mifolio#3166)
    const graphemeDeleteDisposable = installGraphemeDelete(runtime)
    const errorAlignDisposable = installErrorValueAlignment(runtime)
    // CELL("filename") resolves the session's on-disk path; converted
    // imports (needsSaveAs) count as never-saved, like Excel.
    const cellFilenameDisposable = installCellFilenameFunction(runtime, () => {
      const file = lazyWorkbookRef.current?.file
      // A CSV session's on-disk identity is the original .csv, not the
      // converted temp copy the session streams from.
      return file && !file.needsSaveAs ? (file.csvPath ?? file.path ?? null) : null
    })
    // RATE converges near -100% via bisection instead of erroring.
    const rateFallbackDisposable = installRateFallback(runtime)
    // LOOKUP over a 2-D lookup_vector still answers from result_vector, the
    // way Excel reduces the range, instead of the engine's array form.
    const lookupVectorDisposable = installLookupArrayVectorFix(runtime)
    // MINIFS/MAXIFS over zero matching cells return 0, not blank.
    const ifsEmptySetDisposable = installIfsEmptySetFix(runtime)
    // GROUPBY/PIVOTBY with Excel's bare-function argument shape.
    const excel365AggregatorsDisposable = installExcel365Aggregators(runtime)
    const excel365Disposable = installExcel365Functions(runtime)
    // Text numbers coerce by the session's separators, like Excel: "15,68"
    // computes as 15.68 under a comma-decimal language instead of the #VALUE!
    // the engine's en-US parse leaves there (mifolio#2883).
    const localeCoercionDisposable = installFormulaLocaleCoercion(getLang)
    // Repeated *IF(S) '=' compares on text columns survive the inverted-
    // index cache when the criteria was number-coerced ("2026-06").
    const criteriaCompareCacheDisposable = installCriteriaCompareCacheFix()
    // Escaped quotes ("") no longer shift lexer indices and silently
    // rewrite committed formulas.
    const formulaLexerFixDisposable = installFormulaLexerFix(runtime)
    // Renaming a sheet to a case variant of itself is not a duplicate.
    const sheetRenameFixDisposable = installSheetRenameFix()
    // Arrow keys stop at the sheet edge instead of wrapping to the far side.
    const selectionWrapGuardDisposable = installSelectionWrapGuard(runtime)
    // Arrows on a multi-cell selection collapse to the active cell first,
    // then move one step (Excel), instead of stepping past the range edge.
    const arrowCollapseDisposable = installArrowCollapse(runtime)
    const sheetProtectionDisposable = installSheetProtectionGuard(runtime, {
      getState: () => lazyWorkbookRef.current,
      notifyPreview: notifyPreviewWait,
      notify: (message) => {
        setMessage(message)
        showToast(message, 'error')
      },
    })
    const previewPermissionSub = runtime.univer
      .__getInjector()
      .get(SheetPermissionCheckController)
      .triggerPermissionUIEvent$.subscribe(() => {
        if (previewLock.current !== null) notifyPreviewWait()
      })
    const streamedColumnWidthDisposable = installStreamedColumnWidth(runtime, lazyWorkbookRef)
    const ctrlDragFillDisposable = installCtrlDragFill(runtime)
    // A context-menu submenu re-hovered within Univer's close delay stays
    // invisible; re-trigger its positioning (mifolio#337).
    const contextSubmenuReopenDisposable = installContextSubmenuReopenFix()
    // Moving to another item closes the open submenu at once, as a macOS
    // menu does, instead of after Univer's 500 ms delay.
    const contextSubmenuSwitchDisposable = installContextSubmenuSwitch()
    // Enter in a context-menu count box (insert N rows/columns, column
    // width) runs the row's action instead of only committing the number.
    installMenuInputEnter(runtime)
    const cellContextMenuDisposable = installCellContextMenu(runtime)
    const borderDragOpsDisposable = installBorderDragOps(runtime.univerAPI, runtime.univer)
    const disposePastePopupShortcuts = installPastePopupShortcuts(runtime)
    const unregisterInsertClipboardOpener = registerInsertClipboardCellsOpener((kind) =>
      setCellsDialog(kind === 'cut' ? 'insert-cut' : 'insert-copied'),
    )
    // Pasting into an anchor-shaped target (rows a multiple, columns
    // narrower than the copy — or vice versa) repeats like Excel.
    installClipboardAnchorTile(runtime)
    // Row-header double-click autofits every selected row, like Excel.
    const multiRowAutofitDisposable = installMultiRowAutofit(runtime)
    const formatPainterDisposable = installFormatPainter(runtime, (active, turnedOff) => {
      setFormatPainterActive(active)
      if (turnedOff) setMessage('')
    })
    // Ctrl/Cmd+Arrow data-edge jumps must stop at formula cells even when
    // their values are empty strings or not yet materialized (cache mode).
    registerExcelJumpNav(runtime)
    // Ctrl+arrow (mac: Option) word jumps inside the cell editor / formula bar
    registerEditorWordJump(runtime)
    // Excel-standard keys Univer doesn't ship: worksheet-tab switching,
    // Ctrl+Home/End, Home, whole row/column selection. The used-end hint
    // covers streamed workbooks whose cell matrix is a loaded window.
    registerExcelShortcuts(
      runtime,
      (subUnitId) => {
        const state = lazyWorkbookRef.current
        if (!state) return null
        const sheet = state.file.sheets.find((candidate) => candidate.id === subUnitId)
        if (!sheet || sheet.rowCount <= 0 || sheet.columnCount <= 0) return null
        // positional mapping: an insert/delete moves the used end only when it
        // sits at or before it — a distant insert in the empty grid does not
        const ops = state.editJournal.structuralOps.get(subUnitId) ?? []
        const row = lastSurvivingScreenLine(ops, 'row', sheet.rowCount - 1)
        const column = lastSurvivingScreenLine(ops, 'column', sheet.columnCount - 1)
        return row !== null && column !== null ? { row, column } : null
      },
      setCellsDialog,
    )
    // Wide expression CF rules register folded/windowed formula ranges so
    // the engine stops rebuilding millions of per-cell dependency trees on
    // every stream-in recalculation (mifolio#158).
    const cfFormulaFoldDisposable = installCfFormulaFold(runtime)
    // duplicateValues / uniqueValues compare display text like Excel (1981233
    // and "1981233" are duplicates).
    const cfDisplayKeyDisposable = installCfDisplayKeyCompare(runtime)
    // Empty-value formula results (IFERROR/IF/CHOOSE over blank refs)
    // display as 0 like Excel.
    const nullResultDisposable = installFormulaNullResultFix(runtime)
    // Values Excel would compute: SORT/UNIQUE/TEXT/EDATE and friends, `A1#`,
    // circular references and defined names after structure changes.
    let circularShown = ''
    // Data sorting orders cells as Excel does (pinyin, numbers before text).
    const excelSortOrderDisposable = installExcelSortOrder(runtime)
    // Opening a file never replaces Excel's cached results with the engine's
    // differing ones.
    const loadBaselineDisposable = installLoadBaseline(runtime, lazyWorkbookRef)
    const excelInputParityDisposable = installExcelInputParity(runtime, {
      onFormulaRejected: (violation) => {
        const notice = t('appFormulaInvalidRefArray', { fn: violation.fn })
        setMessage(notice)
        showToast(notice, 'error')
      },
    })
    const excelAutoCompleteDisposable = installExcelAutoComplete(runtime)
    const selectionModesDisposable = installSelectionModes(runtime, setSelectionMode)
    const excelAutofillParityDisposable = installExcelAutofillParity(runtime)
    const formulaParityDisposable = installFormulaParity(runtime, {
      locale: {
        lang: getLang,
        currencySymbol: () => regionalCurrency().symbol,
        longDate: regionalLongDatePattern,
      },
      isIterative: () => getIterativeCalcSettings(runtime).enabled,
      onCircularReference: (cells) => {
        const list = cells
          .slice(0, 5)
          .map((cell) => `${columnLabel(cell.column)}${cell.row + 1}`)
          .join(', ')
        if (list === circularShown) return
        circularShown = list
        const notice = t('appCircularReference', { cells: list })
        setMessage(notice)
        showToast(notice, 'info')
      },
    })
    // Copy/cut load their selection into the lazy window first so streamed
    // workbooks don't serialize blanks for never-viewed rows.
    const copyMaterializeDisposable = installCopyMaterialize(runtime, lazyWorkbookRef, setMessage)
    statusBarStatsFilterRef.current = installStatusBarStatsFilter(
      runtime,
      () => statusBarFuncsRef.current,
    )
    // Footer statistics on streamed workbooks aggregate the real file, not
    // the loaded window (a whole-column count read 191 on a 185k-row file).
    const statusBarFileStatsDisposable = installStatusBarFileStats({
      runtime,
      lazyWorkbookRef,
      aggregate: (sheetId, bounds) =>
        aggregateWorkbookRange(readContext(), sheetId, bounds, { skipFileHiddenRows: true }),
    })
    // Validation dropdowns and input messages follow the active cell, matching Excel.
    const dataValidationChromeDisposable = installActiveCellDataValidationChrome(runtime)
    // Excel shows no invalid-data marker until Circle Invalid Data is run.
    const dataValidationMarkerDisposable = installInvalidDataMarkerSuppression(runtime)
    const threadedCommentDisposable = installThreadedCommentAffordances(runtime, {
      theme: () => (isDarkTheme() ? 'dark' : 'light'),
      onHover: setThreadHover,
    })
    // A note that carries a picture shows it under Univer's note popup: the
    // popup itself is text-only (see note-pictures.ts).
    const notePopupCardDisposable = installNotePopupCard(runtime, {
      picturesAt: notePictureAt,
      onCard: setNotePopupCard,
    })
    threadStore.onChange = (sheetId) => {
      const state = lazyWorkbookRef.current
      if (!state) return
      recordNoteChange(state.editJournal, sheetId)
      setPendingEdits(journalSize(state.editJournal))
    }
    void window.desktopApi.getUserDisplayName?.().then((name) => threadStore.setAuthor(name))
    const offAuthorChanged = window.desktopApi.onUserDisplayNameChanged?.((name) =>
      threadStore.setAuthor(name),
    )
    // Univer's own UI (rule-management panels, dialogs) follows the app
    // language instead of hard-coded English.
    void applyUniverLocale(runtime, getLang())
    // Rule-management panels show what each rule actually does: list options /
    // source range, CF formula text, ⚠ on #REF! dead rules.
    const ruleDetailDisposable = installRuleDetail(runtime)
    // Ctrl+F covers every row of a streamed workbook, not just the loaded
    // window: the bridge pages the underlying file for out-of-window hits.
    const lazyFindDisposable = installLazyFindBridge({ runtime, lazyWorkbookRef, setMessage })
    // Replace mode searches as you type, like find mode, so Replace / Replace
    // All enable without a separate Find click.
    const replaceAutoSearchDisposable = installReplaceAutoSearch(
      runtime.univer.__getInjector().get(IFindReplaceService),
    )
    // Ctrl+F / Ctrl+H open the app's Excel-style Find & Replace panel; the
    // stock Univer dialog still mounts (it carries the session lifecycle) but
    // a styles.css rule keeps it invisible.
    setFindReplaceService(runtime.univer.__getInjector().get(IFindReplaceService))
    // A canvas extension highlights the active row and column without
    // allocating per-selection float DOM or covering interactive visuals.
    crossHighlightRef.current = installCrossHighlight(runtime, {
      theme: () => (isDarkTheme() ? 'dark' : 'light'),
    })
    // Excel's headers: grey labels, the selected rows/columns in bold green
    const headerEcho = installHeaderEcho(runtime, () => (isDarkTheme() ? 'dark' : 'light'))
    const gutterHost = document.querySelector<HTMLElement>('.workbook-area')
    outlineGutterRef.current = gutterHost
      ? installOutlineGutter({
          runtime,
          host: gutterHost,
          state: () => lazyWorkbookRef.current,
          onToggleGroup: (axis, group, collapsed) =>
            toggleOutlineGroup(dataToolsContext(), axis, group, collapsed),
          onLevel: (axis, level) => showOutlineLevel(dataToolsContext(), axis, level),
        })
      : null
    const scrollDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.Scroll,
      (params) => {
        const { worksheet } = params
        // The event carries the true post-scroll position; getVisibleRange
        // inside loadVisibleRange lags a frame.
        const eventStart = params as { sheetViewStartRow?: number; sheetViewStartColumn?: number }
        void loadVisibleRange(
          runtime,
          lazyWorkbookRef,
          worksheet,
          setMessage,
          typeof eventStart.sheetViewStartRow === 'number' &&
            typeof eventStart.sheetViewStartColumn === 'number'
            ? { row: eventStart.sheetViewStartRow, column: eventStart.sheetViewStartColumn }
            : undefined,
        )
        let visible: ReturnType<typeof worksheet.getVisibleRange>
        try {
          visible = worksheet.getVisibleRange()
        } catch {
          // The lazy loader falls back to the top-left viewport while Univer
          // replaces its scroll controller; visual installation can wait.
          return
        }
        const viewportKey = visible
          ? `${worksheet.getSheetId()}:${visible.startRow}:${visible.endRow}:${visible.startColumn}:${visible.endColumn}`
          : worksheet.getSheetId()
        if (visualViewportKeyRef.current === viewportKey) return
        visualViewportKeyRef.current = viewportKey
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
        queueSparklineInstall(runtime, lazyWorkbookRef, sparklineDisposablesRef, sparklineTimerRef)
      },
    )
    const zoomDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SheetZoomChanged,
      ({ worksheet }) => {
        setZoomPercent(percentFromRatio(worksheet.getZoom()))
      },
    )
    // In-cell editor open/closed, read by the AutoSave tick: saving reloads
    // the workbook and would wipe an in-progress edit.
    // The main-process close guard only sees what the renderer reports, so an
    // open editor counts as one pending edit until it closes (its commit, if
    // any, then lands in the journal). Reported on open/close only — never per
    // keystroke.
    const syncCellEditorPending = (): void => {
      const state = lazyWorkbookRef.current
      window.desktopApi?.notifyPendingEdits?.(
        pendingEditsForClose(state ? journalSize(state.editJournal) : 0, editingCellRef.current),
      )
    }
    const editStartDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SheetEditStarted,
      () => {
        editingCellRef.current = true
        syncCellEditorPending()
      },
    )
    const editEndDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SheetEditEnded,
      () => {
        editingCellRef.current = false
        syncCellEditorPending()
      },
    )
    const sheetDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.ActiveSheetChanged,
      ({ activeSheet }) => {
        setActiveSheetId(activeSheet.getSheetId())
        if (installingFileSkeleton.current) return
        syncProgressivePreview(activeSheet.getSheetId())
        const state = lazyWorkbookRef.current
        const sheetId = activeSheet.getSheetId()
        const viewport = loadVisibleRange(runtime, lazyWorkbookRef, activeSheet, setMessage)
        if (state?.closure.bySheet) {
          const afterViewport = () => loadProgressiveSheetIndexes(runtime, state, sheetId)
          void viewport.then(afterViewport, afterViewport)
        }
        // formula view is per-sheet (sheetView/@showFormulas)
        applyShowFormulasView(runtime, lazyWorkbookRef.current, activeSheet.getSheetId())
        // zoom is per-sheet state; echo the new sheet's level
        setZoomPercent(percentFromRatio(activeSheet.getZoom()))
        refreshSelectionFormatRef.current()
        visualViewportKeyRef.current = ''
        if (!lazyWorkbookRef.current) {
          queueDemoVisualInstall(runtime)
        }
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
        queueSparklineInstall(runtime, lazyWorkbookRef, sparklineDisposablesRef, sparklineTimerRef)
      },
    )
    const editDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.BeforeSheetEditStart,
      (event) => {
        const state = lazyWorkbookRef.current
        if (!state) return
        const sheetId = event.worksheet.getSheetId()
        const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
        if (!sheet) return
        if (sheet.progressive && !state.sheetProtections.has(sheetId)) {
          event.cancel = true
          notifyPreviewWait()
          return
        }
        // Pivot output is baked into the worksheet; editing it would corrupt
        // the file's pivot semantics. Protected in every load mode; double-
        // clicking a PivotTable value cell drills down into a detail sheet.
        if (
          sheet.pivotRanges.some(
            (range) =>
              event.row >= range.startRow &&
              event.row <= range.endRow &&
              event.column >= range.startColumn &&
              event.column <= range.endColumn,
          )
        ) {
          event.cancel = true
          if (event.eventType === DeviceInputEventType.Dblclick) {
            const drilled = handlePivotDrillDownImpl(
              pivotContextRef.current(),
              event.row,
              event.column,
            )
            if (drilled !== null) {
              setMessage(
                `Drilled down ${drilled.matchCount} rows into ${drilled.suggestedSheetName}`,
              )
              return
            }
          }
          setMessage(t('appPivotCellNoEdit'))
          return
        }
        // Fully-loaded workbooks have nothing left to stream in.
        if (state.flags.preloadComplete) return
        // Editing a cell whose original content hasn't streamed in yet would
        // silently overwrite data the user never saw. Beyond the file's used
        // range every cell is genuinely empty, so those edits are safe — and
        // so are rows/columns inserted this session (journal-owned, nothing
        // streams into them). Bounds are screen-space: structural ops shift
        // the data extent.
        const ops = state.editJournal.structuralOps.get(sheetId) ?? []
        const beyondData =
          event.row >= sheet.rowCount + netAxisDelta(ops, 'row') ||
          event.column >= sheet.columnCount + netAxisDelta(ops, 'column')
        const journalOwned =
          ops.length > 0 &&
          (screenToFile(ops, 'row', event.row) === null ||
            screenToFile(ops, 'column', event.column) === null)
        const loaded = state.loadedRanges.get(sheetId)
        const inLoaded =
          loaded !== undefined &&
          event.row >= loaded.startRow &&
          event.row <= loaded.endRow &&
          event.column >= loaded.startColumn &&
          event.column <= loaded.endColumn
        // frozen rows and columns (or a split's panes) stay loaded
        const panes = pinnedPanes(state, sheetId, sheet)
        const pinnedRows = pinnedRowBand(panes)
        const pinnedColumns = pinnedColumnBand(panes)
        const inFrozen =
          loaded !== undefined &&
          ((pinnedRows !== null && event.row >= pinnedRows[0] && event.row <= pinnedRows[1]) ||
            (pinnedColumns !== null &&
              event.column >= pinnedColumns[0] &&
              event.column <= pinnedColumns[1]))
        if (!beyondData && !journalOwned && !inLoaded && !inFrozen) {
          event.cancel = true
          setMessage(t('appAreaStreaming'))
        }
      },
    )
    const calcEndDisposable = runtime.univerAPI.getFormula().calculationEnd((executed) => {
      if (executed === FormulaExecutedStateType.SUCCESS) {
        flushPendingChartDataSync(visualSyncContext())
      }
    })
    const journalDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CommandExecuted,
      (event) => {
        if (journalSuppression.active) return
        // The formula engine re-applies cached results with these execution
        // options; they are derived state, never user edits. They can still
        // land inside a chart series' c:f range, so dirty those cells for the
        // live chart sync (the user's own edit already queued its bounds).
        const options = event.options as { fromFormula?: boolean } | undefined
        const resultSync = formulaResultSyncBounds(
          { id: event.id, options, params: event.params },
          (id) => id === SET_RANGE_VALUES_MUTATION,
          cellValueBounds,
        )
        // Only after a user edit: the recalculation on open and volatile
        // cells must not journal a chart edit into an untouched workbook.
        const resultState = lazyWorkbookRef.current
        if (resultSync && (!resultState || journalHasEdits(resultState.editJournal))) {
          queueChartDataSync(resultSync.sheetId, resultSync.bounds)
        }
        if (options?.fromFormula) return
        // The copy finished (or failed); a stale source must not claim a
        // later, unrelated insert-sheet.
        if (event.id === COPY_SHEET_COMMAND) {
          pendingCopySource = undefined
          return
        }
        const rowColumn = ROW_COLUMN_MUTATIONS[event.id]
        const merge = MERGE_MUTATIONS[event.id]
        const axisAttr = AXIS_ATTR_MUTATIONS[event.id]
        if (
          event.id !== SET_RANGE_VALUES_MUTATION &&
          event.id !== SET_NUMFMT_MUTATION &&
          event.id !== REMOVE_NUMFMT_MUTATION &&
          !rowColumn &&
          !merge &&
          !axisAttr &&
          !SHEET_LIFECYCLE_MUTATIONS.has(event.id) &&
          event.id !== REORDER_RANGE_MUTATION &&
          !FILTER_MUTATIONS.has(event.id) &&
          !CF_MUTATIONS.has(event.id) &&
          !DV_MUTATIONS.has(event.id) &&
          !DEFINED_NAME_MUTATIONS.has(event.id) &&
          !NOTE_MUTATIONS.has(event.id) &&
          event.id !== MOVE_RANGE_MUTATION &&
          event.id !== MOVE_ROWS_MUTATION &&
          event.id !== SET_FROZEN_MUTATION &&
          event.id !== HELD_FREEZE_MUTATION &&
          event.id !== TOGGLE_GRIDLINES_MUTATION &&
          event.id !== SET_RIGHT_TO_LEFT_MUTATION &&
          event.id !== SET_ZOOM_OPERATION &&
          event.id !== SET_ZOOM_COMMAND
        ) {
          return
        }
        const state = lazyWorkbookRef.current
        if (!state) {
          // Demo mode journals nothing, but chart↔data sync still applies.
          if (event.id === SET_RANGE_VALUES_MUTATION) {
            const demoParams = event.params as
              { subUnitId?: string; cellValue?: unknown } | undefined
            const bounds = cellValueBounds(demoParams?.cellValue)
            if (demoParams?.subUnitId && bounds) queueChartDataSync(demoParams.subUnitId, bounds)
          }
          return
        }
        const params = event.params as
          | {
              unitId?: string
              subUnitId?: string
              cellValue?: unknown
              range?: IRange
              ranges?: IRange[]
              order?: Record<number, number>
              name?: string
              sheet?: { id?: string; name?: string }
            }
          | undefined
        if (params?.unitId !== `file-${state.file.sha256}`) return
        if (SHEET_LIFECYCLE_MUTATIONS.has(event.id)) {
          if (event.id === 'sheet.mutation.insert-sheet') {
            const { id, name } = params.sheet ?? {}
            if (typeof id === 'string' && typeof name === 'string') {
              if (pendingCopySource !== undefined) {
                recordSheetDuplicate(state.editJournal, id, name, pendingCopySource)
                threadStore.copySheet(pendingCopySource, id)
                if (
                  lazySheetMeta(state, pendingCopySource) &&
                  !(state.formulaMode && state.flags.preloadComplete)
                ) {
                  state.streamAliases.set(id, pendingCopySource)
                  const resident = state.loadedRanges.get(pendingCopySource)
                  if (resident) state.loadedRanges.set(id, resident)
                  // The copy becomes active before this handler ran; its
                  // first viewport load found no meta and bailed.
                  setTimeout(() => {
                    if (lazyWorkbookRef.current !== state) return
                    const copy = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(id)
                    if (copy) void loadVisibleRange(runtime, lazyWorkbookRef, copy, setMessage)
                  }, 0)
                }
                pendingCopySource = undefined
              } else {
                recordSheetInsert(state.editJournal, id, name)
                // a new sheet starts at Univer's own 1.0, not at what 100% draws
                // at on this platform (zoom-range.ts): it would show larger than
                // the workbook's other sheets
                if (SHEET_ZOOM_BASE !== 1) {
                  setTimeout(() => {
                    const workbook = runtime.univerAPI.getActiveWorkbook()
                    const added = workbook?.getSheetBySheetId(id)
                    if (!workbook || !added || added.getZoom() !== 1) return
                    // the operation, not `zoom()`: that is refused while a cell is edited
                    void runtime.univer
                      .__getInjector()
                      .get(ICommandService)
                      .executeCommand(SET_ZOOM_OPERATION, {
                        unitId: workbook.getId(),
                        subUnitId: id,
                        zoomRatio: ratioFromPercent(100),
                      })
                      .then(() => {
                        // the operation raises no zoom event, and the sheet was activated at 1.0
                        if (workbook.getActiveSheet()?.getSheetId() === id) {
                          setZoomPercent(percentFromRatio(added.getZoom()))
                        }
                      })
                  }, 0)
                }
              }
            }
          } else if (event.id === 'sheet.mutation.remove-sheet') {
            if (typeof params.subUnitId === 'string') {
              recordSheetRemove(state.editJournal, params.subUnitId)
              threadStore.removeSheet(params.subUnitId)
            }
          } else if (event.id === 'sheet.mutation.set-worksheet-order') {
            recordSheetOrderChange(state.editJournal)
          } else if (event.id === 'sheet.mutation.set-worksheet-hidden') {
            const hidden = (params as { hidden?: number | boolean }).hidden
            if (typeof params.subUnitId === 'string' && hidden !== undefined) {
              const originallyHidden =
                state.file.sheets.find((sheet) => sheet.id === params.subUnitId)?.hidden ?? false
              recordSheetHidden(
                state.editJournal,
                params.subUnitId,
                hidden === true || hidden === 1,
                originallyHidden,
              )
            }
          } else if (event.id === 'sheet.mutation.set-tab-color') {
            if (typeof params.subUnitId === 'string') {
              recordSheetTabColor(
                state.editJournal,
                params.subUnitId,
                (params as { color?: unknown }).color,
                state.file.sheets.find((sheet) => sheet.id === params.subUnitId)?.tabColor,
              )
            }
          } else if (typeof params.subUnitId === 'string' && typeof params.name === 'string') {
            const originalName = state.file.sheets.find(
              (sheet) => sheet.id === params.subUnitId,
            )?.name
            // The live sync matches series refs against live sheet names, so
            // in-memory refs must follow the rename (the file's own c:f refs
            // are rewritten independently at save time).
            const previousName =
              state.editJournal.sheets.renamed.get(params.subUnitId) ??
              state.editJournal.sheets.added.get(params.subUnitId)?.name ??
              originalName
            recordSheetRename(state.editJournal, params.subUnitId, params.name, originalName)
            if (previousName !== undefined && previousName !== params.name) {
              renameChartRefsForSheet(state, previousName, params.name)
            }
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        // Move-range carries its sheet ids inside from/to, not at top level.
        if (event.id === MOVE_RANGE_MUTATION) {
          const move = event.params as
            | {
                from?: { subUnitId?: string; value?: unknown }
                to?: { subUnitId?: string; value?: unknown }
                fromRange?: IRange
                toRange?: IRange
              }
            | undefined
          const fromSheet = move?.from?.subUnitId ?? params.subUnitId
          const toSheet = move?.to?.subUnitId ?? params.subUnitId
          const fromRange = move?.fromRange ?? matrixBounds(move?.from?.value)
          const toRange = move?.toRange ?? matrixBounds(move?.to?.value)
          if (fromSheet && fromRange) journalRangeSnapshot(runtime, state, fromSheet, fromRange)
          if (toSheet && toRange) journalRangeSnapshot(runtime, state, toSheet, toRange)
          if (fromSheet && fromRange && toSheet && toRange) {
            threadStore.moveRange(fromSheet, fromRange, toSheet, toRange)
          }
          // Moved cells feed charts too, same as value mutations.
          if (fromSheet && fromRange) queueChartDataSync(fromSheet, fromRange)
          if (toSheet && toRange) queueChartDataSync(toSheet, toRange)
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        // Workbook-level: defined-name mutations carry no subUnitId.
        if (DEFINED_NAME_MUTATIONS.has(event.id)) {
          recordDefinedNamesChange(state.editJournal)
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        // The sheets-note mutations name their sheet `sheetId`, not
        // `subUnitId` — they must be handled before the generic subUnitId
        // guard, which silently swallowed every note edit (notes changed on
        // screen but never reached the save).
        if (NOTE_MUTATIONS.has(event.id)) {
          const noteSheetId = (params as { sheetId?: string }).sheetId ?? params.subUnitId
          if (noteSheetId) {
            recordNoteChange(state.editJournal, noteSheetId)
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (!params.subUnitId) return
        if (axisAttr) {
          const attrParams = event.params as {
            ranges?: IRange[]
            rowHeight?: number | Record<number, number>
            colWidth?: number | Record<number, number>
            autoHeightInfo?: number | Record<number, number>
          }
          const uniform = axisAttr.axis === 'row' ? attrParams.rowHeight : attrParams.colWidth
          const toFileSize = (pixels: number): number =>
            axisAttr.axis === 'row'
              ? Math.round(pixels * 0.75 * 100) / 100
              : pixelsToCharacterWidth(pixels)
          for (const range of attrParams.ranges ?? []) {
            const start = axisAttr.axis === 'row' ? range.startRow : range.startColumn
            const end = axisAttr.axis === 'row' ? range.endRow : range.endColumn
            if (!Number.isInteger(start) || !Number.isInteger(end) || end < start) continue
            if (end - start >= 100_000) continue
            const sizeKind = axisAttr.axis === 'row' ? 'set-row-size' : 'set-col-size'
            if (axisAttr.kind === 'hidden') {
              recordStructuralOp(state.editJournal, params.subUnitId, {
                kind: axisAttr.axis === 'row' ? 'set-rows-hidden' : 'set-cols-hidden',
                start,
                end,
                hidden: axisAttr.hidden === true,
              })
            } else if (axisAttr.kind === 'auto-size') {
              // Setting an explicit height ALSO emits this mutation with
              // autoHeightInfo=0 (auto off) — only auto ON resets the height.
              const info = attrParams.autoHeightInfo
              if (typeof info === 'number') {
                if (info === 1) {
                  recordStructuralOp(state.editJournal, params.subUnitId, {
                    kind: sizeKind,
                    start,
                    end,
                    size: null,
                  })
                }
              } else if (info && typeof info === 'object') {
                const rows = runtime.univerAPI
                  .getActiveWorkbook()
                  ?.getSheetBySheetId(params.subUnitId)
                  ?.getSheet()
                  .getRowManager()
                for (let line = start; line <= end; line += 1) {
                  if (info[line] === 0) {
                    // Undoing an auto-fit turns auto off again and sends no
                    // height: the row shows its own height once more, so that
                    // is what the save writes, not the fit it replaces.
                    const pixels = rows?.getRow(line)?.h
                    recordStructuralOp(state.editJournal, params.subUnitId, {
                      kind: sizeKind,
                      start: line,
                      end: line,
                      size: typeof pixels === 'number' && pixels > 0 ? toFileSize(pixels) : null,
                    })
                    continue
                  }
                  // An undo restores "never set", which is auto as well.
                  recordStructuralOp(state.editJournal, params.subUnitId, {
                    kind: sizeKind,
                    start: line,
                    end: line,
                    size: null,
                  })
                }
              }
            } else if (typeof uniform === 'number') {
              recordStructuralOp(state.editJournal, params.subUnitId, {
                kind: sizeKind,
                start,
                end,
                size: toFileSize(uniform),
              })
            } else if (uniform && typeof uniform === 'object') {
              // Per-line sizes (undo restores): one op per line in the range.
              for (let line = start; line <= end; line += 1) {
                const pixels = uniform[line]
                if (typeof pixels !== 'number') continue
                recordStructuralOp(state.editJournal, params.subUnitId, {
                  kind: sizeKind,
                  start: line,
                  end: line,
                  size: toFileSize(pixels),
                })
              }
            }
          }
          // Resizes and hidden lines move the automatic page boundaries.
          if (pageBreakLayersRef.current.has(params.subUnitId)) {
            installPageBreakLayers(params.subUnitId)
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (FILTER_MUTATIONS.has(event.id)) {
          recordFilterChange(state.editJournal, params.subUnitId)
          if (
            event.id === 'sheet.mutation.set-filter-range' &&
            isLargeFilterSheet(state, params.subUnitId)
          ) {
            const worksheet = runtime.univerAPI
              .getActiveWorkbook()
              ?.getSheetBySheetId(params.subUnitId)
            if (worksheet) extendLargeFilterRange(runtime, state, worksheet)
          }
          if (event.id === 'sheet.mutation.remove-filter') {
            resetLargeFilter(state, params.subUnitId)
            const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
            if (worksheet?.getSheetId() === params.subUnitId) {
              void loadVisibleRange(runtime, lazyWorkbookRef, worksheet, setMessage)
            }
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (CF_MUTATIONS.has(event.id)) {
          recordCfChange(state.editJournal, params.subUnitId)
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (DV_MUTATIONS.has(event.id)) {
          if (params.subUnitId) {
            recordDvChange(state.editJournal, params.subUnitId)
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        // the freeze a split sheet holds aside is still the sheet's own: saved like one
        const heldFreeze = event.id === HELD_FREEZE_MUTATION
        if (event.id === SET_FROZEN_MUTATION || heldFreeze) {
          const freeze = event.params as
            | {
                subUnitId?: string
                startRow?: number
                startColumn?: number
                ySplit?: number
                xSplit?: number
              }
            | undefined
          if (isViewSplit(event.params)) {
            // A view split is no freeze of the sheet: nothing to journal or
            // save. Its panes stay on screen like frozen ones, so the
            // streaming eviction guard and strip loaders keep and fetch
            // them, wherever the top pane's rows start; once it ends, the
            // sheet's own freeze is what they keep again.
            if (freeze?.subUnitId) {
              setSplitPanes(
                state,
                freeze.subUnitId,
                splitRef.current?.sheetId() === freeze.subUnitId ? panesOfFreeze(freeze) : null,
              )
              state.frozenStripKeys.delete(freeze.subUnitId)
              state.frozenRowStripKeys.delete(freeze.subUnitId)
              const splitSheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
              if (splitSheet?.getSheetId() === freeze.subUnitId) {
                void loadVisibleRange(runtime, lazyWorkbookRef, splitSheet, setMessage)
              }
            }
            return
          }
          // the sheet's own freeze (the split controller has already let a
          // split go when one takes its place)
          if (freeze?.subUnitId && !heldFreeze) setSplitPanes(state, freeze.subUnitId, null)
          // Recording from the mutation (not the ribbon handler) keeps the
          // journal in step with Univer's undo/redo of the freeze.
          if (freeze?.subUnitId && !isSheetRemoved(state.editJournal, freeze.subUnitId)) {
            const frozenRows = Math.max(0, freeze.ySplit ?? 0)
            const frozenColumns = Math.max(0, freeze.xSplit ?? 0)
            recordPageSetup(state.editJournal, freeze.subUnitId, {
              frozenRows,
              frozenColumns,
            })
            setPendingEdits(journalSize(state.editJournal))
            // The streaming eviction guard and the frozen strip loaders read
            // the freeze from the parsed file model, which an in-session
            // freeze never reached — the guard stayed off and the next window
            // advance null-wiped the pinned rows (a frozen top row that
            // "unfroze" after scrolling a streamed workbook — really pinned
            // but blank).
            // Keep the model in step with the mutation (ribbon, AI op,
            // undo/redo alike) and refetch the strips for the new split.
            const sheetMeta = state.file.sheets.find(
              (candidate) => candidate.id === freeze.subUnitId,
            )
            if (sheetMeta) {
              sheetMeta.freeze =
                frozenRows === 0 && frozenColumns === 0 ? null : { frozenRows, frozenColumns }
              state.frozenStripKeys.delete(freeze.subUnitId)
              state.frozenRowStripKeys.delete(freeze.subUnitId)
              const frozenSheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
              if (frozenSheet?.getSheetId() === freeze.subUnitId) {
                void loadVisibleRange(runtime, lazyWorkbookRef, frozenSheet, setMessage)
              }
            }
          }
          return
        }
        if (event.id === TOGGLE_GRIDLINES_MUTATION) {
          const gridlines = event.params as
            { subUnitId?: string; showGridlines?: number } | undefined
          if (
            gridlines?.subUnitId &&
            gridlines.showGridlines !== undefined &&
            !isSheetRemoved(state.editJournal, gridlines.subUnitId)
          ) {
            recordPageSetup(state.editJournal, gridlines.subUnitId, {
              showGridlines: gridlines.showGridlines === 1,
            })
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (event.id === SET_RIGHT_TO_LEFT_MUTATION) {
          // Journaling from the mutation (not the ribbon handler) keeps the
          // save in step with Univer's own undo/redo of the direction flip;
          // the rebuild also re-runs the mirrored viewport anchors, which
          // undo/redo dispatches without the command's render side effects.
          const rtl = event.params as { subUnitId?: string; rightToLeft?: number } | undefined
          if (
            rtl?.subUnitId &&
            rtl.rightToLeft !== undefined &&
            !isSheetRemoved(state.editJournal, rtl.subUnitId)
          ) {
            recordPageSetup(state.editJournal, rtl.subUnitId, {
              rightToLeft: rtl.rightToLeft === 1,
            })
            setPendingEdits(journalSize(state.editJournal))
          }
          refreshSheetRender(runtime)
          return
        }
        if (event.id === SET_ZOOM_OPERATION || event.id === SET_ZOOM_COMMAND) {
          // Excel persists the normal-view zoom in the file; without this the
          // save keeps the stored zoom and the post-save session reload snaps
          // the view back to it.
          const zoom = event.params as { subUnitId?: string; zoomRatio?: number } | undefined
          if (
            zoom?.subUnitId &&
            typeof zoom.zoomRatio === 'number' &&
            Number.isFinite(zoom.zoomRatio) &&
            !isSheetRemoved(state.editJournal, zoom.subUnitId)
          ) {
            recordPageSetup(state.editJournal, zoom.subUnitId, {
              // the percent the user sees, which is Excel's (zoom-range.ts)
              zoomScale: percentFromRatio(zoom.zoomRatio),
            })
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (event.id === REORDER_RANGE_MUTATION) {
          if (params.range) {
            journalRangeSnapshot(runtime, state, params.subUnitId, params.range, params.order)
            // Sorted cells feed charts too, same as value mutations.
            queueChartDataSync(params.subUnitId, params.range)
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (rowColumn || event.id === MOVE_ROWS_MUTATION) {
          let structuralOp: StructuralJournalOp
          if (rowColumn) {
            const range = params.range
            if (!range) return
            const index = rowColumn.axis === 'row' ? range.startRow : range.startColumn
            const count =
              rowColumn.axis === 'row'
                ? range.endRow - range.startRow + 1
                : range.endColumn - range.startColumn + 1
            if (count <= 0) return
            structuralOp = { kind: rowColumn.kind, index, count }
          } else {
            const move = event.params as { sourceRange?: IRange; targetRange?: IRange } | undefined
            if (!move?.sourceRange || !move.targetRange) return
            const index = move.sourceRange.startRow
            const count = move.sourceRange.endRow - move.sourceRange.startRow + 1
            const before = move.targetRange.startRow
            if (count <= 0 || (before >= index && before <= index + count)) return
            structuralOp = { kind: 'move-rows', index, count, before }
          }
          const structuralSheetId = params.subUnitId
          // Refs are matched by live sheet name (they follow renames).
          const structuralSheetName =
            runtime.univerAPI
              .getActiveWorkbook()
              ?.getSheetBySheetId(structuralSheetId)
              ?.getSheetName() ??
            state.file.sheets.find((sheet) => sheet.id === structuralSheetId)?.name
          // Undo of a filled insert (see below) must still cancel the insert:
          // drop the fill op so the inverse remove meets the insert itself.
          if (rowColumn && rowColumn.kind.startsWith('remove')) {
            const ops = state.editJournal.structuralOps.get(structuralSheetId)
            const fill = ops?.[ops.length - 1]
            const insert = ops?.[ops.length - 2]
            const rows = rowColumn.axis === 'row'
            if (
              fill &&
              insert &&
              'level' in fill &&
              fill.kind === (rows ? 'set-rows-outline' : 'set-cols-outline') &&
              'index' in insert &&
              insert.kind === (rows ? 'insert-rows' : 'insert-cols') &&
              insert.index === structuralOp.index &&
              insert.count === structuralOp.count &&
              fill.start === structuralOp.index &&
              fill.end === structuralOp.index + structuralOp.count - 1
            ) {
              ops.pop()
            }
          }
          recordStructuralOp(
            state.editJournal,
            structuralSheetId,
            structuralOp,
            structuralSheetName,
          )
          if (structuralOp.kind === 'move-rows') {
            const outline = sheetOutline(state, structuralSheetId)
            moveOutlineEntries(
              outline.rows,
              structuralOp.index,
              structuralOp.count,
              structuralOp.before,
            )
            outline.version += 1
          }
          if (rowColumn) {
            const outline = sheetOutline(state, structuralSheetId)
            const filled = shiftOutlineEntries(
              rowColumn.axis === 'row' ? outline.rows : outline.cols,
              structuralOp.index,
              rowColumn.kind.startsWith('insert') ? structuralOp.count : -structuralOp.count,
            )
            if (filled > 0) {
              recordStructuralOp(state.editJournal, structuralSheetId, {
                kind: rowColumn.axis === 'row' ? 'set-rows-outline' : 'set-cols-outline',
                start: structuralOp.index,
                end: structuralOp.index + structuralOp.count - 1,
                level: filled,
              })
            }
            outline.version += 1
          }
          threadStore.applyStructuralOp(structuralSheetId, structuralOp)
          // File visuals shift on-screen too (the save shifts the file's own
          // anchors and c:f refs independently); keeping the in-memory copy in
          // the new space keeps the preview and the live data sync honest.
          state.file.visuals.forEach((visual, at) => {
            state.file.visuals[at] = shiftVisualForStructuralOp(
              visual,
              structuralSheetId,
              structuralSheetName,
              structuralOp,
            )
          })
          refreshLazyVisuals(state)
          // Allow-edit ranges are kept in screen space; the page-break
          // overlay's boundaries moved with the rows/columns too.
          const protectedRanges = state.sheetProtectedRanges.get(structuralSheetId)
          if (protectedRanges && protectedRanges.length > 0) {
            state.sheetProtectedRanges.set(
              structuralSheetId,
              mapProtectedRanges(protectedRanges, [structuralOp]),
            )
          }
          if (pageBreakLayersRef.current.has(structuralSheetId)) {
            installPageBreakLayers(structuralSheetId)
          }
          // Univer shifted its installed cells itself, but the loaded-range
          // bookkeeping and frozen strip are now stale — refetch the viewport
          // through the updated coordinate mapping. Moves are exempt: they
          // are gated to fully loaded sheets, and the refetch would re-install
          // cells through undoable commands, burying the move's undo entry.
          if (structuralOp.kind !== 'move-rows') {
            state.loadedRanges.delete(params.subUnitId)
            state.frozenStripKeys.delete(params.subUnitId)
            state.frozenRowStripKeys.delete(params.subUnitId)
          }
          // Pinned closure values shift with the model; pinned formulas are
          // dropped — Univer rewrote their references in the model, so a
          // stale snapshot must not be re-applied after eviction.
          const pinnedClosure = state.closure.pinned.get(params.subUnitId)
          if (pinnedClosure && 'index' in structuralOp) {
            const shifted = shiftPinnedCells(pinnedClosure, structuralOp)
            for (const [key, cell] of [...shifted]) {
              if (cell.f !== undefined) shifted.delete(key)
            }
            state.closure.pinned.set(params.subUnitId, shifted)
          }
          // The recalc fallback reads the on-disk file; structural edits
          // desync every coordinate, so its overlays must not re-apply.
          state.recalc.overlay.clear()
          state.recalc.externalOverlay.clear()
          state.recalc.formulaCells.clear()
          const activeSheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
          if (activeSheet?.getSheetId() === params.subUnitId) {
            void loadVisibleRange(runtime, lazyWorkbookRef, activeSheet, setMessage)
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (merge) {
          for (const range of params.ranges ?? []) {
            if (range.endRow < range.startRow || range.endColumn < range.startColumn) continue
            if (
              merge === 'merge-cells' &&
              range.endRow === range.startRow &&
              range.endColumn === range.startColumn
            ) {
              continue
            }
            recordStructuralOp(state.editJournal, params.subUnitId, {
              kind: merge,
              range: {
                startRow: range.startRow,
                endRow: range.endRow,
                startColumn: range.startColumn,
                endColumn: range.endColumn,
              },
            })
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        // Copy-sheet batches a large source's cellData into follow-up chunk
        // mutations; the save clones the worksheet part, so journaling them
        // as edits would duplicate (and re-encode) content the clone covers.
        // A >20k-cell paste (and its undo/redo) splits into chunks with the
        // same flag but runs them as plain mutations; copy-sheet's real local
        // pass is the idle re-run, which carries onlyLocal.
        const chunkOptions = event.options as { onlyLocal?: boolean } | undefined
        if (
          (event.params as { __splitChunk__?: boolean } | undefined)?.__splitChunk__ &&
          chunkOptions?.onlyLocal
        ) {
          return
        }
        const recorded =
          event.id === SET_NUMFMT_MUTATION
            ? recordSetNumfmt(state.editJournal, params.subUnitId, params)
            : event.id === REMOVE_NUMFMT_MUTATION
              ? recordRemoveNumfmt(state.editJournal, params.subUnitId, params)
              : recordSetRangeValues(
                  state.editJournal,
                  params.subUnitId,
                  params.cellValue,
                  sharedFormulaResolverFor(runtime, params.subUnitId),
                  (row, column) => {
                    const sheetId = params.subUnitId
                    if (!sheetId) return undefined
                    const sheet = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)
                    return sheet?.getRange(row, column)?.getCellDatas()?.[0]?.[0]?.t ?? undefined
                  },
                )
        if (recorded.length === 0) return
        setPendingEdits(journalSize(state.editJournal))
        const contentEdited = recorded.some(
          (entry) => entry.hasValue || entry.formula !== undefined,
        )
        if (contentEdited) {
          const valueEntries = recorded.filter(
            (entry) => entry.hasValue || entry.formula !== undefined,
          )
          queueChartDataSync(params.subUnitId, {
            startRow: Math.min(...valueEntries.map((entry) => entry.row)),
            endRow: Math.max(...valueEntries.map((entry) => entry.row)),
            startColumn: Math.min(...valueEntries.map((entry) => entry.column)),
            endColumn: Math.max(...valueEntries.map((entry) => entry.column)),
          })
          // Sparkline values read live from the grid — re-render them too.
          if (
            state.editJournal.sparklineAdds.length > 0 ||
            state.file.sheets.some((sheet) => sheet.sparklines.length > 0) ||
            [...(state.deferredSparklines?.values() ?? [])].some((groups) => groups.length > 0)
          ) {
            queueSparklineInstall(
              runtime,
              lazyWorkbookRef,
              sparklineDisposablesRef,
              sparklineTimerRef,
            )
          }
        }
        if (
          !state.formulaMode &&
          contentEdited &&
          formulaClosureStatus(
            state,
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId(),
          ) === 'unavailable' &&
          state.recalc.failures < RECALC_MAX_FAILURES
        ) {
          queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
        } else if (
          !state.formulaMode &&
          formulaClosureStatus(state, params.subUnitId) !== 'active' &&
          recorded.some((entry) => entry.formula)
        ) {
          setMessage(t('appFormulaRecordedPartial'))
        }
      },
    )
    const structuralDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.BeforeCommandExecute,
      (event) => {
        const state = lazyWorkbookRef.current
        if (journalSuppression.active || !state) return
        if (event.id === SET_RANGE_VALUES_COMMAND || event.id === SET_RANGE_VALUES_MUTATION) {
          // Quadratic array-criteria formulas (distinct-count COUNTIF idioms
          // over 80k+ rows) freeze the main-thread formula engine for
          // minutes; block them at the edit gate. The AI path is rejected
          // earlier with a model-facing message — this covers typing, and the
          // mutation id covers paste/autofill, which apply mutations directly.
          // Engine-derived mutations (result apply, reference rewrites) carry
          // fromFormula and only restate formulas that already passed.
          const options = event.options as { fromFormula?: boolean } | undefined
          if (options?.fromFormula) return
          const params = event.params as
            { subUnitId?: string; value?: unknown; cellValue?: unknown } | undefined
          const formulas = collectCellFormulaTexts(params?.value ?? params?.cellValue)
          if (formulas.length > 0) {
            const subUnitId =
              params?.subUnitId ??
              runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
            const hostName =
              state.file.sheets.find((candidate) => candidate.id === subUnitId)?.name ?? ''
            const costSheets = state.file.sheets.map((candidate) => ({
              name: candidate.name,
              rows: candidate.rowCount,
              columns: candidate.columnCount,
            }))
            if (
              formulas.some(
                (formula) => quadraticFormulaError(formula, hostName, costSheets) !== null,
              )
            ) {
              event.cancel = true
              setMessage(t('appFormulaTooExpensive'))
            }
          }
          return
        }
        if (CF_RULE_COMMAND_PATTERN.test(event.id)) {
          // The Univer panel offers rules base OOXML cannot hold (x14-only
          // icon sets, date-occurring, equal/notEqual average, …); block them
          // here instead of failing the whole save later.
          const rule = (
            event.params as
              | {
                  rule?: { rule?: Record<string, unknown> & { type?: string; config?: unknown } }
                }
              | undefined
          )?.rule?.rule
          if (rule?.type === 'iconSet' && !iconSetSaveable(rule.config)) {
            event.cancel = true
            setMessage(t('appIconSetUnsupported'))
            return
          }
          if (rule && cfRuleUnsaveableReason(rule) !== null) {
            event.cancel = true
            setMessage(t('appCfRuleUnsaveable'))
          }
          return
        }
        if (STRUCTURAL_EDIT_COMMAND_PATTERN.test(event.id)) {
          // Row/column inserts/removals and merges are allowed in every load
          // mode: viewport reads translate screen ↔ file coordinates through
          // the journaled operation stream (view-transform.ts), and the save
          // replays the same stream against the file. Sheets carrying pivot
          // tables are the exception — a shift would desync the baked pivot
          // output from its definition.
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const sheet = state.file.sheets.find((candidate) => candidate.id === subUnitId)
          if (sheet && sheet.pivotRanges.length > 0) {
            event.cancel = true
            setMessage(t('appPivotSheetNoStructural'))
            return
          }
          // Excel parity (D-H5): deleting rows/columns solely referenced by
          // formulas is allowed; Univer rewrites references to #REF! and the
          // save path mirrors the same rewrite.
          return
        }
        if (
          SORT_COMMAND_PATTERN.test(event.id) ||
          FILTER_COMMAND_PATTERN.test(event.id) ||
          event.id === OPEN_FILTER_PANEL_OPERATION ||
          event.id === MOVE_RANGE_COMMAND ||
          event.id === MOVE_ROWS_COMMAND ||
          RANGE_SHIFT_COMMAND_PATTERN.test(event.id)
        ) {
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const isAddedSheet =
            subUnitId !== undefined && state.editJournal.sheets.added.has(subUnitId)
          const isFilter =
            FILTER_COMMAND_PATTERN.test(event.id) || event.id === OPEN_FILTER_PANEL_OPERATION
          // Filtering only hides rows, so it is safe on the complete data
          // even without live formulas — after a full preload it unlocks.
          // The panel itself is also gated: opened mid-stream it builds its
          // by-value counts from whatever happens to be loaded and reports
          // them as the column's content (24 rows of a value
          // whose real count was 125, 2 008 phantom blanks).
          if (isFilter && !isAddedSheet && !state.flags.preloadComplete) {
            event.cancel = true
            // A silent footer note read as "filtering is broken" — raise an
            // explicit offer to fully load instead.
            // Formula-mode workbooks preload automatically at open — the gate
            // only holds during that brief window. Any other running
            // preload (Load all, Print / PDF export) shows the same notice.
            const verdict = fullLoadGate({
              formulaMode: state.formulaMode,
              preloadRunning: state.flags.preloadRunning,
              cellCounts: workbookCellCounts(state.file.sheets),
            })
            if (verdict === 'workbookTooLarge' && subUnitId !== undefined) {
              const workbook = runtime.univerAPI.getActiveWorkbook()
              const worksheet = workbook?.getSheetBySheetId(subUnitId)
              const current = () => lazyWorkbookRef.current === state
              const finish = async () => {
                if (!current()) return
                setPendingEdits(journalSize(state.editJournal))
                if (
                  workbook &&
                  worksheet &&
                  workbook.getActiveSheet()?.getSheetId() === subUnitId
                ) {
                  const range = filterModelFor(runtime, worksheet)?.getRange()
                  const anchor = getScrollAnchor(workbook, worksheet)
                  const column = anchor?.column ?? 0
                  if (range && anchor?.row !== range.startRow) {
                    worksheet.scrollToCell(range.startRow, column)
                  }
                  await loadVisibleRange(
                    runtime,
                    lazyWorkbookRef,
                    worksheet,
                    setMessage,
                    range ? { row: range.startRow, column } : undefined,
                  )
                }
                if (current()) setMessage(t('appReadyInitial'))
              }
              if (event.id === OPEN_FILTER_PANEL_OPERATION && worksheet) {
                const column = (event.params as { col?: number } | undefined)?.col
                if (typeof column === 'number') {
                  const target = streamedFilterTarget(
                    runtime,
                    state,
                    worksheet,
                    column,
                    async (criteria) => {
                      await setLargeFilterCriteria(
                        runtime,
                        state,
                        worksheet,
                        column,
                        criteria,
                        current,
                      )
                      if (!current()) return
                      await runtime.univerAPI.executeCommand('sheet.operation.close-filter-panel')
                      await finish()
                    },
                  )
                  if (target) prepareLargeFilterPanel(runtime, lazyWorkbookRef, target)
                }
              }
              const action = worksheet ? largeFilterAction(event.id, event.params, worksheet) : null
              if (!action) {
                event.cancel = false
                return
              }
              setMessage(t('appLargeFilterApplying'))
              void action(runtime, state, current)
                .then(finish)
                .catch((error: unknown) => setMessage(String(error)))
              return
            }
            if (verdict === 'loading') {
              // The footer note alone read as "filtering is broken" (a user
              // clicked Filter during the silent print load and saw nothing
              // happen) — surface it where the click landed too.
              setMessage(t('appFullLoadRunning'))
              showToast(t('appFullLoadRunning'), 'info')
            } else setFullLoadPrompt(verdict === 'offerFullLoad' ? 'ask' : 'tooLarge')
            return
          }
          if (!isFilter) {
            // move-rows journals as a structural op, not a cell snapshot
            const ranges =
              event.id === MOVE_ROWS_COMMAND
                ? []
                : reorderCommandRanges(
                    event.id,
                    event.params,
                    runtime.univerAPI.getActiveWorkbook()?.getActiveRange()?.getRange(),
                    subUnitId === undefined ? null : lazySheetScreenExtent(state, subUnitId),
                  )
            const verdict = reorderGate({
              formulaMode: state.formulaMode,
              preloadComplete: state.flags.preloadComplete,
              preloadRunning: state.flags.preloadRunning,
              isAddedSheet,
              cellCounts: workbookCellCounts(state.file.sheets),
              rangeCells: largestRangeCells(ranges),
              rangeHasStreamedFormulas: () =>
                subUnitId !== undefined && rangeHasStreamedFormulas(state, subUnitId, ranges),
            })
            if (verdict !== 'allow') {
              event.cancel = true
              if (verdict === 'loading') {
                setMessage(t('appFullLoadRunning'))
                showToast(t('appFullLoadRunning'), 'info')
              } else if (verdict === 'offerFullLoad') setFullLoadPrompt('ask')
              else if (verdict === 'workbookTooLarge') {
                if (event.id === MOVE_RANGE_COMMAND && ranges[0]?.rangeType === RANGE_TYPE.COLUMN) {
                  // A full-column selection border can start a drag-move
                  // next to the header's resize handle. Keep a move blocked
                  // without putting a full-load dialog over the grid.
                  const message = t('appMoveRowsColsUnsaved')
                  setMessage(message)
                  showToast(message, 'info')
                } else setFullLoadPrompt('tooLarge')
              } else if (verdict === 'valueModeFormulas') setMessage(t('appSortValueModeFormulas'))
              else setMessage(t('appSortRangeTooLarge'))
              return
            }
          }
          if (
            (event.id === MOVE_RANGE_COMMAND ||
              event.id === MOVE_ROWS_COMMAND ||
              RANGE_SHIFT_COMMAND_PATTERN.test(event.id)) &&
            state.file.sheets.find((candidate) => candidate.id === subUnitId)?.pivotRanges.length
          ) {
            event.cancel = true
            setMessage(t('appPivotSheetNoMove'))
            return
          }
          return
        }
        if (event.id === AUTO_FILL_COMMAND && !state.flags.preloadComplete) {
          const target = (event.params as { targetRange?: IRange } | undefined)?.targetRange
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const sheet = state.file.sheets.find((candidate) => candidate.id === subUnitId)
          const loaded = subUnitId === undefined ? undefined : state.loadedRanges.get(subUnitId)
          const ops =
            subUnitId === undefined ? [] : (state.editJournal.structuralOps.get(subUnitId) ?? [])
          const beyondRow = sheet === undefined ? 0 : sheet.rowCount + netAxisDelta(ops, 'row')
          const beyondColumn =
            sheet === undefined ? 0 : sheet.columnCount + netAxisDelta(ops, 'column')
          const covered =
            target !== undefined &&
            (target.startRow >= beyondRow ||
              target.startColumn >= beyondColumn ||
              (loaded !== undefined &&
                target.startRow >= loaded.startRow &&
                target.endRow <= loaded.endRow &&
                target.startColumn >= loaded.startColumn &&
                target.endColumn <= loaded.endColumn))
          if (!covered) {
            event.cancel = true
            setMessage(t('appAutofillStreaming'))
          }
          return
        }
        if (DV_EDIT_COMMAND_PATTERN.test(event.id)) {
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const isAddedSheet =
            subUnitId !== undefined && state.editJournal.sheets.added.has(subUnitId)
          // The save rewrites the whole section from Univer's model, so the
          // file's own rules must be in the model before any edit.
          if (!isAddedSheet && (subUnitId === undefined || !state.appliedDvSheets.has(subUnitId))) {
            event.cancel = true
            setMessage(t('appDvNeedsIndexed'))
          }
          return
        }
        if (STRUCTURE_LOCK_COMMANDS.has(event.id) && workbookStructureLocked(state)) {
          event.cancel = true
          setMessage(t('appWorkbookStructureLocked'))
          return
        }
        if (event.id === COPY_SHEET_COMMAND) {
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const isAddedSheet =
            subUnitId !== undefined && state.editJournal.sheets.added.has(subUnitId)
          // The Univer-side copy clones only the resident window of a
          // streamed source; the insert-sheet handler below aliases the copy
          // to its source so the rest streams in like any other sheet.
          const sheet = subUnitId === undefined ? undefined : lazySheetMeta(state, subUnitId)
          if (sheet && sheet.pivotRanges.length > 0) {
            event.cancel = true
            setMessage(t('appPivotSheetNoDuplicate'))
            return
          }
          // The save clones the worksheet part and fails closed on
          // sheet-scoped defined names — reject before the copy so the user
          // never sees Duplicate succeed and ⌘S fail. The sidecar flag covers
          // hidden and _xlnm.* built-ins the modeled definedNames omit
          // entirely; the scan remains as the older-sidecar fallback.
          const sourceIndex = state.file.sheets.findIndex((candidate) => candidate.id === sheet?.id)
          const scopedNames =
            sheet?.hasScopedDefinedNames ??
            (sourceIndex >= 0 &&
              (state.file.definedNames ?? []).some((name) => name.sheetIndex === sourceIndex))
          if (!isAddedSheet && scopedNames) {
            event.cancel = true
            setMessage(t('appDuplicateScopedNames'))
            return
          }
          if (subUnitId !== undefined) pendingCopySource = subUnitId
          return
        }
        if (BLOCKED_COMMAND_PATTERN.test(event.id)) {
          event.cancel = true
          setMessage(t('appMoveRowsColsUnsaved'))
        }
      },
    )
    // File-menu accelerators (⌘O/⌘S/⇧⌘S) arrive from the main process.
    const unsubscribeMenu =
      window.desktopApi?.onMenuAction((action) => menuActionRef.current(action)) ??
      (() => undefined)
    // Close guard chose Save: run the journal save and report the outcome.
    const unsubscribeCloseSave =
      window.desktopApi?.onCloseSaveRequest?.(() => void closeSaveRef.current()) ??
      (() => undefined)
    const gridHost = document.getElementById('univer-container')
    const disposePictureTransfer = gridHost
      ? installPictureTransfer(gridHost, {
          isCellEditing: () => editingCellRef.current,
          cellAtPoint: (x, y) => cellAtClientPoint(runtime, x, y),
          insert: (file, anchor) => handleInsertPictureFile(visualContext(), file, anchor),
        })
      : () => undefined
    // Double-click on a cell picture opens the viewer instead of the editor.
    const openCellImagePreview = (row: number, column: number): boolean => {
      const state = lazyWorkbookRef.current
      const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
      if (!state || !worksheet) return false
      const sheetId = worksheet.getSheetId()
      const session = cellImageAddAt(state.editJournal, sheetId, row, column)
      if (session) {
        setViewImage(session.dataUrl)
        return true
      }
      const fileImage = fileCellImageAt(
        state.editJournal,
        sheetId,
        state.file.sheets.find((sheet) => sheet.id === sheetId)?.cellImages ?? [],
        row,
        column,
      )
      if (!fileImage) return false
      void window.desktopApi
        .readWorkbookMedia({ sessionId: state.file.sessionId, visualId: fileImage.id })
        .then(async (media) => {
          const next = await workbookMediaDataUrl(media)
          if (next) setViewImage(next)
        })
        .catch((reason: unknown) => {
          console.warn(`cell picture preview unavailable (${fileImage.id})`, reason)
        })
      return true
    }
    const cellImageEditGuard = installCellImageEditGuard(runtime, (row, column) => {
      const state = lazyWorkbookRef.current
      const sheetId = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
      if (!state || !sheetId) return false
      return (
        cellImageAddAt(state.editJournal, sheetId, row, column) !== undefined ||
        fileCellImageAt(
          state.editJournal,
          sheetId,
          state.file.sheets.find((sheet) => sheet.id === sheetId)?.cellImages ?? [],
          row,
          column,
        ) !== undefined
      )
    })
    const disposeCellImagePreview = gridHost
      ? installCellImagePreview(gridHost, {
          isCellEditing: () => editingCellRef.current,
          cellAtPoint: (x, y) => cellAtClientPoint(runtime, x, y),
          openPreview: openCellImagePreview,
        })
      : () => undefined
    const disposeWheelZoom = gridHost
      ? installWheelZoomSteps(gridHost, {
          isCellEditing: () => editingCellRef.current,
          // the steps run on the percent the user sees (zoom-range.ts), not
          // rounded, so a continuous pinch keeps its fraction of a percent
          getZoom: () => {
            const ratio = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getZoom()
            return ratio === undefined ? undefined : ratio / SHEET_ZOOM_BASE
          },
          setZoom: (zoom) => void applyZoom(zoom * 100),
          // Univer's own pinch stops at the ratio limits of its facade, 0.1-4:
          // 10-400% only where 100% draws at 1.0
          continuousZoom: SHEET_ZOOM_BASE !== 1,
        })
      : () => undefined
    const selectionDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SelectionChanged,
      () => {
        refreshSelectionFormatRef.current()
        // A grid click ends any floating-visual selection.
        clearVisualSelection()
      },
    )
    // Style edits (ribbon, dialog, undo/redo, AI apply) all land as these
    // mutations; re-reading the selection keeps the ribbon echo current.
    const formatEchoDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CommandExecuted,
      ({ id }) => {
        if (
          id === SET_RANGE_VALUES_MUTATION ||
          id === SET_NUMFMT_MUTATION ||
          id === REMOVE_NUMFMT_MUTATION
        ) {
          refreshSelectionFormatRef.current()
        }
      },
    )
    const clickDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CellClicked,
      ({ worksheet, row, column }) => {
        const state = lazyWorkbookRef.current
        if (!state) return
        // A journaled link edit (set, changed, or removed) wins over the
        // file's streamed target.
        const journaled = hyperlinkEditAt(state.editJournal, worksheet.getSheetId(), row, column)
        const target =
          journaled !== undefined
            ? journaled
            : state.hyperlinkTargets.get(worksheet.getSheetId())?.get(`${row}:${column}`)
        if (target?.startsWith('http')) {
          void window.desktopApi.openExternal(target)
        } else if (target?.startsWith('#')) {
          navigateToAnchor(runtime, target.slice(1), setMessage)
        }
      },
    )
    return () => {
      unsubscribeMenu()
      unsubscribeCloseSave()
      offThemeChanged?.()
      offDocThemeChanged?.()
      offAuthorChanged?.()
      undoRedoSub.unsubscribe()
      findRevealDispose()
      gridGrowthDispose()
      split.dispose()
      splitRef.current = null
      tableAutoExpandDispose.dispose()
      sheetGroupEditingDispose.dispose()
      virtualScrollbarDispose()
      floatClipDispose()
      canvasResizeDispose()
      editorScrollFollow.dispose()
      cellModeDispose()
      wrapMeasureDisposable.dispose()
      prefersDark.removeEventListener('change', applyUniverDark)
      dateTextDisposable.dispose()
      filteredCopyDisposable.dispose()
      sortFormulaRefsDisposable.dispose()
      cellImageClearDisposable.dispose()
      tsvClipboardDisposable.dispose()
      formulaViewDisposable.dispose()
      formulaTextDisposable.dispose()
      numberSeparatorsDisposable.dispose()
      stopDisplayRepaint()
      dayFirstDateDisposable.dispose()
      leadingSignFormulaDisposable.dispose()
      graphemeDeleteDisposable.dispose()
      formulaBarAutosizeDisposable.dispose()
      formulaBarSurfaceDisposable.dispose()
      fxButtonDisposable.dispose()
      pickRelayDisposable.dispose()
      cachedValueDisposable.dispose()
      formulaNewlineDisposable.dispose()
      functionProbeDisposable.dispose()
      numberFormatFixDisposable.dispose()
      errorAlignDisposable.dispose()
      cellFilenameDisposable.dispose()
      rateFallbackDisposable.dispose()
      lookupVectorDisposable.dispose()
      ifsEmptySetDisposable.dispose()
      excel365AggregatorsDisposable.dispose()
      excel365Disposable.dispose()
      localeCoercionDisposable.dispose()
      criteriaCompareCacheDisposable.dispose()
      formulaLexerFixDisposable.dispose()
      sheetRenameFixDisposable.dispose()
      selectionWrapGuardDisposable.dispose()
      arrowCollapseDisposable.dispose()
      sheetProtectionDisposable.dispose()
      previewPermissionSub.unsubscribe()
      const currentWorkbook = runtime.univerAPI.getActiveWorkbook()
      if (currentWorkbook && previewLock.current === currentWorkbook.getId()) {
        setProgressivePreviewEditable(runtime, currentWorkbook, true)
        previewLock.current = null
      }
      streamedColumnWidthDisposable.dispose()
      ctrlDragFillDisposable.dispose()
      contextSubmenuReopenDisposable.dispose()
      contextSubmenuSwitchDisposable.dispose()
      multiRowAutofitDisposable.dispose()
      cellContextMenuDisposable.dispose()
      borderDragOpsDisposable.dispose()
      disposePastePopupShortcuts()
      unregisterInsertClipboardOpener()
      formatPainterDisposable.dispose()
      cfFormulaFoldDisposable.dispose()
      cfDisplayKeyDisposable.dispose()
      formulaParityDisposable.dispose()
      excelInputParityDisposable.dispose()
      excelAutoCompleteDisposable.dispose()
      selectionModesDisposable.dispose()
      excelAutofillParityDisposable.dispose()
      excelSortOrderDisposable.dispose()
      loadBaselineDisposable.dispose()
      nullResultDisposable.dispose()
      copyMaterializeDisposable.dispose()
      statusBarFileStatsDisposable.dispose()
      statusBarStatsFilterRef.current?.dispose()
      statusBarStatsFilterRef.current = null
      dataValidationChromeDisposable.dispose()
      dataValidationMarkerDisposable.dispose()
      threadedCommentDisposable.dispose()
      notePopupCardDisposable.dispose()
      threadStore.onChange = null
      ruleDetailDisposable()
      lazyFindDisposable.dispose()
      replaceAutoSearchDisposable.dispose()
      setFindReplaceService(null)
      crossHighlightRef.current?.dispose()
      crossHighlightRef.current = null
      headerEcho.dispose()
      outlineGutterRef.current?.dispose()
      outlineGutterRef.current = null
      scrollDisposable.dispose()
      zoomDisposable.dispose()
      editStartDisposable.dispose()
      editEndDisposable.dispose()
      sheetDisposable.dispose()
      editDisposable.dispose()
      calcEndDisposable.dispose()
      journalDisposable.dispose()
      structuralDisposable.dispose()
      selectionDisposable.dispose()
      formatEchoDisposable.dispose()
      clickDisposable.dispose()
      disposePictureTransfer()
      disposeCellImagePreview()
      cellImageEditGuard.dispose()
      disposeWheelZoom()
      if (visualInstallTimerRef.current) clearTimeout(visualInstallTimerRef.current)
      disposeVisuals(visualDisposablesRef.current)
      visualViewportKeyRef.current = ''
      const lazyState = lazyWorkbookRef.current
      lazyWorkbookRef.current = null
      clearLazyState(lazyState)
      if (lazyState) {
        void window.desktopApi.closeWorkbook(lazyState.file.sessionId)
      }
      runtime.univer.dispose()
      univerRef.current = null
    }
  }, [])

  // Canvas render state lives outside React; mirror the toggle into it.
  useEffect(() => {
    crossHighlightRef.current?.setVisible(crossHighlightVisible)
  }, [crossHighlightVisible])

  /// Demo-mode counterpart of queueVisualInstall: charts live in the adapter
  /// snapshot, so every grid rebuild (Apply/undo) and sheet switch re-installs
  /// them from there.
  function queueDemoVisualInstall(runtime: UniverRuntime): void {
    if (demoVisualInstallTimerRef.current) clearTimeout(demoVisualInstallTimerRef.current)
    demoVisualInstallTimerRef.current = setTimeout(function install() {
      demoVisualInstallTimerRef.current = null
      if (lazyWorkbookRef.current) return
      // Fire-time rendered sheet — an enqueue-time snapshot can go stale
      // while the timer pends and would leave stale floats painted.
      const sheetId = resolveRenderedSheetId(runtime)
      if (!sheetId) return
      if (isVisualDragActive()) {
        demoVisualInstallTimerRef.current = setTimeout(install, 100)
        return
      }
      disposeVisuals(demoVisualDisposablesRef.current)
      const visuals = adapterRef.current
        .getSnapshot()
        .sheets.flatMap((sheet) => sheet.visuals ?? [])
      demoVisualDisposablesRef.current =
        visuals.length === 0
          ? []
          : installWorkbookVisuals(
              runtime,
              { sessionId: 'demo-workbook', visuals },
              sheetId,
              {
                edits: EMPTY_CHART_EDITS,
                onEdit: (editKey, edit) => chartEditRef.current(editKey, edit),
                readVector: (editKey, range) => chartVectorRef.current(editKey, range),
              },
              { onEdit: (visualId, changes) => shapeEditRef.current(visualId, changes) },
            )
    }, 100)
  }

  function queueDemoVisualInstallForActiveSheet(): void {
    const runtime = univerRef.current
    if (runtime) queueDemoVisualInstall(runtime)
  }

  /** Ribbon/dialog edits run the same executor as MCP proposals (op-executor.ts). */
  function runUiOps(
    ops: readonly WorkbookOperation[],
    successMessage?: string | null,
  ): Promise<ApplyOutcome> {
    const runtime = univerRef.current
    const state = lazyWorkbookRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !state || !workbook) {
      return Promise.resolve({ ok: false, reason: t('appNoWorkbookOpen') })
    }
    let plan: ChangePlan
    try {
      plan = planFromOps(ops, workbook, 'ribbon')
    } catch (error: unknown) {
      const reason = error instanceof Error ? error.message : t('appApplyTxFailed')
      setMessage(reason)
      return Promise.resolve({ ok: false, reason })
    }
    return applyChangePlan(plan, opExecutorContext(runtime, workbook, state), {
      userFacing: true,
      ...(successMessage === undefined ? {} : { successMessage }),
      // The apply queues behind in-flight applies; the file may be closed or
      // replaced meanwhile — drop the click silently rather than mutate the
      // wrong workbook.
      verifyBeforeApply: () =>
        lazyWorkbookRef.current !== state ||
        univerRef.current !== runtime ||
        runtime.univerAPI.getActiveWorkbook()?.getId() !== workbook.getId()
          ? { ok: false, reason: t('appApplyTxFailed') }
          : null,
    })
  }

  /** App-scope refs/state bundle for the extracted op executors (op-executor.ts). */
  function opExecutorContext(
    runtime: UniverRuntime,
    workbook: ActiveWorkbook,
    state: LazyWorkbookState,
  ): OpExecutorContext {
    return {
      runtime,
      workbook,
      state,
      lazyWorkbookRef,
      sparklineDisposablesRef,
      sparklineTimerRef,
      shapeEditRef,
      chartEditRef,
      setMessage,
      setPendingEdits,
      visualContext,
      pivotContext,
      queueChartDataSync,
    }
  }

  function handleUndo(steps?: number): void {
    const count =
      typeof steps === 'number' && Number.isFinite(steps) ? Math.max(1, Math.floor(steps)) : 1
    // Mirror ⌘Z: interactive grid edits live on Univer's undo stack even in a
    // blank in-memory workbook, so drain that stack first; the adapter's
    // revision history is the fallback once it is empty.
    if (lazyWorkbookRef.current || univerHist.canUndo) {
      const api = univerRef.current?.univerAPI
      if (!api) return
      void (async () => {
        for (let step = 0; step < count; step += 1) await api.undo()
      })()
      return
    }
    try {
      let receipt = adapterRef.current.undo()
      for (let step = 1; step < count; step += 1) receipt = adapterRef.current.undo()
      // Rebuild instead of patching: undo can remove cells and reverse
      // structural changes, neither of which syncUniver can express.
      loadSnapshotIntoUniver(
        univerRef.current,
        adapterRef.current.getSnapshot(),
        'new-workbook',
        'Untitled',
      )
      queueDemoVisualInstallForActiveSheet()
      setRevision(receipt.revision)
      setMessage(t('appUndoCommitted', { revision: receipt.revision }))
    } catch (error: unknown) {
      setMessage(error instanceof Error ? error.message : t('appUndoFailed'))
    }
  }

  /// QAT Redo: workbook history via Univer, supporting multi-step dropdown execution
  /// (the demo adapter has no redo, matching the menu's behavior).
  function handleRedo(steps?: number): void {
    const count =
      typeof steps === 'number' && Number.isFinite(steps) ? Math.max(1, Math.floor(steps)) : 1
    const api = univerRef.current?.univerAPI
    if (!api) return
    void (async () => {
      for (let step = 0; step < count; step += 1) await api.redo()
    })()
  }

  function disposePageBreakLayers(sheetId: string): void {
    const layers = pageBreakLayersRef.current.get(sheetId) ?? []
    pageBreakLayersRef.current.delete(sheetId)
    for (const layer of layers) {
      try {
        layer.dispose()
      } catch {
        // The float layer already died with a closed workbook.
      }
    }
  }

  /// (Re)installs the overlay for one sheet that has the preview enabled.
  function installPageBreakLayers(sheetId: string): void {
    const runtime = univerRef.current
    const state = lazyWorkbookRef.current
    const worksheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)
    if (!runtime || !state || !worksheet) return
    const breaks = effectivePageBreaks(state, sheetId)
    if (breaks === null) return
    disposePageBreakLayers(sheetId)
    pageBreakIdRef.current += 1
    const fileSheet = state.file.sheets.find((sheet) => sheet.id === sheetId)
    const ops = state.editJournal.structuralOps.get(sheetId) ?? []
    pageBreakLayersRef.current.set(
      sheetId,
      installPageBreakPreview(
        runtime,
        worksheet,
        state.editJournal.pageSetup.get(sheetId) ?? {},
        breaks,
        {
          rows: (fileSheet?.rowCount ?? 0) + netAxisDelta(ops, 'row'),
          columns: (fileSheet?.columnCount ?? 0) + netAxisDelta(ops, 'column'),
        },
        `page-break-${pageBreakIdRef.current}`,
        (patch, removed) => {
          const current = lazyWorkbookRef.current
          if (!current) return
          recordPageSetup(current.editJournal, sheetId, patch)
          setPendingEdits(journalSize(current.editJournal))
          const note =
            patch.scale !== undefined
              ? t('appPrintScaleNote', { scale: patch.scale })
              : t(removed ? 'appBreakRemoved' : 'appBreakInserted')
          setMessage(t('appPageSetupRecorded', { note }))
          // The dragged line is one of the layers this replaces.
          setTimeout(() => installPageBreakLayers(sheetId), 0)
        },
      ),
    )
  }

  function refreshPageBreakPreview(): void {
    for (const sheetId of pageBreakPreviewSheets) installPageBreakLayers(sheetId)
  }

  function togglePageBreakPreview(): void {
    const state = lazyWorkbookRef.current
    const worksheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const sheetId = worksheet?.getSheetId()
    if (!state || !sheetId) {
      setMessage(t('appPageSetupNeedsFile'))
      return
    }
    if (pageBreakPreviewSheets.has(sheetId)) {
      disposePageBreakLayers(sheetId)
      setPageBreakPreviewSheets((sheets) => {
        const next = new Set(sheets)
        next.delete(sheetId)
        return next
      })
      setMessage(t('appPageBreakPreviewOff'))
      return
    }
    if (effectivePageBreaks(state, sheetId) === null) {
      setMessage(t('appBreaksNeedIndexed'))
      return
    }
    installPageBreakLayers(sheetId)
    setPageBreakPreviewSheets((sheets) => new Set(sheets).add(sheetId))
    setMessage(t('appPageBreakPreviewOn'))
  }

  /**
   * The pictures put into notes this session, so the pane can show them
   * before the save writes them into the file.
   */
  function pendingNotePictures(): PendingNotePicture[] {
    const journal = lazyWorkbookRef.current?.editJournal
    if (!journal) return []
    return journal.notePictures.map((entry) => ({
      sheetId: entry.sheetId,
      row: entry.row,
      column: entry.column,
      dataUrl: entry.picture?.dataUrl ?? null,
    }))
  }

  /** The note's picture at a cell — what the file has merged with what this
   *  session's journal carries, the same merge the pictures pane shows. */
  function notePictureAt(sheetId: string, row: number, column: number): NotePicture | undefined {
    return collectNotePictures(workbookFileRef.current, pendingNotePictures()).find(
      (entry) => entry.sheetId === sheetId && entry.row === row && entry.column === column,
    )
  }

  /** App-scope refs/state bundle for the extracted ribbon dispatcher (ribbon-actions.ts). */
  function ribbonContext(): RibbonCommandContext {
    return {
      univerRef,
      lazyWorkbookRef,
      runOps: runUiOps,
      traceArrowsRef,
      sparklineDisposablesRef,
      sparklineTimerRef,
      chartEditRef,
      shapeEditRef,
      refreshSelectionFormatRef,
      applyZoom: (percent) => applyZoomRef.current(percent),
      selectedVisual,
      selectedChart,
      setMessage,
      setChartDialog,
      setSymbolDialogOpen,
      openCellsDialog: setCellsDialog,
      setScreenshotDialogOpen,
      setIconsDialogOpen,
      setEquationDialogOpen,
      openRecommendedCharts: () => {
        void handleRecommendedChartsImpl(visualContext()).then((result) => {
          if (result) setRecommendedCharts(result)
        })
      },
      setPendingEdits,
      visualContext,
      dataToolsContext,
      tableDesignContext,
      visualArrangeContext,
      pivotContext,
      handlePageLayoutCommand: (rest) => handlePageLayoutCommandImpl(pageLayoutContext(), rest),
      handleExportPdf: () => handleExportPdfImpl(pageLayoutContext()),
    }
  }

  const functionArgumentsHost = useMemo(
    () =>
      createFunctionArgumentsHost(
        () => univerRef.current,
        () => t('appWorkbookNotReady'),
        () => {
          const file = lazyWorkbookRef.current?.file
          return file && !file.needsSaveAs && file.csvPath === undefined ? file.sessionId : null
        },
      ),
    [],
  )
  const isCellEditing = useCallback((): boolean => {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook() as
      { isCellEditing?(): boolean } | null | undefined
    return workbook?.isCellEditing?.() === true
  }, [])

  const isMultiCellSelection = useCallback((): boolean => {
    const runtime = univerRef.current
    if (!runtime) return false
    try {
      const selections: readonly ISelectionWithStyle[] = runtime.univer
        .__getInjector()
        .get(SheetsSelectionsService)
        .getCurrentSelections()
      if (!selections || selections.length === 0) return false
      if (selections.length > 1) return true
      const sel = selections[0]
      if (!sel) return false
      const { range, primary } = sel
      if (primary) {
        return (
          range.startRow !== primary.startRow ||
          range.endRow !== primary.endRow ||
          range.startColumn !== primary.startColumn ||
          range.endColumn !== primary.endColumn
        )
      }
      return range.endRow > range.startRow || range.endColumn > range.startColumn
    } catch {
      return false
    }
  }, [])

  async function readPasteSpecialSourceFromRuntime(): Promise<PasteSpecialSource> {
    const runtime = univerRef.current
    return runtime ? readPasteSpecialSource(runtime) : { kind: 'none' }
  }

  async function handlePasteSpecial(
    source: PasteSpecialSource,
    options: PasteSpecialOptions,
  ): Promise<string | null> {
    const runtime = univerRef.current
    if (!runtime) return t('dlgPasteSpecialNothing')
    const result = await applyPasteSpecial(runtime, source, options)
    if (result.ok) return null
    return t(
      result.reason === 'out-of-bounds'
        ? 'dlgPasteSpecialOutOfBounds'
        : result.reason === 'no-selection'
          ? 'dlgPasteSpecialNoSelection'
          : 'dlgPasteSpecialNothing',
    )
  }

  /// A clicked ribbon button keeps DOM focus, so arrow-key cell navigation
  /// dies until the user clicks the grid — Excel hands the keyboard straight
  /// back. Only the button that issued the command is sent back: text fields
  /// commit on blur (focus is already moving on, e.g. Tab to the next box) and
  /// the More Colors native input applies live while its picker stays open.
  /// Two frames let a dialog or panel the command opened claim focus first.
  function handleRibbonCommandFromRibbon(command: string): void {
    const source = document.activeElement
    handleRibbonCommand(command)
    if (!(source instanceof HTMLElement) || !source.closest('[data-ribbon-body]')) return
    if (source.matches('input, select, textarea, [contenteditable="true"]')) return
    requestAnimationFrame(() =>
      requestAnimationFrame(() => {
        const active = document.activeElement
        // a palette swatch unmounts when the popover closes, dropping focus to body
        const dropped = !source.isConnected && (active === null || active === document.body)
        if (active !== source && !dropped) return
        source.blur()
        focusSheetGrid()
      }),
    )
  }

  // The workbook's refreshable web queries: the list is read from the package
  // (the renderer never scans it) and each entry carries the sheet and range
  // its rows fill — the destination Excel writes, not the queryTable's own.
  useEffect(() => {
    const sessionId = workbookFile?.sessionId
    if (!sessionId) {
      setQueryConnections([])
      return
    }
    let cancelled = false
    void window.desktopApi
      .listWorkbookConnections({ sessionId })
      .then((result) => {
        if (!cancelled) setQueryConnections(result.connections)
      })
      .catch(() => {
        if (!cancelled) setQueryConnections([])
      })
    return () => {
      cancelled = true
    }
  }, [workbookFile?.sessionId])

  /**
   * Refresh one query: main resolves the URL from the workbook and fetches the
   * table through the SSRF gate, then the plan turns it into grid values for
   * the range the query fills. Numbers go in as numbers (Excel's web query
   * does the same — a SUM over a text copy would read zeros), and the whole
   * writable region is written so cells a shrinking answer no longer fills are
   * cleared instead of keeping stale rows. A ListObject's header cells are
   * preserved: Excel repairs the whole table when a header cell differs from
   * its column name, so the fetched page's header row never overwrites them.
   */
  async function refreshQueryConnection(connectionId: string): Promise<void> {
    const connection = queryConnections.find((c) => c.id === connectionId)
    const sessionId = workbookFile?.sessionId
    const runtime = univerRef.current
    if (!connection || !sessionId || !runtime) return
    setMessage(t('appQueryRefreshing', { name: connection.name }))
    try {
      const table = await window.desktopApi.refreshWorkbookConnection({
        sessionId,
        connectionId: connection.id,
      })
      const target = a1RangeToTarget(connection.range, connection.sheetName)
      const worksheet = target
        ? runtime.univerAPI.getActiveWorkbook()?.getSheetByName(connection.sheetName)
        : undefined
      if (!target || !worksheet) throw new Error('The query has no target range.')
      if (table.headers.length === 0 && table.rows.length === 0) {
        throw new Error('The query returned no rows.')
      }
      const plan = planTableRefresh(target, table, {
        headerRows: connection.headerRows,
        totalsRows: connection.totalsRows,
        hasTable: connection.hasTable,
      })
      // Only the writable region is touched: a ListObject's header row and
      // totals row stay exactly as they were.
      if (plan.values.length > 0) {
        const matrix: ICellData[][] = plan.values.map((row) =>
          row.map((value) => ({ v: value, f: null, si: null, p: null })),
        )
        worksheet
          .getRange(plan.startRow, target.startColumn, plan.values.length, target.width)
          .setValues(matrix)
      }
      // Growing the destination range is out of scope: say so rather than drop
      // the extra rows silently.
      if (plan.droppedRows > 0) {
        setMessage(
          t('appQueryRefreshedClipped', {
            name: connection.name,
            rows: table.rows.length,
            dropped: plan.droppedRows,
          }),
        )
      } else {
        setMessage(t('appQueryRefreshed', { name: connection.name, rows: table.rows.length }))
      }
    } catch {
      setMessage(t('appQueryRefreshFailed', { name: connection.name }))
    }
  }

  function handleRibbonCommand(command: string): void {
    if (command.startsWith('query-refresh:')) {
      void refreshQueryConnection(command.slice('query-refresh:'.length))
      return
    }
    if (command === 'workbook-change-password') {
      if (lazyWorkbookRef.current?.file.passwordProtected) {
        setChangeWorkbookPasswordOpen(true)
      }
      return
    }
    if (command === 'watch-window') {
      setWatchOpen((open) => !open)
      return
    }
    if (command === 'external-links-panel') {
      setLinksOpen((open) => !open)
      return
    }
    if (command === 'toggle-page-break-preview') {
      togglePageBreakPreview()
      return
    }
    if (command === 'view-normal' || command === 'view-page-break-preview') {
      setPageLayoutView(false)
      const worksheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
      const previewOn = worksheet ? pageBreakPreviewSheets.has(worksheet.getSheetId()) : false
      if (previewOn !== (command === 'view-page-break-preview')) togglePageBreakPreview()
      return
    }
    if (command === 'view-page-layout') {
      const worksheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
      if (worksheet && pageBreakPreviewSheets.has(worksheet.getSheetId())) togglePageBreakPreview()
      // a split is a Normal-view arrangement: Page Layout shows whole pages
      splitRef.current?.end()
      setPageLayoutResult(null)
      setPageLayoutView(true)
      return
    }
    if (command === 'toggle-ruler') {
      setShowRuler((on) => !on)
      return
    }
    if (command === 'toggle-split') {
      splitRef.current?.toggle()
      return
    }
    if (command === 'toggle-cross-highlight') {
      const next = !crossHighlightVisible
      setCrossHighlightVisible(next)
      storeCrossHighlightPreference(next)
      setMessage(t(next ? 'appCrossHighlightOn' : 'appCrossHighlightOff'))
      return
    }
    if (command === 'toggle-formula-bar') {
      const next = !formulaBarVisible
      document.getElementById('univer-container')?.classList.toggle('formula-bar-hidden', !next)
      setFormulaBarVisible(next)
      setMessage(t(next ? 'appFormulaBarShown' : 'appFormulaBarHidden'))
      return
    }
    if (command === 'spell-check') {
      // the preference gates the whole feature: F7 and the Review button both
      // land here, so a disabled checker is one consistent answer everywhere
      if (!spellcheckOn) {
        setMessage(t('appSpellOff'))
        return
      }
      setSpellDialogOpen(true)
      return
    }
    if (command === 'spellcheck-toggle') {
      const next = !spellcheckOn
      setSpellcheckOn(next)
      storeSpellcheckEnabled(next)
      setMessage(t(next ? 'appSpellOn' : 'appSpellOff'))
      return
    }
    const runtime = univerRef.current
    if (
      command === 'calc-mode:auto' ||
      command === 'calc-mode:autoNoTable' ||
      command === 'calc-mode:manual'
    ) {
      if (!runtime) return
      const nextMode: CalcMode =
        command === 'calc-mode:manual'
          ? 'manual'
          : command === 'calc-mode:autoNoTable'
            ? 'autoNoTable'
            : 'auto'
      const wasManual = getCalculationMode(runtime) === 'manual'
      setCalculationMode(runtime, nextMode)
      setCalcMode(nextMode)
      setCalcOptionsDirty(true)
      window.desktopApi?.setPendingCalcOptions?.(getWorkbookCalcOptionsForSave(runtime))
      // Excel recalculates when flipping back from manual to automatic.
      if (wasManual && nextMode !== 'manual') calculateNow(runtime)
      setMessage(
        nextMode === 'manual'
          ? t('appCalcManualOn')
          : nextMode === 'autoNoTable'
            ? 'Calculation mode: Automatic except for data tables'
            : t('appCalcAutoOn'),
      )
      return
    }
    if (command === 'calculate-now' || command === 'calculate-sheet') {
      if (!runtime) return
      if (command === 'calculate-now') calculateNow(runtime)
      else calculateSheet(runtime)
      setMessage(t('appRecalculated'))
      return
    }
    if (command === 'calculate-full-rebuild' || command === 'calculate-full-rebuild-dependencies') {
      if (!runtime) return
      calculateFullRebuild(runtime, command === 'calculate-full-rebuild-dependencies')
      setMessage(t('appRecalculated'))
      return
    }
    if (command === 'trace-precedents' || command === 'trace-dependents') {
      const workbook = runtime?.univerAPI.getActiveWorkbook()
      const worksheet = workbook?.getActiveSheet()
      const active = workbook?.getActiveRange()
      if (!runtime || !workbook || !worksheet || !active) {
        setMessage(t('appSelectCellFirst'))
        return
      }
      const sheetId = worksheet.getSheetId()
      const row = active.getRow()
      const column = active.getColumn()
      const kind = command === 'trace-precedents' ? 'precedents' : 'dependents'
      const prev = traceDepthRef.current
      const sameTarget =
        prev !== null &&
        prev.sheetId === sheetId &&
        prev.row === row &&
        prev.column === column &&
        prev.kind === kind
      const depth = sameTarget ? Math.min(prev.depth + 1, 16) : 1
      const idPrefix = `trace-${traceArrowsRef.current.nextId}`
      traceArrowsRef.current.nextId += 1

      if (command === 'trace-precedents') {
        const formula = worksheet.getRange(row, column).getFormula()
        if (!formula) {
          setMessage(t('appTraceNoFormula'))
          return
        }
        const result = collectPrecedentsMultiLevel(
          workbook.getSnapshot(),
          worksheet.getSheetName(),
          { row, column },
          {
            lastRow: worksheet.getLastRow(),
            lastColumn: worksheet.getLastColumn(),
            maxRows: worksheet.getMaxRows(),
            maxColumns: worksheet.getMaxColumns(),
          },
          depth,
        )
        if (
          result.arrows.length === 0 &&
          result.crossSheetRefs.length === 0 &&
          result.offSheet === 0
        ) {
          setMessage(t('appTraceNoRefs'))
          return
        }
        if (sameTarget) {
          for (const disposable of traceArrowsRef.current.disposables) {
            try {
              disposable.dispose()
            } catch {
              // Ignore layers already removed with a closed workbook.
            }
          }
          traceArrowsRef.current.disposables = []
        }
        traceDepthRef.current = { sheetId, row, column, kind, depth }
        traceArrowsRef.current.disposables.push(
          ...installTraceArrows(
            runtime,
            worksheet,
            result.arrows,
            result.highlights,
            idPrefix,
            result.crossSheetRefs.length > 0
              ? {
                  refs: result.crossSheetRefs,
                  onOpenPicker: (refs) => setCrossSheetTraceRefs(refs),
                }
              : undefined,
          ),
        )
        setMessage(
          t('appTracedPrecedents', { count: result.arrows.length }) +
            (result.offSheet > 0
              ? ` ${t('appTraceOffSheetRefs', { count: result.offSheet })}`
              : ''),
        )
        return
      }
      const result = collectDependentsMultiLevel(
        workbook.getSnapshot(),
        worksheet.getSheetName(),
        { row, column },
        depth,
      )
      const loadedNote =
        lazyWorkbookRef.current && !lazyWorkbookRef.current.flags.preloadComplete
          ? t('appLoadedRegionOnly')
          : ''
      if (
        result.arrows.length === 0 &&
        result.crossSheetRefs.length === 0 &&
        result.offSheet === 0
      ) {
        setMessage(t('appTraceNoDependents', { note: loadedNote }))
        return
      }
      if (sameTarget) {
        for (const disposable of traceArrowsRef.current.disposables) {
          try {
            disposable.dispose()
          } catch {
            // Ignore layers already removed with a closed workbook.
          }
        }
        traceArrowsRef.current.disposables = []
      }
      traceDepthRef.current = { sheetId, row, column, kind, depth }
      traceArrowsRef.current.disposables.push(
        ...installTraceArrows(
          runtime,
          worksheet,
          result.arrows,
          [],
          idPrefix,
          result.crossSheetRefs.length > 0
            ? {
                refs: result.crossSheetRefs,
                onOpenPicker: (refs) => setCrossSheetTraceRefs(refs),
              }
            : undefined,
        ),
      )
      setMessage(
        t('appTracedDependents', { count: result.arrows.length, note: loadedNote }) +
          (result.offSheet > 0 ? ` ${t('appTraceOffSheetDeps', { count: result.offSheet })}` : ''),
      )
      return
    }
    if (command === 'remove-arrows') {
      traceDepthRef.current = null
      setCrossSheetTraceRefs(null)
    }
    handleRibbonCommandImpl(ribbonContext(), command)
    if (command === 'pivot-refresh-all') {
      const state = lazyWorkbookRef.current
      if (state) {
        const ctx = pivotContext()
        for (const sheet of state.file.sheets) {
          if (sheet.pivotTables.length > 0) syncPivotRegistryForSheetImpl(ctx, sheet.id)
        }
      }
    }
  }

  /// Adds every cell of the active selection (capped — a whole-column
  /// selection must not spawn a million watches) that isn't watched yet.
  function addWatchSelection(): void {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet()
    const selection = workbook?.getActiveRange()?.getRange()
    if (!workbook || !worksheet || !selection) return
    const sheetId = worksheet.getSheetId()
    const seen = new Set(watchCells.map(watchKey))
    const added: WatchCell[] = []
    const CAP = 20
    outer: for (let row = selection.startRow; row <= selection.endRow; row += 1) {
      for (let column = selection.startColumn; column <= selection.endColumn; column += 1) {
        if (added.length >= CAP) break outer
        const cell = { sheetId, row, column }
        if (!seen.has(watchKey(cell))) added.push(cell)
      }
    }
    if (added.length > 0) setWatchCells([...watchCells, ...added])
  }

  function resolveWatch(cell: WatchCell): WatchRowValue | null {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getSheetBySheetId(cell.sheetId)
    if (!worksheet) return null
    const range = worksheet.getRange(cell.row, cell.column, 1, 1)
    return {
      sheetName: worksheet.getSheetName(),
      value: range.getDisplayValue() ?? '',
      formula: range.getFormula() ?? '',
    }
  }

  function selectionStyle(
    range: NonNullable<ReturnType<ActiveWorkbook['getActiveRange']>>,
  ): IStyleData {
    // Resolves interned style references and merges row/col/sheet styles —
    // raw getCellData().s can be a style-id string with no fields on it.
    return range.getCellStyleData() ?? {}
  }

  function anchorCellValue(): number | string | null {
    try {
      const value = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()?.getValue()
      return typeof value === 'number' || typeof value === 'string' ? value : null
    } catch {
      return null
    }
  }

  refreshSelectionFormatRef.current = () => {
    let range: ReturnType<ActiveWorkbook['getActiveRange']> | undefined
    try {
      range = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()
    } catch {
      // Sheet changes briefly retain the previous sheet's selection. If that
      // row or column is outside the new sheet, Univer rejects the stale
      // range; the next selection event will refresh the ribbon normally.
      return
    }
    if (!range) {
      setSelectionFormat(null)
      setSelectedTable(null)
      setActiveCellA1('')
      setPivotSelectionKey(null)
      return
    }
    setActiveCellA1(`${columnLetter(range.getColumn())}${range.getRow() + 1}`)
    setPivotSelectionKey(pivotSelectionKeyImpl(pivotContext()))
    const tableEcho = selectedTableEcho(tableDesignContext())
    setSelectedTable((previous) =>
      selectedTableEquals(previous, tableEcho) ? previous : tableEcho,
    )
    let pattern: string
    try {
      pattern = range.getNumberFormat()
    } catch {
      // A disposing workbook can race the read; keep the last echo.
      return
    }
    const next = toSelectionFormat(selectionStyle(range), pattern, selectionLinkTarget(range))
    setSelectionFormat((previous) => (selectionFormatEquals(previous, next) ? previous : next))
  }

  function selectionLinkTarget(
    range: NonNullable<ReturnType<ActiveWorkbook['getActiveRange']>>,
  ): string | null {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return null
    const row = range.getRow()
    const column = range.getColumn()
    const journaled = hyperlinkEditAt(state.editJournal, sheetId, row, column)
    if (journaled !== undefined) return journaled
    return state.hyperlinkTargets.get(sheetId)?.get(`${row}:${column}`) ?? null
  }

  function notifyPreviewWait(): void {
    const now = Date.now()
    if (now - lastPreviewToast.current < 800) return
    lastPreviewToast.current = now
    const activeSheetId = univerRef.current?.univerAPI
      .getActiveWorkbook()
      ?.getActiveSheet()
      ?.getSheetId()
    const failed =
      activeSheetId && lazyWorkbookRef.current?.metadataScanFailedSheets?.has(activeSheetId)
    showToast(t(failed ? 'appReadOnlyMetadataFailed' : 'appReadOnlyIndexing'), 'info', 'top-right')
  }

  function syncProgressivePreview(sheetId: string): void {
    const state = lazyWorkbookRef.current
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !workbook || !state || workbook.getId() !== `file-${state.file.sha256}`) {
      setProgressivePreview(null)
      return
    }
    const preview =
      lazySheetMeta(state, sheetId)?.progressive === true && !state.sheetProtections.has(sheetId)
    if (preview && previewLock.current !== workbook.getId()) {
      setProgressivePreviewEditable(runtime, workbook, false)
      previewLock.current = workbook.getId()
    } else if (!preview && previewLock.current === workbook.getId()) {
      setProgressivePreviewEditable(runtime, workbook, true)
      previewLock.current = null
    }
    setProgressivePreview(
      !preview
        ? null
        : state.metadataScanFailedSheets?.has(sheetId)
          ? 'appReadOnlyMetadataFailed'
          : 'appReadOnlyIndexing',
    )
  }

  function loadProgressiveSheetIndexes(
    runtime: UniverRuntime,
    state: LazyWorkbookState,
    sheetId: string,
  ): void {
    const current = () =>
      lazyWorkbookRef.current === state &&
      runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId() === sheetId
    if (!current()) return
    void loadRowOutlines(state, lazyWorkbookRef, sheetId)
    setTimeout(() => {
      if (!current()) return
      if (formulaClosureStatus(state, sheetId) === 'unavailable') {
        queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
      } else {
        void activateFormulaClosure(runtime, lazyWorkbookRef, setMessage)
      }
    }, 1500)
  }

  async function openLazyWorkbook(
    opened: WorkbookFile,
    opts?: { continueChat?: boolean; force?: boolean; onInitialRangeLoaded?: () => void },
  ): Promise<boolean> {
    if (!(await commitActiveEditor()) && !opts?.force) return false
    await untilCellFontsLoaded(registerCellFontAliases(workbookFontFamilies(opened)))
    const selected: WorkbookFile = {
      ...opened,
      visuals: opened.visuals.map((visual) =>
        visual.kind === 'chart' && visual.chart !== undefined
          ? { ...visual, chart: withDefaultBarLabels(visual.chart) }
          : visual,
      ),
    }
    const cellCounts = workbookCellCounts(selected.sheets)
    const progressive = selected.sheets.some((sheet) => sheet.progressive)
    // `<calcPr fullCalcOnLoad="1"/>`: the file declares its cached formula
    // results stale, so the engine has to hold the formulas to show the numbers
    // the file means — otherwise the session displays the caches the file just
    // called out of date. The recalculation budget still applies.
    const recalcOnLoad =
      selected.fullCalcOnLoad === true &&
      !recalcOverBudgetAtOpen(selected.fileBytes, cellCounts.gridCells)
    let initialViewportReady = false
    function scheduleProgressiveFullLoad(): void {
      if (
        !initialViewportReady ||
        !progressiveFullLoadMode(state.file.sheets, state.file.fullCalcOnLoad === true)
      )
        return
      const load = (): void => {
        const runtime = univerRef.current
        if (!runtime || lazyWorkbookRef.current !== state || state.flags.preloadComplete) return
        if (isCellEditing()) {
          setTimeout(load, AUTO_FULL_LOAD_DELAY_MS)
          return
        }
        void startProgressiveFullLoad(runtime, lazyWorkbookRef, state, setMessage)
      }
      setTimeout(load, AUTO_FULL_LOAD_DELAY_MS)
    }
    setWorkbookFile(selected)
    // Calculation mode and iterative settings are workbook state: restore from
    // `<calcPr>` metadata (falling back to Excel defaults).
    const activeRuntime = univerRef.current
    if (activeRuntime) {
      applyWorkbookCalcOptions(activeRuntime, selected.calcOptions ?? null)
      setCalcMode(getCalculationMode(activeRuntime))
      setIterativeCalc(getIterativeCalcSettings(activeRuntime))
    } else {
      setCalcMode(selected.calcOptions?.calcMode ?? 'auto')
      setIterativeCalc(
        normalizeIterativeCalcSettings({
          enabled: selected.calcOptions?.iterate ?? false,
          ...(selected.calcOptions?.iterateCount !== undefined
            ? { maxIterations: selected.calcOptions.iterateCount }
            : {}),
          ...(selected.calcOptions?.iterateDelta !== undefined
            ? { maxChange: selected.calcOptions.iterateDelta }
            : {}),
        }),
      )
    }
    setCalcOptionsDirty(false)
    window.desktopApi?.setPendingCalcOptions?.(null)
    clearRegisteredPivotTables()
    traceDepthRef.current = null
    setCrossSheetTraceRefs(null)
    groupedSheetIdsRef.current = []
    // Values verified against the previous workbook mean nothing for this one.
    clearVerifiedFormulaValues()
    const previous = lazyWorkbookRef.current
    if (previous) {
      clearLazyState(previous)
      void window.desktopApi.closeWorkbook(previous.file.sessionId).catch(() => undefined)
    }
    if (demoVisualInstallTimerRef.current) {
      clearTimeout(demoVisualInstallTimerRef.current)
      demoVisualInstallTimerRef.current = null
    }
    disposeVisuals(demoVisualDisposablesRef.current)
    demoVisualDisposablesRef.current = []
    // The preview's float layers belong to the closed workbook's sheets.
    for (const sheetId of [...pageBreakLayersRef.current.keys()]) disposePageBreakLayers(sheetId)
    setPageBreakPreviewSheets(new Set())
    const state: LazyWorkbookState = {
      file: selected,
      generation: Date.now(),
      loadedRanges: new Map(),
      streamAliases: new Map(),
      loadingKeys: new Map(),
      retryTimers: new Map(),
      appliedMerges: new Map(),
      appliedRowKeys: new Map(),
      measuredWrapRows: new Map(),
      rowColStyleKeys: new Map(),
      sheetProtections: new Map(
        selected.sheets.flatMap(({ id, protection }) =>
          protection ? [[id, fileSheetProtection(protection.sheetProtection)] as const] : [],
        ),
      ),
      sheetPageBreaks: new Map(),
      sheetFilePageSetups: new Map(),
      sheetProtectedRanges: new Map(
        selected.sheets.flatMap(({ id, protection }) =>
          protection ? [[id, mapProtectedRanges(protection.protectedRanges, [])] as const] : [],
        ),
      ),
      uninstalledDefinedNames: new Set(),
      appliedCfSheets: new Set(),
      appliedFilterSheets: new Set(),
      appliedDvSheets: new Set(),
      decorationsPendingSheets: new Set(),
      ...(progressive
        ? {
            deferredSparklines: new Map(),
            metadataScanFailedSheets: new Set(),
            onMetadataScanFailed: (sheetId: string) => {
              if (lazyWorkbookRef.current !== state) return
              const active = univerRef.current?.univerAPI
                .getActiveWorkbook()
                ?.getActiveSheet()
                ?.getSheetId()
              if (active === sheetId) syncProgressivePreview(sheetId)
            },
            onProgressiveSheetReady: (sheetId: string) => {
              const runtime = univerRef.current
              if (!runtime || lazyWorkbookRef.current !== state) return
              const active = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
              if (active !== sheetId) return
              syncProgressivePreview(sheetId)
              if (state.deferredSparklines?.get(sheetId)?.length) {
                queueSparklineInstall(
                  runtime,
                  lazyWorkbookRef,
                  sparklineDisposablesRef,
                  sparklineTimerRef,
                )
              }
            },
            onProgressiveCountsChanged: (recalcFitsBudget: boolean) => {
              if (lazyWorkbookRef.current !== state) return
              setWorkbookFile((file) =>
                file && lazyWorkbookRef.current === state
                  ? { ...file, sheets: state.file.sheets }
                  : file,
              )
              scheduleProgressiveFullLoad()
              const runtime = univerRef.current
              if (initialViewportReady && recalcFitsBudget && runtime) {
                queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
              }
            },
          }
        : {}),
      hyperlinkTargets: new Map(),
      frozenStripKeys: new Map(),
      frozenRowStripKeys: new Map(),
      filterOrigins: new Map(),
      restoredFilterSpans: new Map(),
      showFormulaSheets: new Set(
        selected.sheets.filter((sheet) => sheet.showFormulas).map((sheet) => sheet.id),
      ),
      formulaMode: !progressive && opensInFormulaMode(cellCounts, recalcOnLoad),
      editJournal: createEditJournal(),
      flags: { preloadComplete: false, preloadRunning: false },
      closure: {
        status: 'idle',
        pinned: new Map(),
        ...(progressive ? { bySheet: new Map() } : {}),
      },
      formulaText: new Map(),
      formulaTextTruncated: new Set(),
      sharedFormulaGroups: new Map(),
      cachedFormulaValues: new Map(),
      pivotDefinitions: new Map(),
      hiddenFileRows: new Map(),
      hiddenRowsCoveredThrough: new Map(),
      outline: new Map(),
      recalc: {
        timer: null,
        generation: 0,
        failures: 0,
        engineOverBudget: recalcOverBudgetAtOpen(selected.fileBytes, cellCounts.gridCells),
        formulaCells: new Map(),
        overlay: new Map(),
        externalOverlay: new Map(),
        incompleteRuns: new Set(),
        follow: new Map(),
        running: false,
        lastRunAt: 0,
      },
    }
    // Column outline levels arrive with the sheet metadata; seed them now.
    for (const sheet of selected.sheets) {
      for (const columnWidth of sheet.columnWidths) {
        if (columnWidth.outlineLevel === undefined && !columnWidth.collapsed) continue
        const cols = sheetOutline(state, sheet.id).cols
        const endColumn = Math.min(columnWidth.endColumn, sheet.columnCount - 1)
        for (let column = columnWidth.startColumn; column <= endColumn; column += 1) {
          cols.set(column, {
            level: columnWidth.outlineLevel ?? 0,
            collapsed: columnWidth.collapsed ?? false,
          })
        }
      }
    }
    lazyWorkbookRef.current = state
    if (!progressive) void loadRowOutlines(state, lazyWorkbookRef)
    // The cells the reader withheld, read once per open: every read tool asks
    // about cells, so a lazy read would either cost an archive read per call or
    // leave a window in which the model sees the real values. The next workbook
    // starts from nothing until its own read lands, and a part that exists but
    // cannot be read withholds everything rather than nothing — see
    // ai/redact-load.ts.
    redactionIndexRef.current = null
    redactionStatesRef.current = []
    loadedRedactionStatesRef.current = null
    void window.desktopApi
      .readWorkbookRedactions({ sessionId: selected.sessionId })
      .then((result) => {
        // A superseded session's answer must not install its marks.
        if (lazyWorkbookRef.current !== state) return
        const session = redactionSessionFor(result, getActiveSheetInfo().sheets, t)
        redactionIndexRef.current = session.index
        redactionStatesRef.current = result.status === 'ok' ? result.states : []
        watchStructuralEditsForMarks()
        // What the file holds is the baseline a later edit is measured against;
        // an unreadable part has no baseline, and saves leave it in place.
        loadedRedactionStatesRef.current =
          result.status === 'unreadable' ? null : redactionStatesRef.current
        const redactionMessage = session.error ?? session.notice
        if (redactionMessage !== null) setMessage(redactionMessage)
      })
      .catch((error: unknown) => {
        if (lazyWorkbookRef.current !== state) return
        // The read itself failed, so the marks are unknown — the same state a
        // damaged part produces, and the same answer: withhold, and say so.
        const reason = error instanceof Error ? error.message : String(error)
        redactionIndexRef.current = redactionSessionFor(
          { status: 'unreadable', error: reason },
          [],
          t,
        ).index
        setMessage(reason)
      })
    // Pivot definitions load eagerly so refresh (a synchronous apply step)
    // never waits on IPC. Best effort: a failed parse just disables refresh.
    // Once they are in, the file's own slicer/timeline controls restore
    // against them (they need the field/member tables to rebuild panels).
    const pivotDefinitionLoads: Promise<void>[] = []
    for (const sheet of selected.sheets) {
      for (const pivot of sheet.pivotTables) {
        if (pivot.cachePath === null) continue
        pivotDefinitionLoads.push(
          window.desktopApi
            .readPivotDefinition({
              sessionId: selected.sessionId,
              path: pivot.path,
              cachePath: pivot.cachePath,
            })
            .then((definition) => {
              if (lazyWorkbookRef.current === state) {
                state.pivotDefinitions.set(pivot.path, definition)
              }
            })
            .catch(() => undefined),
        )
      }
    }
    void Promise.all(pivotDefinitionLoads)
      .then(() => {
        if (lazyWorkbookRef.current !== state) return []
        const ctx = pivotContextRef.current()
        for (const sheet of selected.sheets) {
          if (sheet.pivotTables.length > 0) {
            syncPivotRegistryForSheetImpl(ctx, sheet.id)
          }
        }
        return window.desktopApi.readSlicerState({ sessionId: selected.sessionId })
      })
      .then((entries) => {
        if (lazyWorkbookRef.current !== state || entries.length === 0) return
        const restored = restoreSlicerPanels(state, entries)
        setSlicers(restored)
      })
      .catch(() => undefined)
    // Dev-only diagnosis hooks: e2e drivers dump journal state and dispatch
    // Univer commands (drag interactions are hard to synthesize over CDP).
    if (import.meta.env.DEV) {
      ;(window as unknown as Record<string, unknown>).__journal = state.editJournal
      ;(window as unknown as Record<string, unknown>).__lazyState = state
      ;(window as unknown as Record<string, unknown>).__univerRuntime = univerRef.current
      ;(window as unknown as Record<string, unknown>).__univerAPI = univerRef.current?.univerAPI
      // Ribbon commands by wire name, so UI-path drivers need no DOM clicks.
      ;(window as unknown as Record<string, unknown>).__ribbonCommand = handleRibbonCommand
    }
    // Built-app e2e hook, off by default: the preload exposes
    // __mifolioDebugHooks only when MIFOLIO_DEBUG_HOOKS=1 (scroll/freeze
    // drivers read Univer's render state through the Facade).
    if ((window as unknown as Record<string, unknown>).__mifolioDebugHooks === true) {
      ;(window as unknown as Record<string, unknown>).__mifolioDebug = {
        univerAPI: univerRef.current?.univerAPI,
        findReplaceService: univerRef.current?.univer.__getInjector().get(IFindReplaceService),
        // ground truth for typing-into-the-adopted-spare failures: the
        // shortcut gate is these context bits plus the focused unit, and a
        // null focusedUnit is exactly the state where character keys die
        // while Enter/arrows keep working
        focusContext: () => {
          const injector = univerRef.current?.univer.__getInjector()
          const active = document.activeElement as HTMLElement | null
          return {
            focusedUnitId:
              injector?.get(IUniverInstanceService).getFocusedUnit()?.getUnitId() ?? null,
            activeWorkbookId: univerRef.current?.univerAPI.getActiveWorkbook()?.getId() ?? null,
            activeUComp: active?.dataset?.uComp ?? null,
            docHasFocus: document.hasFocus(),
          }
        },
      }
    }
    setRevision(0)
    setPendingEdits(0)
    // Slicers/timelines belong to the previous workbook's session only;
    // switching files invalidates them. The file's own controls are restored
    // below, once the pivot definitions they bind to have loaded.
    setSlicers([])
    setSlicerPicker(null)
    setTimelines([])
    setTimelinePicker(null)
    slicersDirtyRef.current = false
    removedSlicerPartsRef.current = []
    disposeVisuals(visualDisposablesRef.current)
    const previousRuntime = univerRef.current
    const previousWorkbook = previousRuntime?.univerAPI.getActiveWorkbook()
    if (previousRuntime && previousWorkbook && previewLock.current === previousWorkbook.getId()) {
      setProgressivePreviewEditable(previousRuntime, previousWorkbook, true)
    }
    previewLock.current = null
    setProgressivePreview(null)
    installingFileSkeleton.current = progressive
    try {
      loadWorkbookSkeleton(univerRef.current, selected)
    } finally {
      installingFileSkeleton.current = false
    }
    applyWorkbookNotes(univerRef.current, selected)
    threadStore.load(selected)
    // a save reopens the same workbook: the user goes on with the comment they were on
    if (!opts?.continueChat) threadPane.close()
    applyDefinedNames(univerRef.current, selected, state)
    const runtime = univerRef.current
    if (runtime) {
      requestAnimationFrame(() => {
        const workbook = runtime.univerAPI.getActiveWorkbook()
        if (!workbook) {
          opts?.onInitialRangeLoaded?.()
          return
        }
        // Register existing file tables under their displayName so Univer
        // renders filter dropdowns and resolves structured references. The
        // journal stays empty for file tables, so failures are swallowed —
        // the data is still usable.
        const tableInstalls: Promise<unknown>[] = []
        const sessionNames = state.editJournal.tableAdds.map((table) => table.name)
        for (const entry of planFileTableRegistrations(selected.sheets, sessionNames)) {
          const ws = workbook.getSheetBySheetId(entry.sheetId)
          if (!ws) continue
          const { tableId, tableName } = entry
          try {
            // File column names must reach Univer, or empty header cells
            // fall back to its locale template ("Column 1" with a space)
            // where Excel shows the table part's names ("Column1").
            const columnOptions = entry.columns
              ? {
                  columns: entry.columns.map((name, columnIndex) => ({
                    id: `${tableId}-col-${columnIndex}`,
                    displayName: name,
                  })),
                }
              : undefined
            const added = ws.addTable(
              tableName,
              entry.range,
              tableId,
              columnOptions as never,
            ) as unknown
            // Univer paints its own lavender default table theme over the
            // cells; file tables carry Excel's real banding in the cell
            // fills (applyTableBanding), so mute the theme to plain.
            tableInstalls.push(
              Promise.resolve(added)
                .then(() =>
                  (
                    ws as unknown as {
                      addTableTheme(id: string, theme: { name: string }): unknown
                    }
                  ).addTableTheme(tableId, { name: `plain-${tableId}` }),
                )
                // Theme muting is cosmetic; the table itself is registered.
                .catch(() => undefined),
            )
          } catch {
            // Best-effort: skip if Univer rejects (e.g. overlapping ranges)
          }
        }
        // Post-save reopen: swap the load-time decoration's undo entries
        // (table/note/name installs are load artifacts, not edits) for the
        // pre-save user history carried across the session swap. Table
        // registration is async and pushes its undo entries (each push also
        // clears the redo stack) only when its command settles — consume
        // strictly after every install, or the artifacts would land on top
        // of the carried history and wipe the carried redos.
        void Promise.allSettled(tableInstalls).then(() => {
          if (lazyWorkbookRef.current !== state) return
          consumePendingUndoCarry(runtime, workbook.getId())
        })
        const worksheet = workbook.getActiveSheet()
        if (!worksheet) {
          opts?.onInitialRangeLoaded?.()
          return
        }
        // apply the opening sheet's formula view (sheetView/@showFormulas)
        applyShowFormulasView(runtime, state, worksheet.getSheetId())
        setActiveSheetId(worksheet.getSheetId())
        if (progressive) setZoomPercent(percentFromRatio(worksheet.getZoom()))
        syncProgressivePreview(worksheet.getSheetId())
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
        // A post-save reinstall lands back where the user was; anything else
        // (fresh opens) starts at the active sheet's origin. Falls back to the
        // origin when the stashed sheet no longer exists.
        const restore = viewRestoreRef.current
        viewRestoreRef.current = null
        const restored = restore ? resolveViewAnchor(workbook, restore) : null
        try {
          if (restored) showViewAnchor(workbook, restored)
          else worksheet.scrollToCell(0, 0)
        } catch {
          // A workbook opened during startup (the shell's queued-open nudge)
          // can land before Univer's Rendered lifecycle registers the scroll
          // render controller, and the facade then throws a redi
          // QuantityCheckError. The fresh view is already at the origin, so
          // skipping the reset is harmless.
        }
        // getVisibleRange lags the jump by a frame (same as name-box goto) —
        // anchor the first stream at the restored cell, not the stale origin.
        const initialRange = loadVisibleRange(
          runtime,
          lazyWorkbookRef,
          restored?.sheet ?? worksheet,
          setMessage,
          restored
            ? { row: restored.anchor.viewRow, column: restored.anchor.viewColumn }
            : undefined,
          progressive,
        )
        const afterViewport = () => {
          opts?.onInitialRangeLoaded?.()
          if (progressive) {
            initialViewportReady = true
            scheduleProgressiveFullLoad()
            loadProgressiveSheetIndexes(runtime, state, (restored?.sheet ?? worksheet).getSheetId())
          }
        }
        void initialRange.then(afterViewport, (error: unknown) => {
          setMessage(error instanceof Error ? error.message : t('appLoadRangeFailed'))
          afterViewport()
        })
        if (state.formulaMode) {
          void startFullLoad(runtime, lazyWorkbookRef, setMessage)
        } else {
          if (!progressive) {
            setTimeout(() => {
              if (lazyWorkbookRef.current === state) {
                void activateFormulaClosure(runtime, lazyWorkbookRef, setMessage)
              }
            }, 1500)
          }
          // A streamed book within the Full Load budget scrolls badly: every
          // viewport past the ±80-row/±8-column buffer waits on a sidecar
          // round-trip before it paints. Print already makes such books
          // resident silently; take the same path unprompted once open and
          // closure activation have settled, and scrolling stops streaming.
          if (!progressive && autoFullLoadsAtOpen(cellCounts)) {
            setTimeout(() => {
              // Guarded: by now another workbook may own the view, and
              // startFullLoad reads the ref — it would load that one instead.
              // A load Print or Load-all already started keeps its own status.
              if (lazyWorkbookRef.current !== state) return
              if (state.flags.preloadComplete || state.flags.preloadRunning) return
              setMessage(t('appFullLoadRunning'))
              void startFullLoad(runtime, lazyWorkbookRef, setMessage)
            }, AUTO_FULL_LOAD_DELAY_MS)
          }
        }
      })
    } else {
      opts?.onInitialRangeLoaded?.()
    }
    return true
  }

  // A workbook loaded into an already-mounted view (the prewarmed spare) can
  // leave document focus on a node Univer no longer reads keys from; hand it
  // back to the cell editor unless chrome (AI composer, dialogs) holds it.
  // The main process reports how far a delimited import is; the overlay shows
  // it and offers the cancel that stops it (see useImportProgress).
  // Runs from finishOpening, in the same tick that clears openingWorkbook: the
  // <main inert> that guarded the load is still in the DOM until React commits,
  // and an inert subtree refuses focus. The shell also hands webContents focus
  // to an adopted spare asynchronously, so the document may not have focus yet.
  function focusSheetGrid(framesLeft = 10): void {
    const runtime = univerRef.current
    if (!runtime) return
    if (!document.hasFocus()) {
      window.addEventListener('focus', () => focusSheetGrid(), { once: true })
      return
    }
    const active = document.activeElement
    const chromeHoldsFocus =
      active !== null &&
      active !== document.body &&
      active.isConnected &&
      !active.closest('#univer-container')
    if (chromeHoldsFocus) return
    const editor = document.querySelector<HTMLElement>('#univer-container [contenteditable="true"]')
    if (editor?.closest('[inert]') && framesLeft > 0) {
      requestAnimationFrame(() => focusSheetGrid(framesLeft - 1))
      return
    }
    runtime.univer.__getInjector().get(ILayoutService).focus()
    if (editor && document.activeElement !== editor) editor.focus()
  }

  async function handleInspectWorkbook(): Promise<void> {
    if (workbookOpeningRef.current) return
    workbookOpeningRef.current = true
    setOpeningWorkbook(true)
    // each open starts fresh: a cancel belongs to the open it happened in
    importCancelledRef.current = false
    const finishOpening = (): void => {
      workbookOpeningRef.current = false
      setOpeningWorkbook(false)
      focusSheetGrid()
    }
    try {
      if (!window.desktopApi) {
        throw new Error(t('appBridgeUnavailable'))
      }
      let selected = await window.desktopApi.selectWorkbook()
      if (!selected) {
        // The import was cancelled, not the file selection: the user picked a
        // file and then stopped the conversion.
        setMessage(importCancelledRef.current ? t('appImportCanceled') : t('appOpenCanceled'))
        finishOpening()
        return
      }
      if ('passwordRequired' in selected) {
        const encryptedPath = selected.path
        let passwordError: string | null = null
        let decryptedWorkbook: WorkbookFile | null = null
        while (decryptedWorkbook === null) {
          const password = await requestEncryptedWorkbookPassword(passwordError)
          if (password === null) break
          try {
            decryptedWorkbook = await window.desktopApi.openEncryptedWorkbook(
              encryptedPath,
              password,
            )
          } catch (error: unknown) {
            passwordError = error instanceof Error ? error.message : t('appOpenFailed')
          }
        }
        selected = decryptedWorkbook
        if (!selected) {
          setMessage(importCancelledRef.current ? t('appImportCanceled') : t('appOpenCanceled'))
          finishOpening()
          return
        }
      }
      if (!(await openLazyWorkbook(selected, { onInitialRangeLoaded: finishOpening }))) {
        finishOpening()
        setMessage(t('appOpenFailed'))
        return
      }
      setEmptyCsvNotice(selected.emptyCsv === true)
      setMessage(selected.emptyCsv ? '' : t('appOpened', { name: selected.name }))
    } catch (error: unknown) {
      setMessage(error instanceof Error ? error.message : t('appOpenFailed'))
      finishOpening()
    }
  }

  async function handleSave(
    mode: 'save' | 'save-as' | 'recovery',
    quiet = false,
    explicitTarget?: { path: string; overwrite: boolean },
    defaultName?: string,
    session?: 'keep' | 'reopen',
  ): Promise<SaveOutcome> {
    // Manual and AI saves take the same gate as the timers: a recovery copy
    // written beside a real save would outlive it as a phantom Restore prompt.
    const gate = saveGateRef.current
    if (mode === 'recovery' && gate.busy) return { ok: false }
    return gate.run(async () => {
      if (!(await commitActiveEditor())) return { ok: false }
      const calcOptions = getWorkbookCalcOptionsForSave(univerRef.current)
      window.desktopApi?.setPendingCalcOptions?.(calcOptions)
      const outcome = await handleSaveImpl(
        saveContext(),
        mode,
        quiet,
        explicitTarget,
        defaultName,
        session,
      )
      if (outcome.ok) {
        if (mode !== 'recovery') setCalcOptionsDirty(false)
        return outcome
      }
      // If only `<calcPr>` options changed (no cell/sheet edits in the journal),
      // persist `<calcPr>` directly so Calculation Options / Iterative Calc save cleanly.
      const state = lazyWorkbookRef.current
      if (
        outcome.reason === 'no-edits' &&
        calcOptionsDirtyRef.current &&
        mode === 'save' &&
        state !== null
      ) {
        try {
          const saved = await window.desktopApi.saveWorkbookEdits({
            sessionId: state.file.sessionId,
            mode: 'save',
            ...(quiet ? { quiet: true } : {}),
            ...(explicitTarget
              ? { targetPath: explicitTarget.path, overwrite: explicitTarget.overwrite }
              : {}),
            edits: [],
            bulkConstantFills: [],
            structuralOps: [],
            chartEdits: [],
            visualEdits: [],
            visualAdditions: [],
            cellImageAdditions: [],
            cellImageRemovals: [],
            tableAdditions: [],
            tableEdits: [],
            pivotAdditions: [],
            sheetOps: [],
            sheetOrder: [],
            filterStates: [],
            hyperlinkEdits: [],
            cfStates: [],
            dvStates: [],
            pageSetupStates: [],
            noteStates: [],
            pivotCacheRefreshPaths: [],
            pivotRefreshUpdates: [],
            sheetProtections: [],
            sparklineAdditions: [],
            formulaValues: [],
            definedNamesState: null,
            themeState: null,
            workbookProtectionState: null,
            protectedRangeStates: [],
            redactionStates: null,
            slicerState: null,
            externalLinkOps: null,
            calcOptions,
          })
          if (saved.canceled) {
            setMessage(t('appSaveCanceled'))
            return { ok: false }
          }
          setCalcOptionsDirty(false)
          if ('file' in saved) {
            await openLazyWorkbook(saved.file)
          }
          const savedMsg = t('appSaved')
          setMessage(savedMsg)
          if (!quiet) showToast(savedMsg)
          return {
            ok: true,
            ...('file' in saved && saved.file.path !== undefined ? { path: saved.file.path } : {}),
          }
        } catch (error: unknown) {
          const reason = error instanceof Error ? error.message : t('appSaveFailed')
          setMessage(reason)
          if (!quiet) showToast(reason, 'error')
          return { ok: false, error: reason }
        }
      }
      return outcome
    })
  }

  function handleApplyIterativeCalc(next: IterativeCalcSettings): void {
    const runtime = univerRef.current
    if (!runtime) return
    const applied = setIterativeCalcSettings(runtime, next)
    setIterativeCalc(applied)
    setCalcOptionsDirty(true)
    window.desktopApi?.setPendingCalcOptions?.(getWorkbookCalcOptionsForSave(runtime))
    setMessage(
      applied.enabled
        ? `Iterative calculation enabled (${applied.maxIterations} iterations, max change ${applied.maxChange})`
        : 'Iterative calculation disabled',
    )
  }

  function getEvaluateFormulaSeed(): {
    readonly formula: string
    readonly cellRef: string
    readonly resolver: EvaluateFormulaResolver
  } | null {
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet()
    const active = workbook?.getActiveRange()
    if (!workbook || !worksheet || !active) {
      setMessage(t('appSelectCellFirst'))
      return null
    }
    const row = active.getRow()
    const column = active.getColumn()
    const formula = worksheet.getRange(row, column, 1, 1).getFormula()
    if (!formula || !formula.startsWith('=')) {
      setMessage(t('appTraceNoFormula'))
      return null
    }
    const activeSheetName = worksheet.getSheetName()
    const quotedSheet = /[^A-Za-z0-9_]/.test(activeSheetName)
      ? `'${activeSheetName.replace(/'/g, "''")}'`
      : activeSheetName
    const cellRef = `${quotedSheet}!$${columnLabel(column)}$${row + 1}`

    const toFormulaValue = (raw: unknown): FormulaValue => {
      if (raw === null || raw === undefined) return null
      if (typeof raw === 'number' || typeof raw === 'boolean') return raw
      const str = String(raw)
      if (/^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!)$/i.test(str.trim())) {
        return makeFormulaError(str.trim().toUpperCase())
      }
      return str
    }

    const findSheet = (name: string) =>
      workbook
        .getSheets()
        .find((sheet) => sheet.getSheetName().toLowerCase() === name.toLowerCase())

    const resolver: EvaluateFormulaResolver = {
      activeSheetName,
      getCell: (sheetName, r, c) => {
        const sheet = findSheet(sheetName)
        if (!sheet) return { value: makeFormulaError('#REF!') }
        const cell = sheet.getRange(r, c, 1, 1)
        const cellFormula = cell.getFormula()
        return {
          value: toFormulaValue(cell.getValue()),
          ...(cellFormula && cellFormula.startsWith('=') ? { formula: cellFormula } : {}),
        }
      },
      getRange: (sheetName, sr, sc, er, ec) => {
        const sheet = findSheet(sheetName)
        if (!sheet) return [[makeFormulaError('#REF!')]]
        const rows = Math.max(1, Math.min(er - sr + 1, 1000))
        const cols = Math.max(1, Math.min(ec - sc + 1, 100))
        const values = sheet.getRange(sr, sc, rows, cols).getValues()
        return values.map((line) => line.map(toFormulaValue))
      },
      getDefinedName: (name) => {
        const match = lazyWorkbookRef.current?.file.definedNames.find(
          (entry) => entry.name.toLowerCase() === name.toLowerCase(),
        )
        if (!match) return undefined
        const expr = match.formula.startsWith('=') ? match.formula : `=${match.formula}`
        return { value: null, formula: expr }
      },
    }
    return { formula, cellRef, resolver }
  }

  async function handleCreateBlankWorkbook(): Promise<void> {
    if (workbookOpeningRef.current) return
    workbookOpeningRef.current = true
    setOpeningWorkbook(true)
    const finishOpening = (): void => {
      workbookOpeningRef.current = false
      setOpeningWorkbook(false)
      focusSheetGrid()
    }
    try {
      if (!window.desktopApi) throw new Error(t('appBridgeUnavailable'))
      const created = await window.desktopApi.createBlankWorkbook()
      if (!(await openLazyWorkbook(created, { onInitialRangeLoaded: finishOpening }))) {
        finishOpening()
        setMessage(t('appOpenFailed'))
        return
      }
      setEmptyCsvNotice(false)
      setMessage(t('appOpened', { name: created.name }))
    } catch (error: unknown) {
      setMessage(error instanceof Error ? error.message : t('appOpenFailed'))
      finishOpening()
    }
  }

  async function handleCreateFromTemplate(templateId: string): Promise<void> {
    if (workbookOpeningRef.current) return
    workbookOpeningRef.current = true
    setOpeningWorkbook(true)
    const finishOpening = (): void => {
      workbookOpeningRef.current = false
      setOpeningWorkbook(false)
      focusSheetGrid()
    }
    try {
      if (!window.desktopApi) throw new Error(t('appBridgeUnavailable'))
      const created = await window.desktopApi.createFromTemplate(templateId)
      if (!(await openLazyWorkbook(created, { onInitialRangeLoaded: finishOpening }))) {
        finishOpening()
        setMessage(t('appOpenFailed'))
        return
      }
      setEmptyCsvNotice(false)
      setMessage(t('appOpened', { name: created.name }))
    } catch (error: unknown) {
      setMessage(error instanceof Error ? error.message : t('appOpenFailed'))
      finishOpening()
    }
  }

  async function handleSaveAsTemplate(): Promise<void> {
    const state = lazyWorkbookRef.current
    if (!state || !window.desktopApi) return
    try {
      const result = await window.desktopApi.saveAsTemplate({ sessionId: state.file.sessionId })
      if (result.canceled) {
        setMessage(t('appSaveCanceled'))
        return
      }
      const msg = `Saved template: ${result.path}`
      setMessage(msg)
      showToast(msg)
    } catch (error: unknown) {
      const reason = error instanceof Error ? error.message : t('appSaveFailed')
      setMessage(reason)
      showToast(reason, 'error')
    }
  }
  async function updateWorkbookPassword(newPassword: string): Promise<string | null> {
    try {
      return await saveGateRef.current.run(async () => {
        if (!(await commitActiveEditor())) return t('appSaveFailed')
        const beforeSave = lazyWorkbookRef.current
        if (!beforeSave?.file.passwordProtected) {
          return t('appWorkbookNotPasswordProtected')
        }

        // Commit all current sheet edits before changing the package password.
        // The sidecar snapshot stays plaintext for this session, while the
        // main process updates the encrypted file atomically on disk.
        const saved = await handleSaveImpl(saveContext(), 'save', true)
        const current = lazyWorkbookRef.current
        if (!current) return t('appWorkbookNotReady')
        if (!saved.ok && journalSize(current.editJournal) > 0) {
          return saved.error ?? t('appSaveFailed')
        }
        if (!current.file.passwordProtected) {
          return t('appWorkbookNotPasswordProtected')
        }

        const result = await window.desktopApi.updateWorkbookPassword(
          current.file.sessionId,
          newPassword,
        )
        const file: WorkbookFile = { ...current.file, ...result }
        lazyWorkbookRef.current = { ...current, file }
        setWorkbookFile(file)
        setMessage(t('appWorkbookPasswordChanged'))
        return null
      })
    } catch (error: unknown) {
      return error instanceof Error ? error.message : t('appSaveFailed')
    }
  }

  closeSaveRef.current = async () => {
    if (!(await commitActiveEditor())) {
      window.desktopApi?.reportCloseSaveResult?.(false)
      return
    }
    const state = lazyWorkbookRef.current
    if (!state || journalSize(state.editJournal) === 0) {
      window.desktopApi?.reportCloseSaveResult?.(true)
      return
    }
    await handleSave('save')
    // handleSave swallows errors into the status bar; a drained journal
    // (fresh state after openLazyWorkbook) is the success signal.
    const after = lazyWorkbookRef.current
    window.desktopApi?.reportCloseSaveResult?.(
      after === null || journalSize(after.editJournal) === 0,
    )
  }
  function customSortContext(): {
    columns: CustomSortAxisOption[]
    rows: CustomSortAxisOption[]
  } {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet()
    const range = workbook?.getActiveRange()
    if (!worksheet || !range) return { columns: [], rows: [] }
    const rawSheet = worksheet.getSheet()
    const startRow = range.getRow()
    const startCol = range.getColumn()
    const height = Math.min(range.getHeight(), 500)
    const width = Math.min(range.getWidth(), 52)
    const rowOptionCount = Math.min(range.getHeight(), 52)

    const columns: CustomSortAxisOption[] = Array.from({ length: width }, (_, cOff) => {
      const absCol = startCol + cOff
      const cellColors = new Set<string>()
      const fontColors = new Set<string>()
      for (let rOff = 0; rOff < height; rOff += 1) {
        const raw = rawSheet.getCellRaw(startRow + rOff, absCol)
        const style = rawSheet.getComposedCellStyleByCellData(startRow + rOff, absCol, raw)
        const bg = style?.bg?.rgb
        if (bg) cellColors.add(bg)
        const fg = style?.cl?.rgb
        if (fg) fontColors.add(fg)
      }
      const headerCell = rawSheet.getCell(startRow, absCol)
      const headerText =
        headerCell?.v !== null && headerCell?.v !== undefined && String(headerCell.v).trim() !== ''
          ? String(headerCell.v).trim()
          : ''
      const colName = t('appColumnLabel', { col: columnLabel(absCol) })
      return {
        index: cOff,
        label: headerText ? `${colName} (${headerText})` : colName,
        cellColors: [...cellColors],
        fontColors: [...fontColors],
      }
    })

    const rows: CustomSortAxisOption[] = Array.from({ length: rowOptionCount }, (_, rOff) => {
      const absRow = startRow + rOff
      const cellColors = new Set<string>()
      const fontColors = new Set<string>()
      for (let cOff = 0; cOff < width; cOff += 1) {
        const raw = rawSheet.getCellRaw(absRow, startCol + cOff)
        const style = rawSheet.getComposedCellStyleByCellData(absRow, startCol + cOff, raw)
        const bg = style?.bg?.rgb
        if (bg) cellColors.add(bg)
        const fg = style?.cl?.rgb
        if (fg) fontColors.add(fg)
      }
      return {
        index: rOff,
        label: `Row ${absRow + 1}`,
        cellColors: [...cellColors],
        fontColors: [...fontColors],
      }
    })

    return { columns, rows }
  }

  function handleApplyCustomSort(spec: CustomSortSpec): void {
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet()
    const range = workbook?.getActiveRange()
    if (!runtime || !workbook || !worksheet || !range) return

    const sheetId = worksheet.getSheetId()
    const state = lazyWorkbookRef.current
    if (state) {
      const protection = effectiveSheetProtection(state, sheetId)
      if (protection?.protected && !protection.allow.sort) {
        setMessage(t('appProtectedSheetCommandBlocked'))
        return
      }
    }

    const startRow = range.getRow()
    const startCol = range.getColumn()
    const height = range.getHeight()
    const width = range.getWidth()
    const isLeftToRight = spec.options.orientation === 'leftToRight'
    if ((!isLeftToRight && height < 2) || (isLeftToRight && width < 2)) {
      setMessage(t('appSortSelectRows'))
      return
    }
    if (height * width > 50_000) {
      setMessage(t('appTooManyCellsForSetting'))
      return
    }

    const rawSheet = worksheet.getSheet()
    interface SortEntry extends SortableCell {
      readonly raw: ICellData | null
      readonly column: number
    }
    const matrix: SortEntry[][] = []
    for (let r = 0; r < height; r += 1) {
      const rowEntries: SortEntry[] = []
      for (let c = 0; c < width; c += 1) {
        const absRow = startRow + r
        const absCol = startCol + c
        const raw = rawSheet.getCellRaw(absRow, absCol)
        const shown = rawSheet.getCell(absRow, absCol)
        const style = rawSheet.getComposedCellStyleByCellData(absRow, absCol, raw)
        const displayVal = shown?.v ?? raw?.v ?? null
        const normalizedValue: SortableCell['value'] =
          shown?.t === CellValueType.BOOLEAN || raw?.t === CellValueType.BOOLEAN
            ? Boolean(displayVal)
            : typeof displayVal === 'number' ||
                typeof displayVal === 'string' ||
                typeof displayVal === 'boolean'
              ? displayVal
              : null
        rowEntries.push({
          value: normalizedValue,
          fillColor: style?.bg?.rgb ?? null,
          fontColor: style?.cl?.rgb ?? null,
          raw: raw ? structuredClone(raw) : null,
          column: c,
        })
      }
      matrix.push(rowEntries)
    }

    if (!isLeftToRight) {
      // Rows move through the reorder command, which shifts their formulas'
      // relative references the way Excel does.
      const order = computeCustomSortOrder(matrix, spec)
      void runtime.univer
        .__getInjector()
        .get(ICommandService)
        .executeCommand(ReorderRangeCommand.id, {
          unitId: workbook.getId(),
          subUnitId: sheetId,
          range: {
            startRow,
            endRow: startRow + height - 1,
            startColumn: startCol,
            endColumn: startCol + width - 1,
          },
          order: Object.fromEntries(order.map((source, i) => [startRow + i, startRow + source])),
        })
        .then(() => setMessage(t('appSortedCustom')))
      return
    }

    const lexer = runtime.univer.__getInjector().get(LexerTreeBuilder)
    const sorted = applyCustomSort(matrix, spec)
    const valueObj: Record<number, Record<number, ICellData | null>> = {}
    for (let r = 0; r < height; r += 1) {
      const rowObj: Record<number, ICellData | null> = {}
      for (let c = 0; c < width; c += 1) {
        const { raw, column: source } = sorted[r]![c]!
        const formula =
          raw?.f || raw?.si ? worksheet.getRange(startRow + r, startCol + source).getFormula() : ''
        rowObj[startCol + c] = formula
          ? { ...raw, f: lexer.moveFormulaRefOffset(formula, c - source, 0), si: null }
          : raw
      }
      valueObj[startRow + r] = rowObj
    }

    const commandService = runtime.univer.__getInjector().get(ICommandService)
    void commandService.executeCommand(SetRangeValuesCommand.id, {
      unitId: workbook.getId(),
      subUnitId: sheetId,
      range: {
        startRow,
        endRow: startRow + height - 1,
        startColumn: startCol,
        endColumn: startCol + width - 1,
      },
      value: valueObj,
    })
    setMessage(t('appSortedAsc'))
  }

  function selectMultipleRanges(sheetId: string, ranges: readonly RangeBounds[]): void {
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !workbook || ranges.length === 0) return
    const targetSheet = workbook.getSheetBySheetId(sheetId)
    if (!targetSheet) return
    if (workbook.getActiveSheet()?.getSheetId() !== sheetId) {
      targetSheet.activate()
    }
    const commandService = runtime.univer.__getInjector().get(ICommandService)
    const first = ranges[0]!
    const selections = ranges.map((bounds, index) => ({
      range: {
        startRow: bounds.startRow,
        endRow: bounds.endRow,
        startColumn: bounds.startColumn,
        endColumn: bounds.endColumn,
        rangeType: RANGE_TYPE.NORMAL,
      },
      primary:
        index === 0
          ? {
              startRow: bounds.startRow,
              endRow: bounds.startRow,
              startColumn: bounds.startColumn,
              endColumn: bounds.startColumn,
              actualRow: bounds.startRow,
              actualColumn: bounds.startColumn,
              isMerged: false,
              isMergedMainCell: false,
            }
          : null,
      style: null,
    }))
    void commandService.executeCommand(SetSelectionsOperation.id, {
      unitId: workbook.getId(),
      subUnitId: sheetId,
      type: SelectionMoveType.MOVE_END,
      selections,
    })
    void commandService.executeCommand(ScrollToCellOperation.id, {
      range: {
        startRow: first.startRow,
        endRow: first.endRow,
        startColumn: first.startColumn,
        endColumn: first.endColumn,
        rangeType: RANGE_TYPE.NORMAL,
      },
    })
  }

  function handleGoToSpecial(criteria: GoToSpecialCriteria): string | null {
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet()
    if (!runtime || !workbook || !worksheet) return t('appActiveSheetUnavailable')

    const sheetId = worksheet.getSheetId()
    const rawSheet = worksheet.getSheet()
    const activeRange = workbook.getActiveRange()
    const selection: RangeBounds | null = activeRange
      ? {
          startRow: activeRange.getRow(),
          endRow: activeRange.getRow() + activeRange.getHeight() - 1,
          startColumn: activeRange.getColumn(),
          endColumn: activeRange.getColumn() + activeRange.getWidth() - 1,
        }
      : null
    const activeCell = {
      row: selection?.startRow ?? 0,
      col: selection?.startColumn ?? 0,
    }

    // Collect populated bounds from the cell matrix, active selection, and sheet metadata
    // so evaluation stays bounded and fast even on 1M-row sheets.
    let maxRow = selection ? selection.endRow : 0
    let maxCol = selection ? selection.endColumn : 0
    rawSheet.getCellMatrix().forValue((r, c, cell) => {
      if (!cell) return
      if ((cell.v !== null && cell.v !== undefined && cell.v !== '') || cell.f || cell.s) {
        if (r > maxRow) maxRow = r
        if (c > maxCol) maxCol = c
      }
    })

    const noteCells = new Set<string>()
    const fileSheet = lazyWorkbookRef.current?.file.sheets.find((s) => s.id === sheetId)
    for (const comment of fileSheet?.comments ?? []) {
      noteCells.add(`${comment.row}:${comment.column}`)
      if (comment.row > maxRow) maxRow = comment.row
      if (comment.column > maxCol) maxCol = comment.column
    }
    const cfRanges: RangeBounds[] = []
    const cfRules =
      (
        worksheet as unknown as {
          getConditionalFormattingRules?: () => readonly { ranges?: readonly IRange[] }[]
        }
      ).getConditionalFormattingRules?.() ?? []
    for (const rule of cfRules) {
      for (const r of rule.ranges ?? []) {
        cfRanges.push(r)
        if (r.endRow > maxRow) maxRow = r.endRow
        if (r.endColumn > maxCol) maxCol = r.endColumn
      }
    }
    const dvRanges: RangeBounds[] = []
    const dvRules =
      (
        worksheet as unknown as {
          getDataValidations?: () => readonly {
            getRanges?: () => readonly { getRange?: () => IRange }[]
          }[]
        }
      ).getDataValidations?.() ?? []
    for (const dv of dvRules) {
      for (const r of dv.getRanges?.() ?? []) {
        const bounds = r.getRange?.()
        if (bounds) {
          dvRanges.push(bounds)
          if (bounds.endRow > maxRow) maxRow = bounds.endRow
          if (bounds.endColumn > maxCol) maxCol = bounds.endColumn
        }
      }
    }

    const rowCount = Math.min(rawSheet.getRowCount(), Math.max(maxRow + 1, 1), 10_000)
    const colCount = Math.min(rawSheet.getColumnCount(), Math.max(maxCol + 1, 1), 500)

    const hiddenRows = new Set<number>()
    for (let r = 0; r < rowCount; r += 1) {
      if (!rawSheet.getRowVisible(r)) hiddenRows.add(r)
    }
    const hiddenCols = new Set<number>()
    for (let c = 0; c < colCount; c += 1) {
      if (!rawSheet.getColVisible(c)) hiddenCols.add(c)
    }

    const resolveShared = sharedFormulaResolverFor(runtime, sheetId)
    const inRanges = (rangesList: readonly RangeBounds[], r: number, c: number): boolean =>
      rangesList.some(
        (b) => r >= b.startRow && r <= b.endRow && c >= b.startColumn && c <= b.endColumn,
      )

    const snapshot: SpecialSheetSnapshot = {
      rowCount,
      colCount,
      activeCell,
      selection,
      hiddenRows,
      hiddenCols,
      getCell: (r, c): SpecialCellInfo | null => {
        const raw = rawSheet.getCellRaw(r, c)
        const shown = rawSheet.getCell(r, c)
        const formula = raw?.f ?? (raw?.si ? resolveShared(r, c, raw.si) : null) ?? null
        const hasComment = noteCells.has(`${r}:${c}`)
        const hasConditionalFormat = cfRanges.length > 0 && inRanges(cfRanges, r, c)
        const hasDataValidation = dvRanges.length > 0 && inRanges(dvRanges, r, c)
        const hasStyle = raw?.s !== null && raw?.s !== undefined
        if (!raw && !shown && !hasComment && !hasConditionalFormat && !hasDataValidation) {
          return null
        }
        const displayVal = shown?.v ?? raw?.v ?? null
        const value: SpecialCellInfo['value'] =
          shown?.t === CellValueType.BOOLEAN || raw?.t === CellValueType.BOOLEAN
            ? Boolean(displayVal)
            : typeof displayVal === 'number' ||
                typeof displayVal === 'string' ||
                typeof displayVal === 'boolean'
              ? displayVal
              : null
        return {
          value,
          formula,
          hasComment,
          hasConditionalFormat,
          hasDataValidation,
          hasStyle,
        }
      },
    }

    const matchedRanges = evaluateGoToSpecial(snapshot, criteria)
    if (matchedRanges.length === 0) return 'No cells were found.'
    selectMultipleRanges(sheetId, matchedRanges)
    return null
  }

  function handleApplyFormatReplace(
    targets: readonly { sheetId: string; bounds: RangeBounds }[],
    format: CellFormatFilter,
  ): void {
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !workbook || targets.length === 0) return
    const patch = buildFormatReplacePatch(format)
    if (Object.keys(patch).length === 0) return

    const bySheet = new Map<string, { bounds: RangeBounds }[]>()
    for (const target of targets) {
      const list = bySheet.get(target.sheetId) ?? []
      list.push({ bounds: target.bounds })
      bySheet.set(target.sheetId, list)
    }

    const commandService = runtime.univer.__getInjector().get(ICommandService)
    const unitId = workbook.getId()
    for (const [sheetId, sheetTargets] of bySheet) {
      const fSheet = workbook.getSheetBySheetId(sheetId)
      const rawSheet = fSheet?.getSheet()
      if (!rawSheet) continue
      let minRow = Infinity
      let maxRow = -1
      let minCol = Infinity
      let maxCol = -1
      const valueObj: Record<number, Record<number, ICellData>> = {}
      for (const { bounds } of sheetTargets) {
        for (let r = bounds.startRow; r <= bounds.endRow; r += 1) {
          for (let c = bounds.startColumn; c <= bounds.endColumn; c += 1) {
            if (r < minRow) minRow = r
            if (r > maxRow) maxRow = r
            if (c < minCol) minCol = c
            if (c > maxCol) maxCol = c
            const raw = rawSheet.getCellRaw(r, c)
            const existing = rawSheet.getComposedCellStyleByCellData(r, c, raw) ?? {}
            ;(valueObj[r] ??= {})[c] = { s: { ...existing, ...patch } }
          }
        }
      }
      if (maxRow >= minRow && maxCol >= minCol) {
        void commandService.executeCommand(SetRangeValuesCommand.id, {
          unitId,
          subUnitId: sheetId,
          range: { startRow: minRow, endRow: maxRow, startColumn: minCol, endColumn: maxCol },
          value: valueObj,
        })
      }
    }
  }

  menuActionRef.current = (action) => {
    if (action !== 'open' && action !== 'new' && (openingWorkbook || workbookOpeningRef.current))
      return
    if (action === 'new') {
      void handleCreateBlankWorkbook()
    } else if (action === 'open') {
      void handleInspectWorkbook()
    } else if (action === 'print') {
      void openPrintPreviewHost(pageLayoutContext()).then(setPrintHost)
    } else if (action === 'export-pdf') {
      void handleExportPdfImpl(pageLayoutContext())
    } else if (action === 'export-csv') {
      void handleExportCsvImpl(csvExportContext(), undefined, {
        neutralizeFormulas: csvNeutralizeFormulasEnabled(),
      })
    } else if (action === 'undo' || action === 'redo') {
      // The shell's own text fields (AI prompt, dialog inputs) keep native
      // text undo; everywhere else ⌘Z means workbook history.
      const active = document.activeElement
      if (active instanceof HTMLTextAreaElement || active instanceof HTMLInputElement) {
        document.execCommand(action)
      } else if (action === 'undo') {
        void univerRef.current?.univerAPI.undo()
      } else {
        void univerRef.current?.univerAPI.redo()
      }
    } else {
      void handleSave(action)
    }
  }
  handleSaveRef.current = handleSave

  // MCP visible-grid session (planning/mcp-server.md phase 2): the shell pushes
  // read/apply/save commands; they run through the same executors the built-in
  // AI uses. Handlers go through a ref so the bridge never sees stale closures.
  mcpSheetHandlersRef.current = {
    hasWorkbook: () =>
      univerRef.current?.univerAPI.getActiveWorkbook() != null && lazyWorkbookRef.current != null,
    context: () => getActiveSheetInfo(),
    // The MCP read is machine-facing: `value` is the model value, not the
    // rendered text a number format or a narrow column produced. The rendered
    // text rides along as `display` when the two differ, so a caller can still
    // see what the user sees (see modelCellValue).
    readCells: (addresses, sheetId) => {
      const cells = readCellsImpl(readContext(), addresses, sheetId)
      return Object.fromEntries(
        Object.entries(cells).map(([address, cell]) => {
          const value = modelCellValue(cell)
          return [
            address,
            {
              value,
              ...(cell.value !== value ? { display: cell.value } : {}),
              ...(cell.formula === undefined ? {} : { formula: cell.formula }),
            },
          ]
        }),
      )
    },
    sheets: () => getActiveSheetInfo().sheets.map((sheet) => ({ id: sheet.id, name: sheet.name })),
    // The user is watching this grid, so an edit to a sheet the view is not
    // showing would otherwise land invisibly. Switch the tab and bring the
    // first cell of the batch (or the sheet's top-left) into view — the same
    // jump the find bar performs on a hit.
    focusSheet: (sheetId, address) => {
      const runtime = univerRef.current
      if (!runtime) return
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const worksheet = workbook?.getSheetBySheetId(sheetId)
      if (!workbook || !worksheet) return
      focusWorksheet(worksheet, () => {
        if (worksheet.getSheetId() !== workbook.getActiveSheet()?.getSheetId()) {
          workbook.setActiveSheet(worksheet)
        }
      })
      if (address === undefined) return
      try {
        const { row, column } = parseAddress(address)
        void ensureLazyRangeLoaded(
          runtime,
          lazyWorkbookRef,
          worksheet,
          { startRow: row, endRow: row, startColumn: column, endColumn: column },
          setMessage,
        )
        worksheet.getRange(row, column, 1, 1).activate()
      } catch {
        /* the address is malformed, or the workbook closed mid-jump */
      }
    },
    applyOps: async (ops, dryRun) => {
      const runtime = univerRef.current
      const state = lazyWorkbookRef.current
      const workbook = runtime?.univerAPI.getActiveWorkbook()
      if (!runtime || !state || !workbook) {
        return { ok: false, reason: t('appNoWorkbookOpen') }
      }
      if (dryRun) {
        try {
          const plan = planFromOps(ops, workbook, 'mcp')
          return {
            ok: true,
            dryRun: true,
            structuralChanges: plan.structuralChanges.map((change) => change.label),
            formatChanges: plan.formatChanges.map((change) => change.label),
            cellChanges: plan.cellChanges
              .slice(0, 100)
              .map((change) => ({ address: change.address, after: change.after.value })),
            cellChangeCount: plan.cellChanges.length,
            sheetRenames: plan.sheetRenames.map((rename) => `${rename.before} -> ${rename.after}`),
          }
        } catch (error: unknown) {
          return { ok: false, reason: error instanceof Error ? error.message : String(error) }
        }
      }
      const outcome = await runUiOps(ops)
      if (!outcome.ok) return outcome
      // A formula's text lands synchronously but its result is computed
      // asynchronously, so an immediate read of the cells this batch targeted
      // would show null and an agent could read that as a failed edit. Report
      // the computed values with the result (see formula-values.ts).
      const targets = formulaTargetsFromOps(ops)
      if (targets.length === 0) return outcome
      const values = await awaitFormulaValues(targets, (addresses, sheetId) =>
        readCellsImpl(readContext(), [...addresses], sheetId),
      )
      // Remember which cells settled so the next save can write a real cached
      // <v> for them (the overlay skips the very cells a batch just wrote); the
      // value itself is read live at save time, see formula-values.ts.
      for (const cell of values) {
        rememberFormulaValue(cell.sheetId, cell.address, { formula: cell.formula ?? '' })
      }
      return { ...outcome, formulaValues: values }
    },
    saveTo: async (path, overwrite) => handleSave('save-as', true, { path, overwrite }),
  }
  useEffect(() => {
    const handlers = mcpSheetHandlersRef
    return installSheetsMcpBridge({
      hasWorkbook: () => handlers.current?.hasWorkbook() ?? false,
      context: () => handlers.current?.context(),
      readCells: (addresses, sheetId) => handlers.current?.readCells(addresses, sheetId) ?? {},
      sheets: () => handlers.current?.sheets() ?? [],
      focusSheet: (sheetId, address) => handlers.current?.focusSheet(sheetId, address),
      applyOps: async (ops, dryRun) =>
        (await handlers.current?.applyOps(ops, dryRun)) ?? { ok: false, reason: 'not ready' },
      saveTo: async (path, overwrite) =>
        (await handlers.current?.saveTo(path, overwrite)) ?? {
          ok: false,
          error: 'the spreadsheet is not ready',
        },
    })
  }, [])
  /// Re-renders the floating visuals after a journal mutation (edits and
  /// their undo/redo closures share it).
  function refreshLazyVisuals(state: LazyWorkbookState): void {
    const runtime = univerRef.current
    if (!runtime || lazyWorkbookRef.current !== state) return
    setPendingEdits(journalSize(state.editJournal))
    setVisualEditTick((tick) => tick + 1)
    queueVisualInstall(
      runtime,
      lazyWorkbookRef,
      visualDisposablesRef,
      visualInstallTimerRef,
      chartEditRef,
      chartVectorRef,
      shapeEditRef,
    )
  }

  function refreshDemoVisuals(): void {
    if (lazyWorkbookRef.current) return
    setVisualEditTick((tick) => tick + 1)
    queueDemoVisualInstallForActiveSheet()
  }

  const chartSyncRef = useRef<{
    timer: ReturnType<typeof setTimeout> | null
    dirty: Map<string, CellBounds>
    pending: Map<string, CellBounds>
  }>({ timer: null, dirty: new Map(), pending: new Map() })

  function queueChartDataSync(sheetId: string, bounds: CellBounds): void {
    queueChartDataSyncImpl(visualSyncContext(), sheetId, bounds)
  }

  chartEditRef.current = (editKey, edit) => applyChartEditImpl(visualSyncContext(), editKey, edit)
  chartVectorRef.current = (editKey, rangeText) =>
    readChartVectorImpl(visualSyncContext(), editKey, rangeText)
  shapeEditRef.current = (visualId, changes) =>
    applyShapeEditImpl(visualSyncContext(), visualId, changes)

  // Ribbon echo of the selected chart; a live lookup so deletion, file
  // switches, and pending type edits reflect without extra bookkeeping.
  const selectedChart = (() => {
    if (!selectedVisual || selectedVisual.kind !== 'chart') return null
    const state = lazyWorkbookRef.current
    const live: WorkbookVisualObject | undefined = state
      ? [...state.file.visuals, ...state.editJournal.visualAdds].find(
          (candidate) => candidate.id === selectedVisual.id,
        )
      : (adapterRef.current.findVisual(selectedVisual.id) ?? undefined)
    if (!live?.chart || (state && state.editJournal.visualEdits.get(live.id)?.remove)) return null
    const pending =
      state && live.chartPath ? state.editJournal.chartEdits.get(live.chartPath) : undefined
    const currentChart = pending ? applyChartStateEdit(live.chart, pending) : live.chart
    const convertible = convertibleType(live.chart)
    const currentType = pending?.chartType ?? convertible
    const isPie =
      currentType !== null
        ? currentType === 'pie' || currentType === 'doughnut'
        : live.chart.chartTypes.some((type) => type.includes('pie') || type.includes('doughnut'))
    return {
      title: pending?.title ?? live.chart.title,
      convertible,
      currentType,
      canEdit: !state || live.chartPath !== undefined || live.id.startsWith('added-'),
      isPie,
      hasAxes: currentType !== null && !isPie,
      // A pending conversion always lands on a labelable family.
      canLabel: pending?.chartType !== undefined || chartSupportsDataLabels(live.chart.chartTypes),
      seriesCount: currentChart.series.length,
      categoryCount: currentChart.series[0]?.categories.length ?? 0,
      series: currentChart.series,
      legend: pending?.legend ?? live.chart.legend,
      axisTitles: { ...live.chart.axisTitles, ...pending?.axisTitles },
      dataLabels: pending?.dataLabels ?? live.chart.dataLabels,
      grouping: pending?.grouping ?? live.chart.grouping,
    }
  })()

  // Shape Format echo: the selected shape's paint with pending edits applied.
  const selectedShape = ((): SelectedShapeRibbon | null => {
    if (!selectedVisual || selectedVisual.kind !== 'shape') return null
    const state = lazyWorkbookRef.current
    if (!state) return null
    const live = [...state.file.visuals, ...state.editJournal.visualAdds].find(
      (candidate) => candidate.id === selectedVisual.id,
    )
    if (!live || !(isEditableShape(live) || isEditableFileVisual(live))) return null
    const edit = state.editJournal.visualEdits.get(live.id)
    if (edit?.remove) return null
    return {
      fillColor: edit?.fillColor ?? live.fillColor,
      lineColor: edit?.lineColor ?? live.lineColor,
    }
  })()

  const activePageLayout = (() => {
    const worksheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const journalState = worksheet
      ? (lazyWorkbookRef.current?.editJournal.pageSetup.get(worksheet.getSheetId()) ?? {})
      : {}
    return {
      ...journalState,
      showGridlines:
        journalState.showGridlines ?? (worksheet ? !worksheet.hasHiddenGridLines() : true),
      showHeadings:
        journalState.showHeadings ??
        (worksheet
          ? worksheet.getSheet().getConfig().rowHeader.hidden !== BooleanNumber.TRUE
          : true),
      rightToLeft: journalState.rightToLeft ?? (worksheet ? sheetIsRightToLeft(worksheet) : false),
      pageBreakPreview: worksheet ? pageBreakPreviewSheets.has(worksheet.getSheetId()) : false,
    }
  })()

  // Formula view is per sheet and persisted (sheetView/@showFormulas), so a
  // sheet can open showing formulas instead of values. The status bar says so;
  // without it the sheet reads as a broken one. activeSheetId is state so a
  // sheet switch re-renders this even when nothing else changed.
  const activeShowFormulas = (() => {
    const state = lazyWorkbookRef.current
    const sheetId =
      activeSheetId ??
      univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!sheetId || !state) return false
    return formulaViewSheets(state).has(sheetId)
  })()

  // Chart panels resolve their chart live (pending edits applied), so every
  // control reflects the state the next save would write.
  const visualDialogTarget = (() => {
    if (!visualDialog) return null
    const state = lazyWorkbookRef.current
    return state
      ? liveVisual(state, visualDialog.visualId)
      : ((adapterRef.current.findVisual(visualDialog.visualId) as WorkbookVisualObject | null) ??
          null)
  })()
  const chartDialogTarget = (() => {
    if (!chartDialog) return null
    const state = lazyWorkbookRef.current
    const live: WorkbookVisualObject | undefined = state
      ? [...state.file.visuals, ...state.editJournal.visualAdds].find(
          (candidate) =>
            candidate.chartPath === chartDialog.editKey || candidate.id === chartDialog.editKey,
        )
      : (adapterRef.current.findVisual(chartDialog.editKey) ?? undefined)
    // A visual pending removal must not keep a live panel producing edits.
    if (!live?.chart || (state && state.editJournal.visualEdits.get(live.id)?.remove)) return null
    const pending =
      state && live.chartPath ? state.editJournal.chartEdits.get(live.chartPath) : undefined
    return {
      visualId: live.id,
      chart: applyChartStateEdit(live.chart, pending),
      supported: chartSupportsSeriesReplace(live.chart.chartTypes),
    }
  })()

  // mifolio CLI (`open --range`, `selection`): the shell evaluates this hook
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__mifolioControl = (req: ControlRequest) =>
      handleSheetsControl(
        req,
        univerRef.current?.univerAPI.getActiveWorkbook(),
        lazyWorkbookRef.current !== null,
      )
  })

  // reading position kept across tab sleep (shell/src/main/tab-view-state.ts);
  // zoom is journaled as an edit, so a zoomed workbook stays awake
  useEffect(() => {
    publishViewState<ViewAnchor>({
      capture: () => {
        const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
        return workbook && lazyWorkbookRef.current ? readViewAnchor(workbook) : null
      },
      apply: (saved) => {
        const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
        if (!workbook || !lazyWorkbookRef.current) {
          // the file is still coming in: its install lands there by itself
          viewRestoreRef.current = saved
          return null
        }
        try {
          // read first: what held since the last call is what settles it
          const before = readViewAnchor(workbook)
          const target = resolveViewAnchor(workbook, saved)
          if (target) showViewAnchor(workbook, target)
          return JSON.stringify(before)
        } catch {
          return null
        }
      },
    })
  })

  const pageLayoutHeaderFooter: PageLayoutHeaderFooter = {
    leftHeader: activePageLayout.header?.left,
    centerHeader: activePageLayout.header?.center,
    rightHeader: activePageLayout.header?.right,
    leftFooter: activePageLayout.footer?.left,
    centerFooter: activePageLayout.footer?.center,
    rightFooter: activePageLayout.footer?.right,
  }

  openLazyWorkbookRef.current = openLazyWorkbook

  const chartFormatOpen = Boolean(chartDialog && chartDialogTarget && chartDialog.kind === 'format')
  const shownChartFormat = useLastValue(
    chartFormatOpen && chartDialog && chartDialogTarget
      ? {
          editKey: chartDialog.editKey,
          target: chartDialogTarget,
          element:
            chartElement?.visualId === chartDialogTarget.visualId ? chartElement.element : null,
        }
      : null,
  )
  const openingPresence = usePresence(openingWorkbook)
  const spellPresence = usePresence(spellDialogOpen)
  const imageViewerPresence = usePresence(viewImage !== null)
  const shownViewImage = useLastValue(viewImage)

  const rightPanes = (
    <>
      <SheetsRightDrawer open={chartFormatOpen} width={276}>
        {chartDialog && chartDialogTarget && chartDialog.kind === 'format' ? (
          <ChartFormatPane
            chart={chartDialogTarget.chart}
            visualId={chartDialogTarget.visualId}
            element={
              chartElement?.visualId === chartDialogTarget.visualId ? chartElement.element : null
            }
            onEdit={(edit) => chartEditRef.current(chartDialog.editKey, edit)}
            onClose={() => setChartDialog(null)}
          />
        ) : (
          shownChartFormat && (
            <ChartFormatPane
              chart={shownChartFormat.target.chart}
              visualId={shownChartFormat.target.visualId}
              element={shownChartFormat.element}
              onEdit={(edit) => chartEditRef.current(shownChartFormat.editKey, edit)}
              onClose={() => setChartDialog(null)}
            />
          )
        )}
      </SheetsRightDrawer>
      <ThreadedCommentsPane getRuntime={getRuntime} />
      <NotePicturesPane
        file={workbookFile}
        pending={pendingNotePictures()}
        onRemove={(sheetId, row, column) =>
          handleRemoveNotePicture(ribbonContext(), sheetId, row, column)
        }
        getRuntime={getRuntime}
      />
      <SlicerPanels
        slicers={slicers}
        onToggle={(slicerId, member) => {
          const ctx = pivotContext()
          handleSlicerToggleImpl(ctx, slicerId, member)
          const target = slicers.find((entry) => entry.id === slicerId)
          if (target) syncPivotRegistryForSheetImpl(ctx, target.sheetId)
        }}
        onSelectAll={(slicerId) => {
          const ctx = pivotContext()
          handleSlicerSelectAllImpl(ctx, slicerId)
          const target = slicers.find((entry) => entry.id === slicerId)
          if (target) syncPivotRegistryForSheetImpl(ctx, target.sheetId)
        }}
        onRemove={(slicerId) => {
          const ctx = pivotContext()
          const target = slicers.find((entry) => entry.id === slicerId)
          handleRemoveSlicerImpl(ctx, slicerId)
          if (target) syncPivotRegistryForSheetImpl(ctx, target.sheetId)
        }}
      />
      <TimelinePanels
        timelines={timelines}
        onRange={(timelineId, start, end) =>
          handleTimelineRangeImpl(pivotContext(), timelineId, { start, end })
        }
        onClear={(timelineId) => handleTimelineRangeImpl(pivotContext(), timelineId, null)}
        onRemove={(timelineId) => handleRemoveTimelineImpl(pivotContext(), timelineId)}
      />
      <SheetsRightDrawer open={watchOpen} width={360}>
        <WatchWindowPanel
          watches={watchCells}
          onResolve={resolveWatch}
          onAddSelection={addWatchSelection}
          onRemove={(key) => setWatchCells(watchCells.filter((cell) => watchKey(cell) !== key))}
          onClose={() => setWatchOpen(false)}
        />
      </SheetsRightDrawer>
      <SheetsRightDrawer open={linksOpen} width={360}>
        <ExternalLinksPanel
          links={linkStatuses}
          busy={linksBusy}
          notice={linksNotice}
          onUpdate={() => {
            void (async () => {
              const file = lazyWorkbookRef.current?.file
              if (!file || file.needsSaveAs || linksBusy) return
              setLinksBusy(true)
              try {
                await updateExternalLinksFlow({
                  save: () => handleSave('save', true, undefined, undefined, 'reopen'),
                  update: () => {
                    const current = lazyWorkbookRef.current?.file
                    if (!current) return Promise.reject(new Error('Workbook is not open.'))
                    return window.desktopApi.updateExternalLinks({
                      sessionId: current.sessionId,
                    })
                  },
                  apply: (report) => {
                    const linkRuntime = univerRef.current
                    const linkState = lazyWorkbookRef.current
                    if (linkRuntime && linkState) {
                      applyExternalLinkValues(linkState, linkRuntime, report)
                    }
                  },
                  onStatuses: (report) => {
                    setLinksNotice(null)
                    setLinkStatuses(report.links)
                  },
                })
              } finally {
                setLinksBusy(false)
              }
            })()
          }}
          onBreak={(index) => {
            void (async () => {
              const file = lazyWorkbookRef.current?.file
              const sessionId = file && !file.needsSaveAs ? file.sessionId : null
              if (sessionId === null || linksBusy) return
              setLinksBusy(true)
              try {
                await breakExternalLinkFlow({
                  index,
                  readUsage: () => window.desktopApi.readExternalLinkUsage({ sessionId }),
                  journal: async (cells) => {
                    const runtime = univerRef.current
                    if (!runtime) return async () => {}
                    const restore = (await journalExternalLinkLiterals(runtime, cells)).restore
                    const stateAtJournal = lazyWorkbookRef.current
                    return async () => {
                      if (lazyWorkbookRef.current !== stateAtJournal) return
                      await restore()
                    }
                  },
                  queue: (ops) => {
                    pendingExternalLinkOpsRef.current = ops
                  },
                  clear: () => {
                    pendingExternalLinkOpsRef.current = null
                  },
                  save: () => handleSave('save'),
                })
              } finally {
                setLinksBusy(false)
                refreshLinkStatuses()
              }
            })()
          }}
          onChangeSource={(index) => {
            void (async () => {
              const file = lazyWorkbookRef.current?.file
              const sessionId = file && !file.needsSaveAs ? file.sessionId : null
              if (sessionId === null || linksBusy) return
              if (linkStatuses.find((link) => link.index === index)?.source === null) return
              const picked = await window.desktopApi.selectExternalLinkSource()
              if (!picked) return
              setLinksBusy(true)
              try {
                pendingExternalLinkOpsRef.current = {
                  broken: [],
                  retargets: [{ index, target: externalFileTarget(picked) }],
                }
                await handleSave('save')
              } finally {
                pendingExternalLinkOpsRef.current = null
                setLinksBusy(false)
                refreshLinkStatuses()
              }
            })()
          }}
          onReveal={(index) => {
            const file = lazyWorkbookRef.current?.file
            if (file) window.desktopApi.revealLinkSource({ sessionId: file.sessionId, index })
          }}
          onClose={() => setLinksOpen(false)}
        />
      </SheetsRightDrawer>
    </>
  )

  return (
    <>
      <ExternalReloadToast reloadedAt={externalReloadedAt} lang={getLang()} />
      <ToastHost />
      {recoveryPrompt && (
        <RecoveryDialog
          prompt={recoveryPrompt}
          onChoose={(restore) => {
            setRecoveryPrompt(null)
            window.desktopApi?.replyRecoveryPrompt?.(restore)
          }}
        />
      )}
      {fullLoadPrompt && (
        <div className="dialog-backdrop">
          <div
            className="format-cells-dialog recovery-dialog"
            role="dialog"
            aria-label={t('appFullLoadFilterTitle')}
          >
            <section className="dialog-body">
              <div className="recovery-heading">
                <h2>{t('appFullLoadFilterTitle')}</h2>
              </div>
              <p className="recovery-body">
                {t(fullLoadPrompt === 'ask' ? 'appFullLoadFilterBody' : 'appFullLoadTooLarge')}
              </p>
            </section>
            <div className="dialog-actions">
              <button className="secondary" onClick={() => setFullLoadPrompt(null)}>
                {t('appDialogCancel')}
              </button>
              {fullLoadPrompt === 'ask' && (
                <button
                  className="primary-action"
                  autoFocus
                  onClick={() => {
                    setFullLoadPrompt(null)
                    const runtime = univerRef.current
                    if (!runtime) return
                    setMessage(t('appFullLoadRunning'))
                    // Joins a load that is already running (e.g. from Print).
                    void startFullLoad(runtime, lazyWorkbookRef, setMessage)
                  }}
                >
                  {t('appFullLoadStart')}
                </button>
              )}
            </div>
          </div>
        </div>
      )}
      {visualDialog && visualDialogTarget && (
        <VisualDialog
          kind={visualDialog.kind}
          visual={visualDialogTarget}
          frame={
            lazyWorkbookRef.current
              ? visualFrameInfo(lazyWorkbookRef.current, visualDialogTarget.id)
              : null
          }
          onApply={(changes) => {
            const state = lazyWorkbookRef.current
            const runtime = univerRef.current
            if (visualDialog.kind === 'size') {
              const { size, editAs } = changes as SizeDialogResult
              const edit =
                size && state && runtime
                  ? frameChangeEdit(state, runtime, visualDialogTarget, size)
                  : null
              if (!edit && !editAs) return
              shapeEditRef.current(visualDialogTarget.id, {
                ...edit,
                ...(editAs ? { editAs } : {}),
              })
              return
            }
            shapeEditRef.current(visualDialogTarget.id, changes as ShapeEditChanges)
          }}
          onClose={() => setVisualDialog(null)}
        />
      )}
      {imageViewerPresence.present && shownViewImage && (
        <ImageViewer
          src={shownViewImage}
          dataState={imageViewerPresence.dataState}
          lang={getLang()}
          labels={{
            zoomIn: t('appZoomIn'),
            zoomOut: t('appZoomOut'),
            actualSize: t('appImgActualSize'),
            fitToWindow: t('appImgFitWindow'),
            save: t('appImgSaveAs'),
            close: t('appImgClose'),
          }}
          onClose={() => setViewImage(null)}
        />
      )}
      {chartDialog && chartDialogTarget && chartDialog.kind === 'select-data' && (
        <SelectDataDialog
          chart={chartDialogTarget.chart}
          supported={chartDialogTarget.supported}
          readVector={(range) => chartVectorRef.current(chartDialog.editKey, range)}
          onApply={(edit) => chartEditRef.current(chartDialog.editKey, edit)}
          onClose={() => setChartDialog(null)}
        />
      )}
      <ExcelShell
        openingWorkbook={openingWorkbook}
        pageLayout={activePageLayout}
        printHost={printHost}
        onClosePrint={() => setPrintHost(null)}
        calcManual={calcManual}
        calcMode={calcMode}
        iterativeCalc={iterativeCalc}
        onApplyIterativeCalc={handleApplyIterativeCalc}
        onGetEvaluateFormulaSeed={getEvaluateFormulaSeed}
        onListTemplates={() => window.desktopApi.listTemplates()}
        onCreateFromTemplate={handleCreateFromTemplate}
        onSaveAsTemplate={handleSaveAsTemplate}
        queryConnections={queryConnections}
        showFormulas={activeShowFormulas}
        onGoalSeek={(setCell, toValue, byCell) => {
          const runtime = univerRef.current
          if (!runtime) return Promise.reject(new Error(t('appWorkbookNotReady')))
          return solveGoalSeek(runtime, { setCell, toValue, byCell })
        }}
        onDataTable={(input) => {
          const runtime = univerRef.current
          if (!runtime) return Promise.reject(new Error(t('appWorkbookNotReady')))
          return applyDataTable(runtime, input)
        }}
        onGetDataTableRange={() => {
          // Excel's flow starts from the selected table region; a single-cell
          // selection cannot be a data table, so the field starts empty.
          const range = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()
          return range && range.getHeight() > 1 && range.getWidth() > 1 ? range.getA1Notation() : ''
        }}
        onFillSeries={(options) => {
          const runtime = univerRef.current
          return runtime ? applyFillSeries(runtime, options, t) : t('appWorkbookNotReady')
        }}
        onGetFillSeriesContext={() =>
          fillSeriesContext(univerRef.current, lazyWorkbookRef.current?.file.date1904 === true)
        }
        selectionFormat={selectionFormat}
        defaultFontFamily={workbookFile?.styles?.[0]?.fontFamily ?? null}
        formatPainterActive={formatPainterActive}
        cellMode={cellMode}
        selectionMode={selectionMode}
        statusMessage={
          openingWorkbook
            ? t('appOpeningWorkbook')
            : progressivePreview
              ? t(progressivePreview)
              : message
        }
        emptyCsvNotice={emptyCsvNotice}
        onOpenWorkbook={() => void handleInspectWorkbook()}
        onDismissEmptyCsvNotice={() => setEmptyCsvNotice(false)}
        onUndo={handleUndo}
        canUndo={univerHist.canUndo || (!lazyWorkbookRef.current && adapterRef.current.canUndo)}
        canRedo={univerHist.canRedo}
        undoStack={univerHist.undoStack}
        redoStack={univerHist.redoStack}
        onCommand={handleRibbonCommandFromRibbon}
        onIsCellEditing={isCellEditing}
        onIsMultiCellSelection={isMultiCellSelection}
        onNewWorkbook={() => void handleCreateBlankWorkbook()}
        zoomPercent={zoomPercent}
        statusBarFuncs={statusBarFuncs}
        onToggleStatusBarFunc={toggleStatusBarStat}
        canSave={pendingEdits > 0 || calcOptionsDirty || workbookFile?.unsavedNew === true}
        onSave={() => void handleSave('save')}
        canSaveAs={workbookFile !== null}
        onSaveAs={() => void handleSave('save-as')}
        onExportPdf={() => void handleExportPdfImpl(pageLayoutContext())}
        onExportCsv={() =>
          void handleExportCsvImpl(csvExportContext(), undefined, {
            neutralizeFormulas: csvNeutralizeFormulasEnabled(),
          })
        }
        onPrint={() => void openPrintPreviewHost(pageLayoutContext()).then(setPrintHost)}
        onRedo={handleRedo}
        autoSave={autoSave}
        onAutoSaveChange={setAutoSave}
        selectedChart={selectedChart}
        selectedShape={selectedShape}
        selectedVisualKind={
          selectedVisual?.kind === 'image' || selectedVisual?.kind === 'shape'
            ? selectedVisual.kind
            : null
        }
        selectedTable={selectedTable}
        outlineSummary={outlineSummarySettings(
          lazyWorkbookRef.current,
          univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId(),
        )}
        tableCreatedSeq={tableCreatedSeq}
        onGetCreateTableRange={() => createTableDefaultRange(tableDesignContext())}
        onGetCustomSortContext={customSortContext}
        onApplyCustomSort={handleApplyCustomSort}
        onGetSheetProtection={sheetProtectionEcho}
        onProtectSheet={protectActiveSheet}
        onUnprotectSheet={unprotectActiveSheet}
        sheetTabActions={sheetTabActions}
        onGetWorkbookProtection={workbookProtectionEcho}
        passwordProtected={workbookFile?.passwordProtected === true}
        spellcheckOn={spellcheckOn}
        formulaBarVisible={formulaBarVisible}
        crossHighlightVisible={crossHighlightVisible}
        splitActive={splitActive}
        pageLayoutView={pageLayoutView}
        showRuler={showRuler}
        pageLayoutResult={pageLayoutResult}
        pageLayoutActiveCell={pageLayoutActiveCell}
        onGetGridCanvas={gridCanvas}
        onPageLayoutSelectCell={(row, column) => selectPageLayoutCell(row, column, false)}
        onPageLayoutOpenCell={(row, column) => selectPageLayoutCell(row, column, true)}
        onPageLayoutCommitCell={commitPageLayoutCell}
        onPageLayoutGetCellEditValue={getPageLayoutCellEditValue}
        pageLayoutHeaderFooter={pageLayoutHeaderFooter}
        onPageLayoutCommitHeaderFooter={commitPageLayoutHeaderFooter}
        onSheetGroupChange={(ids) => {
          groupedSheetIdsRef.current = ids
        }}
        onGetProtectedRanges={protectedRangesSnapshot}
        onApplyProtectedRanges={applyProtectedRanges}
        onGetDefinedNames={definedNameRows}
        onDefinedNameAction={handleDefinedNameAction}
        onGetPivotFields={(sourceRange) => pivotFieldOptionsImpl(pivotContext(), sourceRange)}
        onGetSourceRange={() => getSourceRangeImpl(pivotContext())}
        onCreatePivot={(request) => handleCreatePivotImpl(pivotContext(), request)}
        onGetPivotEditSeed={() => pivotEditInitialImpl(pivotContext())}
        onEditPivot={(config) => {
          const ctx = pivotContext()
          const err = handleEditPivotApplyImpl(ctx, config)
          const sheetId = univerRef.current?.univerAPI
            .getActiveWorkbook()
            ?.getActiveSheet()
            ?.getSheetId()
          if (err === null && sheetId) syncPivotRegistryForSheetImpl(ctx, sheetId)
          return err
        }}
        onGetPivotFieldMembers={(fieldIndex) => pivotFieldMembersImpl(pivotContext(), fieldIndex)}
        pivotSelectionKey={pivotSelectionKey}
        onRefreshPivot={() => {
          const ctx = pivotContext()
          const err = handleRefreshPivotImpl(ctx)
          const sheetId = univerRef.current?.univerAPI
            .getActiveWorkbook()
            ?.getActiveSheet()
            ?.getSheetId()
          if (err === null && sheetId) syncPivotRegistryForSheetImpl(ctx, sheetId)
          return err
        }}
        onIsSelectionInPivot={() => isSelectionInPivotImpl(pivotContext())}
        onGetActiveCell={() => activeCellLabelImpl(dataToolsContext())}
        onGetAnchorValue={anchorCellValue}
        activeCellA1={activeCellA1}
        onGoToReference={(ref) => goToReferenceImpl(dataToolsContext(), ref)}
        onGoToSpecial={handleGoToSpecial}
        onListDefinedNames={() => listDefinedNamesImpl(dataToolsContext())}
        onReadWorkbookQueries={() =>
          workbookFile
            ? window.desktopApi.readWorkbookQueries({ sessionId: workbookFile.sessionId })
            : Promise.resolve([])
        }
        onReadPasteSpecialSource={readPasteSpecialSourceFromRuntime}
        onPasteSpecial={handlePasteSpecial}
        functionArguments={functionArgumentsHost}
        onListFunctions={() => {
          const runtime = univerRef.current
          return runtime ? readLiveFunctionInfos(runtime) : []
        }}
        onCreateSubtotal={(config) => handleCreateSubtotalImpl(dataToolsContext(), config)}
        onCreateConsolidate={(config) => handleCreateConsolidateImpl(dataToolsContext(), config)}
        onGetConsolidateDefault={() => consolidateDefaultReferenceImpl(dataToolsContext())}
        onApplyHeaderFooter={(result) => handleApplyHeaderFooterImpl(pageLayoutContext(), result)}
        rightPanes={rightPanes}
      />
      {openingPresence.present && (
        <div
          className="workbook-opening-screen ui-motion-backdrop"
          data-state={openingPresence.dataState}
          aria-hidden={openingPresence.closing || undefined}
          role="status"
          aria-live="polite"
        >
          <ImportProgressCard
            progress={importProgress}
            label={t('appOpeningWorkbook')}
            cancelLabel={t('appDialogCancel')}
            onCancel={() => {
              // the open ends with nothing opened, but it is the user's own
              // doing: it is not a failed open and not a cancelled selection
              importCancelledRef.current = true
              void window.desktopApi?.cancelImport?.()
            }}
          />
        </div>
      )}
      {encryptedPasswordPrompt && (
        <EncryptedWorkbookPasswordDialog
          error={encryptedPasswordPrompt.error}
          onSubmit={(password) => answerEncryptedWorkbookPassword(password)}
          onClose={() => answerEncryptedWorkbookPassword(null)}
        />
      )}
      {changeWorkbookPasswordOpen && (
        <ChangeWorkbookPasswordDialog
          onSubmit={updateWorkbookPassword}
          onClose={() => setChangeWorkbookPasswordOpen(false)}
        />
      )}
      <ThreadHoverCard hover={threadHover} />
      <NotePictureHoverCard
        card={notePopupCard}
        sessionId={workbookFile?.sessionId}
        onRemove={(sheetId, row, column) => {
          handleRemoveNotePicture(ribbonContext(), sheetId, row, column)
          setNotePopupCard(null)
        }}
      />
      {findReplaceService && (
        <FindReplacePanel
          service={findReplaceService}
          getWorkbook={() =>
            univerRef.current?.univer
              .__getInjector()
              .get(IUniverInstanceService)
              .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET) ?? null
          }
          onJumpTo={(sheetId, bounds) =>
            void selectWorkbookRange(readContext(), sheetId, bounds, setMessage)
          }
          onSelectAllMatches={(sheetId, ranges) => selectMultipleRanges(sheetId, ranges)}
          onApplyFormatReplace={handleApplyFormatReplace}
          onClose={() =>
            univerRef.current?.univer.__getInjector().get(FindReplaceController).closePanel()
          }
          registerContainer={(element) => {
            const disposable = univerRef.current?.univer
              .__getInjector()
              .get(ILayoutService)
              .registerContainerElement(element)
            return () => disposable?.dispose()
          }}
        />
      )}
      {spellPresence.present && (
        <SpellingDialog
          dataState={spellPresence.dataState}
          onClose={() => setSpellDialogOpen(false)}
          getWorkbook={() => univerRef.current?.univerAPI.getActiveWorkbook() ?? null}
          isWithheld={(sheetId, row, column) =>
            (redactionIndexRef.current ?? NO_REDACTIONS).labelAt(sheetId, row, column) !== null
          }
          onJumpTo={(sheetId, row, column) => {
            void selectWorkbookRange(
              readContext(),
              sheetId,
              { startRow: row, endRow: row, startColumn: column, endColumn: column },
              setMessage,
            )
          }}
          lazyNote={
            lazyWorkbookRef.current && !lazyWorkbookRef.current.flags.preloadComplete
              ? t('appLoadedRegionOnly')
              : ''
          }
          sessionIgnoredRef={spellSessionIgnoredRef}
          setMessage={setMessage}
        />
      )}
      {cellsDialog !== null && univerRef.current && (
        <InsertDeleteCellsDialog
          mode={cellsDialog}
          onApply={(choice) => {
            const runtime = univerRef.current
            if (!runtime) return
            if (cellsDialog === 'insert-cut' || cellsDialog === 'insert-copied') {
              void applyInsertClipboardCells(
                runtime,
                choice === 'shift-horizontal' ? 'shift-horizontal' : 'shift-vertical',
              )
            } else {
              runCellsChoice(runtime, cellsDialog, choice)
            }
          }}
          onClose={() => setCellsDialog(null)}
        />
      )}
      {advancedFilterColumns !== null && (
        <AdvancedFilterDialog
          columns={advancedFilterColumns}
          onApply={(criteria) => handleApplyAdvancedFilterImpl(dataToolsContext(), criteria)}
          onClose={() => setAdvancedFilterColumns(null)}
        />
      )}
      {symbolDialogOpen && (
        <SymbolDialog
          onInsert={(char) => handleInsertSymbolImpl(dataToolsContext(), char)}
          onClose={() => setSymbolDialogOpen(false)}
        />
      )}
      {screenshotDialogOpen && (
        <ScreenshotDialog
          onInsert={(dataUrl, width, height) =>
            handleInsertScreenshot(visualContext(), dataUrl, width, height)
          }
          onClose={() => setScreenshotDialogOpen(false)}
        />
      )}
      {iconsDialogOpen && (
        <IconsDialog
          onInsert={(dataUrl, size, name) =>
            handleInsertIconImpl(visualContext(), dataUrl, size, name)
          }
          onClose={() => setIconsDialogOpen(false)}
        />
      )}
      {equationDialogOpen && (
        <EquationDialog
          onInsert={(dataUrl, width, height) =>
            handleInsertEquationImpl(visualContext(), dataUrl, width, height)
          }
          onClose={() => setEquationDialogOpen(false)}
        />
      )}
      {recommendedCharts !== null && (
        <RecommendedChartsDialog
          recommendations={recommendedCharts}
          onPick={(kind) => void handleInsertChartImpl(visualContext(), kind)}
          onClose={() => setRecommendedCharts(null)}
        />
      )}
      {slicerPicker !== null && (
        <SlicerFieldPicker
          fields={slicerPicker.fields}
          onPick={(field) => handleCreateSlicerImpl(pivotContext(), field)}
          onClose={() => setSlicerPicker(null)}
        />
      )}
      {crossSheetTraceRefs && crossSheetTraceRefs.length > 0 && (
        <CrossSheetTracePicker
          refs={crossSheetTraceRefs}
          onGoTo={(ref) => {
            const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
            if (!workbook) return
            const targetSheet = workbook
              .getSheets()
              .find((sheet) => sheet.getSheetName().toLowerCase() === ref.sheetName.toLowerCase())
            if (!targetSheet) return
            targetSheet.activate()
            const rows = Math.max(1, ref.area.endRow - ref.area.startRow + 1)
            const cols = Math.max(1, ref.area.endColumn - ref.area.startColumn + 1)
            targetSheet.getRange(ref.area.startRow, ref.area.startColumn, rows, cols).activate()
            targetSheet.scrollToCell(ref.area.startRow, ref.area.startColumn)
          }}
          onClose={() => setCrossSheetTraceRefs(null)}
        />
      )}
      {timelinePicker !== null && (
        <TimelineFieldPicker
          fields={timelinePicker.fields}
          onPick={(field) => handleCreateTimelineImpl(pivotContext(), field)}
          onClose={() => setTimelinePicker(null)}
        />
      )}
    </>
  )

  /** the active sheet laid out as printed pages, for View ▸ Page Layout */
  async function buildPageLayout(): Promise<PageLayoutResult> {
    const host = await openPrintPreviewHost(pageLayoutContext())
    if (!host) return { ok: false, message: t('appPageLayoutUnavailable') }
    try {
      const job = await host.buildJob('active', {})
      const document = job.documents[0]
      if (!document) return { ok: false, message: t('appPrintNothing') }
      return {
        ok: true,
        build: {
          html: assemblePrintHtml(job.documents).html,
          pages: document.pages.map((record) => record.page),
          paper: document.paper,
          margins: document.margins,
        },
      }
    } catch (error) {
      if (!(error instanceof PrintError)) console.error('Page Layout failed', error)
      return {
        ok: false,
        message: error instanceof PrintError ? error.message : t('appPageLayoutUnavailable'),
      }
    }
  }

  /** the grid canvas Page Layout covers (the formula bar and sheet tabs stay usable) */
  function gridCanvas(): HTMLElement | null {
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !workbook) return null
    try {
      return (
        runtime.univer
          .__getInjector()
          .get(PageLayoutRenderManager)
          .getRenderById(workbook.getId())
          ?.engine.getCanvasElement() ?? null
      )
    } catch {
      return null
    }
  }

  /** a Page Layout click: select the cell; a double-click edits it back in Normal view */
  function selectPageLayoutCell(row: number, column: number, open: boolean): void {
    const sheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    if (!sheet) return
    try {
      sheet.getRange(row, column, 1, 1).activate()
      setPageLayoutActiveCell({ row, column })
      if (open) setPageLayoutView(false)
    } catch (error) {
      console.error('Page Layout cell selection failed', error)
    }
  }

  function getPageLayoutCellEditValue(row: number, column: number): string {
    const sheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    if (!sheet) return ''
    try {
      const cell = sheet.getRange(row, column, 1, 1)
      const formula = cell.getFormula()
      if (formula && formula.startsWith('=')) return formula
      const value = cell.getValue()
      return value === null || value === undefined ? '' : String(value)
    } catch {
      return ''
    }
  }

  function commitPageLayoutCell(row: number, column: number, value: string): void {
    const sheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    if (!sheet) return
    try {
      const cell = sheet.getRange(row, column, 1, 1)
      if (value === '') {
        cell.clearContent()
      } else if (value.startsWith('=')) {
        cell.setValue({ f: value })
      } else {
        const trimmed = value.trim()
        const numeric = trimmed !== '' ? Number(trimmed) : Number.NaN
        if (Number.isFinite(numeric)) cell.setValue(numeric)
        else if (trimmed.toUpperCase() === 'TRUE') cell.setValue(true)
        else if (trimmed.toUpperCase() === 'FALSE') cell.setValue(false)
        else cell.setValue(value)
      }
    } catch (error) {
      console.error('Page Layout cell commit failed', error)
    }
  }

  function commitPageLayoutHeaderFooter(
    zone: HeaderFooterZone,
    section: HeaderFooterSection,
    text: string,
  ): void {
    const normalizeHalf = (
      base: { left?: string; center?: string; right?: string } | null | undefined,
      patch?: { section: HeaderFooterSection; text: string },
    ) => {
      const next = {
        left: base?.left ?? '',
        center: base?.center ?? '',
        right: base?.right ?? '',
      }
      if (patch) next[patch.section] = patch.text
      return next.left || next.center || next.right ? next : null
    }
    const nextHeader = normalizeHalf(
      activePageLayout.header,
      zone === 'header' ? { section, text } : undefined,
    )
    const nextFooter = normalizeHalf(
      activePageLayout.footer,
      zone === 'footer' ? { section, text } : undefined,
    )
    handleApplyHeaderFooterImpl(pageLayoutContext(), {
      header: nextHeader,
      footer: nextFooter,
    })
  }

  function definedNameRows(): {
    names: DefinedNameRow[]
    sheets: { id: string; name: string }[]
    activeSheetId: string | null
  } {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const activeSheetId = workbook?.getActiveSheet()?.getSheetId() ?? null
    const sheets =
      workbook?.getSheets().map((sheet) => ({
        id: sheet.getSheetId(),
        name: sheet.getSheetName(),
      })) ?? []
    const sheetNames = new Map(sheets.map((sheet) => [sheet.id, sheet.name]))
    const names = univerDefinedNames(univerRef.current).map((defined) => {
      const localSheetId = defined.getLocalSheetId()
      const scoped = localSheetId !== undefined && localSheetId !== 'AllDefaultWorkbook'
      return {
        name: defined.getName(),
        ref: defined.getFormulaOrRefString(),
        scopeSheetId: scoped ? localSheetId : null,
        scopeLabel: scoped ? (sheetNames.get(localSheetId) ?? localSheetId) : t('appScopeWorkbook'),
      }
    })
    return { names, sheets, activeSheetId }
  }

  function handleDefinedNameAction(action: DefinedNameAction): string | null {
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!workbook || !lazyWorkbookRef.current) {
      return t('appNamesNeedFile')
    }
    try {
      if (action.kind === 'add') {
        const wb = workbook as unknown as {
          newDefinedNameBuilder(): {
            load(param: Record<string, unknown>): { build(): unknown }
          }
          insertDefinedNameBuilder(param: unknown): void
        }
        wb.insertDefinedNameBuilder(
          wb
            .newDefinedNameBuilder()
            .load({
              name: action.name,
              formulaOrRefString: action.ref.replace(/^=/, ''),
              localSheetId: action.sheetId ?? 'AllDefaultWorkbook',
            })
            .build(),
        )
      } else {
        const target = univerDefinedNames(runtime).find((defined) => {
          const localSheetId = defined.getLocalSheetId()
          const scoped = localSheetId !== undefined && localSheetId !== 'AllDefaultWorkbook'
          const scopeSheetId = scoped ? localSheetId : null
          const originalName = action.kind === 'update' ? action.originalName : action.name
          return defined.getName() === originalName && scopeSheetId === action.scopeSheetId
        })
        if (!target) return t('appNameGone')
        if (action.kind === 'remove') {
          target.delete()
        } else {
          if (action.name !== action.originalName) target.setName(action.name)
          target.setRef(action.ref.replace(/^=/, ''))
        }
      }
    } catch (error: unknown) {
      return error instanceof Error ? error.message : t('appNameApplyFailed')
    }
    setMessage(t('appNamesUpdated'))
    return null
  }

  /// Effective protection of the active sheet: journal override, else file
  /// state; null while unknown (still indexing) or in the demo workbook.
  function sheetProtectionEcho(): { protected: boolean; hasPassword: boolean } | null {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return null
    const info = effectiveSheetProtection(state, sheetId)
    return info ? { protected: info.protected, hasPassword: info.hasPassword } : null
  }

  async function protectActiveSheet(request: {
    password: string | null
    allow: SheetProtectionAllow
  }): Promise<string | null> {
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!sheetId) return t('appProtectionNeedsFile')
    const outcome = await runUiOps(
      [
        {
          op: 'protect_sheet',
          sheetId,
          protected: true,
          allow: request.allow,
          ...(request.password ? { password: request.password } : {}),
        },
      ],
      t('appProtectionWillWrite'),
    )
    return outcome.ok ? null : (outcome.reason ?? t('appApplyTxFailed'))
  }

  async function unprotectActiveSheet(password: string): Promise<string | null> {
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!sheetId) return t('appProtectionNeedsFile')
    const outcome = await runUiOps(
      [{ op: 'protect_sheet', sheetId, protected: false, password }],
      t('appProtectionWillRemove'),
    )
    return outcome.ok ? null : (outcome.reason ?? t('appApplyTxFailed'))
  }

  function workbookProtectionEcho(): boolean | null {
    const state = lazyWorkbookRef.current
    if (!state) return null
    return workbookStructureLocked(state)
  }

  /// The active sheet's allow-edit ranges, or an error the dialog surfaces.
  function protectedRangesSnapshot(): {
    ranges: readonly {
      name: string
      sqref: string
      hasPassword: boolean
      /** the hash, when this session computed it; a file's own hashes stay in the file */
      password?: SheetPasswordHash
    }[]
    error: string | null
  } {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return { ranges: [], error: t('appProtectionNeedsFile') }
    const file = state.sheetProtectedRanges.get(sheetId)
    if (!file && !state.editJournal.sheets.added.has(sheetId)) {
      return { ranges: [], error: t('appProtectionNeedsIndexed') }
    }
    return { ranges: file ?? [], error: null }
  }

  async function applyProtectedRanges(
    ranges: readonly { name: string; sqref: string; password?: string }[],
  ): Promise<string | null> {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return t('appProtectionNeedsFile')
    const snapshot = protectedRangesSnapshot()
    if (snapshot.error !== null) return snapshot.error
    // A rewrite cannot preserve password hashes it does not know; fail closed.
    // A hash this session computed travels in the request and survives.
    if (snapshot.ranges.some((range) => range.hasPassword && range.password === undefined)) {
      return t('appRangesPasswordBlocked')
    }
    const kept = new Map(snapshot.ranges.map((range) => [range.name, range]))
    const hashed = await Promise.all(
      ranges.map(async (range) => {
        if (range.password) {
          return {
            name: range.name,
            sqref: range.sqref,
            hasPassword: true,
            password: await hashSheetPassword(range.password),
          }
        }
        const prior = kept.get(range.name)
        if (prior?.password !== undefined) {
          return {
            name: range.name,
            sqref: range.sqref,
            hasPassword: true,
            password: prior.password,
          }
        }
        return { name: range.name, sqref: range.sqref, hasPassword: false }
      }),
    )
    state.sheetProtectedRanges.set(sheetId, hashed)
    recordProtectedRangesChange(state.editJournal, sheetId)
    setPendingEdits(journalSize(state.editJournal))
    setMessage(t('appRangesRecorded', { count: ranges.length }))
    return null
  }
}
