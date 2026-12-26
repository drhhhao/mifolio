import type { IFunctionInfo } from '@univerjs/engine-formula'
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { platformShortcuts } from '@mifolio/i18n'
import {
  ColorPicker,
  CommandSearchBox,
  KeyTipBadge,
  MiniToolbar,
  QatBar,
  SHAPE_GALLERY_GROUPS,
  ShapePreview,
  RibbonEdgeScroll,
  measureElementInContainer,
  useDismissablePopover,
  useKeyTips,
  usePaneCycle,
  usePresence,
  useQatPrefs,
  useRibbonCollapse,
  useSpringActiveGlide,
  useSpringHoverTrack,
  type CommandSearchItem,
  type KeyTipItem,
  type MiniToolbarAction,
  type MiniToolbarAnchorRect,
  type PaneCycleZone,
  type QatCommand,
  type UseKeyTipsResult,
} from '@mifolio/ui'

import {
  BorderAllIcon,
  BorderBottomIcon,
  BorderLeftIcon,
  BorderNoneIcon,
  BorderOuterIcon,
  BorderRightIcon,
  BorderThickOuterIcon,
  BorderTopIcon,
  CaretIcon,
  RIBBON_GLYPH_ICONS,
  SaveAsIcon,
  SaveIcon,
} from './ribbon-icons'
import { sheetContextMenuAction } from './sheet-context-menu'

import { ColorDropdown } from './ColorDropdown'
import {
  CustomSortDialog,
  type CustomSortAxisOption,
  type CustomSortSpec,
} from './CustomSortDialog'
import { FormatCellsDialog } from './FormatCellsDialog'
import type { SheetPasswordHash } from '@mifolio/xlsx-gateway/gateway/xlsx-protection-hash'

import { AllowEditRangesDialog } from './AllowEditRangesDialog'
import { ProtectSheetDialog } from './ProtectSheetDialog'
import type { SheetProtectionAllow } from '@mifolio/xlsx-gateway/gateway/xlsx-protection'
import { GoToDialog, type GoToSpecialCriteria } from './GoToDialog'
import { QueriesDialog } from './QueriesDialog'
import { SheetTabContextMenu } from './SheetTabContextMenu'
import type { SheetTabActions } from './sheet-tab-actions'
import { PasteSpecialDialog } from './PasteSpecialDialog'
import { SheetsRightDrawer, useLastValue } from './SheetsMotion'
import { SpringTabTrack } from './SpringTabTrack'
import {
  PASTE_SPECIAL_OPEN_SHELL_COMMAND,
  type PasteSpecialOptions,
  type PasteSpecialSource,
} from './paste-special'
import { COLOR_SCHEMES, FONT_SCHEMES, THEME_PRESETS } from './themes'
import { useI18n, type StringKey } from './i18n/locale'
import { NameManagerDialog, type DefinedNameAction, type DefinedNameRow } from './NameManagerDialog'
import {
  NUMBER_FORMAT_LABEL,
  categoryOptionForPattern,
  numberFormatCategories,
} from './number-format'
import { setContextMenuCommandSink, registerPasteSpecialOpener } from './cell-context-menu'
import {
  alignmentEcho,
  numberFormatLabel,
  underlineEcho,
  type SelectionFormat,
} from './selection-format'
import { fontFamilyGroups, useSystemFontFamilies } from './system-fonts'
import {
  isFormulaBarKeyTarget,
  isGridKeyTarget,
  shouldInterceptClearSelection,
  shouldInterceptRedoRepeat,
} from './clear-selection-keyboard'
import { COMMA_STYLE, PERCENT_STYLE, ribbonAccountingStyle } from './excel-format-shortcuts'
import { isModalOpen, resolveGlobalShortcut } from './global-shortcuts'
import { regionalCurrency } from './regional-format'
import { stepFontSize } from './font-size-ladder'
import { installRibbonFit } from './ribbon-fit'
import { scrollRibbonOnWheel } from './ribbon-wheel'

import type { ChartSeriesVisualState } from '@mifolio/xlsx-gateway/domain/chart-visual'
import type {
  WorkbookConnection as QueryConnection,
  WorkbookQueriesResult,
  WorkbookTemplateInfo,
} from '../shared/desktop-api'
import { DEFAULT_ITERATIVE_CALC, type CalcMode, type IterativeCalcSettings } from './calc-options'
import { IterativeCalcDialog } from './IterativeCalcDialog'
import { EvaluateFormulaDialog } from './EvaluateFormulaDialog'
import type { EvaluateFormulaResolver } from './evaluate-formula'
import {
  PivotDialog,
  type PivotCreateRequest,
  type PivotField,
  type OoXmlPivotConfig,
} from './PivotDialog'
import { PivotFieldPane } from './PivotFieldPane'
import type { PivotEditSeed } from './pivot-actions'
import {
  modelToConfig,
  validatePivotModel,
  type PivotLayoutModel,
  type PivotModelError,
} from './pivot-field-model'
import type { GoalSeekResult } from './goal-seek'
import { GoalSeekDialog } from './GoalSeekDialog'
import type { DataTableInput, DataTableOutcome } from './data-table'
import { DataTableDialog } from './DataTableDialog'
import type { FillSeriesOptions, FillSeriesType } from './fill-series'
import type { FillSeriesContext } from './fill-series-apply'
import { FillSeriesDialog } from './FillSeriesDialog'
import {
  registerFxButtonOpener,
  type FunctionArgumentsHost,
  type FunctionTarget,
} from './function-arguments-runtime'
import { InsertFunctionFlow } from './InsertFunctionFlow'
import { SubtotalDialog, type SubtotalConfig } from './SubtotalDialog'
import { ConsolidateDialog } from './ConsolidateDialog'
import type { ConsolidateConfig } from './consolidate'
import { HeaderFooterDialog, type HeaderFooterResult } from './HeaderFooterDialog'
import {
  PageLayoutView,
  type HeaderFooterSection,
  type HeaderFooterZone,
  type PageLayoutHeaderFooter,
  type PageLayoutResult,
} from './PageLayoutView'
import type { PrintPreviewHost } from './page-layout-actions'
import { PrintDialog } from './PrintDialog'
import type { HeaderFooterParts } from './edit-journal'
import { useModalDialog } from './modal-dialog'
import type { SelectedTableRibbon } from './table-design-actions'
import type { TableOptionKey } from './table-design'
import { builtinTablePalette, tableStyleNames, type TableStyleFamily } from './table-styles'
import { STATUS_BAR_FUNCS, type StatusBarFunc } from './status-bar-stats'
import type { CellMode } from './cell-mode'
import type { SelectionExtensionMode } from './selection-modes'
import { SHEET_ZOOM_MAX, SHEET_ZOOM_MIN, clampZoomPercent } from './zoom-range'
import { ZoomDialog } from './ZoomDialog'

// On macOS, file commands live in the native application menu; on Windows and
// Linux, a File dropdown tab sits at the start of the ribbon tab strip (matching
// Docs and Slides).
const ribbonTabs = ['Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View'] as const

/// 'Chart Design' is contextual: it exists only while a chart is selected,
/// and appears without stealing the active tab.
type RibbonTab =
  (typeof ribbonTabs)[number] | 'Chart Design' | 'Table Design' | 'Shape Format' | 'Picture Format'
const CONTEXTUAL_TABS: readonly RibbonTab[] = [
  'Chart Design',
  'Table Design',
  'Shape Format',
  'Picture Format',
]

// Internal values keep English ids (=== matching, state values unchanged);
// translated only for display
const TAB_LABEL: Record<RibbonTab, StringKey> = {
  Home: 'appTabHome',
  Insert: 'appTabInsert',
  'Page Layout': 'appTabPageLayout',
  Formulas: 'appTabFormulas',
  Data: 'appTabData',
  Review: 'appTabReview',
  View: 'appTabView',
  'Chart Design': 'appTabChartDesign',
  'Shape Format': 'appTabShapeFormat',
  'Table Design': 'appTabTableDesign',
  'Picture Format': 'appTabPictureFormat',
}

/// Paint of the selected editable shape; `'none'` is an explicit no fill/line.
export interface SelectedShapeRibbon {
  readonly fillColor: string | undefined
  readonly lineColor: string | undefined
}

export interface SelectedChartRibbon {
  readonly title: string
  /// Non-null when the chart's type can be rewritten (single-plot
  /// column/bar/line/area/pie/doughnut); scatter/combo/3D keep their type.
  readonly convertible: string | null
  readonly currentType: string | null
  readonly canEdit: boolean
  readonly isPie: boolean
  readonly hasAxes: boolean
  /// Whether the save pipeline can write plot-level data labels for this
  /// chart family (scatter/radar cannot).
  readonly canLabel: boolean
  readonly seriesCount: number
  readonly categoryCount: number
  /// Current series (pending edits applied) for Switch Row/Column.
  readonly series: readonly ChartSeriesVisualState[]
  readonly legend?: string | undefined
  readonly axisTitles?:
    | {
        category?: string | null | undefined
        value?: string | null | undefined
      }
    | undefined
  readonly dataLabels?: string | undefined
  readonly grouping?: string | undefined
}

type ChartTextTarget = 'title' | 'axis-category' | 'axis-value'

const CHART_TEXT_LABELS: Record<ChartTextTarget, { heading: StringKey; command: string }> = {
  title: { heading: 'appChartTitleEl', command: 'chart-title' },
  'axis-category': { heading: 'appCategoryAxisTitle', command: 'chart-axis-cat' },
  'axis-value': { heading: 'appValueAxisTitle', command: 'chart-axis-val' },
}

/// mode=tab: embedded in the shell's tab strip, which owns the traffic
/// lights / caption buttons — the ribbon must not reserve space for them.
const IN_TAB = new URLSearchParams(window.location.search).get('mode') === 'tab'
const IS_MAC = navigator.platform.toLowerCase().includes('mac')

/// Univer's formula bar keeps its expanded state in React component state
/// with no command behind it; the fold arrow is the only way in.
function toggleFormulaBarExpand(): void {
  document
    .querySelector<HTMLElement>('[data-u-comp="formula-bar"] .univer-w-5.univer-cursor-pointer')
    ?.click()
}

/// Glyph icons live in ribbon-icons.tsx, drawn to the shared icon standard
/// (24×24 canvas, 1.5px strokes, round caps/joins); unmapped glyphs render
/// as text (letterforms such as $, ?, θ, ƒx are typography, not icons).
function ToolSymbol({ symbol }: { readonly symbol: string }): React.JSX.Element {
  return (
    <span className="tool-symbol" aria-hidden="true">
      {RIBBON_GLYPH_ICONS[symbol] ?? symbol}
    </span>
  )
}

export interface SheetsKeyTipHandlers {
  readonly isMac: boolean
  readonly canSave: boolean
  readonly canUndo: boolean
  readonly canRedo: boolean
  readonly onOpenFileMenu: () => void
  readonly onSave: () => void
  readonly onUndo: () => void
  readonly onRedo: () => void
  readonly onSelectTab: (tab: RibbonTab) => void
  readonly onCommand: (cmd: string) => void
  readonly onOpenPageSetup: () => void
  readonly onFocusFontFamily: () => void
  readonly onFocusFontSize: () => void
  readonly onOpenFillColor: () => void
  readonly onOpenFontColor: () => void
}

/**
 * Builds Sheets' multi-level Office Alt KeyTips registry (C-H2, C-M6, C-M7, C-M8).
 * Level 0: File + QAT + Tabs (`scope: 'root'`)
 * Level 1: Tab controls (`scope: '<Tab>'`)
 * Level 2: Dropdown submenus (`Home:Borders`, `Home:Format`, `PageLayout:Orientation`, `View:Freeze`)
 */
export function buildSheetsKeyTipItems(h: SheetsKeyTipHandlers): readonly KeyTipItem[] {
  const run = (cmd: string) => () => h.onCommand(cmd)
  const selectTab = (tab: RibbonTab) => () => h.onSelectTab(tab)
  return [
    // Level 0: File, QAT, and main ribbon tabs
    ...(!h.isMac
      ? [
          {
            id: 'tab-file',
            tip: 'F',
            scope: 'root',
            onSelect: h.onOpenFileMenu,
          },
        ]
      : []),
    { id: 'qat-save', tip: '1', scope: 'root', disabled: !h.canSave, onSelect: h.onSave },
    { id: 'qat-undo', tip: '2', scope: 'root', disabled: !h.canUndo, onSelect: h.onUndo },
    { id: 'qat-redo', tip: '3', scope: 'root', disabled: !h.canRedo, onSelect: h.onRedo },
    { id: 'tab-home', tip: 'H', scope: 'root', targetScope: 'Home', onSelect: selectTab('Home') },
    {
      id: 'tab-insert',
      tip: 'N',
      scope: 'root',
      targetScope: 'Insert',
      onSelect: selectTab('Insert'),
    },
    {
      id: 'tab-page-layout',
      tip: 'P',
      scope: 'root',
      targetScope: 'Page Layout',
      onSelect: selectTab('Page Layout'),
    },
    {
      id: 'tab-formulas',
      tip: 'M',
      scope: 'root',
      targetScope: 'Formulas',
      onSelect: selectTab('Formulas'),
    },
    { id: 'tab-data', tip: 'A', scope: 'root', targetScope: 'Data', onSelect: selectTab('Data') },
    {
      id: 'tab-review',
      tip: 'R',
      scope: 'root',
      targetScope: 'Review',
      onSelect: selectTab('Review'),
    },
    { id: 'tab-view', tip: 'W', scope: 'root', targetScope: 'View', onSelect: selectTab('View') },
    // Level 1: Home
    { id: 'h-paste', tip: 'V', scope: 'Home', onSelect: run('paste') },
    { id: 'h-cut', tip: 'X', scope: 'Home', onSelect: run('cut') },
    { id: 'h-copy', tip: 'C', scope: 'Home', onSelect: run('copy') },
    { id: 'h-fp', tip: 'FP', scope: 'Home', onSelect: run('format-painter') },
    { id: 'h-font-family', tip: 'FF', scope: 'Home', onSelect: h.onFocusFontFamily },
    { id: 'h-font-size', tip: 'FS', scope: 'Home', onSelect: h.onFocusFontSize },
    { id: 'h-bold', tip: '1', scope: 'Home', onSelect: run('bold') },
    { id: 'h-italic', tip: '2', scope: 'Home', onSelect: run('italic') },
    { id: 'h-underline', tip: '3', scope: 'Home', onSelect: run('underline') },
    { id: 'h-border', tip: 'B', scope: 'Home', targetScope: 'Home:Borders' },
    { id: 'h-fill-color', tip: 'H', scope: 'Home', onSelect: h.onOpenFillColor },
    { id: 'h-font-color', tip: 'FC', scope: 'Home', onSelect: h.onOpenFontColor },
    { id: 'h-align-left', tip: 'AL', scope: 'Home', onSelect: run('align:left') },
    { id: 'h-align-center', tip: 'AC', scope: 'Home', onSelect: run('align:center') },
    { id: 'h-align-right', tip: 'AR', scope: 'Home', onSelect: run('align:right') },
    { id: 'h-wrap', tip: 'W', scope: 'Home', onSelect: run('wrap') },
    { id: 'h-merge', tip: 'M', scope: 'Home', onSelect: run('merge:center') },
    { id: 'h-percent', tip: 'P', scope: 'Home', onSelect: run(`format:${PERCENT_STYLE}`) },
    { id: 'h-comma', tip: 'K', scope: 'Home', onSelect: run(`format:${COMMA_STYLE}`) },
    { id: 'h-dec-inc', tip: '0', scope: 'Home', onSelect: run('decimal-inc') },
    { id: 'h-dec-dec', tip: '9', scope: 'Home', onSelect: run('decimal-dec') },
    { id: 'h-format', tip: 'O', scope: 'Home', targetScope: 'Home:Format' },
    { id: 'h-format-cells', tip: 'FM', scope: 'Home', onSelect: run('format-cells') },
    { id: 'h-find', tip: 'FD', scope: 'Home', onSelect: run('find') },
    { id: 'h-sort', tip: 'S', scope: 'Home', onSelect: run('sort-custom-open') },
    // Level 2: Home > Borders (Alt H B -> A/N/S/O/P/L/R)
    { id: 'hb-all', tip: 'A', scope: 'Home:Borders', onSelect: run('border:all:#000000') },
    { id: 'hb-none', tip: 'N', scope: 'Home:Borders', onSelect: run('border:none:#000000') },
    { id: 'hb-outer', tip: 'S', scope: 'Home:Borders', onSelect: run('border:outer:#000000') },
    { id: 'hb-bottom', tip: 'O', scope: 'Home:Borders', onSelect: run('border:bottom:#000000') },
    { id: 'hb-top', tip: 'P', scope: 'Home:Borders', onSelect: run('border:top:#000000') },
    { id: 'hb-left', tip: 'L', scope: 'Home:Borders', onSelect: run('border:left:#000000') },
    { id: 'hb-right', tip: 'R', scope: 'Home:Borders', onSelect: run('border:right:#000000') },
    // Level 2: Home > Format (Alt H O -> I/A/H/W/E)
    { id: 'ho-autofit-col', tip: 'I', scope: 'Home:Format', onSelect: run('autofit-col-width') },
    { id: 'ho-autofit-row', tip: 'A', scope: 'Home:Format', onSelect: run('autofit-row-height') },
    { id: 'ho-row-height', tip: 'H', scope: 'Home:Format', onSelect: run('row-height-open') },
    { id: 'ho-col-width', tip: 'W', scope: 'Home:Format', onSelect: run('col-width-open') },
    { id: 'ho-format-cells', tip: 'E', scope: 'Home:Format', onSelect: run('format-cells') },
    // Level 1: Insert
    { id: 'n-pivot', tip: 'V', scope: 'Insert', onSelect: run('pivot-open') },
    // C-M8: Alt N T opens Create Table dialog (range + headers checkbox).
    { id: 'n-table', tip: 'T', scope: 'Insert', onSelect: run('table-create-open') },
    { id: 'n-picture', tip: 'P', scope: 'Insert', onSelect: run('insert-picture') },
    { id: 'n-chart', tip: 'R', scope: 'Insert', onSelect: run('recommended-charts-open') },
    { id: 'n-link', tip: 'I', scope: 'Insert', onSelect: run('link-open') },
    { id: 'n-comment', tip: 'C2', scope: 'Insert', onSelect: run('note-open') },
    { id: 'n-hf', tip: 'HF', scope: 'Insert', onSelect: run('header-footer-open') },
    { id: 'n-symbol', tip: 'U', scope: 'Insert', onSelect: run('insert-symbol') },
    // Level 1: Page Layout
    { id: 'p-orient', tip: 'O', scope: 'Page Layout', targetScope: 'PageLayout:Orientation' },
    {
      id: 'p-margins',
      tip: 'M',
      scope: 'Page Layout',
      onSelect: run('page-layout:margins:normal'),
    },
    { id: 'p-area', tip: 'R', scope: 'Page Layout', onSelect: run('page-layout:print-area:set') },
    {
      id: 'p-breaks',
      tip: 'B',
      scope: 'Page Layout',
      onSelect: run('page-layout:breaks:insert'),
    },
    { id: 'p-gridlines', tip: 'VG', scope: 'Page Layout', onSelect: run('toggle-gridlines') },
    { id: 'p-headings', tip: 'VH', scope: 'Page Layout', onSelect: run('toggle-headings') },
    { id: 'p-setup', tip: 'SP', scope: 'Page Layout', onSelect: h.onOpenPageSetup },
    // Level 2: Page Layout > Orientation (Alt P O -> P/L)
    {
      id: 'po-portrait',
      tip: 'P',
      scope: 'PageLayout:Orientation',
      onSelect: run('page-layout:orientation:portrait'),
    },
    {
      id: 'po-landscape',
      tip: 'L',
      scope: 'PageLayout:Orientation',
      onSelect: run('page-layout:orientation:landscape'),
    },
    // Level 1: Formulas
    { id: 'm-fn', tip: 'F', scope: 'Formulas', onSelect: run('insert-function-open') },
    { id: 'm-sum', tip: 'U', scope: 'Formulas', onSelect: run('autofn:SUM') },
    { id: 'm-names', tip: 'N', scope: 'Formulas', onSelect: run('name-manager-open') },
    { id: 'm-show-formulas', tip: 'H', scope: 'Formulas', onSelect: run('toggle-show-formulas') },
    { id: 'm-err', tip: 'K', scope: 'Formulas', onSelect: run('error-checking') },
    { id: 'm-watch', tip: 'W', scope: 'Formulas', onSelect: run('watch-window') },
    // Excel's Calculate Now KeyTip is Alt M B (C-M7).
    { id: 'm-calc', tip: 'B', scope: 'Formulas', onSelect: run('calculate-now') },
    // Level 1: Data
    { id: 'a-sort-asc', tip: 'SA', scope: 'Data', onSelect: run('sort:asc') },
    { id: 'a-sort-desc', tip: 'SD', scope: 'Data', onSelect: run('sort:desc') },
    { id: 'a-sort-custom', tip: 'SS', scope: 'Data', onSelect: run('sort-custom-open') },
    { id: 'a-filter', tip: 'T', scope: 'Data', onSelect: run('filter-toggle') },
    { id: 'a-filter-clear', tip: 'C', scope: 'Data', onSelect: run('filter-clear') },
    { id: 'a-dedupe', tip: 'M', scope: 'Data', onSelect: run('remove-duplicates-open') },
    { id: 'a-flash', tip: 'FF', scope: 'Data', onSelect: run('flash-fill') },
    { id: 'a-subtotal', tip: 'B', scope: 'Data', onSelect: run('subtotal-open') },
    // Level 1: Review
    { id: 'r-spell', tip: 'S', scope: 'Review', onSelect: run('spell-check') },
    { id: 'r-note', tip: 'C', scope: 'Review', onSelect: run('note-open') },
    { id: 'r-protect', tip: 'PS', scope: 'Review', onSelect: run('sheet-protect') },
    { id: 'r-wb-protect', tip: 'PW', scope: 'Review', onSelect: run('workbook-protect') },
    // Level 1: View
    { id: 'w-normal', tip: 'L', scope: 'View', onSelect: run('view-normal') },
    { id: 'w-page-layout', tip: 'P', scope: 'View', onSelect: run('view-page-layout') },
    { id: 'w-breaks', tip: 'I', scope: 'View', onSelect: run('view-page-break-preview') },
    { id: 'w-gridlines', tip: 'VG', scope: 'View', onSelect: run('toggle-gridlines') },
    { id: 'w-formula-bar', tip: 'VF', scope: 'View', onSelect: run('toggle-formula-bar') },
    { id: 'w-headings', tip: 'VH', scope: 'View', onSelect: run('toggle-headings') },
    { id: 'w-zoom-100', tip: 'J', scope: 'View', onSelect: run('zoom:100') },
    { id: 'w-freeze', tip: 'F', scope: 'View', targetScope: 'View:Freeze' },
    { id: 'w-split', tip: 'S', scope: 'View', onSelect: run('toggle-split') },
    // Level 2: View > Freeze Panes (Alt W F -> F/R/C/U)
    { id: 'wf-freeze', tip: 'F', scope: 'View:Freeze', onSelect: run('freeze-here') },
    { id: 'wf-top-row', tip: 'R', scope: 'View:Freeze', onSelect: run('freeze-top-row') },
    { id: 'wf-first-col', tip: 'C', scope: 'View:Freeze', onSelect: run('freeze-first-col') },
    { id: 'wf-unfreeze', tip: 'U', scope: 'View:Freeze', onSelect: run('unfreeze') },
  ]
}

const TAB_KEYTIP: Partial<Record<RibbonTab, string>> = {
  Home: 'H',
  Insert: 'N',
  'Page Layout': 'P',
  Formulas: 'M',
  Data: 'A',
  Review: 'R',
  View: 'W',
}

type FormatCellsInitialTab = 'Number' | 'Alignment' | 'Font'
const FORMAT_CELLS_TAB_INDEX: Record<FormatCellsInitialTab, number> = {
  Number: 0,
  Alignment: 1,
  Font: 2,
}

const DEFAULT_QAT_PINS = ['save', 'save-as', 'print'] as const

interface ExcelShellProps {
  readonly openingWorkbook: boolean
  readonly selectionFormat: SelectionFormat | null
  readonly defaultFontFamily?: string | null | undefined
  readonly formatPainterActive: boolean
  readonly onUndo: (steps?: number) => void
  readonly onCommand: (command: string) => void
  /// True while Univer's in-cell editor is open (Backspace must delete
  /// characters, not clear the selection).
  readonly onIsCellEditing: () => boolean
  /// True when the current selection spans multiple cells or disjoint ranges
  /// (Backspace on a single cell enters empty edit mode; on multi-cell clears).
  readonly onIsMultiCellSelection?: () => boolean
  readonly onNewWorkbook?: () => void
  /// Left side of the status bar (ready / streaming / AI progress messages).
  readonly statusMessage: string
  /// Excel's status-bar mode: Ready / Enter / Edit
  readonly cellMode?: CellMode
  /// Excel's F8 (Extend Selection) / Shift+F8 (Add to Selection) status-bar mode.
  readonly selectionMode?: SelectionExtensionMode
  readonly emptyCsvNotice: boolean
  readonly onOpenWorkbook: () => void
  readonly onDismissEmptyCsvNotice: () => void
  /// Zoom of the active sheet in percent, echoed by the status-bar slider.
  readonly zoomPercent: number
  /// Aggregates ticked in the status bar's right-click menu (Excel parity).
  readonly statusBarFuncs: readonly StatusBarFunc[]
  readonly onToggleStatusBarFunc: (func: StatusBarFunc) => void
  /// True when the edit journal has unsaved changes (enables the QAT Save).
  readonly canSave: boolean
  readonly onSave: () => void
  /// Save As remains available for a clean workbook, but requires a real
  /// file-backed session (the in-memory demo workbook has nowhere to copy).
  readonly canSaveAs: boolean
  readonly onSaveAs: () => void
  readonly onExportPdf?: () => void
  readonly onExportCsv?: () => void
  readonly onPrint?: () => void
  /// QAT redo (workbook history, same path as the app menu's ⇧⌘Z).
  readonly onRedo: (steps?: number) => void
  /// Undo/redo stack occupancy: the QAT buttons grey out when there is nothing to apply.
  readonly canUndo: boolean
  readonly canRedo: boolean
  /// Recent undo/redo action labels for the QAT history dropdown (index 0 = most recent).
  readonly undoStack?: readonly string[]
  readonly redoStack?: readonly string[]
  /// AutoSave toggle in the tab row (docs/slides parity).
  readonly autoSave: boolean
  readonly onAutoSaveChange: (on: boolean) => void
  /// Non-null while a floating chart is selected in the grid.
  readonly selectedChart: SelectedChartRibbon | null
  /// Non-null while an editable shape is selected (Shape Format tab).
  readonly selectedShape: SelectedShapeRibbon | null
  /// Kind of the selected floating picture/shape (Shape/Picture Format tab).
  readonly selectedVisualKind: 'image' | 'shape' | null
  /// Non-null while the selection sits inside a table (Table Design tab).
  readonly selectedTable: SelectedTableRibbon | null
  /// Active sheet's outlinePr echo for the Data > Group settings toggles.
  readonly outlineSummary: { below: boolean; right: boolean }
  /// Bumps after each successful Create Table; the Table Design tab activates.
  readonly tableCreatedSeq: number
  /// Default range for the Ctrl+T dialog (selection widened to its data block).
  readonly onGetCreateTableRange: () => string
  /// Column/row choices and detected colors of the active selection, read when Custom Sort opens.
  readonly onGetCustomSortContext: () => {
    readonly columns: readonly CustomSortAxisOption[]
    readonly rows: readonly CustomSortAxisOption[]
  }
  /// Applies a multi-level Custom Sort spec onto the active range.
  readonly onApplyCustomSort: (spec: CustomSortSpec) => void
  /// Effective protection of the active sheet (null = unknown / demo).
  readonly onGetSheetProtection: () => { protected: boolean; hasPassword: boolean } | null
  /// Protect Sheet dialog result; resolve to an error message or null.
  readonly onProtectSheet: (request: {
    password: string | null
    allow: SheetProtectionAllow
  }) => Promise<string | null>
  readonly onUnprotectSheet: (password: string) => Promise<string | null>
  readonly sheetTabActions: SheetTabActions | null
  /// Effective workbook structure lock (null = no file open).
  readonly onGetWorkbookProtection: () => boolean | null
  /// True when the current OOXML file is encrypted with a workbook-open password.
  readonly passwordProtected: boolean
  /// Spelling preference echo (Review ▸ Proofing toggle; gates F7 / Spelling).
  readonly spellcheckOn: boolean
  readonly formulaBarVisible: boolean
  /// Cross-highlight ("reading mode") of the active row/column, echoed by the View checkbox.
  readonly crossHighlightVisible: boolean
  /// View ▸ Split on for the active sheet, echoed by its button.
  readonly splitActive: boolean
  /// View ▸ Page Layout on, and its Ruler toggle.
  readonly pageLayoutView: boolean
  readonly showRuler: boolean
  /// The active sheet laid out as pages while Page Layout is on (null: laying out).
  readonly pageLayoutResult: PageLayoutResult | null
  readonly pageLayoutActiveCell: { row: number; column: number } | null
  readonly onGetGridCanvas: () => HTMLElement | null
  readonly onPageLayoutSelectCell: (row: number, column: number) => void
  readonly onPageLayoutOpenCell: (row: number, column: number) => void
  readonly onPageLayoutCommitCell?: (row: number, column: number, value: string) => void
  readonly onPageLayoutGetCellEditValue?: (row: number, column: number) => string
  readonly pageLayoutHeaderFooter?: PageLayoutHeaderFooter | undefined
  readonly onPageLayoutCommitHeaderFooter?: (
    zone: HeaderFooterZone,
    section: HeaderFooterSection,
    text: string,
  ) => void
  readonly onSheetGroupChange?: (groupedSheetIds: readonly string[]) => void
  /// Allow-edit ranges of the active sheet, read when the dialog opens.
  readonly onGetProtectedRanges: () => {
    ranges: readonly {
      name: string
      sqref: string
      hasPassword: boolean
      password?: SheetPasswordHash
    }[]
    error: string | null
  }
  readonly onApplyProtectedRanges: (
    ranges: readonly { name: string; sqref: string; password?: string }[],
  ) => Promise<string | null> | string | null
  /// Name Manager data + actions (actions return an error message or null).
  readonly onGetDefinedNames: () => {
    names: DefinedNameRow[]
    sheets: { id: string; name: string }[]
    activeSheetId: string | null
  }
  readonly onDefinedNameAction: (action: DefinedNameAction) => string | null
  /// Subtotals use the selection; pivots pass their resolved source range.
  readonly onGetPivotFields: (sourceRange?: string) => PivotField[]
  readonly onGetSourceRange: () => string
  readonly onCreatePivot: (request: PivotCreateRequest) => string | null
  /// PivotTable Fields pane: seed of the pivot under the cursor (null = App
  /// already showed why), the apply callback, and the member list of one
  /// source field for the report-filter item picker.
  readonly onGetPivotEditSeed: () => PivotEditSeed | null
  readonly onEditPivot: (config: OoXmlPivotConfig) => string | null
  readonly onGetPivotFieldMembers: (fieldIndex: number) => string[]
  /// Identity of the pivot under the selection; the pane follows it like Excel.
  readonly pivotSelectionKey: string | null
  readonly onRefreshPivot: () => string | null
  readonly onIsSelectionInPivot: () => boolean
  readonly onGetActiveCell: () => string
  /// Value of the selection's top-left cell, read when Format Cells opens
  /// (number-format preview).
  readonly onGetAnchorValue: () => number | string | null
  /// A1 label of the active cell, echoed live by the Name Box.
  readonly activeCellA1: string
  /// Name Box / Go To jump; returns an error message, or null on success.
  readonly onGoToReference: (ref: string) => string | null
  /// Go To Special selection; returns an error message, or null on success.
  readonly onGoToSpecial: (criteria: GoToSpecialCriteria) => string | null
  readonly onListDefinedNames: () => readonly { name: string; ref: string }[]
  /// Data › Queries & Connections: the open workbook's connections (read-only).
  readonly onReadWorkbookQueries: () => Promise<WorkbookQueriesResult>
  readonly onReadPasteSpecialSource: () => Promise<PasteSpecialSource>
  /// Resolves to an error message, or null on success.
  readonly onPasteSpecial: (
    source: PasteSpecialSource,
    options: PasteSpecialOptions,
  ) => Promise<string | null>
  /// Function descriptions from the running formula engine (Insert Function).
  readonly onListFunctions: () => readonly IFunctionInfo[]
  readonly functionArguments: FunctionArgumentsHost
  readonly onCreateSubtotal: (config: SubtotalConfig) => string | null
  readonly onCreateConsolidate: (config: ConsolidateConfig) => string | null
  /// Prefill for the Consolidate reference input (current multi-cell selection).
  readonly onGetConsolidateDefault: () => string
  /// Header & Footer dialog OK; returns an error message, or null on success.
  readonly onApplyHeaderFooter: (result: HeaderFooterResult) => string | null
  /// Print with Preview, open while non-null.
  readonly printHost: PrintPreviewHost | null
  readonly onClosePrint: () => void
  /// Session page-layout settings of the active sheet, echoed by the Page
  /// Layout tab's controls (untouched fields show the app default).
  readonly pageLayout: PageLayoutEcho
  /// Manual-recalc mode echo for the Calculation Options menu.
  readonly calcManual: boolean
  /// Active calculation mode (`auto`, `autoNoTable`, `manual`).
  readonly calcMode?: CalcMode
  /// Active workbook iterative calculation settings.
  readonly iterativeCalc?: IterativeCalcSettings
  /// Persists iterative calculation changes back to the runtime & workbook.
  readonly onApplyIterativeCalc?: (settings: IterativeCalcSettings) => void
  /// Builds an Evaluate Formula session seed for the active cell (null if no formula).
  readonly onGetEvaluateFormulaSeed?: () => {
    readonly formula: string
    readonly cellRef: string
    readonly resolver: EvaluateFormulaResolver
  } | null
  /// Built-in & user `.xltx` template gallery actions.
  readonly onListTemplates?: () => Promise<WorkbookTemplateInfo[]>
  readonly onCreateFromTemplate?: (templateId: string) => Promise<void>
  readonly onSaveAsTemplate?: () => Promise<void>
  /// The workbook's refreshable web queries.
  readonly queryConnections: readonly QueryConnection[]
  /// Formula view (sheetView/@showFormulas) of the active sheet: the sheet
  /// renders formulas instead of their values.
  readonly showFormulas: boolean
  /// Goal Seek solve; rejects with a user-facing Error message.
  readonly onGoalSeek: (setCell: string, toValue: number, byCell: string) => Promise<GoalSeekResult>
  /// Data Table (What-If) run; rejects with a user-facing Error message.
  readonly onDataTable: (input: DataTableInput) => Promise<DataTableOutcome>
  /// Prefill for the Data Table range field (the multi-cell selection).
  readonly onGetDataTableRange: () => string
  /// Fill > Series… OK; returns an error message, or null on success.
  readonly onFillSeries: (options: FillSeriesOptions) => string | null
  /// Series dialog defaults (selection shape, workbook date system).
  readonly onGetFillSeriesContext: () => FillSeriesContext
  /// Docked right-side task panes rendered beside the spreadsheet canvas so
  /// they smoothly squeeze/release the grid when opening or closing.
  readonly rightPanes?: React.ReactNode
}

export interface PageLayoutEcho {
  readonly orientation?: 'portrait' | 'landscape' | undefined
  readonly paperSize?: number | undefined
  readonly scale?: number | undefined
  readonly fitToWidth?: number | undefined
  readonly fitToHeight?: number | undefined
  readonly margins?: 'normal' | 'wide' | 'narrow' | undefined
  readonly printGridlines?: boolean | undefined
  readonly printHeadings?: boolean | undefined
  readonly showGridlines: boolean
  readonly showHeadings: boolean
  /// Mirrored grid (column A at the right edge) for the active sheet.
  readonly rightToLeft: boolean
  readonly printArea?: string | null | undefined
  readonly printTitles?: string | null | undefined
  readonly header?: HeaderFooterParts | null | undefined
  readonly footer?: HeaderFooterParts | null | undefined
  /// Page Break Preview overlay on for the active sheet (View tab echo).
  readonly pageBreakPreview?: boolean | undefined
}

interface PivotPaneState {
  readonly seed: PivotEditSeed
  readonly model: PivotLayoutModel
  readonly deferred: boolean
  readonly dirty: boolean
  readonly error: string | null
}

const PIVOT_MODEL_ERRORS: Record<PivotModelError, StringKey> = {
  needRow: 'appNeedRowField',
  needValue: 'dlgPivotErrNeedValue',
  colNeedsSingleValue: 'dlgPivotErrColNeedsSingleValue',
  calcIncomplete: 'dlgPivotErrCalcFieldIncomplete',
  rangeStep: 'dlgPivotErrRangeStep',
  labelFilterText: 'dlgPivotErrLabelFilterText',
  oneValueFilter: 'dlgPivotErrOneValueFilter',
  filterConflict: 'dlgPivotErrFilterConflict',
  dupValueName: 'dlgPivotErrDupValueName',
}

export function ExcelShell({
  selectionFormat,
  defaultFontFamily,
  formatPainterActive,
  onGetCustomSortContext,
  onApplyCustomSort,
  onGetSheetProtection,
  onProtectSheet,
  onUnprotectSheet,
  sheetTabActions,
  onGetWorkbookProtection,
  passwordProtected,
  spellcheckOn,
  formulaBarVisible,
  crossHighlightVisible,
  splitActive,
  pageLayoutView,
  showRuler,
  pageLayoutResult,
  pageLayoutActiveCell,
  onGetGridCanvas,
  onPageLayoutSelectCell,
  onPageLayoutOpenCell,
  onPageLayoutCommitCell,
  onPageLayoutGetCellEditValue,
  pageLayoutHeaderFooter,
  onPageLayoutCommitHeaderFooter,
  onSheetGroupChange,
  onGetProtectedRanges,
  onApplyProtectedRanges,
  onGetDefinedNames,
  onDefinedNameAction,
  onGetPivotFields,
  onGetSourceRange,
  onCreatePivot,
  onGetPivotEditSeed,
  onEditPivot,
  onGetPivotFieldMembers,
  pivotSelectionKey,
  onRefreshPivot,
  onIsSelectionInPivot,
  onGetActiveCell,
  onGetAnchorValue,
  activeCellA1,
  onGoToReference,
  onGoToSpecial,
  onListDefinedNames,
  onReadWorkbookQueries,
  onReadPasteSpecialSource,
  onPasteSpecial,
  functionArguments,
  onListFunctions,
  onCreateSubtotal,
  onCreateConsolidate,
  onGetConsolidateDefault,
  onApplyHeaderFooter,
  printHost,
  onClosePrint,
  onUndo,
  onCommand,
  onIsCellEditing,
  onIsMultiCellSelection,
  onNewWorkbook,
  openingWorkbook,
  statusMessage,
  cellMode = 'ready',
  selectionMode = 'none',
  emptyCsvNotice,
  onOpenWorkbook,
  onDismissEmptyCsvNotice,
  zoomPercent,
  statusBarFuncs,
  onToggleStatusBarFunc,
  canSave,
  onSave,
  canSaveAs,
  onSaveAs,
  onExportPdf,
  onExportCsv,
  onPrint,
  onRedo,
  canUndo,
  canRedo,
  undoStack,
  redoStack,
  autoSave,
  onAutoSaveChange,
  selectedChart,
  selectedShape,
  selectedTable,
  outlineSummary,
  selectedVisualKind,
  tableCreatedSeq,
  onGetCreateTableRange,
  pageLayout,
  calcManual,
  calcMode,
  iterativeCalc,
  onApplyIterativeCalc,
  onGetEvaluateFormulaSeed,
  onListTemplates,
  onCreateFromTemplate,
  onSaveAsTemplate,
  queryConnections,
  showFormulas,
  onGoalSeek,
  onDataTable,
  onGetDataTableRange,
  onFillSeries,
  onGetFillSeriesContext,
  rightPanes,
}: ExcelShellProps): React.JSX.Element {
  const { t } = useI18n()
  const [activeTab, setActiveTab] = useState<RibbonTab>('Home')
  const collapse = useRibbonCollapse('ai-sheets-ribbon-collapsed', {
    collapse: t('appRibbonCollapse'),
    expand: t('appRibbonExpand'),
    // ⌥⌘K / Ctrl+Alt+K: the icon-only middle density (docs parity, see #362)
    compact: t('appRibbonCompact'),
    expandFull: t('appRibbonExpand'),
  })
  // Native listener, delegated because each ribbon tab mounts its own `.ribbon`,
  // and because React registers wheel as passive, which forbids preventDefault.
  useEffect(() => {
    window.addEventListener('wheel', scrollRibbonOnWheel, { passive: false })
    return () => window.removeEventListener('wheel', scrollRibbonOnWheel)
  }, [])
  // Tight metrics, then icon-only groups from the right, only when the band would scroll
  const ribbonRoot = collapse.rootRef
  useEffect(() => {
    const header = ribbonRoot.current
    return header ? installRibbonFit(header) : undefined
  }, [ribbonRoot])
  const [formatCellsTab, setFormatCellsTab] = useState<FormatCellsInitialTab | null>(null)
  const openFormatCellsAt = useCallback((tab: FormatCellsInitialTab = 'Number') => {
    setFormatCellsTab(tab)
  }, [])
  useEffect(() => {
    if (!formatCellsTab || formatCellsTab === 'Number') return
    const idx = FORMAT_CELLS_TAB_INDEX[formatCellsTab]
    const tabs = document.querySelectorAll<HTMLButtonElement>(
      '.format-cells-dialog .dialog-tabs button',
    )
    tabs[idx]?.click()
  }, [formatCellsTab])
  const [miniToolbarAnchor, setMiniToolbarAnchor] = useState<MiniToolbarAnchorRect | null>(null)
  const [miniPopover, setMiniPopover] = useState<null | 'borders' | 'fill' | 'font'>(null)
  const [miniFillColor, setMiniFillColor] = useState('#FFF2CC')
  const [miniFontColor, setMiniFontColor] = useState('#C00000')
  const dismissMiniToolbar = useCallback(() => {
    setMiniToolbarAnchor(null)
    setMiniPopover(null)
  }, [])
  const qatPrefs = useQatPrefs('mifolio-sheets-qat', DEFAULT_QAT_PINS)
  const [recentCommandIds, setRecentCommandIds] = useState<string[]>([])
  const recordRecentCommand = useCallback((item: CommandSearchItem) => {
    setRecentCommandIds((prev) => [item.id, ...prev.filter((id) => id !== item.id)].slice(0, 6))
  }, [])
  const [axisSizeTarget, setAxisSizeTarget] = useState<'row' | 'col' | null>(null)
  const [showLinkDialog, setShowLinkDialog] = useState(false)
  const [showSortDialog, setShowSortDialog] = useState(false)
  const [showDedupeDialog, setShowDedupeDialog] = useState(false)
  const [showCreateTable, setShowCreateTable] = useState(false)
  const [showResizeTable, setShowResizeTable] = useState(false)
  const [showNameManager, setShowNameManager] = useState(false)
  const [showPivotDialog, setShowPivotDialog] = useState(false)
  const [pivotPane, setPivotPane] = useState<PivotPaneState | null>(null)
  const shownPivotPane = useLastValue(pivotPane)
  /// Pane the user closed for this pivot; reopens once the selection leaves it.
  const dismissedPivotRef = useRef<string | null>(null)
  const openPivotPane = (): void => {
    const seed = onGetPivotEditSeed()
    if (!seed) return
    dismissedPivotRef.current = null
    setPivotPane({ seed, model: seed.model, deferred: false, dirty: false, error: null })
  }
  const applyPivotModel = (pane: PivotPaneState, model: PivotLayoutModel): PivotPaneState => {
    const invalid = validatePivotModel(model)
    if (invalid !== null)
      return { ...pane, model, dirty: false, error: t(PIVOT_MODEL_ERRORS[invalid]) }
    const failure = onEditPivot(modelToConfig(model, pane.seed.sourceRange, pane.seed.targetCell))
    return { ...pane, model, dirty: false, error: failure }
  }
  useEffect(() => {
    if (pivotSelectionKey === null) {
      // Leaving the pivot hides the pane unless deferred edits would be lost,
      // and a dismissed pane may open again on the next visit.
      dismissedPivotRef.current = null
      setPivotPane((current) => (current && !(current.deferred && current.dirty) ? null : current))
      return
    }
    if (pivotPane?.seed.key === pivotSelectionKey) return
    // Another pivot: the pane always follows the cursor so edits never land
    // on the previous table; a missing seed leaves it closed.
    setPivotPane(null)
    if (dismissedPivotRef.current !== pivotSelectionKey) openPivotPane()
    // Only the pivot identity drives this; the callbacks are App-scoped closures.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pivotSelectionKey])
  /** null = closed; otherwise the catalog category to open on and the cell the formula lands in */
  const [insertFunction, setInsertFunction] = useState<{
    category: string
    target: FunctionTarget
  } | null>(null)
  const insertFunctionOpen = insertFunction !== null
  const liveFunctions = useMemo(
    () => (insertFunctionOpen ? onListFunctions() : []),
    [insertFunctionOpen],
  )
  const insertFunctionOpenRef = useRef(insertFunctionOpen)
  insertFunctionOpenRef.current = insertFunctionOpen
  const openInsertFunction = (category: string): void => {
    // The modeless Function Arguments card keeps its cell: a grid pick moved
    // the active cell, so a second fx click must not re-target the session.
    if (insertFunctionOpenRef.current) return
    void functionArguments.readTarget().then((target) => {
      if (target && !insertFunctionOpenRef.current) setInsertFunction({ category, target })
    })
  }
  const [showSubtotalDialog, setShowSubtotalDialog] = useState(false)
  const [showGoalSeek, setShowGoalSeek] = useState(false)
  const [showDataTable, setShowDataTable] = useState(false)
  const [showFillSeries, setShowFillSeries] = useState(false)
  const [showConsolidateDialog, setShowConsolidateDialog] = useState(false)
  const [showGoTo, setShowGoTo] = useState(false)
  const [showQueries, setShowQueries] = useState(false)
  const [pasteSpecialSource, setPasteSpecialSource] = useState<PasteSpecialSource | null>(null)
  const [showZoomDialog, setShowZoomDialog] = useState(false)
  const [fileMenuOpen, setFileMenuOpen] = useState(false)
  const fileMenuPresence = usePresence(fileMenuOpen)
  const emptyCsvNoticePresence = usePresence(emptyCsvNotice)
  const fileMenuWrapRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(fileMenuOpen, () => setFileMenuOpen(false), {
    inside: () => [fileMenuWrapRef.current],
  })
  useEscapeClose(fileMenuOpen, () => setFileMenuOpen(false))
  const [statsMenuAt, setStatsMenuAt] = useState<{ x: number; y: number } | null>(null)
  const statsMenuPresence = usePresence(statsMenuAt !== null)
  const shownStatsMenuAt = useLastValue(statsMenuAt)
  const openStatsMenu = (event: { clientX: number; clientY: number; preventDefault(): void }) => {
    event.preventDefault()
    setStatsMenuAt({ x: event.clientX, y: event.clientY })
  }
  useEffect(() => {
    // Univer owns the footer that hosts the sheet tabs and the statistics;
    // right-clicking anywhere in it outside the tab strip opens our menu.
    // Everything else the decision covers is sheet-context-menu.ts's: the
    // grid right-click must cancel the DOM event or Electron's native menu
    // stacks on top of Univer's own (mifolio#1816).
    const onContextMenu = (event: MouseEvent): void => {
      const action = sheetContextMenuAction(event.target)
      if (action.statsMenu) {
        dismissMiniToolbar()
        openStatsMenu(event)
      } else if (action.suppressNativeMenu) {
        event.preventDefault()
        const target = event.target instanceof Element ? event.target : null
        if (target?.closest('#univer-container canvas')) {
          setMiniPopover(null)
          setMiniToolbarAnchor({
            left: event.clientX,
            top: event.clientY,
            right: event.clientX,
            bottom: event.clientY,
          })
        } else {
          dismissMiniToolbar()
        }
      } else {
        dismissMiniToolbar()
      }
    }
    document.addEventListener('contextmenu', onContextMenu)
    return () => document.removeEventListener('contextmenu', onContextMenu)
  }, [dismissMiniToolbar])
  const [showHeaderFooter, setShowHeaderFooter] = useState(false)
  const [printRevision, setPrintRevision] = useState(0)
  const [showAllowEditRanges, setShowAllowEditRanges] = useState(false)
  const [protectSheetMode, setProtectSheetMode] = useState<'protect' | 'unprotect' | null>(null)
  const [showIterativeCalc, setShowIterativeCalc] = useState(false)
  const [evaluateFormulaSeed, setEvaluateFormulaSeed] = useState<{
    readonly formula: string
    readonly cellRef: string
    readonly resolver: EvaluateFormulaResolver
  } | null>(null)
  const [showTemplateGallery, setShowTemplateGallery] = useState(false)
  const [templateList, setTemplateList] = useState<readonly WorkbookTemplateInfo[]>([])
  const [templatesLoading, setTemplatesLoading] = useState(false)
  const openTemplateGallery = useCallback(() => {
    setShowTemplateGallery(true)
    if (!onListTemplates) return
    setTemplatesLoading(true)
    void onListTemplates()
      .then((list) => setTemplateList(list))
      .catch(() => setTemplateList([]))
      .finally(() => setTemplatesLoading(false))
  }, [onListTemplates])
  const effectiveCalcMode: CalcMode = calcMode ?? (calcManual ? 'manual' : 'auto')
  /// Non-null while the Chart Design → Add Chart Element text prompt is open.
  const [chartTextTarget, setChartTextTarget] = useState<ChartTextTarget | null>(null)
  const onCommandRef = useRef(onCommand)
  const onIsCellEditingRef = useRef(onIsCellEditing)
  const onIsMultiCellSelectionRef = useRef(onIsMultiCellSelection ?? (() => false))
  const openingWorkbookRef = useRef(openingWorkbook)
  onCommandRef.current = onCommand
  onIsCellEditingRef.current = onIsCellEditing
  onIsMultiCellSelectionRef.current = onIsMultiCellSelection ?? (() => false)
  openingWorkbookRef.current = openingWorkbook
  const dispatchCommand = (command: string): void => {
    if (command === 'format-cells') openFormatCellsAt('Number')
    else if (command === 'format-cells:font') openFormatCellsAt('Font')
    else if (command === 'format-cells:alignment') openFormatCellsAt('Alignment')
    else if (command === 'format-cells:number') openFormatCellsAt('Number')
    else if (command === 'row-height-open') setAxisSizeTarget('row')
    else if (command === 'col-width-open') setAxisSizeTarget('col')
    else if (command === 'link-open') setShowLinkDialog(true)
    else if (command === 'sort-custom-open') setShowSortDialog(true)
    else if (command === 'remove-duplicates-open') setShowDedupeDialog(true)
    else if (command === 'table-create-open') setShowCreateTable(true)
    else if (command === 'table-resize-open') setShowResizeTable(true)
    else if (command === 'name-manager-open') setShowNameManager(true)
    else if (command === 'pivot-open') setShowPivotDialog(true)
    else if (command === 'pivot-edit') openPivotPane()
    else if (command === 'insert-function-open') openInsertFunction('All')
    else if (command.startsWith('insert-function-open:'))
      openInsertFunction(command.slice('insert-function-open:'.length))
    else if (command === 'goal-seek-open') setShowGoalSeek(true)
    else if (command === 'data-table-open') setShowDataTable(true)
    else if (command === 'fill-series-open') setShowFillSeries(true)
    else if (command === 'subtotal-open') setShowSubtotalDialog(true)
    else if (command === 'consolidate-open') setShowConsolidateDialog(true)
    else if (command === 'goto-open') setShowGoTo(true)
    else if (command === 'queries-open') setShowQueries(true)
    else if (command === PASTE_SPECIAL_OPEN_SHELL_COMMAND) {
      void onReadPasteSpecialSource().then((source) => setPasteSpecialSource(source))
    } else if (command === 'header-footer-open') setShowHeaderFooter(true)
    else if (command === 'calc-iterative-open') setShowIterativeCalc(true)
    else if (command === 'evaluate-formula-open') {
      const seed = onGetEvaluateFormulaSeed?.() ?? null
      if (seed) setEvaluateFormulaSeed(seed)
    } else if (command === 'templates-open') openTemplateGallery()
    else if (command === 'allow-edit-ranges-open') setShowAllowEditRanges(true)
    else if (command === 'sheet-protect') {
      const protection = onGetSheetProtection()
      if (!protection) onCommand('sheet-protect')
      else if (!protection.protected) setProtectSheetMode('protect')
      else if (protection.hasPassword) setProtectSheetMode('unprotect')
      else onCommand('sheet-unprotect')
    } else if (command === 'chart-element-title') setChartTextTarget('title')
    else if (command === 'chart-element-axis-cat') setChartTextTarget('axis-category')
    else if (command === 'chart-element-axis-val') setChartTextTarget('axis-value')
    else if (command === 'formula-bar-toggle') toggleFormulaBarExpand()
    else if (command === 'file-new') onNewWorkbook?.()
    else if (command === 'file-open') onOpenWorkbook()
    else if (command === 'file-save') onSave()
    else if (command === 'file-save-as') onSaveAs()
    else if (command === 'file-print') onPrint?.()
    else onCommand(command)
  }
  const dispatchCommandRef = useRef(dispatchCommand)
  dispatchCommandRef.current = dispatchCommand
  useEffect(() => {
    setContextMenuCommandSink((command) => dispatchCommandRef.current(command))
    const unregisterFx = registerFxButtonOpener(() =>
      dispatchCommandRef.current('insert-function-open'),
    )
    const unregisterPasteSpecial = registerPasteSpecialOpener(() =>
      dispatchCommandRef.current(PASTE_SPECIAL_OPEN_SHELL_COMMAND),
    )
    return () => {
      setContextMenuCommandSink(null)
      unregisterPasteSpecial()
      unregisterFx()
    }
  }, [])
  useEffect(() => {
    // Table + gating live in global-shortcuts.ts; text fields (AI chat,
    // dialogs, Univer's find/replace and formula bar) never trigger these.
    const onKeyDown = (event: KeyboardEvent): void => {
      if (openingWorkbookRef.current) return
      const action = resolveGlobalShortcut(event, {
        isMac: IS_MAC,
        modalOpen: isModalOpen(),
        cellEditing: onIsCellEditingRef.current(),
        gridTarget: isGridKeyTarget(event.target),
        formulaBarTarget: isFormulaBarKeyTarget(event.target),
      })
      if (!action) return
      event.preventDefault()
      if (action.kind === 'dialog') {
        if (action.dialog === 'formatCells') openFormatCellsAt('Number')
        else setShowGoTo(true)
        return
      }
      dispatchCommandRef.current(action.command)
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [])
  // Univer's shortcut dispatcher captures keydown and binds Backspace to
  // "delete-and-start-editing" (active cell only). Register on window
  // capture *here* (child effect runs before App creates Univer) so we
  // win the race and clear the whole selection instead. Keep the listener
  // mounted once: re-binding after Univer starts would lose capture order.
  useEffect(() => {
    const onKeyDownCapture = (event: KeyboardEvent): void => {
      if (openingWorkbookRef.current) return
      if (shouldInterceptRedoRepeat(event, onIsCellEditingRef.current(), isModalOpen())) {
        event.preventDefault()
        event.stopImmediatePropagation()
        dispatchCommandRef.current('redo-or-repeat')
        return
      }
      if (
        !shouldInterceptClearSelection(
          event,
          onIsCellEditingRef.current(),
          onIsMultiCellSelectionRef.current(),
        )
      )
        return
      event.preventDefault()
      event.stopImmediatePropagation()
      onCommandRef.current('clear-contents')
    }
    window.addEventListener('keydown', onKeyDownCapture, true)
    return () => window.removeEventListener('keydown', onKeyDownCapture, true)
  }, [])
  // Deselecting while on the contextual tab lands back on Home.
  useEffect(() => {
    if (!selectedChart && activeTab === 'Chart Design') setActiveTab('Home')
  }, [selectedChart, activeTab])
  // Leaving a table while on its tab lands back on Home.
  useEffect(() => {
    if (!selectedTable && activeTab === 'Table Design') setActiveTab('Home')
  }, [selectedTable, activeTab])
  useEffect(() => {
    if (
      (activeTab === 'Shape Format' && selectedVisualKind !== 'shape') ||
      (activeTab === 'Picture Format' && selectedVisualKind !== 'image')
    ) {
      setActiveTab('Home')
    }
  }, [selectedVisualKind, activeTab])
  // A freshly created table activates its tab (Excel). The create may finish
  // asynchronously (streamed rows load first), so the signal is a counter,
  // consumed only once the selection echo has caught up with the new table.
  const seenTableCreatedSeq = useRef(tableCreatedSeq)
  useEffect(() => {
    if (tableCreatedSeq === seenTableCreatedSeq.current || !selectedTable) return
    seenTableCreatedSeq.current = tableCreatedSeq
    setActiveTab('Table Design')
  }, [tableCreatedSeq, selectedTable])
  // Univer's formula-bar Name Box (the defined-name selector) is the only
  // cell-reference box; the Go To ▾ arrow rides inside the bar next to it.
  // The bar is Univer-owned DOM that can remount with the workbench, so the
  // button is (re)inserted on mutation rather than rendered by React.
  const gotoTip = t('appGoToButtonTitle')
  const gotoTipRef = useRef(gotoTip)
  gotoTipRef.current = gotoTip
  useEffect(() => {
    const button = document.querySelector<HTMLButtonElement>('.goto-in-bar')
    if (button) button.dataset['tip'] = gotoTip
  }, [gotoTip])
  useEffect(() => {
    const ensure = (): void => {
      // The Name Box sits in a fixed-width block wrapper; the flex row is the
      // bar itself, so the button must ride as the wrapper's sibling.
      const wrapper = document.querySelector('[data-u-comp="defined-name"]')?.parentElement
      const bar = wrapper?.parentElement
      if (!wrapper || !bar) return
      let button = bar.querySelector<HTMLButtonElement>('.goto-in-bar')
      if (!button) {
        button = document.createElement('button')
        button.type = 'button'
        button.className = 'goto-in-bar'
        button.textContent = '▾'
        button.setAttribute('aria-label', 'Go To')
        button.addEventListener('click', () => setShowGoTo(true))
        wrapper.after(button)
      }
      if (button.dataset['tip'] !== gotoTipRef.current) button.dataset['tip'] = gotoTipRef.current
    }
    ensure()
    const container = document.getElementById('univer-container')
    if (!container) return undefined
    const observer = new MutationObserver(ensure)
    observer.observe(container, { childList: true, subtree: true })
    return () => {
      observer.disconnect()
      document.querySelector('.goto-in-bar')?.remove()
    }
  }, [])
  const visibleTabs: readonly RibbonTab[] = [
    ...ribbonTabs,
    ...(selectedChart ? (['Chart Design'] as const) : []),
    ...(selectedTable ? (['Table Design'] as const) : []),
    ...(selectedVisualKind === 'shape' ? (['Shape Format'] as const) : []),
    ...(selectedVisualKind === 'image' ? (['Picture Format'] as const) : []),
  ]
  const visibleTabsKey = visibleTabs.join('|')
  const ribbonTabsRef = useRef<HTMLElement | null>(null)
  const ribbonTrackBgRef = useRef<HTMLSpanElement | null>(null)
  const ribbonTabHoverRef = useRef<HTMLSpanElement | null>(null)
  const ribbonTabActiveRef = useRef<HTMLSpanElement | null>(null)
  const visibleActiveTab: RibbonTab | null =
    !collapse.collapsed || collapse.peeking ? activeTab : null
  const activeTabIsContextual =
    visibleActiveTab !== null && CONTEXTUAL_TABS.includes(visibleActiveTab)
  const findRibbonTab = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const buttons = container.querySelectorAll<HTMLElement>('button[data-ribbon-tab]')
    for (const button of buttons) {
      if (button.dataset.ribbonTab === key) return button
    }
    return null
  }, [])
  useSpringHoverTrack({
    containerRef: ribbonTabsRef,
    indicatorRef: ribbonTabHoverRef,
    itemSelector: '.ribbon-tabs > button:not(.qa-btn)',
    skipSelector: '.active',
    axis: 'x',
    preset: 'tabHover',
  })
  useSpringActiveGlide({
    containerRef: ribbonTabsRef,
    indicatorRef: ribbonTabActiveRef,
    activeKey: visibleActiveTab,
    findElement: findRibbonTab,
    axis: 'x',
    preset: 'tab',
  })
  // Position the capsule track backdrop strictly behind the direct <button>
  // tabs so the sliding hover and active indicators sit between the track
  // surface and the tab labels without wrapping buttons in an extra element.
  useLayoutEffect(() => {
    const nav = ribbonTabsRef.current
    const bg = ribbonTrackBgRef.current
    if (!nav || !bg) return
    const syncTrackBg = (): void => {
      const buttons = nav.querySelectorAll<HTMLElement>('button[data-ribbon-tab]')
      const first = buttons[0]
      const last = buttons[buttons.length - 1]
      if (!first || !last) {
        bg.style.opacity = '0'
        return
      }
      const firstRect = measureElementInContainer(nav, first)
      const lastRect = measureElementInContainer(nav, last)
      const left = Math.min(firstRect.left, lastRect.left) - 1
      const right = Math.max(firstRect.left + firstRect.width, lastRect.left + lastRect.width) + 1
      const width = right - left
      if (width <= 2 || firstRect.height <= 0) {
        bg.style.opacity = '0'
        return
      }
      bg.style.transform = `translate3d(${left.toFixed(2)}px, ${firstRect.top.toFixed(2)}px, 0)`
      bg.style.width = `${width.toFixed(2)}px`
      bg.style.height = `${firstRect.height.toFixed(2)}px`
      bg.style.opacity = '1'
    }
    syncTrackBg()
    const resizeObserver =
      typeof ResizeObserver === 'function' ? new ResizeObserver(syncTrackBg) : null
    if (resizeObserver) {
      resizeObserver.observe(nav)
      const qat = nav.querySelector<HTMLElement>('.gs-qat')
      if (qat) resizeObserver.observe(qat)
      const buttons = nav.querySelectorAll<HTMLElement>('button[data-ribbon-tab]')
      if (buttons[0]) resizeObserver.observe(buttons[0])
      if (buttons[buttons.length - 1]) resizeObserver.observe(buttons[buttons.length - 1]!)
    }
    let cancelled = false
    void document.fonts?.ready.then(() => {
      if (!cancelled) syncTrackBg()
    })
    return () => {
      cancelled = true
      resizeObserver?.disconnect()
    }
  }, [visibleTabsKey, qatPrefs.pinnedIds, t, collapse.density])
  const activeWorkbookView = pageLayoutView
    ? 'page-layout'
    : pageLayout.pageBreakPreview === true
      ? 'page-break'
      : 'normal'
  const saveAsTitle = `${t('appSaveAs')} (${platformShortcuts('⇧⌘S')})`

  const openPageSetupLauncher = useCallback(() => {
    if (onPrint) onPrint()
    else setShowHeaderFooter(true)
  }, [onPrint])

  // Office-style Alt KeyTips: level 0 (File + QAT + tabs), level 1 (tab controls),
  // and level 2 (dropdown submenus with Escape step-back, C-H2 / C-M6 / C-M7 / C-M8).
  const keyTipItems = useMemo<readonly KeyTipItem[]>(() => {
    const run = (cmd: string) => () => dispatchCommandRef.current(cmd)
    const selectTab = (tab: RibbonTab) => () => {
      setActiveTab(tab)
      if (collapse.collapsed) collapse.openPeek(tab)
    }
    const focusControl = (selector: string) => () => {
      requestAnimationFrame(() => {
        const el = document.querySelector<HTMLElement>(selector)
        if (!el) return
        if (el instanceof HTMLInputElement) {
          el.focus()
          el.select()
        } else {
          el.click()
        }
      })
    }
    return buildSheetsKeyTipItems({
      isMac: IS_MAC,
      canSave,
      canUndo,
      canRedo,
      onOpenFileMenu: () => setFileMenuOpen(true),
      onSave,
      onUndo: () => onUndo(1),
      onRedo: () => onRedo(1),
      onSelectTab: (tab) => selectTab(tab)(),
      onCommand: (cmd) => run(cmd)(),
      onOpenPageSetup: openPageSetupLauncher,
      onFocusFontFamily: focusControl('.ribbon .font-name input'),
      onFocusFontSize: focusControl('.ribbon .font-size input'),
      onOpenFillColor: focusControl('[data-keytip-trigger="fill-color"] button:last-of-type'),
      onOpenFontColor: focusControl('[data-keytip-trigger="font-color"] button:last-of-type'),
    })
  }, [canSave, canUndo, canRedo, onSave, onUndo, onRedo, collapse, openPageSetupLauncher])

  const keyTips = useKeyTips({
    enabled: !IS_MAC && !openingWorkbook,
    items: keyTipItems,
    activeScope: activeTab,
    onStepBack: (exitedScope) => {
      if (exitedScope === 'root') setFileMenuOpen(false)
    },
  })

  // Office-style F6 / Shift+F6 landmark pane cycling across workspace zones.
  const paneCycleZones = useMemo<readonly PaneCycleZone[]>(
    () => [
      { id: 'ribbon', selector: '.ribbon-shell' },
      { id: 'formula-bar', selector: '[data-u-comp="formula-bar"]' },
      {
        id: 'grid-canvas',
        selector: '#univer-container canvas',
        focus: (el) => {
          if (el.tabIndex < 0) el.tabIndex = 0
          el.focus()
        },
      },
      {
        id: 'right-panel',
        selector:
          '.pivot-fields-pane, .chart-format-pane, .threaded-comments-pane, .note-pictures-pane, .watch-window-panel, .external-links-panel',
      },
      {
        id: 'sheet-bar',
        getElement: () =>
          document.querySelector<HTMLElement>('#univer-container footer') ??
          document.querySelector<HTMLElement>('#univer-container [data-u-comp="slide-tab-bar"]'),
      },
      { id: 'status-bar', selector: '.status-bar' },
    ],
    [],
  )
  usePaneCycle({ zones: paneCycleZones, enabled: !openingWorkbook })

  // Customizable Quick Access Toolbar commands (persisted per app via useQatPrefs).
  const qatCommands: readonly QatCommand[] = [
    {
      id: 'save',
      label: t('appSaveTitle'),
      icon: <SaveIcon />,
      shortcut: platformShortcuts('⌘S'),
      disabled: !canSave,
      keyTip: '1',
      onClick: onSave,
    },
    {
      id: 'save-as',
      label: saveAsTitle,
      shortcut: platformShortcuts('⇧⌘S'),
      disabled: !canSaveAs,
      onClick: onSaveAs,
      icon: <SaveAsIcon />,
    },
    {
      id: 'print',
      label: t('appFilePrint'),
      icon: <ToolSymbol symbol="🖨" />,
      shortcut: platformShortcuts('⌘P'),
      disabled: !onPrint,
      onClick: () => onPrint?.(),
    },
    {
      id: 'open',
      label: t('appFileOpen'),
      icon: <ToolSymbol symbol="📂" />,
      shortcut: platformShortcuts('⌘O'),
      onClick: onOpenWorkbook,
    },
    {
      id: 'export-pdf',
      label: t('appExportPdfTitle'),
      icon: <ToolSymbol symbol="🗎" />,
      disabled: !onExportPdf,
      onClick: () => onExportPdf?.(),
    },
    {
      id: 'sort-asc',
      label: t('appSortAToZ'),
      icon: <ToolSymbol symbol="⇅" />,
      onClick: () => dispatchCommand('sort:asc'),
    },
    {
      id: 'sort-desc',
      label: t('appSortZToA'),
      icon: <ToolSymbol symbol="⇅" />,
      onClick: () => dispatchCommand('sort:desc'),
    },
    {
      id: 'filter',
      label: t('appFilter'),
      icon: <ToolSymbol symbol="▥" />,
      onClick: () => dispatchCommand('filter-toggle'),
    },
    {
      id: 'format-cells',
      label: t('appFormatCells'),
      icon: <ToolSymbol symbol="🎨" />,
      shortcut: platformShortcuts('⌘1'),
      onClick: () => openFormatCellsAt('Number'),
    },
  ]

  // Global Alt+Q command search registry across Sheets ribbon actions.
  const searchCommandsList: readonly CommandSearchItem[] = [
    {
      id: 'save',
      label: t('appFileSave'),
      category: t('appTabFile'),
      shortcut: platformShortcuts('⌘S'),
      disabled: !canSave,
      keywords: ['save', 'workbook'],
      run: onSave,
    },
    {
      id: 'save-as',
      label: t('appSaveAs'),
      category: t('appTabFile'),
      shortcut: platformShortcuts('⇧⌘S'),
      disabled: !canSaveAs,
      keywords: ['save as', 'copy', 'export'],
      run: onSaveAs,
    },
    {
      id: 'new-from-template',
      label: t('appNewFromTemplate'),
      category: t('appTabFile'),
      disabled: !onListTemplates || !onCreateFromTemplate,
      keywords: ['template', 'new', 'budget', 'invoice', 'kpi', 'tracker', 'xltx'],
      run: openTemplateGallery,
    },
    {
      id: 'save-as-template',
      label: t('appSaveAsTemplate'),
      category: t('appTabFile'),
      disabled: !canSaveAs || !onSaveAsTemplate,
      keywords: ['template', 'save', 'xltx'],
      run: () => void onSaveAsTemplate?.(),
    },
    {
      id: 'evaluate-formula',
      label: t('appEvaluateFormula'),
      category: t('appTabFormulas'),
      disabled: !onGetEvaluateFormulaSeed,
      keywords: ['evaluate', 'formula', 'debug', 'step in', 'audit'],
      run: () => dispatchCommand('evaluate-formula-open'),
    },
    {
      id: 'iterative-calculation',
      label: t('appIterativeCalc'),
      category: t('appTabFormulas'),
      keywords: ['iterative', 'circular', 'calculation', 'calc', 'iterations'],
      run: () => setShowIterativeCalc(true),
    },
    {
      id: 'print',
      label: t('appFilePrint'),
      category: t('appTabFile'),
      shortcut: platformShortcuts('⌘P'),
      disabled: !onPrint,
      keywords: ['print', 'preview', 'page setup'],
      run: () => onPrint?.(),
    },
    {
      id: 'export-pdf',
      label: t('appExportPdfTitle'),
      category: t('appTabFile'),
      disabled: !onExportPdf,
      keywords: ['pdf', 'export'],
      run: () => onExportPdf?.(),
    },
    {
      id: 'export-csv',
      label: t('appFileExportCsv'),
      category: t('appTabFile'),
      disabled: !onExportCsv,
      keywords: ['csv', 'export'],
      run: () => onExportCsv?.(),
    },
    {
      id: 'undo',
      label: t('appUndo'),
      category: t('appTabHome'),
      shortcut: platformShortcuts('⌘Z'),
      disabled: !canUndo,
      keywords: ['undo'],
      run: () => onUndo(1),
    },
    {
      id: 'redo',
      label: t('appRedo'),
      category: t('appTabHome'),
      shortcut: platformShortcuts('⇧⌘Z'),
      disabled: !canRedo,
      keywords: ['redo'],
      run: () => onRedo(1),
    },
    {
      id: 'bold',
      label: t('appBold'),
      category: t('appGroupFont'),
      shortcut: platformShortcuts('⌘B'),
      keywords: ['bold', 'font', 'strong'],
      run: () => dispatchCommand('bold'),
    },
    {
      id: 'italic',
      label: t('appItalic'),
      category: t('appGroupFont'),
      shortcut: platformShortcuts('⌘I'),
      keywords: ['italic', 'font'],
      run: () => dispatchCommand('italic'),
    },
    {
      id: 'underline',
      label: t('appUnderline'),
      category: t('appGroupFont'),
      shortcut: platformShortcuts('⌘U'),
      keywords: ['underline', 'font'],
      run: () => dispatchCommand('underline'),
    },
    {
      id: 'strikethrough',
      label: t('appStrikethrough'),
      category: t('appGroupFont'),
      keywords: ['strike', 'strikethrough'],
      run: () => dispatchCommand('strike'),
    },
    {
      id: 'format-painter',
      label: t('appFormatPainter'),
      category: t('appGroupClipboard'),
      keywords: ['format painter', 'brush', 'copy format'],
      run: () => dispatchCommand('format-painter'),
    },
    {
      id: 'paste-special',
      label: t('appPasteSpecial'),
      category: t('appGroupClipboard'),
      shortcut: platformShortcuts('⌥⌘V'),
      keywords: ['paste special', 'values', 'transpose', 'formulas'],
      run: () => dispatchCommand(PASTE_SPECIAL_OPEN_SHELL_COMMAND),
    },
    {
      id: 'border-all',
      label: t('appBorderAll'),
      category: t('appGroupFont'),
      keywords: ['border', 'grid', 'all borders'],
      run: () => dispatchCommand('border:all:#000000'),
    },
    {
      id: 'border-outer',
      label: t('appBorderOuter'),
      category: t('appGroupFont'),
      keywords: ['border', 'outside'],
      run: () => dispatchCommand('border:outer:#000000'),
    },
    {
      id: 'align-left',
      label: t('appAlignLeft'),
      category: t('appGroupAlignment'),
      keywords: ['align', 'left'],
      run: () => dispatchCommand('align:left'),
    },
    {
      id: 'align-center',
      label: t('appAlignCenter'),
      category: t('appGroupAlignment'),
      keywords: ['align', 'center'],
      run: () => dispatchCommand('align:center'),
    },
    {
      id: 'align-right',
      label: t('appAlignRight'),
      category: t('appGroupAlignment'),
      keywords: ['align', 'right'],
      run: () => dispatchCommand('align:right'),
    },
    {
      id: 'wrap-text',
      label: t('dlgFcWrapText'),
      category: t('appGroupAlignment'),
      keywords: ['wrap', 'text'],
      run: () => dispatchCommand('wrap'),
    },
    {
      id: 'merge-center',
      label: t('appMergeCenter'),
      category: t('appGroupAlignment'),
      keywords: ['merge', 'center', 'cells'],
      run: () => dispatchCommand('merge:center'),
    },
    {
      id: 'format-cells',
      label: t('appFormatCells'),
      category: t('appGroupCells'),
      shortcut: platformShortcuts('⌘1'),
      keywords: ['format cells', 'number', 'alignment', 'font', 'border', 'fill', 'protection'],
      run: () => openFormatCellsAt('Number'),
    },
    {
      id: 'currency',
      label: t('appCurrency'),
      category: t('appGroupNumber'),
      keywords: ['currency', 'money', 'accounting'],
      run: () => dispatchCommand(`format:${ribbonAccountingStyle()}`),
    },
    {
      id: 'percent',
      label: t('appPercentTitle'),
      category: t('appGroupNumber'),
      keywords: ['percent', '%'],
      run: () => dispatchCommand(`format:${PERCENT_STYLE}`),
    },
    {
      id: 'comma',
      label: t('appThousands'),
      category: t('appGroupNumber'),
      keywords: ['comma', 'thousands', 'number'],
      run: () => dispatchCommand(`format:${COMMA_STYLE}`),
    },
    {
      id: 'cf-open',
      label: t('appConditionalFormatting'),
      category: t('appGroupStyles'),
      keywords: ['conditional formatting', 'rules', 'highlight'],
      run: () => dispatchCommand('cf-open'),
    },
    {
      id: 'format-as-table',
      label: t('appFormatAsTable'),
      category: t('appGroupStyles'),
      shortcut: platformShortcuts('⌘T'),
      keywords: ['table', 'format as table'],
      run: () => dispatchCommand('format-as-table'),
    },
    {
      id: 'autosum',
      label: t('appAutoSum'),
      category: t('appGroupEditing'),
      keywords: ['sum', 'autosum', 'formula'],
      run: () => dispatchCommand('autofn:SUM'),
    },
    {
      id: 'flash-fill',
      label: t('appFlashFill'),
      category: t('appTabData'),
      shortcut: platformShortcuts('⌘E'),
      keywords: ['flash fill', 'pattern', 'fill'],
      run: () => dispatchCommand('flash-fill'),
    },
    {
      id: 'sort-asc',
      label: t('appSortAToZ'),
      category: t('appTabData'),
      keywords: ['sort', 'ascending', 'a to z'],
      run: () => dispatchCommand('sort:asc'),
    },
    {
      id: 'sort-desc',
      label: t('appSortZToA'),
      category: t('appTabData'),
      keywords: ['sort', 'descending', 'z to a'],
      run: () => dispatchCommand('sort:desc'),
    },
    {
      id: 'custom-sort',
      label: t('appCustomSort'),
      category: t('appTabData'),
      keywords: ['custom sort', 'multi level', 'sort by color'],
      run: () => dispatchCommand('sort-custom-open'),
    },
    {
      id: 'filter',
      label: t('appFilter'),
      category: t('appTabData'),
      keywords: ['filter', 'autofilter'],
      run: () => dispatchCommand('filter-toggle'),
    },
    {
      id: 'remove-duplicates',
      label: t('appRemoveDuplicates'),
      category: t('appTabData'),
      keywords: ['duplicates', 'dedupe'],
      run: () => dispatchCommand('remove-duplicates-open'),
    },
    {
      id: 'find',
      label: t('appFind'),
      category: t('appGroupEditing'),
      shortcut: platformShortcuts('⌘F'),
      keywords: ['find', 'search'],
      run: () => dispatchCommand('find'),
    },
    {
      id: 'replace',
      label: t('appReplace'),
      category: t('appGroupEditing'),
      shortcut: platformShortcuts('⌘H'),
      keywords: ['replace', 'find and replace'],
      run: () => dispatchCommand('replace'),
    },
    {
      id: 'goto',
      label: t('appGoTo'),
      category: t('appGroupEditing'),
      shortcut: platformShortcuts('⌘G'),
      keywords: ['go to', 'special', 'blanks', 'formulas', 'constants'],
      run: () => setShowGoTo(true),
    },
    {
      id: 'pivot',
      label: t('appPivotTable'),
      category: t('appTabInsert'),
      keywords: ['pivot', 'pivottable', 'summarize'],
      run: () => dispatchCommand('pivot-open'),
    },
    {
      id: 'chart',
      label: t('appRecommendedCharts'),
      category: t('appTabInsert'),
      keywords: ['chart', 'graph', 'plot'],
      run: () => dispatchCommand('recommended-charts-open'),
    },
    {
      id: 'insert-function',
      label: t('appInsertFunction'),
      category: t('appTabFormulas'),
      keywords: ['function', 'formula', 'fx'],
      run: () => dispatchCommand('insert-function-open'),
    },
    {
      id: 'name-manager',
      label: t('appNameManager'),
      category: t('appTabFormulas'),
      keywords: ['name manager', 'defined names'],
      run: () => dispatchCommand('name-manager-open'),
    },
    {
      id: 'show-formulas',
      label: t('appShowFormulas'),
      category: t('appTabFormulas'),
      keywords: ['show formulas', 'audit'],
      run: () => dispatchCommand('toggle-show-formulas'),
    },
    {
      id: 'header-footer',
      label: t('appHeaderFooter'),
      category: t('appTabInsert'),
      keywords: ['header', 'footer', 'page setup'],
      run: () => dispatchCommand('header-footer-open'),
    },
    {
      id: 'freeze-panes',
      label: t('appFreezePanes'),
      category: t('appTabView'),
      keywords: ['freeze', 'panes', 'top row'],
      run: () => dispatchCommand('freeze-panes'),
    },
    {
      id: 'split',
      label: t('appSplit'),
      category: t('appTabView'),
      keywords: ['split', 'panes'],
      run: () => dispatchCommand('toggle-split'),
    },
    {
      id: 'page-layout-view',
      label: t('appPageLayoutViewTitle'),
      category: t('appTabView'),
      keywords: ['page layout', 'view', 'print preview'],
      run: () => dispatchCommand('view-page-layout'),
    },
    {
      id: 'page-break-preview',
      label: t('appPageBreakPreviewTip'),
      category: t('appTabView'),
      keywords: ['page break', 'preview', 'view'],
      run: () => dispatchCommand('view-page-break-preview'),
    },
    {
      id: 'protect-sheet',
      label: t('appProtectSheet'),
      category: t('appTabReview'),
      keywords: ['protect', 'lock', 'sheet'],
      run: () => dispatchCommand('sheet-protect'),
    },
    {
      id: 'spelling',
      label: t('appSpellTitle'),
      category: t('appTabReview'),
      shortcut: 'F7',
      keywords: ['spelling', 'spell check', 'proofing'],
      run: () => dispatchCommand('spellcheck-run'),
    },
  ]

  // Floating Mini Toolbar mounted above Univer's cell context menu on right-click.
  const runMiniCommand = (command: string): void => {
    dispatchCommand(command)
    dismissMiniToolbar()
  }
  const miniAlignEcho = alignmentEcho(selectionFormat)
  const miniToolbarRows: ReadonlyArray<readonly MiniToolbarAction[]> = [
    [
      {
        id: 'mini-bold',
        label: t('appBold'),
        shortcut: platformShortcuts('⌘B'),
        icon: <b>B</b>,
        active: Boolean(selectionFormat?.bold),
        onClick: () => runMiniCommand('bold'),
      },
      {
        id: 'mini-italic',
        label: t('appItalic'),
        shortcut: platformShortcuts('⌘I'),
        icon: <em>I</em>,
        active: Boolean(selectionFormat?.italic),
        onClick: () => runMiniCommand('italic'),
      },
      {
        id: 'mini-underline',
        label: t('appUnderline'),
        shortcut: platformShortcuts('⌘U'),
        icon: <u>U</u>,
        active: Boolean(selectionFormat?.underline),
        onClick: () => runMiniCommand('underline'),
      },
      { kind: 'separator', id: 'mini-sep-1' },
      {
        kind: 'dropdown',
        id: 'mini-borders',
        label: t('appBorders'),
        icon: <ToolSymbol symbol="⊡" />,
        expanded: miniPopover === 'borders',
        onClick: () => setMiniPopover((prev) => (prev === 'borders' ? null : 'borders')),
        renderPopover: () => (
          <div
            className="menu-select-drop ui-motion-pop"
            role="listbox"
            aria-label={t('appBorders')}
          >
            {(
              [
                ['all', 'appBorderAll', <BorderAllIcon key="all" />],
                ['outer', 'appBorderOuter', <BorderOuterIcon key="outer" />],
                ['thick-outer', 'appBorderThickOuter', <BorderThickOuterIcon key="thick" />],
                ['top', 'appBorderTop', <BorderTopIcon key="top" />],
                ['bottom', 'appBorderBottom', <BorderBottomIcon key="bottom" />],
                ['left', 'appBorderLeft', <BorderLeftIcon key="left" />],
                ['right', 'appBorderRight', <BorderRightIcon key="right" />],
                ['none', 'appBorderNone', <BorderNoneIcon key="none" />],
              ] as const
            ).map(([edge, labelKey, icon]) => (
              <button
                key={edge}
                type="button"
                role="option"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => runMiniCommand(`border:${edge}:#000000`)}
              >
                <span className="menu-option-icon">{icon}</span>
                {t(labelKey)}
              </button>
            ))}
          </div>
        ),
      },
      {
        kind: 'color',
        id: 'mini-fill',
        label: t('appFillColor'),
        icon: <ToolSymbol symbol="◧" />,
        swatchColor: selectionFormat?.fillColor ?? miniFillColor,
        expanded: miniPopover === 'fill',
        onClick: () => setMiniPopover((prev) => (prev === 'fill' ? null : 'fill')),
        renderPopover: () => (
          <div className="sheets-color-pop ui-motion-pop">
            <ColorPicker
              value={selectionFormat?.fillColor ?? miniFillColor}
              strings={{
                auto: t('dlgFcNoFill'),
                themeColors: t('appThemeColors'),
                standardColors: t('appStandardColors'),
                moreColors: t('appMoreColors'),
              }}
              onPick={(hex) => {
                if (hex) setMiniFillColor(hex)
                runMiniCommand(hex ? `fill:${hex}` : 'fill:none')
              }}
            />
          </div>
        ),
      },
      {
        kind: 'color',
        id: 'mini-font-color',
        label: t('appFontColor'),
        text: 'A',
        swatchColor: selectionFormat?.fontColor ?? miniFontColor,
        expanded: miniPopover === 'font',
        onClick: () => setMiniPopover((prev) => (prev === 'font' ? null : 'font')),
        renderPopover: () => (
          <div className="sheets-color-pop ui-motion-pop">
            <ColorPicker
              value={selectionFormat?.fontColor ?? miniFontColor}
              strings={{
                auto: t('appAutomaticColor'),
                themeColors: t('appThemeColors'),
                standardColors: t('appStandardColors'),
                moreColors: t('appMoreColors'),
              }}
              onPick={(hex) => {
                setMiniFontColor(hex ?? '#000000')
                runMiniCommand(hex ? `font-color:${hex}` : 'font-color:auto')
              }}
            />
          </div>
        ),
      },
      { kind: 'separator', id: 'mini-sep-2' },
      {
        id: 'mini-format-painter',
        label: t('appFormatPainter'),
        icon: <ToolSymbol symbol="🖌" />,
        active: formatPainterActive,
        onClick: () => runMiniCommand('format-painter'),
      },
    ],
    [
      {
        id: 'mini-align-left',
        label: t('appAlignLeft'),
        icon: <ToolSymbol symbol="≡" />,
        active: miniAlignEcho.horizontal === 'left',
        onClick: () => runMiniCommand('align:left'),
      },
      {
        id: 'mini-align-center',
        label: t('appAlignCenter'),
        icon: <ToolSymbol symbol="≣" />,
        active: miniAlignEcho.horizontal === 'center',
        onClick: () => runMiniCommand('align:center'),
      },
      {
        id: 'mini-align-right',
        label: t('appAlignRight'),
        icon: <ToolSymbol symbol="☰" />,
        active: miniAlignEcho.horizontal === 'right',
        onClick: () => runMiniCommand('align:right'),
      },
      { kind: 'separator', id: 'mini-sep-3' },
      {
        id: 'mini-currency',
        label: t('appCurrency'),
        text: regionalCurrency().symbol,
        onClick: () => runMiniCommand(`format:${ribbonAccountingStyle()}`),
      },
      {
        id: 'mini-percent',
        label: t('appPercentTitle'),
        text: '%',
        onClick: () => runMiniCommand(`format:${PERCENT_STYLE}`),
      },
      {
        id: 'mini-comma',
        label: t('appThousands'),
        text: ',',
        onClick: () => runMiniCommand(`format:${COMMA_STYLE}`),
      },
      {
        id: 'mini-dec-inc',
        label: t('appIncreaseDecimal'),
        text: '.0+',
        onClick: () => runMiniCommand('decimal-inc'),
      },
      {
        id: 'mini-dec-dec',
        label: t('appDecreaseDecimal'),
        text: '.0−',
        onClick: () => runMiniCommand('decimal-dec'),
      },
    ],
  ]

  return (
    <main
      className="app-shell copilot-collapsed copilot-off"
      inert={openingWorkbook}
      aria-busy={openingWorkbook}
    >
      <header className={`excel-header ribbon-shell ${collapse.rootClass}`} ref={collapse.rootRef}>
        <nav
          ref={ribbonTabsRef}
          className={`ribbon-tabs ${IN_TAB ? '' : IS_MAC ? 'ribbon-tabs-mac' : 'ribbon-tabs-win'}`}
          aria-label={t('appScopeWorkbook')}
          onDoubleClick={collapse.onTabsDoubleClick}
        >
          {!IS_MAC && (
            <div ref={fileMenuWrapRef} className="file-tab-wrap">
              <button
                type="button"
                className={`ribbon-tab-file ${fileMenuOpen ? 'open' : ''}`}
                style={{ position: 'relative' }}
                aria-haspopup="menu"
                aria-expanded={fileMenuOpen}
                onClick={() => setFileMenuOpen((v) => !v)}
              >
                {t('appTabFile')}
                <KeyTipBadge
                  tip="F"
                  visible={keyTips.isTipVisible('root', 'F')}
                  prefix={keyTips.prefix}
                />
              </button>
              {fileMenuPresence.present && (
                <div
                  className="file-menu ui-motion-pop"
                  data-state={fileMenuPresence.dataState}
                  aria-hidden={fileMenuPresence.closing || undefined}
                  role="menu"
                >
                  {onNewWorkbook && (
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setFileMenuOpen(false)
                        onNewWorkbook()
                      }}
                    >
                      {t('appFileNew')} <span className="file-menu-key">Ctrl+N</span>
                    </button>
                  )}
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setFileMenuOpen(false)
                      onOpenWorkbook()
                    }}
                  >
                    {t('appFileOpen')} <span className="file-menu-key">Ctrl+O</span>
                  </button>
                  {onListTemplates && onCreateFromTemplate && (
                    <button
                      type="button"
                      role="menuitem"
                      data-testid="file-menu-new-from-template"
                      onClick={() => {
                        setFileMenuOpen(false)
                        openTemplateGallery()
                      }}
                    >
                      {t('appNewFromTemplate')}
                    </button>
                  )}
                  <button
                    type="button"
                    role="menuitem"
                    disabled={!canSave}
                    onClick={() => {
                      setFileMenuOpen(false)
                      onSave()
                    }}
                  >
                    {t('appFileSave')} <span className="file-menu-key">Ctrl+S</span>
                  </button>
                  <button
                    type="button"
                    role="menuitem"
                    disabled={!canSaveAs}
                    onClick={() => {
                      setFileMenuOpen(false)
                      onSaveAs()
                    }}
                  >
                    {t('appSaveAs')} <span className="file-menu-key">F12</span>
                  </button>
                  {onSaveAsTemplate && (
                    <button
                      type="button"
                      role="menuitem"
                      data-testid="file-menu-save-as-template"
                      disabled={!canSaveAs}
                      onClick={() => {
                        setFileMenuOpen(false)
                        void onSaveAsTemplate()
                      }}
                    >
                      {t('appSaveAsTemplate')}
                    </button>
                  )}
                  <div className="file-menu-sep" role="separator" />
                  {onExportPdf && (
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setFileMenuOpen(false)
                        onExportPdf()
                      }}
                    >
                      {t('appExportPdfTitle')}
                    </button>
                  )}
                  {onExportCsv && (
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setFileMenuOpen(false)
                        onExportCsv()
                      }}
                    >
                      {t('appFileExportCsv')}
                    </button>
                  )}
                  {onPrint && (
                    <>
                      <div className="file-menu-sep" role="separator" />
                      <button
                        type="button"
                        role="menuitem"
                        onClick={() => {
                          setFileMenuOpen(false)
                          onPrint()
                        }}
                      >
                        {t('appFilePrint')} <span className="file-menu-key">Ctrl+P</span>
                      </button>
                    </>
                  )}
                </div>
              )}
            </div>
          )}
          <QatBar
            commands={qatCommands}
            pinnedIds={qatPrefs.pinnedIds}
            onTogglePin={qatPrefs.togglePinned}
            onResetPins={qatPrefs.reset}
            undoStack={undoStack ?? []}
            redoStack={redoStack ?? []}
            canUndo={canUndo}
            canRedo={canRedo}
            onUndo={(steps) => onUndo(steps)}
            onRedo={(steps) => onRedo(steps)}
            undoKeyTip="2"
            redoKeyTip="3"
            showKeyTips={keyTips.active && keyTips.level === 0}
            keyTipPrefix={keyTips.prefix}
            labels={{
              undo: t('appUndo'),
              redo: t('appRedo'),
              undoHistory: t('appQatUndoHistory'),
              redoHistory: t('appQatRedoHistory'),
              customize: t('appQatCustomize'),
              customizeHeader: t('appQatCustomize'),
              resetDefault: t('appQatResetDefault'),
              toolbarAriaLabel: t('appQatToolbarAria'),
            }}
          />
          <label
            className={`autosave-toggle ${autoSave ? 'on' : ''}`}
            data-tip={t('appAutoSaveTip')}
          >
            <span className="autosave-knob" />
            <span className="autosave-text">{t('appAutoSave')}</span>
            <input
              type="checkbox"
              checked={autoSave}
              onChange={(e) => onAutoSaveChange(e.target.checked)}
            />
          </label>
          <span className="qa-sep" aria-hidden="true" />
          <span ref={ribbonTrackBgRef} className="ribbon-tabs-track-bg" aria-hidden="true" />
          <span ref={ribbonTabHoverRef} className="ribbon-tab-hover-indicator" aria-hidden="true" />
          <span
            ref={ribbonTabActiveRef}
            className={`ribbon-tab-active-indicator${activeTabIsContextual ? ' is-contextual' : ''}`}
            aria-hidden="true"
          />
          {visibleTabs.map((tab) => {
            const tabTip = TAB_KEYTIP[tab]
            return (
              <button
                data-ribbon-tab={tab}
                className={`${collapse.tabClass(tab === activeTab)} ${CONTEXTUAL_TABS.includes(tab) ? 'contextual' : ''}`}
                data-tip={collapse.tabTip(tab === activeTab)}
                key={tab}
                onClick={() => collapse.onTabClick(tab, activeTab, setActiveTab)}
              >
                {t(TAB_LABEL[tab])}
                {tabTip ? (
                  <KeyTipBadge
                    tip={tabTip}
                    visible={keyTips.isTipVisible('root', tabTip)}
                    prefix={keyTips.prefix}
                  />
                ) : null}
              </button>
            )
          })}
          <span className="ribbon-tabs-spacer" />
          <CommandSearchBox
            commands={searchCommandsList}
            placeholder={t('appSearchCommandsPlaceholder')}
            emptyMessage={t('appSearchCommandsEmpty')}
            ariaLabel={t('appSearchCommandsAria')}
            recentIds={recentCommandIds}
            onExecute={recordRecentCommand}
          />
          <span className="workbook-status" role="status" aria-live="polite">
            {statusMessage}
          </span>
        </nav>

        <Ribbon
          activeTab={activeTab}
          keyTips={keyTips}
          onOpenFormatCells={openFormatCellsAt}
          onOpenPageSetup={openPageSetupLauncher}
          selectionFormat={selectionFormat}
          defaultFontFamily={defaultFontFamily}
          formatPainterActive={formatPainterActive}
          sheetProtected={onGetSheetProtection()?.protected ?? null}
          workbookProtected={onGetWorkbookProtection()}
          passwordProtected={passwordProtected}
          spellcheckOn={spellcheckOn}
          formulaBarVisible={formulaBarVisible}
          crossHighlightVisible={crossHighlightVisible}
          splitActive={splitActive}
          pageLayoutView={pageLayoutView}
          showRuler={showRuler}
          zoomPercent={zoomPercent}
          pageLayout={pageLayout}
          selectedChart={selectedChart}
          selectedShape={selectedShape}
          selectedTable={selectedTable}
          outlineSummary={outlineSummary}
          onListNames={() => {
            // Names scoped to another sheet resolve to #NAME? here; only
            // workbook-scoped and active-sheet names are usable in a formula.
            const data = onGetDefinedNames()
            return data.names
              .filter(
                (entry) => entry.scopeSheetId === null || entry.scopeSheetId === data.activeSheetId,
              )
              .map((entry) => entry.name)
          }}
          calcMode={effectiveCalcMode}
          iterativeCalcEnabled={iterativeCalc?.enabled === true}
          queryConnections={queryConnections}
          showFormulas={showFormulas}
          onRefreshPivot={onRefreshPivot}
          onIsSelectionInPivot={onIsSelectionInPivot}
          onCommand={dispatchCommand}
        />
        <RibbonEdgeScroll />
      </header>

      <div className="sheet-body">
        <div className="sheet-workspace">
          <div className="sheet-main">
            <section className="workbook-area">
              <div id="univer-container" className="spreadsheet" />
              {pageLayoutView && (
                <PageLayoutView
                  result={pageLayoutResult}
                  zoomPercent={zoomPercent}
                  showRuler={showRuler}
                  showGridlines={pageLayout.showGridlines}
                  activeCell={pageLayoutActiveCell}
                  getCanvas={onGetGridCanvas}
                  onSelectCell={onPageLayoutSelectCell}
                  onOpenCell={onPageLayoutOpenCell}
                  onEditHeaderFooter={() => setShowHeaderFooter(true)}
                  {...(onPageLayoutCommitCell ? { onCommitCell: onPageLayoutCommitCell } : {})}
                  {...(onPageLayoutGetCellEditValue
                    ? { getCellEditValue: onPageLayoutGetCellEditValue }
                    : {})}
                  headerFooter={pageLayoutHeaderFooter}
                  {...(onPageLayoutCommitHeaderFooter
                    ? { onCommitHeaderFooter: onPageLayoutCommitHeaderFooter }
                    : {})}
                />
              )}
              {emptyCsvNoticePresence.present && (
                <div
                  className="csv-empty-notice ui-motion-toast ui-motion-toast--top"
                  data-state={emptyCsvNoticePresence.dataState}
                  aria-hidden={emptyCsvNoticePresence.closing || undefined}
                  role="status"
                >
                  <span>{t('appCsvEmpty')}</span>
                  <button type="button" onClick={onOpenWorkbook}>
                    {t('appOpenWorkbookTitle')}
                  </button>
                  <button
                    type="button"
                    className="csv-empty-notice-close"
                    aria-label={t('appClose')}
                    onClick={onDismissEmptyCsvNotice}
                  >
                    ×
                  </button>
                </div>
              )}
            </section>

            <footer className="status-bar" onContextMenu={openStatsMenu}>
              <div className="status-left">
                <span className="status-mode">{t(CELL_MODE_LABEL[cellMode])}</span>
                {selectionMode !== 'none' && (
                  <span className="status-flag" data-testid="status-selection-mode" role="status">
                    {t(
                      selectionMode === 'extend' ? 'appModeExtendSelection' : 'appModeAddSelection',
                    )}
                  </span>
                )}
                {/* Formula view is per sheet and survives a save, so a sheet can
                  open showing formulas instead of values. Say so in the status
                  bar: the one-off toast that announced the switch is gone by
                  the time anyone notices, and the sheet looks broken. */}
                {showFormulas && (
                  <span className="status-flag" role="status" title={t('appShowingFormulas')}>
                    {t('appShowingFormulasActive')}
                  </span>
                )}
                <span className="status-msg">{statusMessage}</span>
              </div>
              <div className="status-right">
                {/* One-of-N view switcher, so it is a radiogroup rather than a
                  second set of buttons named like the View tab's. */}
                <SpringTabTrack
                  className="view-switch"
                  role="radiogroup"
                  aria-label={t('appGroupWorkbookViews')}
                  activeKey={activeWorkbookView}
                  axis="x"
                  activePreset="segmented"
                  hoverPreset="tabHover"
                  itemSelector=".view-btn"
                  skipSelector="[aria-checked='true']"
                  hoverClassName="view-switch-hover-indicator"
                  activeClassName="view-switch-active-indicator"
                >
                  <button
                    className="view-btn"
                    role="radio"
                    data-spring-key="normal"
                    data-tip={t('appNormalViewTip')}
                    aria-label={t('appNormalViewTip')}
                    aria-checked={!pageLayoutView && pageLayout.pageBreakPreview !== true}
                    onClick={() => onCommand('view-normal')}
                  >
                    ▦
                  </button>
                  <button
                    className="view-btn"
                    role="radio"
                    data-spring-key="page-layout"
                    data-tip={t('appPageLayoutViewTitle')}
                    aria-label={t('appPageLayoutViewTitle')}
                    aria-checked={pageLayoutView}
                    onClick={() => onCommand('view-page-layout')}
                  >
                    ▤
                  </button>
                  <button
                    className="view-btn"
                    role="radio"
                    data-spring-key="page-break"
                    data-tip={t('appPageBreakPreviewTip')}
                    aria-label={t('appPageBreakPreviewTip')}
                    aria-checked={!pageLayoutView && pageLayout.pageBreakPreview === true}
                    onClick={() => onCommand('view-page-break-preview')}
                  >
                    ┆
                  </button>
                </SpringTabTrack>
                <button
                  className="zoom-btn"
                  data-tip={t('appZoomOut')}
                  aria-label={t('appZoomOut')}
                  onClick={() => onCommand('zoom-out')}
                >
                  <svg
                    width="12"
                    height="12"
                    viewBox="0 0 12 12"
                    fill="none"
                    stroke="currentColor"
                    strokeWidth="1.5"
                    strokeLinecap="round"
                    aria-hidden="true"
                  >
                    <line x1="2.5" y1="6" x2="9.5" y2="6" />
                  </svg>
                </button>
                <span className="zoom-slider-wrap">
                  <input
                    className="zoom-slider"
                    type="range"
                    min={SHEET_ZOOM_MIN}
                    max={SHEET_ZOOM_MAX}
                    step={1}
                    value={clampZoomPercent(zoomPercent)}
                    onChange={(event) => onCommand(`zoom:${event.target.value}`)}
                  />
                </span>
                <button
                  className="zoom-btn"
                  data-tip={t('appZoomIn')}
                  aria-label={t('appZoomIn')}
                  onClick={() => onCommand('zoom-in')}
                >
                  <svg
                    width="12"
                    height="12"
                    viewBox="0 0 12 12"
                    fill="none"
                    stroke="currentColor"
                    strokeWidth="1.5"
                    strokeLinecap="round"
                    aria-hidden="true"
                  >
                    <line x1="6" y1="2.5" x2="6" y2="9.5" />
                    <line x1="2.5" y1="6" x2="9.5" y2="6" />
                  </svg>
                </button>
                <button
                  className="zoom-value"
                  data-tip={t('appZoomLevel')}
                  aria-label={t('appZoomLevel')}
                  onClick={() => setShowZoomDialog(true)}
                >
                  {zoomPercent}%
                </button>
              </div>
            </footer>
            {statsMenuPresence.present && shownStatsMenuAt && (
              <StatusBarStatsMenu
                at={shownStatsMenuAt}
                dataState={statsMenuPresence.dataState}
                enabled={statusBarFuncs}
                onToggle={onToggleStatusBarFunc}
                onClose={() => setStatsMenuAt(null)}
              />
            )}
          </div>
          <div className="sheets-right-dock">
            <SheetsRightDrawer open={pivotPane !== null} width={292}>
              {shownPivotPane && (
                <PivotFieldPane
                  fields={shownPivotPane.seed.fields}
                  model={shownPivotPane.model}
                  deferred={shownPivotPane.deferred}
                  dirty={shownPivotPane.dirty}
                  error={shownPivotPane.error}
                  onModelChange={(model) =>
                    setPivotPane((prev) =>
                      prev
                        ? prev.deferred
                          ? { ...prev, model, dirty: true, error: null }
                          : applyPivotModel(prev, model)
                        : null,
                    )
                  }
                  onDeferredChange={(deferred) =>
                    setPivotPane((prev) =>
                      prev
                        ? !deferred && prev.dirty
                          ? { ...applyPivotModel(prev, prev.model), deferred }
                          : { ...prev, deferred }
                        : null,
                    )
                  }
                  onUpdate={() =>
                    setPivotPane((prev) => (prev ? applyPivotModel(prev, prev.model) : null))
                  }
                  onGetFieldMembers={onGetPivotFieldMembers}
                  onClose={() => {
                    if (pivotPane) dismissedPivotRef.current = pivotPane.seed.key
                    setPivotPane(null)
                  }}
                />
              )}
            </SheetsRightDrawer>
            {rightPanes}
          </div>
        </div>
      </div>
      <MiniToolbar
        open={miniToolbarAnchor !== null}
        anchorRect={miniToolbarAnchor}
        rows={miniToolbarRows}
        onDismiss={dismissMiniToolbar}
        align="start"
        gap={10}
      />
      {formatCellsTab !== null && (
        <FormatCellsDialog
          selectionFormat={selectionFormat}
          anchorValue={onGetAnchorValue()}
          onCommand={onCommand}
          onClose={() => setFormatCellsTab(null)}
        />
      )}
      {axisSizeTarget && (
        <AxisSizeDialog
          axis={axisSizeTarget}
          onCommand={onCommand}
          onClose={() => setAxisSizeTarget(null)}
        />
      )}
      {showLinkDialog && (
        <LinkDialog
          currentTarget={selectionFormat?.link ?? null}
          onCommand={onCommand}
          onClose={() => setShowLinkDialog(false)}
        />
      )}
      {chartTextTarget && selectedChart && (
        <ChartTextDialog
          target={chartTextTarget}
          initial={
            chartTextTarget === 'title'
              ? selectedChart.title
              : ((chartTextTarget === 'axis-category'
                  ? selectedChart.axisTitles?.category
                  : selectedChart.axisTitles?.value) ?? '')
          }
          onCommand={onCommand}
          onClose={() => setChartTextTarget(null)}
        />
      )}
      {showSortDialog &&
        (() => {
          const sortCtx = onGetCustomSortContext()
          return (
            <CustomSortDialog
              columns={sortCtx.columns}
              rows={sortCtx.rows}
              onApply={onApplyCustomSort}
              onClose={() => setShowSortDialog(false)}
            />
          )
        })()}
      {showDedupeDialog && (
        <RemoveDuplicatesDialog onCommand={onCommand} onClose={() => setShowDedupeDialog(false)} />
      )}
      {showCreateTable && (
        <TableRangeDialog
          title={t('appCreateTable')}
          note={t('appCreateTableWhere')}
          initialRange={onGetCreateTableRange()}
          headersOption
          onSubmit={(range, headers) => dispatchCommand(`table-create:${range}:${headers ? 1 : 0}`)}
          onClose={() => setShowCreateTable(false)}
        />
      )}
      {showResizeTable && selectedTable && (
        <TableRangeDialog
          title={t('appResizeTable')}
          note={t('appResizeTableNote')}
          initialRange={selectedTable.rangeA1}
          onSubmit={(range) => onCommand(`table-resize:${range}`)}
          onClose={() => setShowResizeTable(false)}
        />
      )}
      {showNameManager &&
        (() => {
          const data = onGetDefinedNames()
          return (
            <NameManagerDialog
              names={data.names}
              sheets={data.sheets}
              onAction={onDefinedNameAction}
              onClose={() => setShowNameManager(false)}
            />
          )
        })()}
      {showPivotDialog &&
        (() => {
          const sourceRange = onGetSourceRange()
          return (
            <PivotDialog
              hasFields={onGetPivotFields(sourceRange).length > 0}
              sourceRange={sourceRange}
              onCreate={(request) => {
                const failure = onCreatePivot(request)
                if (failure === null) openPivotPane()
                return failure
              }}
              onClose={() => setShowPivotDialog(false)}
            />
          )
        })()}
      {showFillSeries && (
        <FillSeriesDialog
          context={onGetFillSeriesContext()}
          defaultType={fillSeriesDefaultType(selectionFormat?.numberFormat)}
          onApply={onFillSeries}
          onClose={() => setShowFillSeries(false)}
        />
      )}
      {showGoalSeek && (
        <GoalSeekDialog
          initialSetCell={onGetActiveCell()}
          onSolve={onGoalSeek}
          onClose={() => setShowGoalSeek(false)}
        />
      )}
      {showDataTable && (
        <DataTableDialog
          initialRange={onGetDataTableRange()}
          onApply={onDataTable}
          onClose={() => setShowDataTable(false)}
        />
      )}
      {insertFunction !== null && (
        <InsertFunctionFlow
          functions={liveFunctions}
          target={insertFunction.target}
          initialCategory={insertFunction.category}
          host={functionArguments}
          onClose={() => setInsertFunction(null)}
        />
      )}
      {showSubtotalDialog && (
        <SubtotalDialog
          fields={onGetPivotFields()}
          onCreate={onCreateSubtotal}
          onClose={() => setShowSubtotalDialog(false)}
        />
      )}
      {showConsolidateDialog && (
        <ConsolidateDialog
          defaultReference={onGetConsolidateDefault()}
          targetLabel={onGetActiveCell()}
          onCreate={onCreateConsolidate}
          onClose={() => setShowConsolidateDialog(false)}
        />
      )}
      {showZoomDialog && (
        <ZoomDialog
          zoomPercent={zoomPercent}
          onCommand={onCommand}
          onClose={() => setShowZoomDialog(false)}
        />
      )}
      {pasteSpecialSource && (
        <PasteSpecialDialog
          source={pasteSpecialSource}
          onApply={(options) => onPasteSpecial(pasteSpecialSource, options)}
          onClose={() => setPasteSpecialSource(null)}
        />
      )}
      {showQueries && (
        <QueriesDialog
          load={onReadWorkbookQueries}
          onGo={onGoToReference}
          refreshable={queryConnections}
          onRefresh={(connectionId) => onCommand(`query-refresh:${connectionId}`)}
          onClose={() => setShowQueries(false)}
        />
      )}
      {showGoTo && (
        <GoToDialog
          names={onListDefinedNames()}
          onGo={onGoToReference}
          onGoToSpecial={onGoToSpecial}
          onClose={() => setShowGoTo(false)}
        />
      )}
      {protectSheetMode && (
        <ProtectSheetDialog
          mode={protectSheetMode}
          onProtect={onProtectSheet}
          onUnprotect={onUnprotectSheet}
          onClose={() => setProtectSheetMode(null)}
        />
      )}
      {showAllowEditRanges &&
        (() => {
          const snapshot = onGetProtectedRanges()
          return (
            <AllowEditRangesDialog
              ranges={
                snapshot.error === null
                  ? snapshot.ranges.map((range) => ({
                      name: range.name,
                      sqref: range.sqref,
                      hasPassword: range.hasPassword,
                      locked: range.hasPassword && range.password === undefined,
                    }))
                  : []
              }
              defaultRef={activeCellA1}
              onApply={(ranges) => {
                const failed = snapshot.error ?? onApplyProtectedRanges(ranges)
                return failed instanceof Promise ? failed : Promise.resolve(failed)
              }}
              onClose={() => setShowAllowEditRanges(false)}
            />
          )
        })()}
      {printHost && (
        <PrintDialog
          host={printHost}
          onClose={onClosePrint}
          onPageSetup={() => setShowHeaderFooter(true)}
          revision={printRevision}
        />
      )}
      {showHeaderFooter && (
        <HeaderFooterDialog
          initialHeader={pageLayout.header ?? null}
          initialFooter={pageLayout.footer ?? null}
          onApply={onApplyHeaderFooter}
          onClose={() => {
            setShowHeaderFooter(false)
            setPrintRevision((value) => value + 1)
          }}
        />
      )}
      {showIterativeCalc && (
        <IterativeCalcDialog
          settings={iterativeCalc ?? DEFAULT_ITERATIVE_CALC}
          onApply={(next) => onApplyIterativeCalc?.(next)}
          onClose={() => setShowIterativeCalc(false)}
        />
      )}
      {evaluateFormulaSeed && (
        <EvaluateFormulaDialog
          formula={evaluateFormulaSeed.formula}
          cellRef={evaluateFormulaSeed.cellRef}
          resolver={evaluateFormulaSeed.resolver}
          onClose={() => setEvaluateFormulaSeed(null)}
        />
      )}
      {showTemplateGallery && (
        <TemplateGalleryDialog
          templates={templateList}
          loading={templatesLoading}
          onSelect={(templateId) => {
            setShowTemplateGallery(false)
            void onCreateFromTemplate?.(templateId)
          }}
          onClose={() => setShowTemplateGallery(false)}
        />
      )}
      <SheetTabContextMenu
        actions={sheetTabActions}
        getSheetProtected={() => onGetSheetProtection()?.protected ?? null}
        getWorkbookLocked={onGetWorkbookProtection}
        onProtectSheet={() => dispatchCommand('sheet-protect')}
        {...(onSheetGroupChange ? { onGroupChange: onSheetGroupChange } : {})}
      />
    </main>
  )
}

function RemoveDuplicatesDialog({
  onCommand,
  onClose,
}: {
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [hasHeader, setHasHeader] = useState(true)
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog sort-dialog"
        role="dialog"
        {...modal}
        aria-label={t('appRemoveDuplicates')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t('appRemoveDuplicates')}</header>
        <div className="dialog-body">
          <p className="dialog-note">{t('appRemoveDuplicatesNote')}</p>
          <label className="sort-header-check">
            <input
              type="checkbox"
              checked={hasHeader}
              onChange={(event) => setHasHeader(event.target.checked)}
            />
            {t('appMyDataHasHeaders')}
          </label>
        </div>
        <footer className="dialog-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button
            className="primary"
            onClick={() => {
              onCommand(`remove-duplicates:${hasHeader ? 1 : 0}`)
              onClose()
            }}
          >
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

/// Table Name box: commits on Enter / blur, Esc restores.
function TableNameInput({
  name,
  onCommit,
}: {
  readonly name: string
  readonly onCommit: (name: string) => void
}): React.JSX.Element {
  const [value, setValue] = useState(name)
  // Escape blurs the box; the blur must then restore, not commit the stale text.
  const cancelledRef = useRef(false)
  const commit = (): void => {
    if (cancelledRef.current) {
      cancelledRef.current = false
      setValue(name)
      return
    }
    const next = value.trim()
    if (next.length > 0 && next !== name) onCommit(next)
    else setValue(name)
  }
  return (
    <input
      className="table-name-input"
      value={value}
      spellCheck={false}
      onChange={(event) => setValue(event.target.value)}
      onBlur={commit}
      onKeyDown={(event) => {
        if (event.key === 'Enter') {
          event.preventDefault()
          commit()
          event.currentTarget.blur()
        } else if (event.key === 'Escape') {
          cancelledRef.current = true
          setValue(name)
          event.currentTarget.blur()
        }
        event.stopPropagation()
      }}
    />
  )
}

/// Excel's Table Styles gallery: Light / Medium / Dark rows of swatches
/// drawn from the same palette rules the grid renders with.
function TableStyleGallery({
  current,
  onPick,
}: {
  readonly current: string | null
  readonly onPick: (style: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const wrapRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  const families: { family: TableStyleFamily; label: string }[] = [
    { family: 'Light', label: t('appTableStyleFamilyLight') },
    { family: 'Medium', label: t('appTableStyleFamilyMedium') },
    { family: 'Dark', label: t('appTableStyleFamilyDark') },
  ]
  const swatch = (style: string, label: string): React.JSX.Element => {
    const palette = builtinTablePalette(style, undefined)
    const rowFill = (index: number): string | undefined =>
      index % 2 === 0 ? palette.stripeFill : (palette.secondRowStripeFill ?? palette.wholeTableFill)
    return (
      <button
        key={style}
        className={`table-style-swatch ${current === style ? 'active' : ''}`}
        data-tip={label}
        onClick={() => {
          onPick(style)
          setOpen(false)
        }}
      >
        <span
          className="swatch-row header"
          style={{
            background: palette.headerFill,
            borderColor: palette.borderColor ?? palette.wholeTableBorderColor ?? palette.headerFill,
          }}
        >
          {[0, 1, 2].map((cell) => (
            <i key={cell} style={{ background: palette.headerFontColor }} />
          ))}
        </span>
        {[0, 1, 2, 3].map((row) => (
          <span
            key={row}
            className="swatch-row"
            style={{ background: rowFill(row), borderColor: palette.innerHorizontalBorderColor }}
          >
            {[0, 1, 2].map((cell) => (
              <i key={cell} style={{ background: palette.bodyFontColor }} />
            ))}
          </span>
        ))}
      </button>
    )
  }
  const currentLabel = (() => {
    const match = current ? /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(current) : null
    if (!match) return t('appGroupTableStyles')
    const family = families.find((entry) => entry.family === match[1])
    return `${family?.label ?? match[1]} ${match[2]}`
  })()
  return (
    <div className="table-style-gallery" ref={wrapRef}>
      <button
        className="styles-row as-button"
        data-tip={t('appTableStylesGalleryTip')}
        aria-haspopup="dialog"
        aria-expanded={open}
        onClick={() => setOpen((value) => !value)}
      >
        <ToolSymbol symbol="▦" />
        {currentLabel}
        <CaretIcon />
      </button>
      {presence.present && (
        <div
          className="table-style-panel ui-motion-pop"
          data-state={presence.dataState}
          aria-hidden={presence.closing || undefined}
          role="dialog"
          aria-label={t('appGroupTableStyles')}
        >
          {families.map(({ family, label }) => (
            <section key={family}>
              <header>{label}</header>
              <div className="table-style-grid">
                {tableStyleNames(family).map((style, index) =>
                  swatch(style, `${label} ${index + 1}`),
                )}
              </div>
            </section>
          ))}
        </div>
      )}
    </div>
  )
}

/// Create Table (Ctrl+T) / Resize Table: one range box, optionally the
/// "My table has headers" check.
function TableRangeDialog({
  title,
  note,
  initialRange,
  headersOption = false,
  onSubmit,
  onClose,
}: {
  readonly title: string
  readonly note: string
  readonly initialRange: string
  readonly headersOption?: boolean
  readonly onSubmit: (range: string, headers: boolean) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [range, setRange] = useState(initialRange)
  const [headers, setHeaders] = useState(true)
  const modal = useModalDialog(onClose)
  const submit = (): void => {
    if (range.trim().length === 0) return
    onSubmit(range.trim().toUpperCase(), headers)
    onClose()
  }
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog sort-dialog"
        role="dialog"
        {...modal}
        aria-label={title}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{title}</header>
        <div className="dialog-body">
          <p className="dialog-note">{note}</p>
          <input
            className="table-range-input"
            autoFocus
            value={range}
            spellCheck={false}
            onChange={(event) => setRange(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === 'Enter') submit()
            }}
          />
          {headersOption && (
            <label className="sort-header-check">
              <input
                type="checkbox"
                checked={headers}
                onChange={(event) => setHeaders(event.target.checked)}
              />
              {t('appMyTableHasHeaders')}
            </label>
          )}
        </div>
        <footer className="dialog-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button className="primary" onClick={submit}>
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

/// Chart Design → Add Chart Element text prompt (title / axis titles).
/// An empty axis title removes that axis title; an empty chart title blanks it.
function ChartTextDialog({
  target,
  initial,
  onCommand,
  onClose,
}: {
  readonly target: ChartTextTarget
  readonly initial: string
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [value, setValue] = useState(initial)
  const { heading, command } = CHART_TEXT_LABELS[target]
  const apply = (): void => {
    onCommand(`${command}:${value.trim()}`)
    onClose()
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog link-dialog"
        role="dialog"
        {...modal}
        aria-label={t(heading)}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t(heading)}</header>
        <div className="dialog-body">
          <label>
            {t(target === 'title' ? 'appTitleText' : 'appAxisTitleText')}
            <input
              autoFocus
              type="text"
              value={value}
              maxLength={255}
              onChange={(event) => setValue(event.target.value)}
              onKeyDown={(event) => {
                if (event.key === 'Enter') apply()
              }}
            />
          </label>
        </div>
        <footer className="dialog-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button className="primary" onClick={apply}>
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

/// Numeric row-height / column-width entry (Excel's Format → Row Height /
/// Column Width). Applies to the rows/columns of the current selection.
function AxisSizeDialog({
  axis,
  onCommand,
  onClose,
}: {
  readonly axis: 'row' | 'col'
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [value, setValue] = useState('')
  const max = axis === 'row' ? 409.5 : 255
  const parsed = Number(value.trim().replace(',', '.'))
  const valid = value.trim() !== '' && Number.isFinite(parsed) && parsed >= 0 && parsed <= max
  const apply = (): void => {
    if (!valid) return
    onCommand(`${axis === 'row' ? 'row-height' : 'col-width'}:${parsed}`)
    onClose()
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog link-dialog"
        role="dialog"
        {...modal}
        aria-label={t(axis === 'row' ? 'appRowHeight' : 'appColWidth')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t(axis === 'row' ? 'appRowHeight' : 'appColWidth')}</header>
        <div className="dialog-body">
          <label>
            {t(axis === 'row' ? 'appRowHeightLabel' : 'appColWidthLabel')}
            <input
              autoFocus
              type="text"
              inputMode="decimal"
              value={value}
              onChange={(event) => setValue(event.target.value)}
              onKeyDown={(event) => {
                if (event.key === 'Enter') apply()
              }}
            />
          </label>
        </div>
        <footer className="dialog-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button className="primary" disabled={!valid} onClick={apply}>
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

function LinkDialog({
  currentTarget,
  onCommand,
  onClose,
}: {
  readonly currentTarget: string | null
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [value, setValue] = useState(currentTarget ?? '')
  const apply = (): void => {
    if (value.trim()) onCommand(`link-set:${encodeURIComponent(value)}`)
    onClose()
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog link-dialog"
        role="dialog"
        {...modal}
        aria-label={t(currentTarget ? 'appEditLinkTitle' : 'appInsertLinkTitle')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t(currentTarget ? 'appEditLinkTitle' : 'appInsertLinkTitle')}</header>
        <div className="dialog-body">
          <label>
            {t('appLinkAddressLabel')}
            <input
              autoFocus
              type="text"
              value={value}
              placeholder={t('appLinkPlaceholder')}
              onChange={(event) => setValue(event.target.value)}
              onKeyDown={(event) => {
                if (event.key === 'Enter') apply()
              }}
            />
          </label>
        </div>
        <footer className="dialog-actions">
          {currentTarget && (
            <button
              onClick={() => {
                onCommand('link-remove')
                onClose()
              }}
            >
              {t('appRemoveLink')}
            </button>
          )}
          <button onClick={onClose}>{t('appCancel')}</button>
          <button className="primary" disabled={!value.trim()} onClick={apply}>
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

function Ribbon({
  activeTab,
  keyTips,
  onOpenFormatCells,
  onOpenPageSetup,
  selectionFormat,
  defaultFontFamily,
  formatPainterActive,
  sheetProtected,
  workbookProtected,
  passwordProtected,
  spellcheckOn,
  formulaBarVisible,
  crossHighlightVisible,
  splitActive,
  pageLayoutView,
  showRuler,
  zoomPercent,
  pageLayout,
  selectedChart,
  selectedShape,
  selectedTable,
  outlineSummary,
  onCommand,
  onListNames,
  calcMode,
  iterativeCalcEnabled,
  queryConnections,
  showFormulas,
  onRefreshPivot,
  onIsSelectionInPivot,
}: {
  readonly activeTab: RibbonTab
  readonly keyTips: UseKeyTipsResult
  readonly onOpenFormatCells: (tab: FormatCellsInitialTab) => void
  readonly onOpenPageSetup: () => void
  readonly selectionFormat: SelectionFormat | null
  readonly defaultFontFamily?: string | null | undefined
  readonly formatPainterActive: boolean
  readonly sheetProtected: boolean | null
  readonly workbookProtected: boolean | null
  readonly passwordProtected: boolean
  /// Spelling preference echo for the Review ▸ Proofing toggle.
  readonly spellcheckOn: boolean
  /// View > Show echo for the formula bar toggle (app-level, not per sheet).
  readonly formulaBarVisible: boolean
  readonly crossHighlightVisible: boolean
  readonly splitActive: boolean
  readonly pageLayoutView: boolean
  readonly showRuler: boolean
  readonly zoomPercent: number
  readonly pageLayout: PageLayoutEcho
  readonly selectedChart: SelectedChartRibbon | null
  readonly selectedShape: SelectedShapeRibbon | null
  readonly selectedTable: SelectedTableRibbon | null
  readonly outlineSummary: { below: boolean; right: boolean }
  readonly onCommand: (command: string) => void
  /// Formula view of the active sheet; the button reads as pressed.
  readonly showFormulas: boolean
  /** Defined names for the Use in Formula menu. */
  readonly onListNames: () => readonly string[]
  /** Active calculation mode (`auto`, `autoNoTable`, `manual`). */
  readonly calcMode: CalcMode
  /** True when iterative calculation is enabled for the workbook. */
  readonly iterativeCalcEnabled: boolean
  /** The workbook's refreshable web queries, listed under Data ▸ Get data. */
  readonly queryConnections: readonly QueryConnection[]
  readonly onRefreshPivot: () => string | null
  readonly onIsSelectionInPivot: () => boolean
}): React.JSX.Element {
  const { t, lang } = useI18n()
  const [fontColor, setFontColor] = useState('#C00000')
  const [fillColor, setFillColor] = useState('#FFF2CC')
  const [borderColor, setBorderColor] = useState('#000000')
  const { families: systemFontFamilies, load: loadSystemFonts } = useSystemFontFamilies()
  // the selection's alignment, pressed on the Alignment group as in Excel
  const alignEcho = alignmentEcho(selectionFormat)
  // Large menu button: a native select stretched invisibly over the tool,
  // each option carrying its full command string.
  const largeMenu = (
    label: string,
    symbol: string,
    title: string,
    options: readonly { value: string; label: string; keyTip?: string }[],
    // accessible name when the visible label is ambiguous (Cells › Insert
    // beside the Insert tab)
    ariaLabel = label,
    kt?: { readonly tip: string; readonly scope: string; readonly submenuScope?: string },
  ): React.JSX.Element => (
    <div className="ribbon-tool large" style={{ position: 'relative' }} data-tip={title}>
      <span className="tool-icon-row">
        <ToolSymbol symbol={symbol} />
        <CaretIcon />
      </span>
      <span>
        <strong>{label}</strong>
      </span>
      {kt && (
        <KeyTipBadge
          tip={kt.tip}
          visible={keyTips.isTipVisible(kt.scope, kt.tip)}
          prefix={keyTips.prefix}
        />
      )}
      <MenuSelect
        cover
        label={ariaLabel}
        options={options}
        onPick={onCommand}
        forceOpen={Boolean(kt?.submenuScope && keyTips.active && keyTips.scope === kt.submenuScope)}
        menuKeyTipScope={kt?.submenuScope}
        keyTips={keyTips}
      />
    </div>
  )
  if (activeTab === 'Chart Design') {
    const canConvert = Boolean(selectedChart?.convertible && selectedChart.canEdit)
    const canEditChart = Boolean(selectedChart?.canEdit)
    const labelValue = selectedChart?.isPie ? 'percent' : 'value'
    // ✓ mirrors the chart's current state (parsed from the file + pending
    // edits), so the menu reads as checked toggles.
    const activeLabels = selectedChart?.dataLabels ?? 'none'
    const activeLegend = selectedChart?.legend ?? 'none'
    const check = (on: boolean): string => (on ? ' ✓' : '')
    const elementOptions = [
      { value: 'chart-element-title', label: t('appChartElTitle') },
      ...(selectedChart?.hasAxes
        ? [
            {
              value: 'chart-element-axis-cat',
              label: t('appChartElAxisCat') + check(Boolean(selectedChart.axisTitles?.category)),
            },
            {
              value: 'chart-element-axis-val',
              label: t('appChartElAxisVal') + check(Boolean(selectedChart.axisTitles?.value)),
            },
          ]
        : []),
      ...(selectedChart?.canLabel
        ? [
            ...(selectedChart.isPie
              ? [
                  {
                    value: 'chart-labels:category-percent',
                    label:
                      t('appChartElLabelsNamePct') + check(activeLabels === 'category-percent'),
                  },
                ]
              : []),
            {
              value: `chart-labels:${labelValue}`,
              label:
                t(selectedChart.isPie ? 'appChartElLabelsPct' : 'appChartElLabelsValues') +
                check(activeLabels === labelValue),
            },
            {
              value: 'chart-labels:none',
              label: t('appChartElLabelsNone') + check(activeLabels === 'none'),
            },
          ]
        : []),
      {
        value: 'chart-legend:right',
        label: t('appChartElLegendRight') + check(activeLegend === 'right'),
      },
      {
        value: 'chart-legend:top',
        label: t('appChartElLegendTop') + check(activeLegend === 'top'),
      },
      {
        value: 'chart-legend:bottom',
        label: t('appChartElLegendBottom') + check(activeLegend === 'bottom'),
      },
      {
        value: 'chart-legend:left',
        label: t('appChartElLegendLeft') + check(activeLegend === 'left'),
      },
      {
        value: 'chart-legend:none',
        label: t('appChartElLegendNone') + check(activeLegend === 'none'),
      },
    ]
    const layoutLabels = t(selectedChart?.isPie ? 'appLayoutLabelsNamePct' : 'appLayoutLabelsValue')
    const layoutOptions = [
      { value: 'chart-layout:1', label: t('appLayout1', { labels: layoutLabels }) },
      { value: 'chart-layout:2', label: t('appLayout2', { labels: layoutLabels }) },
      { value: 'chart-layout:3', label: t('appLayout3') },
      { value: 'chart-layout:4', label: t('appLayout4', { labels: layoutLabels }) },
    ]
    const colorOptions = [
      { value: 'chart-colors:office', label: t('appColorsOffice') },
      { value: 'chart-colors:blue', label: t('appColorsBlue') },
      { value: 'chart-colors:green', label: t('appColorsGreen') },
      { value: 'chart-colors:warm', label: t('appColorsWarm') },
      { value: 'chart-colors:gray', label: t('appColorsGray') },
    ]
    const canRecolor =
      canEditChart &&
      ((selectedChart?.isPie ? selectedChart.categoryCount : selectedChart?.seriesCount) ?? 0) > 0
    const stackable =
      canEditChart && ['column', 'bar', 'line', 'area'].includes(selectedChart?.currentType ?? '')
    // 'standard' is how line/area spell side-by-side in OOXML.
    const activeGrouping =
      selectedChart?.grouping === 'stacked' || selectedChart?.grouping === 'percentStacked'
        ? selectedChart.grouping
        : 'clustered'
    const groupingOptions = [
      {
        value: 'chart-grouping:clustered',
        label: t('appGroupingClustered') + check(activeGrouping === 'clustered'),
      },
      {
        value: 'chart-grouping:stacked',
        label: t('appGroupingStacked') + check(activeGrouping === 'stacked'),
      },
      {
        value: 'chart-grouping:percentStacked',
        label: t('appGroupingPercent') + check(activeGrouping === 'percentStacked'),
      },
    ]
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupChartLayouts" label={t('appGroupChartLayouts')}>
          {canEditChart ? (
            largeMenu(t('appAddChartElement'), '📊', t('appAddChartElementTitle'), elementOptions)
          ) : (
            <RibbonButton
              large
              menu
              label={t('appAddChartElement')}
              detail={t('appSelectEditableChart')}
              symbol="📊"
              disabled
              onClick={() => {}}
            />
          )}
          {canEditChart ? (
            largeMenu(t('appQuickLayout'), '▦', t('appQuickLayoutTitle'), layoutOptions)
          ) : (
            <RibbonButton
              large
              menu
              label={t('appQuickLayout')}
              detail={t('appSelectEditableChart')}
              symbol="▦"
              disabled
              onClick={() => {}}
            />
          )}
          {canRecolor ? (
            largeMenu(
              t('appChangeColors'),
              '🎨',
              t(selectedChart?.isPie ? 'appRecolorSlices' : 'appRecolorSeries'),
              colorOptions,
            )
          ) : (
            <RibbonButton
              large
              label={t('appChangeColors')}
              detail={t('appSelectEditableChart')}
              symbol="🎨"
              disabled
              onClick={() => {}}
            />
          )}
        </RibbonGroup>
        <RibbonGroup id="appChangeChartType" label={t('appChangeChartType')}>
          {(
            [
              ['column', 'appChartColumn'],
              ['bar', 'appChartBar'],
              ['line', 'appChartLine'],
              ['area', 'appChartTypeArea'],
              ['pie', 'appChartPie'],
              ['doughnut', 'appChartDoughnut'],
            ] as const
          ).map(([type, labelKey]) => (
            <RibbonButton
              key={type}
              large
              label={t(labelKey)}
              detail={
                selectedChart?.currentType === type
                  ? t('appCurrentType')
                  : canConvert
                    ? t('appChangeChartType')
                    : t('appScatterKeepType')
              }
              symbol={type === 'line' || type === 'area' ? '🗠' : '📊'}
              active={selectedChart?.currentType === type}
              disabled={!canConvert}
              onClick={() => onCommand(`chart-type-${type}`)}
            />
          ))}
          {stackable
            ? largeMenu(t('appGroupingBtn'), '▤', t('appGroupingTitle'), groupingOptions)
            : null}
        </RibbonGroup>
        <RibbonGroup id="appGroupData" label={t('appGroupData')}>
          <RibbonButton
            large
            label={t('appSelectDataBtn')}
            detail={t('appSeriesNamesRanges')}
            symbol="📊"
            disabled={!canEditChart}
            onClick={() => onCommand('chart-select-data')}
          />
          <RibbonButton
            large
            label={t('appSwitchRowColumn')}
            detail={t('appSwitchRowColumnDetail')}
            symbol="⇄"
            disabled={!canEditChart || (selectedChart?.categoryCount ?? 0) === 0}
            onClick={() => onCommand('chart-switch-row-col')}
          />
          <RibbonButton
            large
            label={t('appFormatPane')}
            detail={t('appFormatPaneDetail')}
            symbol="🎨"
            disabled={!canEditChart}
            onClick={() => onCommand('chart-format-pane')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupChartActions" label={t('appGroupChartActions')}>
          <RibbonButton
            large
            label={t('appDeleteChart')}
            detail={selectedChart?.title ?? t('appRemoveFromSheet')}
            symbol="🗑"
            onClick={() => onCommand('chart-delete')}
          />
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Shape Format' || activeTab === 'Picture Format') {
    const paintSwatch = (color: string | undefined): string =>
      color === undefined || color === 'none' ? 'transparent' : color
    // No current paint: the glyph opens the palette instead of re-applying
    // a placeholder color.
    const hasPaint = (color: string | undefined): color is string =>
      color !== undefined && color !== 'none'
    const zOrder = (prefix: 'front' | 'back') => [
      {
        value: `visual:z:${prefix}`,
        label: t(prefix === 'front' ? 'appVisualBringToFront' : 'appVisualSendToBack'),
      },
      {
        value: `visual:z:${prefix === 'front' ? 'forward' : 'backward'}`,
        label: t(prefix === 'front' ? 'appVisualBringForward' : 'appVisualSendBackward'),
      },
    ]
    const alignOptions = [
      { value: 'visual:align:left', label: t('appVisualAlignLeft') },
      { value: 'visual:align:center', label: t('appVisualAlignCenter') },
      { value: 'visual:align:right', label: t('appVisualAlignRight') },
      { value: 'visual:align:top', label: t('appVisualAlignTop') },
      { value: 'visual:align:middle', label: t('appVisualAlignMiddle') },
      { value: 'visual:align:bottom', label: t('appVisualAlignBottom') },
      { value: 'visual:distribute:horizontal', label: t('appVisualDistributeH') },
      { value: 'visual:distribute:vertical', label: t('appVisualDistributeV') },
    ]
    const rotateOptions = [
      { value: 'visual:rotate:cw', label: t('appVisualRotateCw') },
      { value: 'visual:rotate:ccw', label: t('appVisualRotateCcw') },
      { value: 'visual:flip:v', label: t('appVisualFlipV') },
      { value: 'visual:flip:h', label: t('appVisualFlipH') },
    ]
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        {selectedShape && (
          <RibbonGroup id="appGroupShapeStyles" label={t('appGroupShapeStyles')}>
            <ColorDropdown
              label="Shape fill"
              data-tip={t('appShapeFill')}
              split={hasPaint(selectedShape.fillColor)}
              display={
                <span className="swatch-letter">
                  <ToolSymbol symbol="◧" />
                  <i style={{ background: paintSwatch(selectedShape.fillColor) }} />
                </span>
              }
              value={hasPaint(selectedShape.fillColor) ? selectedShape.fillColor : '#FFFFFF'}
              auto={t('dlgFcNoFill')}
              onPick={(hex) => onCommand(`shape-fill:${hex ?? 'none'}`)}
            />
            <ColorDropdown
              label="Shape outline"
              data-tip={t('appShapeOutline')}
              split={hasPaint(selectedShape.lineColor)}
              display={
                <span className="swatch-letter">
                  <ToolSymbol symbol="◻" />
                  <i style={{ background: paintSwatch(selectedShape.lineColor) }} />
                </span>
              }
              value={hasPaint(selectedShape.lineColor) ? selectedShape.lineColor : '#FFFFFF'}
              auto={t('appShapeNoOutline')}
              onPick={(hex) => onCommand(`shape-outline:${hex ?? 'none'}`)}
            />
            <RibbonButton
              large
              label={t('appDeleteShape')}
              detail={t('appRemoveFromSheet')}
              symbol="🗑"
              onClick={() => onCommand('shape-delete')}
            />
          </RibbonGroup>
        )}
        <RibbonGroup id="appGroupArrange" label={t('appGroupArrange')}>
          {largeMenu(t('appVisualBringToFront'), '⬆', t('appVisualBringToFront'), zOrder('front'))}
          {largeMenu(t('appVisualSendToBack'), '⬇', t('appVisualSendToBack'), zOrder('back'))}
          {largeMenu(t('appVisualAlign'), '⫴', t('appVisualAlignTitle'), alignOptions)}
          {largeMenu(t('appVisualRotate'), '⟳', t('appVisualRotateTitle'), rotateOptions)}
        </RibbonGroup>
        <RibbonGroup id="appGroupSize" label={t('appGroupSize')}>
          <RibbonButton
            large
            label={t('appVisualSizeProperties')}
            detail=""
            symbol="⤢"
            onClick={() => onCommand('visual:size')}
          />
          <RibbonButton
            large
            label={t('appVisualEditAltText')}
            detail=""
            symbol="Alt"
            onClick={() => onCommand('visual:alt-text')}
          />
        </RibbonGroup>
      </div>
    )
  }
  if (activeTab === 'Table Design') {
    const table = selectedTable
    const option = (key: TableOptionKey, label: string): React.JSX.Element => (
      <button
        className="check-item"
        data-tip={label}
        disabled={!table}
        onClick={() => onCommand(`table-option:${key}:${table?.[key] ? 0 : 1}`)}
      >
        <i className="check-box">{table?.[key] ? '\u2713' : ''}</i>
        {label}
      </button>
    )
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupTableProperties" label={t('appGroupTableProperties')}>
          <div className="row-stack table-name-field">
            <label className="table-name-label">{t('appTableNameLabel')}</label>
            <TableNameInput
              key={table?.key ?? ''}
              name={table?.name ?? ''}
              onCommit={(name) => onCommand(`table-rename:${name}`)}
            />
          </div>
          <RibbonButton
            large
            label={t('appResizeTable')}
            detail={table?.rangeA1 ?? ''}
            symbol="⤢"
            disabled={!table}
            onClick={() => onCommand('table-resize-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupTableTools" label={t('appGroupTableTools')}>
          <RibbonButton
            large
            label={t('appRemoveDuplicates')}
            detail={t('appInSelection')}
            symbol="⧉"
            onClick={() => onCommand('remove-duplicates-open')}
          />
          <RibbonButton
            large
            label={t('appConvertToRange')}
            detail={table?.name ?? ''}
            symbol="▦"
            disabled={!table}
            onClick={() => onCommand('table-convert-range')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupTableStyleOptions" label={t('appGroupTableStyleOptions')}>
          <div className="row-stack table-options">
            {option('headerRow', t('appTableOptHeaderRow'))}
            {option('totalsRow', t('appTableOptTotalRow'))}
            {option('bandedRows', t('appTableOptBandedRows'))}
          </div>
          <div className="row-stack table-options">
            {option('firstColumn', t('appTableOptFirstColumn'))}
            {option('lastColumn', t('appTableOptLastColumn'))}
            {option('bandedColumns', t('appTableOptBandedColumns'))}
          </div>
          <div className="row-stack table-options">
            {option('filterButton', t('appTableOptFilterButton'))}
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupTableStyles" label={t('appGroupTableStyles')}>
          <TableStyleGallery
            current={table?.style ?? null}
            onPick={(style) => onCommand(`table-style:${style}`)}
          />
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Insert') {
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupTables" label={t('appGroupTables')}>
          <RibbonButton
            large
            label={t('appPivotTable')}
            detail={t('appFromSelection')}
            symbol="⊞"
            keyTip="V"
            keyTipScope="Insert"
            keyTips={keyTips}
            onClick={() => onCommand('pivot-open')}
          />
          <RibbonButton
            large
            label={t('appEditPivotTable')}
            detail={t('appChangeFields')}
            symbol="⊞"
            onClick={() => onCommand('pivot-edit')}
          />
          <RibbonButton
            large
            label={t('appTableBtn')}
            detail={t('appRealExcelTable')}
            symbol="▦"
            keyTip="T"
            keyTipScope="Insert"
            keyTips={keyTips}
            onClick={() => onCommand('table-create-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupIllustrations" label={t('appGroupIllustrations')}>
          <RibbonButton
            large
            label={t('appPictures')}
            detail={t('appPictureTypes')}
            symbol="🖼"
            keyTip="P"
            keyTipScope="Insert"
            keyTips={keyTips}
            onClick={() => onCommand('insert-picture')}
          />
          <div className="row-stack">
            <span className="styles-row" data-tip={t('appInsertShapeTitle')}>
              <ToolSymbol symbol="◇" />
              {t('appShapes')}
              <CaretIcon />
              <ShapeGallerySelect
                label="Shapes"
                onPick={(prst) => onCommand(`insert-shape:${prst}`)}
              />
            </span>
            <button
              className="styles-row as-button"
              data-tip={t('appIcons')}
              onClick={() => onCommand('insert-icons')}
            >
              <ToolSymbol symbol="✧" />
              {t('appIcons')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appScreenshot')}
              onClick={() => onCommand('insert-screenshot')}
            >
              <ToolSymbol symbol="⧉" />
              {t('appScreenshot')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupCheckbox" label={t('appGroupCheckbox')}>
          <RibbonButton
            large
            label={t('appGroupCheckbox')}
            detail={t('appAtSelection')}
            symbol="☑"
            onClick={() => onCommand('insert-checkbox')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupCharts" label={t('appGroupCharts')}>
          <RibbonButton
            large
            label={t('appRecommendedCharts')}
            detail={t('appFromSelection')}
            symbol="📊"
            keyTip="R"
            keyTipScope="Insert"
            keyTips={keyTips}
            onClick={() => onCommand('recommended-charts-open')}
          />
          <div className="chart-grid">
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartColumn') })}
              aria-label={t('appChartGridTitle', { type: t('appChartColumn') })}
              onClick={() => onCommand('insert-chart:column')}
            >
              <ToolSymbol symbol="▮▬" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartBar') })}
              aria-label={t('appChartGridTitle', { type: t('appChartBar') })}
              onClick={() => onCommand('insert-chart:bar')}
            >
              <ToolSymbol symbol="▤" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartLine') })}
              aria-label={t('appChartGridTitle', { type: t('appChartLine') })}
              onClick={() => onCommand('insert-chart:line')}
            >
              <ToolSymbol symbol="📈" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartTypeArea') })}
              aria-label={t('appChartGridTitle', { type: t('appChartTypeArea') })}
              onClick={() => onCommand('insert-chart:area')}
            >
              <ToolSymbol symbol="◪" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartPie') })}
              aria-label={t('appChartGridTitle', { type: t('appChartPie') })}
              onClick={() => onCommand('insert-chart:pie')}
            >
              <ToolSymbol symbol="◔" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartScatter') })}
              aria-label={t('appChartGridTitle', { type: t('appChartScatter') })}
              onClick={() => onCommand('insert-chart:scatter')}
            >
              <ToolSymbol symbol="∴" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartRadar') })}
              aria-label={t('appChartGridTitle', { type: t('appChartRadar') })}
              onClick={() => onCommand('insert-chart:radar')}
            >
              <ToolSymbol symbol="✳" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartDoughnut') })}
              aria-label={t('appChartGridTitle', { type: t('appChartDoughnut') })}
              onClick={() => onCommand('insert-chart:doughnut')}
            >
              <ToolSymbol symbol="◍" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartCombo') })}
              aria-label={t('appChartGridTitle', { type: t('appChartCombo') })}
              onClick={() => onCommand('insert-chart:combo')}
            >
              <ToolSymbol symbol="𝄜" />
            </button>
          </div>
          {largeMenu(
            t('appPivotChart'),
            '🗠',
            onIsSelectionInPivot() ? t('appPivotChartHintIn') : t('appPivotChartHintOut'),
            [
              { value: 'insert-pivot-chart:column', label: t('appChartColumn') },
              { value: 'insert-pivot-chart:bar', label: t('appChartBar') },
              { value: 'insert-pivot-chart:line', label: t('appChartLine') },
              { value: 'insert-pivot-chart:pie', label: t('appChartPie') },
              { value: 'insert-pivot-chart:doughnut', label: t('appChartDoughnut') },
              { value: 'insert-pivot-chart:radar', label: t('appChartRadar') },
            ],
          )}
        </RibbonGroup>
        <RibbonGroup id="appGroupSparklines" label={t('appGroupSparklines')}>
          {largeMenu(t('appGroupSparklines'), '〜', t('appSparklinesTitle'), [
            { value: 'sparkline:line', label: t('appSparkLine') },
            { value: 'sparkline:column', label: t('appSparkColumn') },
            { value: 'sparkline:stacked', label: t('appSparkWinLoss') },
          ])}
        </RibbonGroup>
        <RibbonGroup id="appGroupFilters" label={t('appGroupFilters')}>
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={onIsSelectionInPivot() ? t('appSlicerHintIn') : t('appSlicerHintOut')}
              onClick={() => onCommand('slicer-open')}
            >
              <ToolSymbol symbol="▥" />
              {t('appSlicer')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={onIsSelectionInPivot() ? t('appTimelineHintIn') : t('appTimelineHintOut')}
              onClick={() => onCommand('timeline-open')}
            >
              <ToolSymbol symbol="🕒" />
              {t('appTimeline')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupLinks" label={t('appGroupLinks')}>
          <RibbonButton
            large
            label={t('appLink')}
            detail={t('appAtSelection')}
            symbol="🔗"
            keyTip="I"
            keyTipScope="Insert"
            keyTips={keyTips}
            onClick={() => onCommand('link-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupComments" label={t('appGroupComments')}>
          <RibbonButton
            large
            label={t('appNewComment')}
            detail={t('appAtSelection')}
            symbol="🗨"
            keyTip="C2"
            keyTipScope="Insert"
            keyTips={keyTips}
            onClick={() => onCommand('note-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupText" label={t('appGroupText')}>
          <RibbonButton
            large
            label={t('appTextBox')}
            detail={t('appAtSelection')}
            symbol="A"
            onClick={() => onCommand('insert-textbox')}
          />
          <RibbonButton
            large
            label={t('appHeaderFooter')}
            detail={t('appPrintedPages')}
            symbol="🗎"
            keyTip="HF"
            keyTipScope="Insert"
            keyTips={keyTips}
            onClick={() => onCommand('header-footer-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupSymbols" label={t('appGroupSymbols')}>
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appEquation')}
              onClick={() => onCommand('insert-equation')}
            >
              <ToolSymbol symbol="π" />
              {t('appEquation')}
            </button>
            <button
              className="styles-row as-button"
              style={{ position: 'relative' }}
              data-tip={t('appSymbol')}
              onClick={() => onCommand('insert-symbol')}
            >
              <ToolSymbol symbol="Ω" />
              {t('appSymbol')}
              <KeyTipBadge
                tip="U"
                visible={keyTips.isTipVisible('Insert', 'U')}
                prefix={keyTips.prefix}
              />
            </button>
          </div>
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Page Layout') {
    const fitOptions = (axis: 'width' | 'height') => {
      const current = String(
        (axis === 'width' ? pageLayout.fitToWidth : pageLayout.fitToHeight) ?? 0,
      )
      const options = [
        { value: '0', label: t('appFitAutomaticOption') },
        ...[1, 2, 3, 4, 5].map((pages) => ({
          value: String(pages),
          label: t(pages === 1 ? 'appFitPage1' : 'appFitPagesN', { count: pages }),
        })),
      ]
      return (
        <MenuSelect
          className="select-like compact"
          label={`Fit to ${axis}`}
          data-tip={axis === 'width' ? t('appWidth') : t('appHeight')}
          value={current}
          display={options.find((option) => option.value === current)?.label ?? current}
          options={options}
          onPick={(value) => onCommand(`page-layout:fit-${axis}:${value}`)}
        />
      )
    }
    const marginLabels = {
      normal: t('appMarginNormal'),
      wide: t('appMarginWide'),
      narrow: t('appMarginNarrow'),
    } as const
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupThemes" label={t('appGroupThemes')}>
          {largeMenu(
            t('appGroupThemes'),
            '🎨',
            t('appThemesTitle'),
            THEME_PRESETS.map((preset) => ({
              value: `page-layout:theme:${preset.id}`,
              label: preset.name,
            })),
          )}
          <div className="row-stack">
            <span className="styles-row" data-tip={t('appThemeColorsTitle')}>
              <ToolSymbol symbol="▤" />
              {t('appColors')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appColors')}
                options={COLOR_SCHEMES.map((scheme) => ({
                  value: `page-layout:theme-colors:${scheme.id}`,
                  label: scheme.name,
                }))}
                onPick={onCommand}
              />
            </span>
            <span className="styles-row" data-tip={t('appThemeFontsTitle')}>
              <ToolSymbol symbol="A" />
              {t('appFonts')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appFonts')}
                options={FONT_SCHEMES.map((scheme) => ({
                  value: `page-layout:theme-fonts:${scheme.id}`,
                  label: scheme.name,
                }))}
                onPick={onCommand}
              />
            </span>
          </div>
        </RibbonGroup>
        <RibbonGroup
          id="appGroupPageSetup"
          label={t('appGroupPageSetup')}
          onLauncher={onOpenPageSetup}
          launcherTip={t('appGroupPageSetup')}
        >
          {largeMenu(
            t('appMargins'),
            '⿴',
            t('appMarginsTitle', {
              value: pageLayout.margins ? marginLabels[pageLayout.margins] : t('appAsSavedInFile'),
            }),
            [
              { value: 'page-layout:margins:normal', label: t('appMarginNormal') },
              { value: 'page-layout:margins:wide', label: t('appMarginWide') },
              { value: 'page-layout:margins:narrow', label: t('appMarginNarrow') },
            ],
            undefined,
            { tip: 'M', scope: 'Page Layout' },
          )}
          {largeMenu(
            t('appOrientationLabel'),
            '⤢',
            t('appOrientationTitle', {
              value: pageLayout.orientation
                ? t(pageLayout.orientation === 'portrait' ? 'appPortrait' : 'appLandscape')
                : t('appAsSavedInFile'),
            }),
            [
              { value: 'page-layout:orientation:portrait', label: t('appPortrait'), keyTip: 'P' },
              {
                value: 'page-layout:orientation:landscape',
                label: t('appLandscape'),
                keyTip: 'L',
              },
            ],
            undefined,
            { tip: 'O', scope: 'Page Layout', submenuScope: 'PageLayout:Orientation' },
          )}
          {largeMenu(t('appSizeLabel'), '▭', t('appPaperSizeTitle'), [
            { value: 'page-layout:paper:1', label: 'Letter' },
            { value: 'page-layout:paper:5', label: 'Legal' },
            { value: 'page-layout:paper:3', label: 'Tabloid' },
            { value: 'page-layout:paper:7', label: 'Executive' },
            { value: 'page-layout:paper:8', label: 'A3' },
            { value: 'page-layout:paper:9', label: 'A4' },
            { value: 'page-layout:paper:11', label: 'A5' },
          ])}
          {largeMenu(
            t('appPrintArea'),
            '⬚',
            pageLayout.printArea
              ? t('appPrintAreaTitle', { area: pageLayout.printArea })
              : t('appPrintAreaFromSelection'),
            [
              { value: 'page-layout:print-area:set', label: t('appSetPrintArea') },
              { value: 'page-layout:print-area:clear', label: t('appClearPrintArea') },
            ],
            undefined,
            { tip: 'R', scope: 'Page Layout' },
          )}
          {largeMenu(
            t('appBreaks'),
            '┆',
            t('appBreaksTitle'),
            [
              { value: 'page-layout:breaks:insert', label: t('appInsertPageBreak') },
              { value: 'page-layout:breaks:remove', label: t('appRemovePageBreak') },
              { value: 'page-layout:breaks:reset', label: t('appResetAllPageBreaks') },
            ],
            undefined,
            { tip: 'B', scope: 'Page Layout' },
          )}
          {largeMenu(
            t('appPrintTitlesLabel'),
            '▤',
            pageLayout.printTitles
              ? t('appPrintTitlesTitle', { rows: pageLayout.printTitles })
              : t('appPrintTitlesHint'),
            [
              { value: 'page-layout:print-titles:first-row', label: t('appRepeatRow1') },
              { value: 'page-layout:print-titles:selection', label: t('appRepeatSelectedRows') },
              { value: 'page-layout:print-titles:clear', label: t('appClearPrintTitles') },
            ],
          )}
        </RibbonGroup>
        <RibbonGroup id="appGroupScaleToFit" label={t('appGroupScaleToFit')}>
          <div className="row-stack">
            <label className="styles-row" data-tip={t('appWidth')}>
              <ToolSymbol symbol="↔" />
              {t('appWidth')}:{fitOptions('width')}
            </label>
            <label className="styles-row" data-tip={t('appHeight')}>
              <ToolSymbol symbol="↕" />
              {t('appHeight')}:{fitOptions('height')}
            </label>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupSheetOptions" label={t('appGroupSheetOptions')} icon="☑">
          <div className="check-column">
            <span className="check-head">{t('appGridlines')}</span>
            <button
              className="check-item"
              style={{ position: 'relative' }}
              data-tip={t('appGridlines')}
              onClick={() => onCommand('toggle-gridlines')}
            >
              <i className="check-box">{pageLayout.showGridlines ? '✓' : ''}</i>
              {t('appViewCheck')}
              <KeyTipBadge
                tip="VG"
                visible={keyTips.isTipVisible('Page Layout', 'VG')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              className="check-item"
              data-tip={t('appPrintGridlinesTitle')}
              onClick={() =>
                onCommand(`page-layout:print-gridlines:${pageLayout.printGridlines ? '0' : '1'}`)
              }
            >
              <i className="check-box">{pageLayout.printGridlines ? '✓' : ''}</i>
              {t('appPrintCheck')}
            </button>
          </div>
          <div className="check-column">
            <span className="check-head">{t('appHeadings')}</span>
            <button
              className="check-item"
              style={{ position: 'relative' }}
              data-tip={t('appHeadings')}
              onClick={() => onCommand('toggle-headings')}
            >
              <i className="check-box">{pageLayout.showHeadings ? '✓' : ''}</i>
              {t('appViewCheck')}
              <KeyTipBadge
                tip="VH"
                visible={keyTips.isTipVisible('Page Layout', 'VH')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              className="check-item"
              data-tip={t('appPrintHeadingsTitle')}
              onClick={() =>
                onCommand(`page-layout:print-headings:${pageLayout.printHeadings ? '0' : '1'}`)
              }
            >
              <i className="check-box">{pageLayout.printHeadings ? '✓' : ''}</i>
              {t('appPrintCheck')}
            </button>
          </div>
          <div className="check-column">
            <button
              className="check-item"
              data-tip={t('appRightToLeft')}
              onClick={() => onCommand('toggle-right-to-left')}
            >
              <i className="check-box">{pageLayout.rightToLeft ? '✓' : ''}</i>
              {t('appSheetRightToLeft')}
            </button>
          </div>
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Formulas') {
    const definedNames = onListNames()
    // Category buttons all open the same catalog dialog; the per-category
    // menus funnel into Insert Function.
    // Each button opens the catalog filtered to its own category; 'All'
    // for the ones the catalog has no counterpart for (Recently Used / More Functions).
    const functionCategory = (label: string, symbol: string, category: string) => (
      <RibbonButton
        large
        menu
        label={label}
        detail={category === 'All' ? t('appBrowseCatalog') : t('appBrowseCatalogFiltered')}
        symbol={symbol}
        onClick={() => onCommand(`insert-function-open:${category}`)}
      />
    )
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupFunctionLibrary" label={t('appGroupFunctionLibrary')}>
          <RibbonButton
            large
            label={t('appInsertFunction')}
            detail={t('appBrowseCatalog')}
            symbol="ƒx"
            keyTip="F"
            keyTipScope="Formulas"
            keyTips={keyTips}
            onClick={() => onCommand('insert-function-open')}
          />
          <div
            className="ribbon-tool large"
            style={{ position: 'relative' }}
            data-tip={t('appAutoSumTitle')}
          >
            <span className="tool-icon-row">
              <ToolSymbol symbol="Σ" />
              <CaretIcon />
            </span>
            <span>
              <strong>{t('appAutoSum')}</strong>
            </span>
            <KeyTipBadge
              tip="U"
              visible={keyTips.isTipVisible('Formulas', 'U')}
              prefix={keyTips.prefix}
            />
            <MenuSelect
              cover
              label="AutoSum"
              options={autoSumOptions(t)}
              onPick={(value) => onCommand(`autofn:${value}`)}
            />
          </div>
          {functionCategory(t('appFnCatRecentlyUsed'), '🕘', 'All')}
          {functionCategory(t('appFnCatFinancial'), '$', 'Financial')}
          {functionCategory(t('appFnCatLogical'), '?', 'Logical')}
          {functionCategory(t('appFnCatText'), 'A', 'Text')}
          {functionCategory(t('appFnCatDateTime'), '🕐', 'Date & Time')}
          {functionCategory(t('appFnCatLookup'), '🔍', 'Lookup')}
          {functionCategory(t('appFnCatMathTrig'), 'θ', 'Math')}
          {functionCategory(t('appFnCatMore'), '⋯', 'All')}
        </RibbonGroup>
        <RibbonGroup id="appGroupDefinedNames" label={t('appGroupDefinedNames')}>
          <RibbonButton
            large
            label={t('appNameManager')}
            detail={t('appNameManagerDetail')}
            symbol="🏷"
            keyTip="N"
            keyTipScope="Formulas"
            keyTips={keyTips}
            onClick={() => onCommand('name-manager-open')}
          />
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appDefineName')}
              onClick={() => onCommand('name-manager-open')}
            >
              <ToolSymbol symbol="🏷" />
              {t('appDefineName')}
              <CaretIcon />
            </button>
            <span className="styles-row" data-tip={t('appUseInFormulaTitle')}>
              <ToolSymbol symbol="ƒ" />
              {t('appUseInFormula')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appUseInFormula')}
                options={
                  definedNames.length > 0
                    ? definedNames.map((name) => ({ value: `use-in-formula:${name}`, label: name }))
                    : [{ value: 'name-manager-open', label: t('appNoNamesYet') }]
                }
                onPick={onCommand}
              />
            </span>
            <span className="styles-row" data-tip={t('appCreateFromSelectionTitle')}>
              <ToolSymbol symbol="⊞" />
              {t('appCreateFromSelection')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appCreateFromSelection')}
                options={[
                  { value: 'create-names:top', label: t('appCreateNamesTopRow') },
                  { value: 'create-names:left', label: t('appCreateNamesLeftCol') },
                ]}
                onPick={onCommand}
              />
            </span>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupFormulaAuditing" label={t('appGroupFormulaAuditing')}>
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appTracePrecedentsTitle')}
              onClick={() => onCommand('trace-precedents')}
            >
              <ToolSymbol symbol="⇢" />
              {t('appTracePrecedents')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appTraceDependentsTitle')}
              onClick={() => onCommand('trace-dependents')}
            >
              <ToolSymbol symbol="⇠" />
              {t('appTraceDependents')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appRemoveArrowsTitle')}
              onClick={() => onCommand('remove-arrows')}
            >
              <ToolSymbol symbol="⌫" />
              {t('appRemoveArrows')}
            </button>
          </div>
          <RibbonButton
            large
            active={showFormulas}
            label={t('appShowFormulas')}
            detail={t('appShowFormulasDetail')}
            symbol="ƒ"
            keyTip="H"
            keyTipScope="Formulas"
            keyTips={keyTips}
            onClick={() => onCommand('toggle-show-formulas')}
          />
          <RibbonButton
            large
            label={t('appErrorChecking')}
            detail={t('appErrorCheckingDetail')}
            symbol="⚠"
            keyTip="K"
            keyTipScope="Formulas"
            keyTips={keyTips}
            onClick={() => onCommand('error-checking')}
          />
          <RibbonButton
            large
            label={t('appEvaluateFormula')}
            detail={t('appEvaluateFormula')}
            symbol="ƒx"
            onClick={() => onCommand('evaluate-formula-open')}
          />
          <RibbonButton
            large
            label={t('appWatchWindow')}
            detail={t('appWatchWindowDetail')}
            symbol="👓"
            keyTip="W"
            keyTipScope="Formulas"
            keyTips={keyTips}
            onClick={() => onCommand('watch-window')}
          />
          <RibbonButton
            large
            label={t('appLinksPanel')}
            detail={t('appLinksPanelDetail')}
            symbol="🔗"
            onClick={() => onCommand('external-links-panel')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupCalculation" label={t('appGroupCalculation')}>
          {largeMenu(t('appCalculationOptions'), '🧮', t('appCalculationOptionsTitle'), [
            {
              value: 'calc-mode:auto',
              label: t('appCalcAuto') + (calcMode === 'auto' ? ' ✓' : ''),
            },
            {
              value: 'calc-mode:autoNoTable',
              label: 'Automatic except for data tables' + (calcMode === 'autoNoTable' ? ' ✓' : ''),
            },
            {
              value: 'calc-mode:manual',
              label: t('appCalcManual') + (calcMode === 'manual' ? ' ✓' : ''),
            },
            {
              value: 'calc-iterative-open',
              label: t('appIterativeCalc') + (iterativeCalcEnabled ? ' ✓' : ''),
            },
          ])}
          <div className="row-stack">
            <button
              className="styles-row as-button"
              style={{ position: 'relative' }}
              data-tip={t('appCalculateNowTitle')}
              onClick={() => onCommand('calculate-now')}
            >
              <ToolSymbol symbol="⟳" />
              {t('appCalculateNow')}
              <KeyTipBadge
                tip="B"
                visible={keyTips.isTipVisible('Formulas', 'B')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appCalculateSheetTitle')}
              onClick={() => onCommand('calculate-sheet')}
            >
              <ToolSymbol symbol="▦" />
              {t('appCalculateSheet')}
            </button>
          </div>
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Data') {
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appPivotTable" label={t('appPivotTable')}>
          <RibbonButton
            large
            label={t('appPivotTable')}
            detail={t('appOoxmlPivot')}
            symbol="⊞"
            onClick={() => onCommand('pivot-open')}
          />
          <RibbonButton
            large
            label={t('appRefresh')}
            detail={onIsSelectionInPivot() ? t('appRefreshHintIn') : t('appRefreshHintOut')}
            symbol="⟳"
            onClick={() => {
              const err = onRefreshPivot()
              if (err) onCommand(`error:${err}`)
            }}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupGetData" label={t('appGroupGetData')}>
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appFromTextCsvTitle')}
              onClick={() => onCommand('import-csv')}
            >
              <ToolSymbol symbol="🗎" />
              {t('appFromTextCsv')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appMergeWorkbooksTip')}
              onClick={() => onCommand('merge-workbooks')}
            >
              <ToolSymbol symbol="⧉" />
              {t('appMergeWorkbooks')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appRefreshAllTitle')}
              onClick={() => onCommand('refresh-all')}
            >
              <ToolSymbol symbol="⟳" />
              {t('appRefreshAll')}
            </button>
            {queryConnections.length > 0 ? (
              <span className="styles-row" data-tip={t('appQueryConnectionsTitle')}>
                <ToolSymbol symbol="⟳" />
                {t('appRefreshQuery')}
                <CaretIcon />
                <MenuSelect
                  cover
                  label={t('appRefreshQuery')}
                  options={queryConnections.map((c) => ({
                    value: `query-refresh:${c.id}`,
                    label: `${c.name} — ${queryConnectionHost(c.source)}`,
                  }))}
                  onPick={onCommand}
                />
              </span>
            ) : null}
            <button
              className="styles-row as-button"
              data-tip={t('appQueriesConnectionsTitle')}
              onClick={() => onCommand('queries-open')}
            >
              <ToolSymbol symbol="⇄" />
              {t('appQueriesConnections')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupSortFilter" label={t('appGroupSortFilter')}>
          {largeMenu(
            t('appSort'),
            '⇅',
            t('appSortSelectionTitle'),
            [
              { value: 'sort:asc', label: t('appSortAToZ') },
              { value: 'sort:desc', label: t('appSortZToA') },
              { value: 'sort-custom-open', label: t('appCustomSort') },
            ],
            undefined,
            { tip: 'SS', scope: 'Data' },
          )}
          <RibbonButton
            large
            label={t('appFilter')}
            detail={platformShortcuts(t('appFilterToggleDetail'))}
            symbol="▽"
            keyTip="T"
            keyTipScope="Data"
            keyTips={keyTips}
            onClick={() => onCommand('filter-toggle')}
          />
          <div className="row-stack">
            <button
              className="styles-row as-button"
              style={{ position: 'relative' }}
              data-tip={t('appClearFilterTitle')}
              onClick={() => onCommand('filter-clear')}
            >
              <ToolSymbol symbol="⊘" />
              {t('appClear')}
              <KeyTipBadge
                tip="C"
                visible={keyTips.isTipVisible('Data', 'C')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appReapplyTitle')}
              onClick={() => onCommand('filter-reapply')}
            >
              <ToolSymbol symbol="↻" />
              {t('appReapply')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appAdvancedFilterTitle')}
              onClick={() => onCommand('filter-advanced')}
            >
              <ToolSymbol symbol="▽" />
              {t('appAdvanced')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupDataTools" label={t('appGroupDataTools')}>
          {largeMenu(t('appTextToColumns'), '⇶', t('appTextToColumnsTitle'), [
            { value: 'text-to-columns:2', label: t('appSplitByComma') },
            { value: 'text-to-columns:4', label: t('appSplitBySemicolon') },
            { value: 'text-to-columns:8', label: t('appSplitBySpace') },
            { value: 'text-to-columns:1', label: t('appSplitByTab') },
          ])}
          <RibbonButton
            large
            label={t('appFlashFill')}
            detail={t('appFlashFillDetail')}
            symbol="⚡"
            keyTip="FF"
            keyTipScope="Data"
            keyTips={keyTips}
            onClick={() => onCommand('flash-fill')}
          />
          <RibbonButton
            large
            label={t('appRemoveDuplicates')}
            detail={t('appInSelection')}
            symbol="⧉"
            keyTip="M"
            keyTipScope="Data"
            keyTips={keyTips}
            onClick={() => onCommand('remove-duplicates-open')}
          />
          <RibbonButton
            large
            menu
            label={t('appDataValidation')}
            detail={t('appRulesPanel')}
            symbol="✓"
            onClick={() => onCommand('dv-open')}
          />
          <RibbonButton
            large
            label={t('appConsolidate')}
            detail={t('appCombineRanges')}
            symbol="⊕"
            onClick={() => onCommand('consolidate-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupForecast" label={t('appGroupForecast')}>
          {largeMenu(t('appWhatIfAnalysis'), '❔', t('appWhatIfTitle'), [
            { value: 'goal-seek-open', label: t('appGoalSeek') },
            { value: 'data-table-open', label: t('appDataTable') },
          ])}
        </RibbonGroup>
        <RibbonGroup id="appGroupOutline" label={t('appGroupOutline')}>
          {largeMenu(t('appOutlineGroup'), '⊟', t('appOutlineGroupTitle'), [
            { value: 'outline-group:rows', label: t('appGroupRows') },
            { value: 'outline-group:cols', label: t('appGroupCols') },
            { value: 'outline-hide-detail:rows', label: t('appHideDetailRows') },
            { value: 'outline-hide-detail:cols', label: t('appHideDetailCols') },
            {
              value: 'outline-summary-below',
              label: `${outlineSummary.below ? '✓ ' : ''}${t('appOutlineSummaryBelow')}`,
            },
            {
              value: 'outline-summary-right',
              label: `${outlineSummary.right ? '✓ ' : ''}${t('appOutlineSummaryRight')}`,
            },
          ])}
          {largeMenu(t('appOutlineUngroup'), '⊞', t('appOutlineUngroupTitle'), [
            { value: 'outline-ungroup:rows', label: t('appUngroupRows') },
            { value: 'outline-ungroup:cols', label: t('appUngroupCols') },
            { value: 'outline-show-detail:rows', label: t('appShowDetailRows') },
            { value: 'outline-show-detail:cols', label: t('appShowDetailCols') },
            { value: 'outline-clear', label: t('appClearOutline') },
          ])}
          <RibbonButton
            large
            label={t('appSubtotal')}
            detail={t('appSubtotalDetail')}
            symbol="∑"
            keyTip="B"
            keyTipScope="Data"
            keyTips={keyTips}
            onClick={() => onCommand('subtotal-open')}
          />
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'View') {
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupWorkbookViews" label={t('appGroupWorkbookViews')}>
          <RibbonButton
            large
            label={t('appNormalView')}
            detail={t('appCurrentViewTitle')}
            symbol="▦"
            active={!pageLayoutView && pageLayout.pageBreakPreview !== true}
            keyTip="L"
            keyTipScope="View"
            keyTips={keyTips}
            onClick={() => onCommand('view-normal')}
          />
          <RibbonButton
            large
            label={t('appPageBreakPreview')}
            detail={t('appPageBreakPreviewTitle')}
            symbol="┆"
            active={!pageLayoutView && pageLayout.pageBreakPreview === true}
            keyTip="I"
            keyTipScope="View"
            keyTips={keyTips}
            onClick={() => onCommand('view-page-break-preview')}
          />
          <RibbonButton
            large
            label={t('appPageLayoutView')}
            detail={t('appPageLayoutViewTitle')}
            symbol="▤"
            active={pageLayoutView}
            keyTip="P"
            keyTipScope="View"
            keyTips={keyTips}
            onClick={() => onCommand('view-page-layout')}
          />
        </RibbonGroup>
        {/* Excel's Show group: Ruler, Gridlines and Formula Bar in one column,
            Headings and Focus Cell in the next */}
        <RibbonGroup id="appGroupShow" label={t('appGroupShow')} icon="☑">
          <div className="check-column check-column-view">
            <button
              className="check-item"
              data-tip={t('appRulerTip')}
              disabled={!pageLayoutView}
              onClick={() => onCommand('toggle-ruler')}
            >
              <i className="check-box">{showRuler ? '✓' : ''}</i>
              {t('appRuler')}
            </button>
            <button
              className="check-item"
              style={{ position: 'relative' }}
              data-tip={t('appGridlines')}
              onClick={() => onCommand('toggle-gridlines')}
            >
              <i className="check-box">{pageLayout.showGridlines ? '✓' : ''}</i>
              {t('appGridlines')}
              <KeyTipBadge
                tip="VG"
                visible={keyTips.isTipVisible('View', 'VG')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              className="check-item"
              style={{ position: 'relative' }}
              data-tip={t('appFormulaBar')}
              onClick={() => onCommand('toggle-formula-bar')}
            >
              <i className="check-box">{formulaBarVisible ? '✓' : ''}</i>
              {t('appFormulaBar')}
              <KeyTipBadge
                tip="VF"
                visible={keyTips.isTipVisible('View', 'VF')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              className="check-item"
              style={{ position: 'relative' }}
              data-tip={t('appHeadings')}
              onClick={() => onCommand('toggle-headings')}
            >
              <i className="check-box">{pageLayout.showHeadings ? '✓' : ''}</i>
              {t('appHeadings')}
              <KeyTipBadge
                tip="VH"
                visible={keyTips.isTipVisible('View', 'VH')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              className="check-item"
              data-tip={t('appFocusCellTip')}
              onClick={() => onCommand('toggle-cross-highlight')}
            >
              <i className="check-box">{crossHighlightVisible ? '✓' : ''}</i>
              {t('appCrossHighlight')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appZoomLabel" label={t('appZoomLabel')}>
          <div className="row-stack zoom-stack">
            <ZoomBox
              percent={zoomPercent}
              label={t('appZoomLabel')}
              onCommit={(percent) => onCommand(`zoom:${percent}`)}
            />
            <button
              className="styles-row as-button"
              style={{ position: 'relative' }}
              data-tip={t('appResetZoom')}
              onClick={() => onCommand('zoom-reset')}
            >
              <ToolSymbol symbol="⊙" />
              {t('appZoomTo100')}
              <KeyTipBadge
                tip="J"
                visible={keyTips.isTipVisible('View', 'J')}
                prefix={keyTips.prefix}
              />
            </button>
          </div>
          <RibbonButton
            large
            label={t('appZoomToSelection')}
            detail={t('appZoomToSelectionDetail')}
            symbol="⌖"
            onClick={() => onCommand('zoom-to-selection')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupWindow" label={t('appGroupWindow')}>
          {largeMenu(
            t('appFreezePanes'),
            '❄',
            t('appFreezeTitle'),
            [
              { value: 'freeze-here', label: t('appFreezeAtSelection'), keyTip: 'F' },
              { value: 'freeze-top-row', label: t('appFreezeTopRow'), keyTip: 'R' },
              { value: 'freeze-first-col', label: t('appFreezeFirstCol'), keyTip: 'C' },
              { value: 'unfreeze', label: t('appUnfreeze'), keyTip: 'U' },
            ],
            undefined,
            { tip: 'F', scope: 'View', submenuScope: 'View:Freeze' },
          )}
          {/* Split as a tall button beside Freeze Panes, pressed while on */}
          <button
            className={`ribbon-tool as-button large${splitActive ? ' is-current' : ''}`}
            style={{ position: 'relative' }}
            aria-pressed={splitActive}
            data-tip={t('appSplitTip')}
            onClick={() => onCommand('toggle-split')}
          >
            <span className="tool-icon-row">
              <ToolSymbol symbol="⊞" />
            </span>
            <span>
              <strong>{t('appSplit')}</strong>
            </span>
            <KeyTipBadge
              tip="S"
              visible={keyTips.isTipVisible('View', 'S')}
              prefix={keyTips.prefix}
            />
          </button>
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Review') {
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupProofing" label={t('appGroupProofing')}>
          <RibbonButton
            large
            label={t('appSpellTitle')}
            detail={t('appSpellBtnDetail')}
            symbol="✓"
            keyTip="S"
            keyTipScope="Review"
            keyTips={keyTips}
            onClick={() => onCommand('spell-check')}
          />
          <RibbonButton
            large
            label={t('appWorkbookStatsLabel')}
            detail={t('appSheetsCellsFormulas')}
            symbol="🧮"
            onClick={() => onCommand('workbook-statistics')}
          />
          {/* A tall toggle like its neighbours, pressed while on (it was the
              one small icon-beside-label row in a group of tall buttons). */}
          <button
            className={`ribbon-tool as-button large${spellcheckOn ? ' is-current' : ''}`}
            aria-pressed={spellcheckOn}
            data-tip={t('appSpellToggleTip')}
            onClick={() => onCommand('spellcheck-toggle')}
          >
            <span className="tool-icon-row">
              <ToolSymbol symbol="﹏" />
            </span>
            <span>
              <strong>{t('appSpellToggle')}</strong>
            </span>
          </button>
        </RibbonGroup>
        <RibbonGroup id="appGroupComments" label={t('appGroupComments')}>
          <RibbonButton
            large
            label={t('appNewComment')}
            detail={t('appNewCommentDetail')}
            symbol="🗨"
            onClick={() => onCommand('comment-new')}
          />
          <RibbonButton
            large
            label={t('appDeleteLabel')}
            detail={t('appCommentAtSelection')}
            symbol="🗑"
            onClick={() => onCommand('comment-delete')}
          />
          {/* Excel's Comments group: Previous / Next / Show Comments as tall
              buttons beside New Comment and Delete */}
          <RibbonButton
            large
            label={t('appPrevious')}
            detail={t('appNotePrevTitle')}
            symbol="←"
            onClick={() => onCommand('comment-prev')}
          />
          <RibbonButton
            large
            label={t('appNext')}
            detail={t('appNoteNextTitle')}
            symbol="→"
            onClick={() => onCommand('comment-next')}
          />
          <RibbonButton
            large
            label={t('appShowComments')}
            detail={t('appShowCommentsPaneTitle')}
            symbol="🗨"
            onClick={() => onCommand('comments-pane-toggle')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupNotes" label={t('appGroupNotes')}>
          {largeMenu(
            t('appGroupNotes'),
            '🗒',
            t('appNotesDetail'),
            [
              { value: 'note-open', label: t('appNewNote') },
              { value: 'note-insert-picture', label: t('appNoteInsertPicture') },
              { value: 'note-show-toggle', label: t('appShowHideNote') },
              { value: 'note-show-all', label: t('appShowAllNotes') },
              { value: 'notes-convert', label: t('appConvertToNotes') },
              { value: 'note-pictures-pane-toggle', label: t('appNotePicturesToggle') },
            ],
            undefined,
            { tip: 'C', scope: 'Review' },
          )}
        </RibbonGroup>
        <RibbonGroup id="appGroupProtection" label={t('appGroupProtection')}>
          <RibbonButton
            large
            label={t(sheetProtected ? 'appUnprotectSheet' : 'appProtectSheet')}
            detail={t(sheetProtected === null ? 'appOpenFileFirst' : 'appProtectSheetDetail')}
            symbol={sheetProtected ? '🔓' : '🔒'}
            keyTip="PS"
            keyTipScope="Review"
            keyTips={keyTips}
            onClick={() => onCommand('sheet-protect')}
          />
          <RibbonButton
            large
            label={t(workbookProtected ? 'appUnprotectWorkbook' : 'appProtectWorkbook')}
            detail={t(workbookProtected === null ? 'appOpenFileFirst' : 'appProtectWorkbookTitle')}
            symbol={workbookProtected ? '🔓' : '🔐'}
            onClick={() => onCommand('workbook-protect')}
          />
          {passwordProtected && (
            <RibbonButton
              large
              label={t('appChangePassword')}
              detail={t('appChangePassword')}
              symbol="🔑"
              onClick={() => onCommand('workbook-change-password')}
            />
          )}
          <RibbonButton
            large
            label={t('appAllowEditRanges')}
            detail={t('appAllowEditRangesTitle')}
            symbol="⬚"
            onClick={() => onCommand('allow-edit-ranges-open')}
          />
        </RibbonGroup>
      </div>
    )
  }

  const fontSizes = [9, 10, 11, 12, 14, 16, 18, 22, 26]
  const underline = underlineEcho(selectionFormat)
  const echoFamily = selectionFormat?.fontFamily ?? defaultFontFamily ?? 'Calibri'
  const echoSize = selectionFormat?.fontSize ?? 11
  const fontGroups = fontFamilyGroups(lang, systemFontFamilies, echoFamily)
  const familyOptions = [
    ...fontGroups.common.map((family) => ({ value: family, label: family })),
    ...fontGroups.system.map((family, index) => ({
      value: family,
      label: family,
      sep: index === 0,
    })),
  ]
  const sizeOptions = fontSizes.includes(echoSize)
    ? fontSizes
    : [...fontSizes, echoSize].sort((a, b) => a - b)
  return (
    <div className="ribbon" data-ribbon-body={activeTab}>
      <RibbonGroup id="appGroupClipboard" label={t('appGroupClipboard')} icon="📋">
        {/* Excel's split Paste: the icon pastes, the caret beside it opens
            the Paste Special choices. */}
        <div className="ribbon-tool large split-large" data-tip={t('appPasteTitle')}>
          <span className="tool-icon-row">
            <button
              type="button"
              className="split-large-main"
              style={{ position: 'relative' }}
              aria-label={t('appPaste')}
              onClick={() => onCommand('paste')}
            >
              <ToolSymbol symbol="📋" />
              <KeyTipBadge
                tip="V"
                visible={keyTips.isTipVisible('Home', 'V')}
                prefix={keyTips.prefix}
              />
            </button>
            <span className="split-large-caret" data-tip={t('appPasteSpecialTitle')}>
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appPasteSpecial')}
                options={[
                  { value: 'paste-special:value', label: t('appPasteValuesOnly') },
                  { value: 'paste-special:formula', label: t('appPasteFormulasOnly') },
                  { value: 'paste-special:format', label: t('appPasteFormattingOnly') },
                  { value: 'paste-special:col-width', label: t('appPasteColWidths') },
                  { value: 'paste-special:besides-border', label: t('appPasteExceptBorders') },
                  { value: PASTE_SPECIAL_OPEN_SHELL_COMMAND, label: t('appPasteSpecialDialog') },
                ]}
                onPick={onCommand}
              />
            </span>
          </span>
          <button type="button" className="split-large-label" onClick={() => onCommand('paste')}>
            <strong>{t('appPaste')}</strong>
          </button>
        </div>
        <div className="tool-stack labeled">
          <button
            style={{ position: 'relative' }}
            data-tip={t('appCutTitle')}
            aria-label={t('appCutTitle')}
            onClick={() => onCommand('cut')}
          >
            <ToolSymbol symbol="✂" />
            {t('appVisualCut')}
            <KeyTipBadge
              tip="X"
              visible={keyTips.isTipVisible('Home', 'X')}
              prefix={keyTips.prefix}
            />
          </button>
          <button
            style={{ position: 'relative' }}
            data-tip={t('appCopyTitle')}
            aria-label={t('appCopyTitle')}
            onClick={() => onCommand('copy')}
          >
            <ToolSymbol symbol="⧉" />
            {t('appVisualCopy')}
            <KeyTipBadge
              tip="C"
              visible={keyTips.isTipVisible('Home', 'C')}
              prefix={keyTips.prefix}
            />
          </button>
          <button
            style={{ position: 'relative' }}
            data-tip={t('appFormatPainterTip')}
            aria-label={t('appFormatPainter')}
            aria-pressed={formatPainterActive}
            className={formatPainterActive ? 'is-active' : ''}
            onClick={(event) =>
              onCommand(event.detail >= 2 ? 'format-painter:dblclick' : 'format-painter')
            }
          >
            <ToolSymbol symbol="🖌" />
            {/* Excel for Mac's short label; the tip keeps the full name */}
            {t('appFormatMenu')}
            <KeyTipBadge
              tip="FP"
              visible={keyTips.isTipVisible('Home', 'FP')}
              prefix={keyTips.prefix}
            />
          </button>
        </div>
      </RibbonGroup>
      <RibbonGroup
        id="appGroupFont"
        label={t('appGroupFont')}
        icon="A"
        onLauncher={() => onOpenFormatCells('Font')}
        launcherTip={`${t('appFormatCells')} — ${t('dlgFcTabFont')}`}
      >
        <div className="ribbon-rows">
          <div className="inline-tools">
            <span style={{ position: 'relative', display: 'inline-flex' }}>
              <EditableMenuSelect
                className="select-like font-name"
                label="Font family"
                data-tip={t('appFontFamilyTip')}
                value={echoFamily}
                options={familyOptions}
                onOpen={loadSystemFonts}
                onPick={(value) => onCommand(`font-family:${value}`)}
                commit={(text) => onCommand(`font-family:${text}`)}
              />
              <KeyTipBadge
                tip="FF"
                visible={keyTips.isTipVisible('Home', 'FF')}
                prefix={keyTips.prefix}
              />
            </span>
            <span style={{ position: 'relative', display: 'inline-flex' }}>
              <EditableMenuSelect
                className="select-like font-size"
                label="Font size"
                data-tip={t('appFontSizeTip')}
                value={String(echoSize)}
                options={sizeOptions.map((size) => ({ value: String(size), label: String(size) }))}
                onPick={(value) => onCommand(`font-size:${value}`)}
                commit={(text) => {
                  const size = Number(text.replace(',', '.'))
                  // Excel's font-size bounds
                  if (Number.isFinite(size) && size >= 1 && size <= 409)
                    onCommand(`font-size:${size}`)
                }}
              />
              <KeyTipBadge
                tip="FS"
                visible={keyTips.isTipVisible('Home', 'FS')}
                prefix={keyTips.prefix}
              />
            </span>
            <button
              data-tip={t('appIncreaseFontSize')}
              aria-label={t('appIncreaseFontSize')}
              onClick={() => onCommand(`font-size:${stepFontSize(echoSize, 1)}`)}
            >
              <ToolSymbol symbol="A↑" />
            </button>
            <button
              data-tip={t('appDecreaseFontSize')}
              aria-label={t('appDecreaseFontSize')}
              onClick={() => onCommand(`font-size:${stepFontSize(echoSize, -1)}`)}
            >
              <ToolSymbol symbol="A↓" />
            </button>
          </div>
          {/* Excel's second font row: B I U▾ | Borders▾ | Fill▾ Font color▾.
              Double underline sits in the underline menu, and superscript /
              subscript with strikethrough under one effects menu (the Effects
              box of Excel's Format Cells), so the row stays Excel's width. */}
          <div className="inline-tools">
            <button
              style={{ position: 'relative' }}
              data-tip={t('appBold')}
              className={selectionFormat?.bold ? 'is-active' : ''}
              onClick={() => onCommand('bold')}
            >
              <b>B</b>
              <KeyTipBadge
                tip="1"
                visible={keyTips.isTipVisible('Home', '1')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              style={{ position: 'relative' }}
              data-tip={t('appItalic')}
              className={selectionFormat?.italic ? 'is-active' : ''}
              onClick={() => onCommand('italic')}
            >
              <em>I</em>
              <KeyTipBadge
                tip="2"
                visible={keyTips.isTipVisible('Home', '2')}
                prefix={keyTips.prefix}
              />
            </button>
            <SplitMenu
              label={t('appUnderline')}
              pressed={underline.pressed}
              main={
                <u style={underline.double ? { textDecorationStyle: 'double' } : undefined}>U</u>
              }
              onMain={() => onCommand(underline.command)}
              value={underline.menuValue}
              options={[
                { value: 'underline:on', label: t('appUnderline') },
                { value: 'underline:double', label: t('appDoubleUnderline') },
              ]}
              onPick={onCommand}
            />
            <SplitMenu
              label={t('appStrikethrough')}
              pressed={Boolean(selectionFormat?.strike)}
              main={<s>S</s>}
              onMain={() => onCommand('strike')}
              value={selectionFormat?.vertAlign ?? ''}
              options={[
                { value: 'strike', label: t('appStrikethrough') },
                { value: 'superscript', label: t('appSuperscript') },
                { value: 'subscript', label: t('appSubscript') },
              ]}
              onPick={onCommand}
            />
            <span className="inline-sep" aria-hidden="true" />
            <MenuSelect
              className="select-like compact"
              label={t('appBorders')}
              data-tip={t('appBorders')}
              display={<ToolSymbol symbol="⊡" />}
              triggerKeyTip="B"
              triggerScope="Home"
              forceOpen={keyTips.active && keyTips.scope === 'Home:Borders'}
              menuKeyTipScope="Home:Borders"
              keyTips={keyTips}
              options={[
                { value: 'all', label: t('appBorderAll'), icon: <BorderAllIcon />, keyTip: 'A' },
                {
                  value: 'outer',
                  label: t('appBorderOuter'),
                  icon: <BorderOuterIcon />,
                  keyTip: 'S',
                },
                {
                  value: 'thick-outer',
                  label: t('appBorderThickOuter'),
                  icon: <BorderThickOuterIcon />,
                },
                { value: 'top', label: t('appBorderTop'), icon: <BorderTopIcon />, keyTip: 'P' },
                {
                  value: 'bottom',
                  label: t('appBorderBottom'),
                  icon: <BorderBottomIcon />,
                  keyTip: 'O',
                },
                { value: 'left', label: t('appBorderLeft'), icon: <BorderLeftIcon />, keyTip: 'L' },
                {
                  value: 'right',
                  label: t('appBorderRight'),
                  icon: <BorderRightIcon />,
                  keyTip: 'R',
                },
                { value: 'none', label: t('appBorderNone'), icon: <BorderNoneIcon />, keyTip: 'N' },
              ]}
              onPick={(value) => onCommand(`border:${value}:${borderColor}`)}
            />
            <ColorDropdown
              label="Border color"
              data-tip={t('appBorderColor')}
              display={
                <span className="swatch-letter">
                  <ToolSymbol symbol="⊡" />
                  <i style={{ background: borderColor }} />
                </span>
              }
              value={borderColor}
              onPick={(hex) => {
                if (hex) setBorderColor(hex)
              }}
            />
            <span className="inline-sep" aria-hidden="true" />
            <span
              style={{ position: 'relative', display: 'inline-flex' }}
              data-keytip-trigger="fill-color"
            >
              <ColorDropdown
                label="Fill color"
                data-tip={t('appFillColor')}
                split
                display={
                  <span className="swatch-letter">
                    <ToolSymbol symbol="◧" />
                    <i style={{ background: fillColor }} />
                  </span>
                }
                value={fillColor}
                auto={t('dlgFcNoFill')}
                onPick={(hex) => {
                  if (hex) setFillColor(hex)
                  onCommand(hex ? `fill:${hex}` : 'fill:none')
                }}
              />
              <KeyTipBadge
                tip="H"
                visible={keyTips.isTipVisible('Home', 'H')}
                prefix={keyTips.prefix}
              />
            </span>
            <span
              style={{ position: 'relative', display: 'inline-flex' }}
              data-keytip-trigger="font-color"
            >
              <ColorDropdown
                label="Font color"
                data-tip={t('appFontColor')}
                split
                display={
                  <span className="swatch-letter">
                    A<i style={{ background: fontColor }} />
                  </span>
                }
                value={fontColor}
                auto={t('appAutomaticColor')}
                onPick={(hex) => {
                  setFontColor(hex ?? '#000000')
                  onCommand(hex ? `font-color:${hex}` : 'font-color:auto')
                }}
              />
              <KeyTipBadge
                tip="FC"
                visible={keyTips.isTipVisible('Home', 'FC')}
                prefix={keyTips.prefix}
              />
            </span>
          </div>
        </div>
      </RibbonGroup>
      <RibbonGroup
        id="appGroupAlignment"
        label={t('appGroupAlignment')}
        icon="≡"
        onLauncher={() => onOpenFormatCells('Alignment')}
        launcherTip={`${t('appFormatCells')} — ${t('dlgFcTabAlignment')}`}
      >
        <div className="ribbon-rows">
          <div className="inline-tools alignment-tools">
            <SpringTabTrack
              className="align-seg-track"
              activeKey={alignEcho.vertical ?? null}
              axis="x"
              activePreset="segmented"
              hoverPreset="tabHover"
              skipSelector=".is-active"
              hoverClassName="align-seg-hover-indicator"
              activeClassName="align-seg-active-indicator"
            >
              <button
                data-spring-key="top"
                data-tip={t('appTopAlign')}
                aria-label={t('appTopAlign')}
                className={alignEcho.vertical === 'top' ? 'is-active' : ''}
                aria-pressed={alignEcho.vertical === 'top'}
                onClick={() => onCommand('valign:top')}
              >
                <ToolSymbol symbol="⤒" />
              </button>
              <button
                data-spring-key="center"
                data-tip={t('appMiddleAlign')}
                aria-label={t('appMiddleAlign')}
                className={alignEcho.vertical === 'center' ? 'is-active' : ''}
                aria-pressed={alignEcho.vertical === 'center'}
                onClick={() => onCommand('valign:middle')}
              >
                <ToolSymbol symbol="↕" />
              </button>
              <button
                data-spring-key="bottom"
                data-tip={t('appBottomAlign')}
                aria-label={t('appBottomAlign')}
                className={alignEcho.vertical === 'bottom' ? 'is-active' : ''}
                aria-pressed={alignEcho.vertical === 'bottom'}
                onClick={() => onCommand('valign:bottom')}
              >
                <ToolSymbol symbol="⤓" />
              </button>
            </SpringTabTrack>
            <span className="inline-sep" aria-hidden="true" />
            <MenuSelect
              className="select-like compact"
              label="Orientation"
              data-tip={t('dlgFcOrientation')}
              display={<ToolSymbol symbol="⤴" />}
              options={[
                { value: '45', label: t('appAngleCcw') },
                { value: '-45', label: t('appAngleCw') },
                { value: 'vertical', label: t('appVerticalText') },
                { value: '90', label: t('appRotateUp') },
                { value: '-90', label: t('appRotateDown') },
                { value: '0', label: t('appClearRotation') },
              ]}
              onPick={(value) => onCommand(`rotate:${value}`)}
            />
            <span className="inline-sep" aria-hidden="true" />
            <button
              style={{ position: 'relative' }}
              data-tip={t('dlgFcWrapText')}
              aria-label={t('dlgFcWrapText')}
              className={`labeled${selectionFormat?.wrap ? ' is-active' : ''}`}
              onClick={() => onCommand('wrap')}
            >
              <ToolSymbol symbol="↩" /> {t('dlgFcWrapText')}
              <KeyTipBadge
                tip="W"
                visible={keyTips.isTipVisible('Home', 'W')}
                prefix={keyTips.prefix}
              />
            </button>
          </div>
          <div className="inline-tools alignment-tools">
            <SpringTabTrack
              className="align-seg-track"
              activeKey={alignEcho.horizontal ?? null}
              axis="x"
              activePreset="segmented"
              hoverPreset="tabHover"
              skipSelector=".is-active"
              hoverClassName="align-seg-hover-indicator"
              activeClassName="align-seg-active-indicator"
            >
              <button
                data-spring-key="left"
                style={{ position: 'relative' }}
                data-tip={t('appAlignLeft')}
                aria-label={t('appAlignLeft')}
                className={alignEcho.horizontal === 'left' ? 'is-active' : ''}
                aria-pressed={alignEcho.horizontal === 'left'}
                onClick={() => onCommand('align:left')}
              >
                <ToolSymbol symbol="≡" />
                <KeyTipBadge
                  tip="AL"
                  visible={keyTips.isTipVisible('Home', 'AL')}
                  prefix={keyTips.prefix}
                />
              </button>
              <button
                data-spring-key="center"
                style={{ position: 'relative' }}
                data-tip={t('appAlignCenter')}
                aria-label={t('appAlignCenter')}
                className={alignEcho.horizontal === 'center' ? 'is-active' : ''}
                aria-pressed={alignEcho.horizontal === 'center'}
                onClick={() => onCommand('align:center')}
              >
                <ToolSymbol symbol="≣" />
                <KeyTipBadge
                  tip="AC"
                  visible={keyTips.isTipVisible('Home', 'AC')}
                  prefix={keyTips.prefix}
                />
              </button>
              <button
                data-spring-key="right"
                style={{ position: 'relative' }}
                data-tip={t('appAlignRight')}
                aria-label={t('appAlignRight')}
                className={alignEcho.horizontal === 'right' ? 'is-active' : ''}
                aria-pressed={alignEcho.horizontal === 'right'}
                onClick={() => onCommand('align:right')}
              >
                <ToolSymbol symbol="☰" />
                <KeyTipBadge
                  tip="AR"
                  visible={keyTips.isTipVisible('Home', 'AR')}
                  prefix={keyTips.prefix}
                />
              </button>
            </SpringTabTrack>
            <span className="inline-sep" aria-hidden="true" />
            <button
              data-tip={t('appDecreaseIndent')}
              aria-label={t('appDecreaseIndent')}
              disabled={!selectionFormat?.indent}
              onClick={() => onCommand('indent-step:-1')}
            >
              <ToolSymbol symbol="⇤" />
            </button>
            <button
              data-tip={t('appIncreaseIndent')}
              aria-label={t('appIncreaseIndent')}
              disabled={(selectionFormat?.indent ?? 0) >= 250}
              onClick={() => onCommand('indent-step:1')}
            >
              <ToolSymbol symbol="⇥" />
            </button>
            <span className="inline-sep" aria-hidden="true" />
            <SplitMenu
              label={t('appMergeCells')}
              mainClass="labeled"
              main={
                <>
                  <ToolSymbol symbol="⇔" /> {t('appMergeCenter')}
                </>
              }
              onMain={() => onCommand('merge:center')}
              options={[
                { value: 'merge:center', label: t('appMergeCenter') },
                { value: 'merge:across', label: t('appMergeAcross') },
                { value: 'merge:cells', label: t('appMergeCells') },
                { value: 'merge:unmerge', label: t('appUnmergeCells') },
              ]}
              onPick={onCommand}
            />
          </div>
        </div>
      </RibbonGroup>
      <RibbonGroup
        id="appGroupNumber"
        label={t('appGroupNumber')}
        icon="%"
        onLauncher={() => onOpenFormatCells('Number')}
        launcherTip={`${t('appFormatCells')} — ${t('dlgFcTabNumber')}`}
      >
        <div className="ribbon-rows">
          <NumberFormatSelect pattern={selectionFormat?.numberFormat ?? ''} onCommand={onCommand} />
          <div className="inline-tools">
            <button
              data-tip={t('appCurrency')}
              aria-label={t('appCurrency')}
              onClick={() => onCommand(`format:${ribbonAccountingStyle()}`)}
            >
              {regionalCurrency().symbol}
            </button>
            <button
              style={{ position: 'relative' }}
              data-tip={t('appPercentTitle')}
              aria-label={t('appPercentTitle')}
              onClick={() => onCommand(`format:${PERCENT_STYLE}`)}
            >
              %
              <KeyTipBadge
                tip="P"
                visible={keyTips.isTipVisible('Home', 'P')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              style={{ position: 'relative' }}
              data-tip={t('appThousands')}
              aria-label={t('appThousands')}
              onClick={() => onCommand(`format:${COMMA_STYLE}`)}
            >
              ,
              <KeyTipBadge
                tip="K"
                visible={keyTips.isTipVisible('Home', 'K')}
                prefix={keyTips.prefix}
              />
            </button>
            <span className="inline-sep" aria-hidden="true" />
            <button
              style={{ position: 'relative' }}
              data-tip={t('appIncreaseDecimal')}
              aria-label={t('appIncreaseDecimal')}
              onClick={() => onCommand('decimal-inc')}
            >
              .0+
              <KeyTipBadge
                tip="0"
                visible={keyTips.isTipVisible('Home', '0')}
                prefix={keyTips.prefix}
              />
            </button>
            <button
              style={{ position: 'relative' }}
              data-tip={t('appDecreaseDecimal')}
              aria-label={t('appDecreaseDecimal')}
              onClick={() => onCommand('decimal-dec')}
            >
              .0−
              <KeyTipBadge
                tip="9"
                visible={keyTips.isTipVisible('Home', '9')}
                prefix={keyTips.prefix}
              />
            </button>
          </div>
        </div>
      </RibbonGroup>
      {/* Styles, Cells and Editing as Excel draws them: tall buttons whose
          labels take two lines, so the band fits without dropping labels. */}
      <RibbonGroup id="appGroupStyles" label={t('appGroupStyles')} icon="▤">
        <button
          className="ribbon-tool as-button large"
          data-tip={t('appConditionalFormatting')}
          onClick={() => onCommand('cf-open')}
        >
          <span className="tool-icon-row">
            <ToolSymbol symbol="▤" />
          </span>
          <span>
            <strong>{t('appConditionalFormatting')}</strong>
          </span>
        </button>
        {largeMenu(t('appFormatAsTable'), '▦', t('appFormatAsTableTitle'), [
          { value: 'format-as-table:TableStyleLight1', label: t('appTableStyleLight1') },
          { value: 'format-as-table:TableStyleLight9', label: t('appTableStyleLight9') },
          { value: 'format-as-table:TableStyleMedium2', label: t('appTableStyleMedium2') },
          { value: 'format-as-table:TableStyleMedium4', label: t('appTableStyleMedium4') },
          { value: 'format-as-table:TableStyleMedium7', label: t('appTableStyleMedium7') },
          { value: 'format-as-table:TableStyleDark2', label: t('appTableStyleDark2') },
        ])}
        {largeMenu(
          t('appCellStyles'),
          '🎨',
          t('appCellStylesTitle'),
          [
            { value: 'good', label: t('appStyleGood') },
            { value: 'bad', label: t('appStyleBad') },
            { value: 'neutral', label: t('appStyleNeutral') },
            { value: 'input', label: t('appStyleInput') },
            { value: 'output', label: t('appStyleOutput') },
            { value: 'calculation', label: t('appStyleCalculation') },
            { value: 'warning-text', label: t('appStyleWarningText') },
            { value: 'title', label: t('appTitle') },
            { value: 'heading-1', label: t('appStyleHeading1') },
            { value: 'heading-2', label: t('appStyleHeading2') },
            { value: 'total', label: t('appStyleTotal') },
            { value: 'accent1-20', label: t('appStyleAccent120') },
            { value: 'accent1-40', label: t('appStyleAccent140') },
            { value: 'accent1', label: t('appStyleAccent1') },
          ].map((option) => ({ ...option, value: `cell-style:${option.value}` })),
        )}
      </RibbonGroup>
      <RibbonGroup id="appGroupCells" label={t('appGroupCells')} icon="⊞">
        {largeMenu(
          t('appTabInsert'),
          '⊞',
          t('appInsertCells'),
          [
            { value: 'insert-cells', label: t('appInsertCells') },
            { value: 'insert-row-here', label: t('appInsertRow') },
            { value: 'insert-col-here', label: t('appInsertCol') },
          ],
          t('appInsertCells'),
        )}
        {largeMenu(
          t('appDeleteLabel'),
          '⊟',
          t('appDeleteCells'),
          [
            { value: 'delete-cells', label: t('appDeleteCells') },
            { value: 'delete-row-here', label: t('appDeleteRow') },
            { value: 'delete-col-here', label: t('appDeleteCol') },
          ],
          t('appDeleteCells'),
        )}
        {largeMenu(
          t('appFormatMenu'),
          '▥',
          t('appFormatMenu'),
          [
            { value: 'row-height-open', label: `${t('appRowHeight')}…`, keyTip: 'H' },
            { value: 'autofit-row-height', label: t('appAutoFitRowHeight'), keyTip: 'A' },
            { value: 'col-width-open', label: `${t('appColWidth')}…`, keyTip: 'W' },
            { value: 'autofit-col-width', label: t('appAutoFitColWidth'), keyTip: 'I' },
            { value: 'format-cells', label: `${t('appFormatCells')}…`, keyTip: 'E' },
          ],
          undefined,
          { tip: 'O', scope: 'Home', submenuScope: 'Home:Format' },
        )}
      </RibbonGroup>
      <RibbonGroup id="appGroupEditing" label={t('appGroupEditing')} icon="🔍">
        <div className="inline-tools mini-stack">
          <SplitMenu
            label={t('appAutoSumTitle')}
            mainClass="labeled"
            main={
              <>
                <ToolSymbol symbol="Σ" /> {t('appAutoSum')}
              </>
            }
            onMain={() => onCommand('autofn:SUM')}
            options={autoSumOptions(t).map((option) => ({
              ...option,
              value: `autofn:${option.value}`,
            }))}
            onPick={onCommand}
          />
          <MenuSelect
            className="select-like compact"
            label="Fill"
            data-tip={t('appFillMenu')}
            display={
              <>
                <ToolSymbol symbol="↓" /> {t('appFillMenu')}
              </>
            }
            options={[
              { value: 'fill-down', label: t('appFillDown') },
              { value: 'fill-right', label: t('appFillRight') },
              { value: 'fill-up', label: t('appFillUp') },
              { value: 'fill-left', label: t('appFillLeft') },
              { value: 'fill-series-open', label: t('appFillSeries') },
              { value: 'flash-fill', label: t('appFlashFill') },
            ]}
            onPick={(value) => onCommand(value)}
          />
          <MenuSelect
            className="select-like compact"
            label="Clear"
            data-tip={t('appClear')}
            display={
              <>
                <ToolSymbol symbol="⌫" /> {t('appClear')}
              </>
            }
            options={[
              { value: 'all', label: t('appClearAll') },
              { value: 'formats', label: t('appClearFormats') },
              { value: 'contents', label: t('appClearContents') },
              { value: 'comments', label: t('appClearComments') },
              { value: 'hyperlinks', label: t('appClearHyperlinks') },
            ]}
            onPick={(value) => onCommand(`clear-${value}`)}
          />
        </div>
        {largeMenu(t('appGroupSortFilter'), '⇅', t('appGroupSortFilter'), [
          { value: 'sort:asc', label: t('appSortAToZ') },
          { value: 'sort:desc', label: t('appSortZToA') },
          { value: 'sort-custom-open', label: t('appCustomSort') },
          { value: 'filter-toggle', label: t('appFilter') },
          { value: 'filter-clear', label: t('appClearFilterTitle') },
          { value: 'filter-reapply', label: t('appReapplyTitle') },
        ])}
        {largeMenu(t('appFindSelect'), '🔍', t('appFindSelect'), [
          { value: 'find', label: `${t('appFind')}…` },
          { value: 'replace', label: `${t('appReplace')}…` },
          { value: 'goto-open', label: `${t('appGoTo')}…` },
        ])}
      </RibbonGroup>
    </div>
  )
}

function autoSumOptions(t: (key: StringKey) => string): { value: string; label: string }[] {
  return [
    { value: 'SUM', label: t('appFnSum') },
    { value: 'AVERAGE', label: t('appFnAverage') },
    { value: 'COUNT', label: t('appFnCountNumbers') },
    { value: 'MAX', label: t('appFnMax') },
    { value: 'MIN', label: t('appFnMin') },
  ]
}

const CELL_MODE_LABEL: Record<CellMode, StringKey> = {
  ready: 'appModeReady',
  enter: 'appModeEnter',
  edit: 'appModeEdit',
  point: 'appModePoint',
}

const STAT_LABEL: Record<StatusBarFunc, StringKey> = {
  AVERAGE: 'appStatAverage',
  COUNTA: 'appStatCount',
  COUNT: 'appStatNumericalCount',
  MIN: 'appStatMin',
  MAX: 'appStatMax',
  SUM: 'appStatSum',
}

/// Excel's status bar right-click menu: tick the aggregates the footer shows.
function StatusBarStatsMenu({
  at,
  dataState,
  enabled,
  onToggle,
  onClose,
}: {
  readonly at: { x: number; y: number }
  readonly dataState?: 'open' | 'closing'
  readonly enabled: readonly StatusBarFunc[]
  readonly onToggle: (func: StatusBarFunc) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const ref = useRef<HTMLDivElement>(null)
  const isClosing = dataState === 'closing'
  useEscapeClose(!isClosing, onClose)
  useEffect(() => {
    if (isClosing) return
    const onPress = (event: MouseEvent): void => {
      if (!ref.current?.contains(event.target as Node)) onClose()
    }
    window.addEventListener('mousedown', onPress)
    return () => window.removeEventListener('mousedown', onPress)
  }, [onClose, isClosing])
  // Flip up when the cursor sits near the bottom: the status bar always does.
  const style: React.CSSProperties = {
    left: Math.max(8, Math.min(at.x, window.innerWidth - 208)),
    bottom: Math.max(8, window.innerHeight - at.y),
  }
  const origin = at.x > window.innerWidth - 200 ? 'bottom-right' : 'bottom-left'
  return (
    <div
      ref={ref}
      className="status-stats-menu ui-motion-pop"
      data-state={dataState}
      data-origin={origin}
      aria-hidden={dataState === 'closing' || undefined}
      role="menu"
      style={style}
    >
      {STATUS_BAR_FUNCS.map((func) => (
        <button
          key={func}
          type="button"
          role="menuitemcheckbox"
          aria-checked={enabled.includes(func)}
          onClick={() => onToggle(func)}
        >
          <i className="check-box">{enabled.includes(func) ? '✓' : ''}</i>
          {t(STAT_LABEL[func])}
        </button>
      ))}
    </div>
  )
}

/// Escape-to-close for the ribbon dropdowns; outside-press / blur / shell
/// chrome-press dismissal lives in the shared useDismissablePopover.
function useEscapeClose(open: boolean, close: () => void): void {
  const closeRef = useRef(close)
  closeRef.current = close
  useEffect(() => {
    if (!open) return
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') closeRef.current()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [open])
}

/// Custom ribbon dropdown replacing the native <select>: macOS pops the native
/// menu over the control (covering ribbon content), while this panel is
/// anchored below its trigger — same pattern as the slides ribbon's .rb-drop.
function MenuSelect({
  label,
  'data-tip': tip,
  className,
  cover = false,
  display,
  value = '',
  options,
  onPick,
  forceOpen = false,
  triggerKeyTip,
  triggerScope,
  menuKeyTipScope,
  keyTips,
}: {
  /// aria-label (mirrors the old select's aria-label)
  readonly label: string
  readonly 'data-tip'?: string
  /// trigger classes for the combobox look (e.g. 'select-like compact')
  readonly className?: string
  /// invisible trigger stretched over the host tool (old .cover-select)
  readonly cover?: boolean
  /// content shown in the trigger (combobox variants)
  readonly display?: React.ReactNode
  /// currently applied value, highlighted in the open panel ('' = none)
  readonly value?: string
  readonly options: readonly {
    value: string
    label: string
    icon?: React.ReactNode
    keyTip?: string
  }[]
  readonly onPick: (value: string) => void
  readonly forceOpen?: boolean | undefined
  readonly triggerKeyTip?: string | undefined
  readonly triggerScope?: string | undefined
  readonly menuKeyTipScope?: string | undefined
  readonly keyTips?: UseKeyTipsResult | undefined
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const isOpen = open || forceOpen
  const presence = usePresence(isOpen)
  const wrapRef = useRef<HTMLDivElement>(null)
  // outside press / window blur / shell chrome press — the shared hook
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  return (
    <div ref={wrapRef} className={`menu-select${cover ? ' menu-select-cover' : ''}`}>
      <button
        type="button"
        style={triggerKeyTip ? { position: 'relative' } : undefined}
        className={cover ? 'cover-select' : className}
        data-tip={tip}
        aria-label={label}
        aria-haspopup="listbox"
        aria-expanded={isOpen}
        onClick={() => setOpen((v) => !v)}
      >
        {!cover && (
          <>
            <span className="menu-select-value">{display}</span>
            <CaretIcon />
          </>
        )}
        {triggerKeyTip && triggerScope && keyTips && (
          <KeyTipBadge
            tip={triggerKeyTip}
            visible={keyTips.isTipVisible(triggerScope, triggerKeyTip)}
            prefix={keyTips.prefix}
          />
        )}
      </button>
      {presence.present && (
        <div
          className="menu-select-drop ui-motion-pop"
          data-state={presence.dataState}
          aria-hidden={presence.closing || undefined}
          role="listbox"
          aria-label={label}
        >
          {options.map((option) => (
            <button
              type="button"
              key={option.value}
              role="option"
              aria-selected={value !== '' && option.value === value}
              className={value !== '' && option.value === value ? 'on' : ''}
              onClick={() => {
                setOpen(false)
                onPick(option.value)
              }}
            >
              {option.icon && <span className="menu-option-icon">{option.icon}</span>}
              {option.label}
              {option.keyTip && menuKeyTipScope && keyTips && (
                <KeyTipBadge
                  tip={option.keyTip}
                  visible={keyTips.isTipVisible(menuKeyTipScope, option.keyTip)}
                  prefix={keyTips.prefix}
                  position="inline"
                />
              )}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}

/// Excel's split toggle: the face applies the command (Underline, Merge &
/// Center, AutoSum), the slim caret beside it opens the related choices. Same
/// pair styling as the split color tools.
function SplitMenu({
  label,
  main,
  mainClass,
  pressed,
  onMain,
  value = '',
  options,
  onPick,
}: {
  readonly label: string
  readonly main: React.ReactNode
  readonly mainClass?: string
  readonly pressed?: boolean
  readonly onMain: () => void
  /// currently applied choice, highlighted in the open panel ('' = none)
  readonly value?: string
  readonly options: readonly { value: string; label: string }[]
  readonly onPick: (value: string) => void
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const wrapRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  return (
    <div ref={wrapRef} className="menu-select color-split split-tool">
      <button
        type="button"
        className={`color-tool${mainClass ? ` ${mainClass}` : ''}${pressed ? ' is-active' : ''}`}
        data-tip={label}
        aria-label={label}
        aria-pressed={pressed}
        onClick={onMain}
      >
        {main}
      </button>
      <button
        type="button"
        className={`color-tool-caret${open ? ' is-active' : ''}`}
        data-tip={label}
        aria-label={label}
        aria-haspopup="listbox"
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
      >
        <CaretIcon />
      </button>
      {presence.present && (
        <div
          className="menu-select-drop ui-motion-pop"
          data-state={presence.dataState}
          aria-hidden={presence.closing || undefined}
          role="listbox"
          aria-label={label}
        >
          {options.map((option) => (
            <button
              type="button"
              key={option.value}
              role="option"
              aria-selected={value !== '' && option.value === value}
              className={value !== '' && option.value === value ? 'on' : ''}
              onClick={() => {
                setOpen(false)
                onPick(option.value)
              }}
            >
              {option.label}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}

/// Cross-app shared shape gallery (slides parity), minus Lines — the grid
/// renderer draws shapes as filled paths and cannot show stroke-only connectors.
const SHEET_SHAPE_GROUPS = SHAPE_GALLERY_GROUPS.filter(
  (g) => g.groupKey !== 'ribbonShapeGroupLines',
)

/// Shapes dropdown: grouped outline-icon grid (same look/content as docs and
/// slides); the trigger is an invisible cover like MenuSelect's `cover` mode.
function ShapeGallerySelect({
  label,
  onPick,
}: {
  readonly label: string
  readonly onPick: (prst: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const wrapRef = useRef<HTMLDivElement>(null)
  // outside press / window blur / shell chrome press — the shared hook
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  return (
    <div ref={wrapRef} className="menu-select menu-select-cover">
      <button
        type="button"
        className="cover-select"
        aria-label={label}
        aria-haspopup="listbox"
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
      />
      {presence.present && (
        <div
          className="menu-select-drop rb-shape-gallery ui-motion-pop"
          data-state={presence.dataState}
          aria-hidden={presence.closing || undefined}
          role="listbox"
          aria-label={label}
        >
          {SHEET_SHAPE_GROUPS.map((group) => (
            <div key={group.groupKey}>
              <div className="rb-drop-title">{t(group.groupKey as StringKey)}</div>
              <div className="rb-shape-grid">
                {group.shapes.map((s) => (
                  <button
                    type="button"
                    key={s.prst}
                    className="rb-shape-cell"
                    data-tip={t(s.labelKey as StringKey)}
                    aria-label={t(s.labelKey as StringKey)}
                    onClick={() => {
                      setOpen(false)
                      onPick(s.prst)
                    }}
                  >
                    <ShapePreview prst={s.prst} size={18} />
                  </button>
                ))}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  )
}

/// MenuSelect variant whose trigger is a free-text input (Excel's font
/// name/size boxes): Enter or clicking away commits the typed value, Esc
/// reverts, the caret opens the preset list.
function EditableMenuSelect({
  label,
  'data-tip': tip,
  className,
  value,
  options,
  onOpen,
  onPick,
  commit,
}: {
  readonly label: string
  readonly 'data-tip'?: string
  readonly className?: string
  readonly value: string
  readonly options: readonly { value: string; label: string; sep?: boolean }[]
  /// fired on the click that opens the list (lazy option loading)
  readonly onOpen?: () => void
  readonly onPick: (value: string) => void
  /// apply typed text (caller validates; invalid input is dropped silently)
  readonly commit: (text: string) => void
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const [draft, setDraftState] = useState<string | null>(null)
  // mirrors draft synchronously: Enter/Esc call blur(), whose handler runs
  // before the setState above lands
  const draftRef = useRef<string | null>(null)
  const setDraft = (next: string | null): void => {
    draftRef.current = next
    setDraftState(next)
  }
  const wrapRef = useRef<HTMLDivElement>(null)
  // outside press / window blur / shell chrome press — the shared hook
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  const commitDraft = (): void => {
    const text = draftRef.current?.trim()
    if (text && text !== value) commit(text)
    setDraft(null)
  }
  return (
    <div ref={wrapRef} className="menu-select">
      <span className={`${className ?? ''} menu-select-edit`} data-tip={tip}>
        <input
          value={draft ?? value}
          aria-label={label}
          onFocus={(event) => event.currentTarget.select()}
          onChange={(event) => setDraft(event.currentTarget.value)}
          onKeyDown={(event) => {
            if (event.key === 'Enter') {
              event.currentTarget.blur() // blur handler commits
            } else if (event.key === 'Escape') {
              setDraft(null)
              event.currentTarget.blur()
            }
          }}
          onBlur={(event) => {
            // focus moved into the dropdown → let the option click win
            if (wrapRef.current?.contains(event.relatedTarget as Node)) return
            commitDraft()
          }}
        />
        <button
          type="button"
          className="menu-select-caret"
          aria-label={label}
          aria-haspopup="listbox"
          aria-expanded={open}
          onClick={() => {
            if (!open) onOpen?.()
            setOpen(!open)
          }}
        >
          <CaretIcon />
        </button>
      </span>
      {presence.present && (
        <div
          className="menu-select-drop ui-motion-pop"
          data-state={presence.dataState}
          aria-hidden={presence.closing || undefined}
          role="listbox"
          aria-label={label}
        >
          {options.map((option) => (
            <button
              type="button"
              key={option.value}
              role="option"
              aria-selected={option.value === value}
              className={`${option.value === value ? 'on' : ''}${option.sep ? ' sep-above' : ''}`}
              onClick={() => {
                setOpen(false)
                setDraft(null)
                onPick(option.value)
              }}
            >
              {option.label}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}

function NumberFormatSelect({
  pattern,
  onCommand,
}: {
  readonly pattern: string
  readonly onCommand: (command: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const current = categoryOptionForPattern(pattern)
  const localized = (label: string): string => {
    const labelKey = NUMBER_FORMAT_LABEL[label]
    return labelKey ? t(labelKey) : label
  }
  return (
    <MenuSelect
      className="select-like"
      label="Number format"
      data-tip={pattern || t('dlgFcNumGeneral')}
      value={current}
      display={localized(current)}
      options={numberFormatCategories().map((category) => ({
        value: category.label,
        label: localized(category.label),
      }))}
      onPick={(value) => {
        const category = numberFormatCategories().find((candidate) => candidate.label === value)
        if (category) onCommand(`format:${category.pattern}`)
      }}
    />
  )
}

/// The Zoom group's percent box, as on Excel's View tab: type a percent and
/// press Enter, or pick one of the presets. It shows the sheet's zoom while
/// the user is not typing in it.
const ZOOM_PRESETS = [400, 200, 150, 125, 100, 75, 50, 25] as const

function ZoomBox({
  percent,
  label,
  onCommit,
}: {
  readonly percent: number
  readonly label: string
  readonly onCommit: (percent: number) => void
}): React.JSX.Element {
  // what the user is typing; null shows the sheet's zoom. Kept in a ref as
  // well: Enter and Escape blur the box, and the blur must see their outcome
  // rather than the render's stale copy
  const [draft, setDraftState] = useState<string | null>(null)
  const draftRef = useRef<string | null>(null)
  const setDraft = (value: string | null): void => {
    draftRef.current = value
    setDraftState(value)
  }
  const commit = (): void => {
    const text = draftRef.current
    setDraft(null)
    if (text === null) return
    const value = Number(text.replace(/[%\s]/g, '').replace(',', '.'))
    if (Number.isFinite(value) && value > 0) onCommit(clampZoomPercent(Math.round(value)))
  }
  return (
    <label className="zoom-box">
      <span>{label}</span>
      <input
        type="text"
        inputMode="numeric"
        list="sheets-zoom-presets"
        aria-label={label}
        value={draft ?? `${percent}%`}
        onFocus={(event) => {
          setDraft(String(percent))
          event.currentTarget.select()
        }}
        onChange={(event) => {
          setDraft(event.target.value)
          // picking a preset from the list commits at once, as Excel's box does;
          // typing the same text key by key waits for Enter
          const inputType = (event.nativeEvent as InputEvent).inputType
          if (
            /^\d+%$/.test(event.target.value) &&
            (inputType === undefined || inputType === 'insertReplacementText')
          ) {
            commit()
          }
        }}
        onKeyDown={(event) => {
          if (event.key === 'Enter') {
            event.preventDefault()
            commit()
            event.currentTarget.blur()
          } else if (event.key === 'Escape') {
            setDraft(null)
            event.currentTarget.blur()
          }
        }}
        onBlur={commit}
      />
      <datalist id="sheets-zoom-presets">
        {ZOOM_PRESETS.map((preset) => (
          <option key={preset} value={`${preset}%`} />
        ))}
      </datalist>
    </label>
  )
}

function RibbonGroup({
  id,
  label,
  icon,
  onLauncher,
  launcherTip,
  children,
}: {
  /// the label's i18n key: ribbon-scaling.ts names the group by it
  readonly id?: string
  readonly label: string
  /// glyph of the folded group button; by default the group's first glyph
  readonly icon?: string
  /// Optional Excel-style group dialog launcher (↘) in the bottom-right corner.
  readonly onLauncher?: () => void
  readonly launcherTip?: string
  readonly children: React.ReactNode
}): React.JSX.Element {
  // No visible group captions — the label stays for assistive tech. When the
  // band runs out of room ribbon-fit folds the group (COLLAPSED_CLASS): the
  // contents hide behind one button named after the group, which drops them
  // down as a popup, as Excel's narrow ribbon does. The popup state is a data
  // attribute, not a class: re-rendering className would wipe the classes
  // ribbon-fit sets on this element.
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const groupRef = useRef<HTMLElement>(null)
  const iconRef = useRef<HTMLSpanElement>(null)
  const contentRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(open, () => setOpen(false), { inside: () => [groupRef.current] })
  useEscapeClose(open, () => setOpen(false))
  // The folded button wears the group's first glyph, as Excel's group buttons
  // do; copied after each render so it follows the group's contents.
  useLayoutEffect(() => {
    const target = iconRef.current
    const content = contentRef.current
    if (icon || !target || !content) return
    const glyph =
      content.querySelector('.tool-symbol svg') ??
      content.querySelector('.tool-symbol') ??
      content.querySelector('svg')
    const html = glyph?.outerHTML ?? ''
    if (target.innerHTML !== html) target.innerHTML = html
  })
  return (
    <section
      ref={groupRef}
      className="ribbon-group"
      style={onLauncher ? { position: 'relative' } : undefined}
      data-group={id}
      aria-label={label}
      data-group-open={presence.present || undefined}
      data-group-state={presence.present ? presence.dataState : undefined}
    >
      <button
        type="button"
        className="ribbon-group-fold"
        aria-haspopup="true"
        aria-expanded={open}
        data-tip={label}
        onClick={() => setOpen((v) => !v)}
      >
        <span className="tool-icon-row">
          {icon ? (
            <ToolSymbol symbol={icon} />
          ) : (
            <span className="tool-symbol" ref={iconRef} aria-hidden="true" />
          )}
          <CaretIcon />
        </span>
        <span>
          <strong>{label}</strong>
        </span>
      </button>
      <div
        ref={contentRef}
        className="ribbon-group-content"
        onClick={(event) => {
          // a command run from the popup closes it; a trigger that opens a
          // menu of its own (aria-haspopup) keeps it open
          if (!open) return
          const button = (event.target as HTMLElement).closest('button')
          if (button && !button.hasAttribute('aria-haspopup')) setOpen(false)
        }}
      >
        {children}
        {onLauncher && (
          <button
            type="button"
            className="ribbon-group-launcher"
            data-group-launcher={id}
            aria-label={launcherTip ?? label}
            data-tip={launcherTip ?? label}
            style={{
              position: 'absolute',
              right: 2,
              bottom: 1,
              width: 14,
              height: 14,
              padding: 0,
              border: 0,
              borderRadius: 2,
              background: 'transparent',
              color: 'var(--text-secondary)',
              fontSize: 10,
              lineHeight: 1,
              display: 'inline-flex',
              alignItems: 'center',
              justifyContent: 'center',
              cursor: 'pointer',
            }}
            onMouseDown={(e) => e.preventDefault()}
            onClick={onLauncher}
          >
            ↘
          </button>
        )}
      </div>
    </section>
  )
}

function RibbonButton({
  label,
  detail,
  symbol,
  accent = false,
  menu = false,
  compact = false,
  large = false,
  active = false,
  disabled = false,
  keyTip,
  keyTipScope,
  keyTips,
  onClick,
}: {
  readonly label: string
  readonly detail: string
  readonly symbol: string
  readonly accent?: boolean
  readonly menu?: boolean
  /** Icon-only in narrow windows (e.g. Cut/Copy). */
  readonly compact?: boolean
  /** Icon over label, for the tall Insert-tab buttons. */
  readonly large?: boolean
  /** Pressed-state echo (e.g. highlighting the current chart type). */
  readonly active?: boolean
  readonly disabled?: boolean
  readonly keyTip?: string
  readonly keyTipScope?: string
  readonly keyTips?: UseKeyTipsResult
  readonly onClick: () => void
}): React.JSX.Element {
  return (
    <button
      style={keyTip ? { position: 'relative' } : undefined}
      className={`ribbon-tool as-button ${accent ? 'accent' : ''} ${compact ? 'compact-icon' : ''} ${large ? 'large' : ''} ${active ? 'active' : ''}`}
      onClick={onClick}
      disabled={disabled}
      data-tip={label}
      data-tip-detail={detail}
    >
      {large ? (
        // The dropdown caret sits beside the icon (top row, inside the
        // hover plate), not after the label
        <span className="tool-icon-row">
          <ToolSymbol symbol={symbol} />
          {menu && <CaretIcon />}
        </span>
      ) : (
        <ToolSymbol symbol={symbol} />
      )}
      <span>
        <strong>
          {label}
          {!large && menu && <CaretIcon />}
        </strong>
        <small>{detail}</small>
      </span>
      {keyTip && keyTipScope && keyTips && (
        <KeyTipBadge
          tip={keyTip}
          visible={keyTips.isTipVisible(keyTipScope, keyTip)}
          prefix={keyTips.prefix}
        />
      )}
    </button>
  )
}

function fillSeriesDefaultType(numberFormat: string | undefined): FillSeriesType {
  return numberFormat && numberFormatLabel(numberFormat) === 'Date' ? 'date' : 'linear'
}

/// The host a query reads from, shown next to its name so the reader can see
/// where a refresh would go before they ask for one.
function queryConnectionHost(source: string): string {
  try {
    return new URL(source).host
  } catch {
    return source
  }
}

function TemplateGalleryDialog({
  templates,
  loading,
  onSelect,
  onClose,
}: {
  readonly templates: readonly WorkbookTemplateInfo[]
  readonly loading: boolean
  readonly onSelect: (templateId: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [selectedId, setSelectedId] = useState<string>('')
  const modal = useModalDialog(onClose)
  const effectiveId = selectedId || templates[0]?.id || ''
  const selectedTemplate = templates.find((item) => item.id === effectiveId) ?? templates[0]

  const commit = (): void => {
    if (selectedTemplate) onSelect(selectedTemplate.id)
  }

  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog sheet-tab-dialog"
        role="dialog"
        {...modal}
        aria-label={t('appNewFromTemplateTitle')}
        data-testid="template-gallery-dialog"
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t('appNewFromTemplateTitle')}</header>
        <section className="dialog-body">
          {loading ? (
            <p className="dialog-note">Loading templates…</p>
          ) : templates.length === 0 ? (
            <p className="dialog-note">No templates available.</p>
          ) : (
            <>
              <label className="dialog-span sheet-tab-label">
                Template:
                <select
                  autoFocus
                  size={Math.min(8, Math.max(4, templates.length))}
                  className="sheet-tab-select"
                  value={effectiveId}
                  onChange={(event) => setSelectedId(event.target.value)}
                  onDoubleClick={commit}
                >
                  {templates.map((item) => (
                    <option key={item.id} value={item.id}>
                      {item.name}
                    </option>
                  ))}
                </select>
              </label>
              {selectedTemplate && <p className="dialog-note">{selectedTemplate.description}</p>}
            </>
          )}
        </section>
        <div className="dialog-actions">
          <button type="button" className="secondary" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary-action"
            disabled={loading || !selectedTemplate}
            onClick={commit}
          >
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
