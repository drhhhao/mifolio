/**
 * Ribbon: tab bar + grouped buttons. Same mechanism as the apps/docs Ribbon
 * (local state switches tabs, .ribbon-body dispatches); content is trimmed to slide capabilities,
 * unimplemented items are grayed placeholders.
 */
import {
  accentColors,
  pictureEffectSections,
  shapeEffectSections,
  textEffectSections,
  type EffectPaneSection,
} from '../effect-presets'
import React, {
  useCallback,
  useContext,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from 'react'
import { createPortal } from 'react-dom'
import { SpringTrack } from './SpringTrack'
import { PresenceWrap, usePresenceValue } from './PresenceSlot'
import type {
  GradientFillSpec,
  PictureFormatPatch,
  SchemeFillSpec,
  TransitionKind,
} from '../../shared/ipc'
import type { ChartStyleInfo } from '@mifolio/pptx-render'
import {
  CommandSearchBox,
  KeyTipBadge,
  QatBar,
  useDismissablePopover,
  useEscapeLayer,
  useKeyTips,
  useQatPrefs,
  useRibbonCollapse,
  RibbonEdgeScroll,
  ColorPicker,
  ColorPickerThemeContext,
  Dropdown,
  THEME_COLORS,
  THEME_COLOR_SHADES,
  STANDARD_COLORS,
  type CommandSearchItem,
  type KeyTipItem,
  type QatCommand,
  type ThemeColorPick,
  type ThemePaletteCell,
} from '@mifolio/ui'
import {
  createRecentColorSession,
  getRecentColors,
  type RecentColorSession,
} from '../recent-colors'
import { ICON_COLORS, isChartexKind } from '../insert-presets'
import { THEME_PRESETS, type SlideThemePreset } from '../themes'
import { sameColors, schemeKey, variantsFor } from '../theme-variants'
import { VariantSwatch } from './VariantSwatch'
import { restoreEditSelection } from '../TextEditOverlay'
import { armColorInput, toPickerHex } from '../color-input'
import { nextPreset, prevPreset } from '../zoom-steps'
import {
  animGalleryFor,
  MOTION_PATH_CUSTOM,
  MOTION_PATH_GALLERY,
  animGalleryStrip,
  motionPathBox,
  motionPathFamilyEntry,
  type AnimGalleryClass,
  type AnimGalleryEntry,
  type MotionPathFamilyEntry,
} from '../anim-gallery'
import { animClassOf } from '../animation-play'
import { transitionSoundLabel } from '../transition-sounds'
import { TABLE_SHADING_COLORS } from './table-shading-colors'
import { useI18n, type StringKey } from '../i18n/locale'
import { RibbonDrawTab, type PenPanel } from './DrawTab'
import {
  IconSlideMaster,
  IconHandoutMaster,
  IconNotesMaster,
  IconArrangeAll,
  IconComment,
  IconBook,
  IconLock,
  IconSpellcheck,
  IconTranslate,
  IconPen,
  IconCustomShow,
  IconHideSlide,
  IconFormatPainter,
  IconNavPane,
  IconOutlineView,
  IconPageColor,
  IconApplyAll,
  IconEffectOptions,
  IconPageSize,
  IconPlayCurrent,
  IconTransition,
  IconPlayFromStart,
  IconPresenterView,
  IconPrintLayout,
  IconNotesPage,
  IconReadMode,
  IconRecord,
  IconRemoveBg,
  IconRehearse,
  IconSave,
  IconSetupShow,
  IconSparkle,
  IconFitWindow,
  IconZoom100,
  IconZoomIn,
  IconZoomOut,
  IconSwitchRowCol,
  IconEditChartData,
  IconChangeChartType,
  AnimEffectIcon,
  IconPageBorders,
  IconPosition,
  IconArrange,
  IconRefresh,
  IconPalette,
  IconBrightness,
  IconPictureEffects,
  IconAltText,
  IconTextFill,
  IconTextEffects,
  IconMergeShapes,
  IconMargins,
  IconTextBox,
  IconWordArt,
  IconBringForward,
  IconSendBackward,
  IconObjAlignLeft,
  IconObjGroup,
  IconNoneX,
  IconPathDiagonal,
  IconShapes,
  IconShapeStyle,
  IconFillColor,
  IconObjFlipH,
  IconObjFlipV,
  IconReplacePicture,
  IconRotateLeft,
  IconRotateRight,
  IconSelectionPane,
  Icon3d,
  IconRowAbove,
  IconRowBelow,
  IconColLeft,
  IconColRight,
  IconMergeRight,
  IconCursor,
  IconObjDistributeH,
  IconObjDistributeV,
  IconTrash,
  IconSplit,
  IconObjAlignTop,
  IconObjAlignMiddle,
  IconObjAlignBottom,
  IconAlignLeft,
  IconAlignCenter,
  IconAlignRight,
  IconEraser,
  IconTransparency,
  IconBordersAll,
  IconBordersNone,
  IconCrop,
  IconPlus,
} from './icons'
import { TableSizeField } from './TableSizeField'
import { IconColWidth, IconRowHeight, IconTextDirection } from './icons'
// brand-supplied textures
import texPaper from '../assets/textures/paper.png'
import texCanvas from '../assets/textures/canvas.png'
import texWood from '../assets/textures/wood.png'
import texMarble from '../assets/textures/marble.png'
import texGranite from '../assets/textures/granite.png'
import texDenim from '../assets/textures/denim.png'
import texCork from '../assets/textures/cork.png'
import texParchment from '../assets/textures/parchment.png'
import { ChartTypeDialog, isSurfaceKind, readsColumnsByPosition } from './ChartTypeDialog'
import { quickLayoutActive, quickLayoutOp, quickLayoutsFor } from '../chart-quick-layouts'
import {
  BIG,
  STACK_ICON,
  Group,
  RbCaret,
  RIBBON_SHAPE_STYLES,
  closeSiblingPanels,
  type Props,
  type InsertDropKey,
  type RibbonPanelKey,
  type RibbonTabCtx,
} from './ribbon-shared'
import { TextDirectionMenu } from './ribbon-shared'
export type { FormatCmd, SlidesViewMode } from './ribbon-shared'
import type { FormatCmd } from './ribbon-shared'
import {
  TRANSITION_CATEGORY_LABEL,
  TRANSITION_GALLERY,
  TRANSITION_KINDS,
  TRANSITION_LABEL,
  TRANSITION_VARIANT_LABEL,
  transitionDurationMs,
  transitionVariantsOf,
} from '../transition-options'
import { animGalleryKindOf, animOptionGroups } from '../anim-effect-options'
import { RibbonHomeTab } from './RibbonHomeTab'
import { ArrangeRows } from './ArrangeMenu'
import { onMenuArrowKeys } from './RibbonSubmenu'
import { CELL_MARGIN_PRESETS } from '../table-actions'
import {
  ALIGN_ROWS,
  ALIGN_TARGET_ROWS,
  ARRANGE_ROWS,
  REORDER_ROWS,
  ROTATE_ROWS,
  type ArrangeEntry,
} from '../commands/arrange-menu'
import {
  CorrectionsMenu,
  ArtisticEffectsMenu,
  ChangePictureMenu,
  PictureQualityMenu,
  ColorMenu,
  CropMenu,
  EffectsMenu,
  PictureSizeFields,
  PictureStylesMenu,
  TransparencyMenu,
} from './RibbonPictureMenus'
import { RibbonInsertTab, SHAPE_SUBMENU_KEYTIPS } from './RibbonInsertTab'
import { RibbonSmartArtTab } from './RibbonSmartArtTab'
import {
  DEFAULT_MEDIA_PLAYBACK_CONFIG,
  RibbonMediaTab,
  type MediaPlaybackConfig,
} from './RibbonMediaTab'
import { ShapeGalleryContent } from './ShapeGalleryPopover'
import {
  autoContextTabForElement,
  contextTabForElement,
  contextTabsForElement,
  type ContextTab,
} from './context-tabs'
import { MODEL3D_VIEWS } from '../model3d/views'
import { withRibbonMotion, type RibbonMotionSpec } from '@mifolio/ui/ribbon-fit-motion'
import { FIT_ATTR, fitRibbon, type FitStep } from './ribbon-fit'
import {
  defaultNewSlideSize,
  isPortrait,
  matchSlideSizePreset,
  presetSize,
  saveDefaultNewSlideSize,
} from '../slide-size'
import { NO_ROTATION } from '@mifolio/pptx-engine/model3d'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')
/** shell tab mode: the tab strip above owns traffic lights / caption buttons */
const IN_TAB = new URLSearchParams(window.location.search).get('mode') === 'tab'

type MainTab =
  | 'file'
  | 'home'
  | 'insert'
  | 'draw'
  | 'design'
  | 'transitions'
  | 'animations'
  | 'slideShow'
  | 'record'
  | 'review'
  | 'view'

// Mac has no "File" tab (file operations go through the native menu), Windows does
const TABS: readonly MainTab[] = IS_MAC
  ? [
      'home',
      'insert',
      'draw',
      'design',
      'transitions',
      'animations',
      'slideShow',
      'record',
      'review',
      'view',
    ]
  : [
      'file',
      'home',
      'insert',
      'draw',
      'design',
      'transitions',
      'animations',
      'slideShow',
      'record',
      'review',
      'view',
    ]

const TAB_LABEL: Record<MainTab | Exclude<ContextTab, 'mediaPlayback'>, StringKey> = {
  file: 'ribbonTabFile',
  home: 'ribbonTabHome',
  insert: 'ribbonTabInsert',
  draw: 'ribbonTabDraw',
  design: 'ribbonTabDesign',
  transitions: 'ribbonTabTransitions',
  animations: 'ribbonTabAnimations',
  slideShow: 'ribbonTabSlideShow',
  record: 'ribbonRecord',
  review: 'ribbonTabReview',
  view: 'ribbonTabView',
  tableDesign: 'ribbonTabTableDesign',
  tableLayout: 'ribbonTabTableLayout',
  chartDesign: 'ribbonTabChartDesign',
  pictureFormat: 'ribbonTabPictureFormat',
  model3dFormat: 'ribbonTabModel3d',
  smartArtDesign: 'ribbonTabSmartArtDesign',
  shapeFormat: 'ribbonTabShapeFormat',
}

const tabDisplayLabel = (
  tb: MainTab | ContextTab,
  translate: (key: StringKey) => string,
): string => (tb === 'mediaPlayback' ? 'Playback' : translate(TAB_LABEL[tb]))

/** PowerPoint Alt KeyTips for top-level ribbon tabs. */
const MAIN_TAB_KEYTIPS: Record<MainTab, string> = {
  file: 'F',
  home: 'H',
  insert: 'N',
  draw: 'JI',
  design: 'G',
  transitions: 'K',
  animations: 'A',
  slideShow: 'S',
  record: 'C',
  review: 'R',
  view: 'W',
}

/** Group dialog launcher button rendered in the bottom-right corner of Home tab groups. */
function DialogLauncherBtn({
  group,
  label,
  keyTip,
  showKeyTip,
  keyTipPrefix,
  disabled,
  onClick,
}: {
  group: 'font' | 'paragraph' | 'drawing'
  label: string
  keyTip: string
  showKeyTip: boolean
  keyTipPrefix: string
  disabled?: boolean
  onClick: () => void
}) {
  return (
    <button
      type="button"
      className="rb-dialog-launcher"
      data-dialog-launcher={group}
      aria-label={label}
      data-tip={label}
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      <svg width="10" height="10" viewBox="0 0 12 12" fill="none" aria-hidden="true">
        <path
          d="M2 2h7v2M2 2v7h2M4.5 4.5 10 10M7 10h3V7"
          stroke="currentColor"
          strokeWidth="1.2"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
      <KeyTipBadge
        tip={keyTip}
        visible={showKeyTip}
        prefix={keyTipPrefix}
        position="bottom-right"
      />
    </button>
  )
}

// display names only — tp.name stays as written into theme*.xml
const THEME_NAME: Record<string, StringKey> = {
  office: 'ribbonThemeOffice',
  ember: 'ribbonThemeEmber',
  indigo: 'ribbonThemeIndigo',
  forest: 'ribbonThemeForest',
  cream: 'ribbonThemeCream',
  rose: 'ribbonThemeRose',
  graphite: 'ribbonThemeGraphite',
  midnight: 'ribbonThemeMidnight',
}
const themeDisplayName = (tp: SlideThemePreset, t: (key: StringKey) => string): string =>
  THEME_NAME[tp.id] ? t(THEME_NAME[tp.id]) : tp.name

/** Transitions shown on the ribbon itself; the rest are in the gallery's drop-down. */
const TRANS_STRIP = 8

const MERGE_MODES = [
  ['union', 'ribbonMergeUnion'],
  ['combine', 'ribbonMergeCombine'],
  ['fragment', 'ribbonMergeFragment'],
  ['intersect', 'ribbonMergeIntersect'],
  ['subtract', 'ribbonMergeSubtract'],
] as const

const ANIM_CLS_TITLE: Record<AnimGalleryClass, StringKey> = {
  entr: 'ribbonAnimEntrance',
  emph: 'ribbonAnimEmphasis',
  exit: 'ribbonAnimExit',
  media: 'ribbonAnimMedia',
}

/** A preset motion path drawn as its own icon. */
function MotionPathIcon({ path, size }: { path: string; size: number }) {
  const box = motionPathBox(path)
  const side = Math.max(box.w, box.h, 0.01)
  const pad = side * 0.12
  return (
    <svg
      width={size}
      height={size}
      viewBox={`${box.x - (side - box.w) / 2 - pad} ${box.y - (side - box.h) / 2 - pad} ${side + pad * 2} ${side + pad * 2}`}
      fill="none"
      stroke="currentColor"
      strokeLinecap="round"
      strokeLinejoin="round"
    >
      <path d={path} strokeWidth={1.5} vectorEffect="non-scaling-stroke" />
    </svg>
  )
}

// ── Constants + helper components used by contextual tabs ─────────────────────

/** Mini table thumbnail of a preset style (colors match the engine-side TABLE_STYLE_PRESETS literals) */
function TableMiniPreview({
  header,
  band,
  rowLine,
  gridLine,
  outline,
}: {
  /** Header row background color */
  header?: string
  /** Banded stripe color (rows 2/4) */
  band?: string
  /** Horizontal line color between rows */
  rowLine?: string
  /** All-gridlines color (horizontal + vertical) */
  gridLine?: string
  /** Outer border color */
  outline?: string
}) {
  const W = 44
  const H = 26
  const rows = 4
  const cols = 3
  const rh = H / rows
  const cw = W / cols
  const hLines = [1, 2, 3].map((i) => i * rh)
  const line = gridLine ?? rowLine
  return (
    <svg width={W} height={H} shapeRendering="crispEdges" aria-hidden>
      <rect x={0} y={0} width={W} height={H} fill="#fff" />
      {band &&
        [1, 3].map((r) => <rect key={r} x={0} y={r * rh} width={W} height={rh} fill={band} />)}
      {header && <rect x={0} y={0} width={W} height={rh} fill={header} />}
      {line &&
        hLines.map((y) => (
          <line key={y} x1={0} y1={y} x2={W} y2={y} stroke={line} strokeWidth={1} />
        ))}
      {gridLine &&
        [1, 2].map((c) => (
          <line key={c} x1={c * cw} y1={0} x2={c * cw} y2={H} stroke={gridLine} strokeWidth={1} />
        ))}
      <rect
        x={0.5}
        y={0.5}
        width={W - 1}
        height={H - 1}
        fill="none"
        stroke={outline ?? '#E3E3E3'}
        strokeWidth={1}
      />
    </svg>
  )
}

/** UI descriptions of the 8 table preset styles */
const TABLE_STYLE_PRESETS_UI: Array<{
  key: string
  label: StringKey
  preview: { header?: string; band?: string; rowLine?: string; gridLine?: string; outline?: string }
}> = [
  { key: 'none', label: 'ribbonTableStyleNone', preview: {} },
  {
    key: 'lightGrid',
    label: 'ribbonTableStyleLightGrid',
    preview: { gridLine: '#BFBFBF', outline: '#BFBFBF' },
  },
  {
    key: 'zebraBlue',
    label: 'ribbonTableStyleZebraBlue',
    preview: { header: '#4472C4', band: '#D6E4F0', outline: '#C9D8EA' },
  },
  {
    key: 'zebraGray',
    label: 'ribbonTableStyleZebraGray',
    preview: { header: '#595959', band: '#EDEDED', outline: '#D0D0D0' },
  },
  {
    key: 'headerDarkBlue',
    label: 'ribbonTableStyleHeaderDarkBlue',
    preview: { header: '#1F3864', rowLine: '#D9D9D9', outline: '#D0D0D0' },
  },
  {
    key: 'headerOrange',
    label: 'ribbonTableStyleHeaderOrange',
    preview: { header: '#ED7D31', rowLine: '#D9D9D9', outline: '#D0D0D0' },
  },
  { key: 'noBorder', label: 'ribbonTableStyleNoBorder', preview: { band: '#F2F2F2' } },
  {
    key: 'fullBorder',
    label: 'ribbonTableStyleFullBorder',
    preview: { gridLine: '#595959', outline: '#595959' },
  },
]

/** Chart style presets (legend/gridlines/data labels/bar width combinations, applied to the same-named EditChartOp fields) */
interface ChartStylePreset {
  key: string
  label: StringKey
  style: {
    legendPos: 'b' | 't' | 'r' | 'l' | 'none'
    dataLabels: boolean
    gridlines: boolean
    gapWidthPct: number
  }
}
const CHART_STYLE_PRESETS: ChartStylePreset[] = [
  {
    key: 'classic',
    label: 'ribbonChartStyleClassic',
    style: { legendPos: 'b', dataLabels: false, gridlines: false, gapWidthPct: 150 },
  },
  {
    key: 'grid',
    label: 'ribbonChartStyleGrid',
    style: { legendPos: 'b', dataLabels: false, gridlines: true, gapWidthPct: 150 },
  },
  {
    key: 'labeled',
    label: 'ribbonDataLabels',
    style: { legendPos: 'b', dataLabels: true, gridlines: false, gapWidthPct: 150 },
  },
  {
    key: 'detail',
    label: 'ribbonChartStyleDetail',
    style: { legendPos: 'b', dataLabels: true, gridlines: true, gapWidthPct: 150 },
  },
  {
    key: 'minimal',
    label: 'ribbonChartStyleMinimal',
    style: { legendPos: 'none', dataLabels: false, gridlines: false, gapWidthPct: 150 },
  },
  {
    key: 'minimal-labeled',
    label: 'ribbonChartStyleMinimalLabeled',
    style: { legendPos: 'none', dataLabels: true, gridlines: false, gapWidthPct: 150 },
  },
  {
    key: 'bold',
    label: 'ribbonChartStyleBold',
    style: { legendPos: 'b', dataLabels: false, gridlines: true, gapWidthPct: 50 },
  },
  {
    key: 'slim',
    label: 'ribbonChartStyleSlim',
    style: { legendPos: 'b', dataLabels: false, gridlines: true, gapWidthPct: 300 },
  },
  {
    key: 'legend-top',
    label: 'ribbonChartStyleLegendTop',
    style: { legendPos: 't', dataLabels: false, gridlines: true, gapWidthPct: 150 },
  },
  {
    key: 'legend-right',
    label: 'ribbonChartStyleLegendRight',
    style: { legendPos: 'r', dataLabels: false, gridlines: true, gapWidthPct: 150 },
  },
]

/** Whether the current chart style matches a preset (bar width compared only for bar-family charts). */
function chartPresetActive(info: ChartStyleInfo | null | undefined, p: ChartStylePreset): boolean {
  if (!info) return false
  const s = p.style
  const barKind =
    info.kind === 'bar' ||
    info.kind === 'bar3D' ||
    info.kind === 'barStacked' ||
    info.kind === 'comboBarLine'
  return (
    info.legendPos === s.legendPos &&
    info.dataLabels === s.dataLabels &&
    info.gridlines === s.gridlines &&
    (!barKind || (info.gapWidthPct ?? 150) === s.gapWidthPct)
  )
}

/** Style preset thumbnail (draws a bar/line/pie sample per the current chart type). */
function ChartStyleThumb({
  kind,
  style,
}: {
  kind?: ChartStyleInfo['kind']
  style: ChartStylePreset['style']
}) {
  const W = 64
  const H = 40
  const C1 = '#4472C4'
  const C2 = '#ED7D31'
  const plot = { x: 5, y: 4, w: W - 10, h: H - 9 }
  if (style.legendPos === 'b') plot.h -= 6
  else if (style.legendPos === 't') {
    plot.y += 7
    plot.h -= 7
  } else if (style.legendPos === 'r') plot.w -= 13
  else if (style.legendPos === 'l') {
    plot.x += 13
    plot.w -= 13
  }
  const els: ReactNode[] = []
  const family =
    kind === 'line' || kind === 'area' || kind === 'scatter' || kind === 'radar'
      ? 'line'
      : kind === 'pie' || kind === 'pie3D' || kind === 'doughnut'
        ? 'pie'
        : 'bar'
  if (style.gridlines && family !== 'pie') {
    for (let i = 1; i <= 3; i++) {
      const y = plot.y + (plot.h * i) / 4
      els.push(
        <line
          key={`g${i}`}
          x1={plot.x}
          y1={y}
          x2={plot.x + plot.w}
          y2={y}
          stroke="#DADADA"
          strokeWidth={0.8}
        />,
      )
    }
  }
  if (family === 'bar') {
    const vals: Array<[number, number]> = [
      [0.55, 0.35],
      [0.8, 0.5],
      [0.65, 0.9],
    ]
    const slot = plot.w / 3
    const barW = Math.min(slot / (2 + style.gapWidthPct / 100), slot * 0.45)
    vals.forEach(([a, b], i) => {
      const gx = plot.x + i * slot + (slot - barW * 2) / 2
      const draw = (v: number, off: number, color: string, key: string) => {
        const h = plot.h * v
        els.push(
          <rect
            key={key}
            x={gx + off}
            y={plot.y + plot.h - h}
            width={barW}
            height={h}
            fill={color}
          />,
        )
        if (style.dataLabels)
          els.push(
            <circle
              key={`${key}d`}
              cx={gx + off + barW / 2}
              cy={plot.y + plot.h - h - 2.5}
              r={1.1}
              fill="#777"
            />,
          )
      }
      draw(a, 0, C1, `b${i}a`)
      draw(b, barW, C2, `b${i}b`)
    })
  } else if (family === 'line') {
    const mk = (vals: number[], color: string, key: string) => {
      const pts = vals.map(
        (v, i) => [plot.x + (plot.w * (i + 0.5)) / vals.length, plot.y + plot.h * (1 - v)] as const,
      )
      els.push(
        <polyline
          key={key}
          points={pts.map((p) => p.join(',')).join(' ')}
          fill="none"
          stroke={color}
          strokeWidth={1.5}
        />,
      )
      if (style.dataLabels)
        pts.forEach((p, i) =>
          els.push(<circle key={`${key}d${i}`} cx={p[0]} cy={p[1] - 2.5} r={1.1} fill="#777" />),
        )
    }
    mk([0.3, 0.55, 0.45, 0.8], C1, 'l1')
    mk([0.15, 0.35, 0.6, 0.5], C2, 'l2')
  } else {
    const cx = plot.x + plot.w / 2
    const cy = plot.y + plot.h / 2
    const r = Math.min(plot.w, plot.h) / 2 - 1
    // Main circle + 120° sector (clockwise from 12 o'clock)
    els.push(<circle key="p1" cx={cx} cy={cy} r={r} fill={C1} />)
    const a = ((-90 + 120) * Math.PI) / 180
    els.push(
      <path
        key="p2"
        d={`M ${cx} ${cy} L ${cx} ${cy - r} A ${r} ${r} 0 0 1 ${cx + Math.cos(a) * r} ${cy + Math.sin(a) * r} Z`}
        fill={C2}
      />,
    )
    if (kind === 'doughnut')
      els.push(<circle key="ph" cx={cx} cy={cy} r={r * 0.45} fill="var(--surface, #fff)" />)
    if (style.dataLabels) {
      els.push(<circle key="pd1" cx={cx - r * 0.45} cy={cy + r * 0.2} r={1.1} fill="#fff" />)
      els.push(<circle key="pd2" cx={cx + r * 0.5} cy={cy - r * 0.3} r={1.1} fill="#fff" />)
    }
  }
  // Legend dots
  if (style.legendPos !== 'none') {
    const horiz = style.legendPos === 'b' || style.legendPos === 't'
    const ly = style.legendPos === 'b' ? H - 4 : style.legendPos === 't' ? 4 : H / 2 - 3
    const lx = style.legendPos === 'r' ? W - 9 : style.legendPos === 'l' ? 4 : W / 2 - 7
    els.push(<rect key="lg1" x={lx} y={ly - 1.5} width={5} height={3} fill={C1} />)
    els.push(
      <rect
        key="lg2"
        x={horiz ? lx + 9 : lx}
        y={horiz ? ly - 1.5 : ly + 4.5}
        width={5}
        height={3}
        fill={C2}
      />,
    )
  }
  return (
    <svg width={W} height={H} viewBox={`0 0 ${W} ${H}`} aria-hidden>
      {els}
    </svg>
  )
}

/** Chart color schemes */
const CHART_COLOR_SCHEME_UI: Array<{ key: string; label: StringKey; colors: string[] }> = [
  { key: 'default', label: 'ribbonSchemeDefault', colors: [] },
  { key: 'blue', label: 'ribbonSchemeBlue', colors: ['#2E75B6', '#4472C4', '#5B9BD5', '#70AD47'] },
  { key: 'warm', label: 'ribbonSchemeWarm', colors: ['#ED7D31', '#FFC000', '#FF0000', '#C55A11'] },
  { key: 'cool', label: 'ribbonSchemeCool', colors: ['#0070C0', '#00B0F0', '#00B0A0', '#7030A0'] },
  { key: 'mono', label: 'ribbonSchemeMono', colors: ['#404040', '#666666', '#888888', '#AAAAAA'] },
]

/** Table option toggle button (state can't be displayed, click only toggles). */
function TableToggleBtn({
  label,
  on,
  disabled,
  onClick,
  offClick,
}: {
  label: string
  on: boolean
  disabled?: boolean
  onClick: () => void
  offClick: () => void
}) {
  const { t } = useI18n()
  return (
    <button
      className={`rb-icon ${on ? 'active' : ''}`}
      disabled={disabled}
      data-tip={t(on ? 'ribbonToggleOffTip' : 'ribbonToggleOnTip', { name: label })}
      onClick={() => (on ? offClick() : onClick())}
    >
      {label}
    </button>
  )
}

/** Per tab, the small-label steps of the narrowing ladder (ribbon-fit.ts), in
 * the order they are taken as the window narrows: PowerPoint for Mac's order
 * where it has one, otherwise from the right. They come after the band has
 * gone tight and before any big button gives up its caption, and between them
 * they reach every small labelled row of the tab, so no big caption goes while
 * a small label is still showing. A tab with no entry has no small rows. */
const FIT_ORDER: Record<string, readonly FitStep[]> = {
  // Insert's and Drawing's small rows drop their labels, then Slides'
  home: [
    ['homeInsert', 'icons'],
    ['drawing', 'icons'],
    ['slides', 'icons'],
  ],
  // Date & Time, Slide Number and Object go to a column of icons, then 3D
  // Models, SmartArt and Chart to labelled rows and to their icons
  insert: [
    ['insertText', 'stack'],
    ['insertIllustrations', 'rows'],
    ['insertIllustrations', 'stack'],
  ],
  animations: [['animAdvanced', 'stack']],
  // Set Up's Hide Slide / Rehearse Timings / Record go to rows, then Custom
  // Slide Show to a row and to its icon; last, Set Up's rows to their icons
  slideShow: [
    ['showSetUp', 'rows'],
    ['showStart', 'rows'],
    ['showStart', 'stack'],
    ['showSetUp', 'stack'],
  ],
  tableLayout: [
    ['tblAlign', 'icons'],
    ['tblCellSize', 'icons'],
  ],
  pictureFormat: [
    ['picArrange', 'icons'],
    ['picStyles', 'icons'],
    ['picAdjust', 'icons'],
  ],
  smartArtDesign: [['smartCreate', 'icons']],
  shapeFormat: [
    ['shpArrange', 'icons'],
    ['shpWordArt', 'icons'],
    ['shpStyles', 'icons'],
    ['shpInsert', 'icons'],
  ],
}

/** what slides to its new place when the band takes or gives back a fit step
 * (@mifolio/ui ribbon-fit-motion); open drop-down panels are left alone */
const RIBBON_MOTION: RibbonMotionSpec = {
  parts:
    'button, input, label, select, .rb-font-btn, .rb-trans-row, .rb-label, .ribbon-sep, .rb-mini-sep',
  // a group that has taken `rows` counts once, one that has taken `icons` through its items
  steps: `[${FIT_ATTR}~='rows'], [${FIT_ATTR}~='icons'] > .ribbon-group-items`,
  captions: '.rb-big > span:not(.rb-big-icon), .rb-small > span',
  skip: '.rb-drop',
}

const CELL_MARGIN_LABELS = {
  normal: 'ribbonBulletHangNormal',
  none: 'ribbonNone',
  narrow: 'ribbonBulletHangNarrow',
  wide: 'ribbonBulletHangWide',
} as const satisfies Record<string, StringKey>

/** Checkbox row for toggle commands (View tab's Show group) */
function RbCheck({
  label,
  on,
  disabled,
  title,
  onClick,
  keyTipBadge,
}: {
  label: string
  on: boolean
  disabled?: boolean
  title?: string
  onClick: () => void
  keyTipBadge?: ReactNode
}) {
  return (
    <button
      className={`rb-check${on ? ' on' : ''}`}
      disabled={disabled}
      data-tip={title}
      onClick={onClick}
    >
      {keyTipBadge}
      <span className="rb-check-box">
        <svg
          className="rb-check-mark"
          width="12"
          height="12"
          viewBox="0 0 24 24"
          aria-hidden="true"
        >
          <path
            d="M5 12.4 10 17.4l9-10.8"
            fill="none"
            stroke="currentColor"
            strokeWidth="2.1"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      </span>
      <span>{label}</span>
    </button>
  )
}

/** Bundled seamless texture-fill presets (tiled at natural size when applied). */
const FILL_TEXTURES: Array<{ url: string; tipKey: StringKey }> = [
  { url: texPaper, tipKey: 'ribbonTexturePaper' },
  { url: texCanvas, tipKey: 'ribbonTextureCanvas' },
  { url: texWood, tipKey: 'ribbonTextureWood' },
  { url: texMarble, tipKey: 'ribbonTextureMarble' },
  { url: texGranite, tipKey: 'ribbonTextureGranite' },
  { url: texDenim, tipKey: 'ribbonTextureDenim' },
  { url: texCork, tipKey: 'ribbonTextureCork' },
  { url: texParchment, tipKey: 'ribbonTextureParchment' },
]

/** Bundled asset → raw base64 (for shipping texture bytes over IPC). */
async function urlToBase64(url: string): Promise<string> {
  const bytes = new Uint8Array(await (await fetch(url)).arrayBuffer())
  let bin = ''
  for (let i = 0; i < bytes.length; i += 0x8000)
    bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(bin)
}

/** Trigger menu: the slide's objects under "On Click of"; the ticked one, picked again, lets go of the effect. */
function TriggerMenu({
  current,
  listObjects,
  onPick,
}: {
  current: string | null
  listObjects: () => Promise<Array<{ sourceId: string; name: string }>>
  onPick: (triggerId: string | null) => void
}) {
  const { t } = useI18n()
  const [rows, setRows] = useState<Array<{ sourceId: string; name: string }>>([])
  const list = useRef(listObjects)
  useEffect(() => {
    let stale = false
    void list.current().then((r) => {
      if (!stale) setRows(r)
    })
    return () => {
      stale = true
    }
  }, [])
  return (
    <div className="rb-menu" data-testid="anim-trigger-menu">
      <div className="rb-drop-title">{t('ribbonAnimTriggerOnClickOf')}</div>
      {rows.map((row) => (
        <button
          key={row.sourceId}
          className={row.sourceId === current ? 'active' : ''}
          onClick={() => onPick(row.sourceId === current ? null : row.sourceId)}
        >
          {row.name}
        </button>
      ))}
    </div>
  )
}

/** Right-pointing chevron on the gradient/texture submenu rows. */
/** Table border weight picker (the old <select> was uncontrolled; the picked value lives here). */
function BorderWeightDropdown({
  tip,
  onPick,
}: {
  readonly tip?: string
  readonly onPick: (pt: number) => void
}) {
  const [val, setVal] = useState('1')
  return (
    <Dropdown
      className="rb-border-weight-dd"
      value={val}
      tip={tip}
      options={['0.5', '1', '1.5', '2.25', '3'].map((v) => ({ value: v, label: `${v}pt` }))}
      onPick={(v) => {
        setVal(v)
        onPick(Number(v))
      }}
    />
  )
}

function RbSubCaret() {
  return (
    <svg
      className="rbf-sub-caret"
      width="10"
      height="10"
      viewBox="0 0 24 24"
      fill="none"
      aria-hidden="true"
    >
      <path
        d="M9.25 5.5 15.75 12l-6.5 6.5"
        stroke="currentColor"
        strokeWidth="2.6"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

/** #RRGGBB blended toward `to` by t (0..1); gradient preset variants. */
function mixHex(from: string, to: string, t: number): string {
  const pf = parseInt(from.slice(1), 16)
  const pt = parseInt(to.slice(1), 16)
  const ch = (shift: number) => {
    const a = (pf >> shift) & 255
    const b = (pt >> shift) & 255
    return Math.round(a + (b - a) * t)
  }
  return `#${((ch(16) << 16) | (ch(8) << 8) | ch(0)).toString(16).padStart(6, '0').toUpperCase()}`
}

/**
 * PowerPoint-style shape fill popup: no-fill, theme colors + shades, standard
 * colors, recent colors, more-colors native picker, then picture / gradient
 * variants / texture. Color sections reuse the shared picker's gcp-* styling
 * (the popup root carries .gcp-palette); previews/values are document colors,
 * set inline.
 */
function ShapeFillMenu({
  currentFill,
  onPickFill,
  onPickImage,
  onMoreGradient,
  onClose,
}: {
  /** Selected shape's solid fill #RRGGBB, 'none' when the shape has no fill (null = non-solid) */
  currentFill: string | null | undefined
  onPickFill: (fill: string | GradientFillSpec | SchemeFillSpec) => void
  onPickImage:
    ((mode: 'stretch' | 'tile', source?: { base64: string; ext: string }) => void) | undefined
  /** "More Gradients…": opens the format pane's gradient editor */
  onMoreGradient: (() => void) | undefined
  onClose: () => void
}) {
  const { t } = useI18n()
  const recent = getRecentColors()
  const isNoFill = currentFill === 'none'
  const current = !currentFill || isNoFill ? null : currentFill.toUpperCase()
  // Gradient/texture preset flyout: opens beside its row on hover, survives the
  // pointer crossing the gap via a short close delay
  const [flyout, setFlyout] = useState<{
    kind: 'gradient' | 'texture'
    x: number
    y: number
    placement: 'left' | 'right'
  } | null>(null)
  const flyoutPresence = usePresenceValue(flyout)
  const flyoutTimer = useRef<number | null>(null)
  const cancelFlyoutClose = () => {
    if (flyoutTimer.current) window.clearTimeout(flyoutTimer.current)
    flyoutTimer.current = null
  }
  const scheduleFlyoutClose = () => {
    cancelFlyoutClose()
    flyoutTimer.current = window.setTimeout(() => setFlyout(null), 150)
  }
  const openFlyout = (kind: 'gradient' | 'texture', e: React.MouseEvent<HTMLElement>) => {
    cancelFlyoutClose()
    const r = e.currentTarget.getBoundingClientRect()
    const flipLeft = r.right + 4 > window.innerWidth - 270
    setFlyout({
      kind,
      x: flipLeft ? Math.max(8, r.left - 266) : Math.min(r.right + 4, window.innerWidth - 270),
      y: Math.max(
        8,
        Math.min(r.top - 8, window.innerHeight - (kind === 'texture' ? 160 : 190) - 8),
      ),
      placement: flipLeft ? 'left' : 'right',
    })
  }
  useEffect(() => cancelFlyoutClose, [])
  // The native input previews a color per drag movement of the OS panel;
  // recording each one would flood the whole recents row with the drag trail
  // of a single pick. The session records only the final value,
  // on whichever path closes the menu.
  const recentSession = useRef<RecentColorSession | null>(null)
  if (recentSession.current === null) recentSession.current = createRecentColorSession()
  useEffect(() => () => recentSession.current?.close(), [])
  const palette = useContext(ColorPickerThemeContext)
  const pickHex = (hex: string, theme?: ThemeColorPick) => {
    onClose()
    recentSession.current?.commit(hex)
    onPickFill(theme ? { ...theme, hex } : hex)
  }
  const themeSwatch = ({ hex, ...theme }: ThemePaletteCell, key: string) => {
    const bare = hex.slice(1).toUpperCase()
    return swatch(bare, hex.toUpperCase(), `${key}-${bare}`, theme)
  }
  const swatch = (bare: string, title: string, key?: string, theme?: ThemeColorPick) => (
    <button
      key={key ?? bare}
      type="button"
      className={`gcp-swatch ${current === `#${bare.toUpperCase()}` ? 'selected' : ''}`}
      title={title}
      style={{ background: `#${bare}` }}
      onMouseDown={(e) => e.preventDefault()}
      onClick={() => pickHex(`#${bare}`, theme)}
    />
  )
  // Gradient variants: light/dark rows built from the shape's color (fallback: last used, then Office blue)
  const base = current ?? recent[0] ?? '#4472C4'
  const variants = [
    { from: mixHex(base, '#FFFFFF', 0.7), to: base, tip: t('ribbonGradientLight') },
    { from: base, to: mixHex(base, '#000000', 0.5), tip: t('ribbonGradientDark') },
  ]
  // OOXML angle (0°=left→right, 90°=top→bottom) with its CSS preview equivalent
  const dirs: Array<{ angleDeg?: number; radial?: boolean; css: string; tip: string }> = [
    { angleDeg: 90, css: 'linear-gradient(180deg', tip: t('ribbonGradientDirDown') },
    { angleDeg: 0, css: 'linear-gradient(90deg', tip: t('ribbonGradientDirRight') },
    { angleDeg: 45, css: 'linear-gradient(135deg', tip: t('ribbonGradientDirDiag') },
    { radial: true, css: 'radial-gradient(circle', tip: t('ribbonGradientDirRadial') },
  ]
  return (
    <div className="rb-drop gcp-palette rb-fill-menu" onMouseDown={(e) => e.stopPropagation()}>
      <button
        type="button"
        className={`gcp-auto ${isNoFill ? 'selected' : ''}`}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          onClose()
          onPickFill('none')
        }}
      >
        {t('paneFormatNoFill')}
      </button>
      <div className="gcp-section-title">{t('ribbonThemeColorsSection')}</div>
      <div className="gcp-theme-base">
        {palette
          ? palette[0]?.map((cell, c) => themeSwatch(cell, `0-${c}`))
          : THEME_COLORS.map((c) => swatch(c.hex, c.name))}
      </div>
      <div className="gcp-theme-shades">
        {palette
          ? palette
              .slice(1)
              .flatMap((row, r) => row.map((cell, c) => themeSwatch(cell, `${r + 1}-${c}`)))
          : THEME_COLOR_SHADES.flatMap((row, r) =>
              row.map((hex, c) => swatch(hex, `#${hex}`, `${r}-${c}-${hex}`)),
            )}
      </div>
      <div className="gcp-section-title">{t('ribbonStandardColors')}</div>
      <div className="gcp-standard-row">{STANDARD_COLORS.map((c) => swatch(c.hex, c.name))}</div>
      {recent.length > 0 && (
        <>
          <div className="gcp-section-title">{t('ribbonRecentColors')}</div>
          <div className="gcp-standard-row">
            {recent.map((hex, i) => swatch(hex.slice(1), hex, `recent-${i}-${hex}`))}
          </div>
        </>
      )}
      <div className="rbf-actions">
        <label className="rbf-row">
          {t('ribbonMoreFillColors')}
          <input
            type="color"
            defaultValue={(current ?? '#ffffff').toLowerCase()}
            onPointerDown={(e) => armColorInput(e.currentTarget)}
            onChange={(e) => {
              recentSession.current?.preview(e.target.value)
              onPickFill(e.target.value)
            }}
          />
        </label>
        {onPickImage && (
          <button
            type="button"
            className="rbf-row"
            onClick={() => {
              onClose()
              onPickImage('stretch')
            }}
          >
            {t('ribbonFillPicture')}
          </button>
        )}
        <button
          type="button"
          className={`rbf-row rbf-row-sub${flyout?.kind === 'gradient' ? ' rbf-row-sub-open' : ''}`}
          aria-expanded={flyout?.kind === 'gradient'}
          onMouseEnter={(e) => openFlyout('gradient', e)}
          onMouseLeave={scheduleFlyoutClose}
          onClick={(e) => openFlyout('gradient', e)}
        >
          {t('paneFormatGradient')}
          <RbSubCaret />
        </button>
        {onPickImage && (
          <button
            type="button"
            className={`rbf-row rbf-row-sub${flyout?.kind === 'texture' ? ' rbf-row-sub-open' : ''}`}
            aria-expanded={flyout?.kind === 'texture'}
            onMouseEnter={(e) => openFlyout('texture', e)}
            onMouseLeave={scheduleFlyoutClose}
            onClick={(e) => openFlyout('texture', e)}
          >
            {t('ribbonFillTexture')}
            <RbSubCaret />
          </button>
        )}
      </div>
      {flyoutPresence.present && flyoutPresence.value && (
        <div
          className="rbf-flyout"
          data-placement={flyoutPresence.value.placement}
          data-state={flyoutPresence.dataState}
          aria-hidden={flyoutPresence.closing || undefined}
          style={{ left: flyoutPresence.value.x, top: flyoutPresence.value.y }}
          onMouseEnter={cancelFlyoutClose}
          onMouseLeave={scheduleFlyoutClose}
        >
          {flyoutPresence.value.kind === 'gradient' ? (
            <>
              <div className="rbf-actions rbf-actions-top">
                <button
                  type="button"
                  className="rbf-row"
                  onClick={() => {
                    onClose()
                    onPickFill(base)
                  }}
                >
                  {t('ribbonNoGradient')}
                </button>
              </div>
              {variants.map((v, vi) => (
                <React.Fragment key={vi}>
                  <div className="gcp-section-title">{v.tip}</div>
                  <div className="rbf-gradients">
                    {dirs.map((d, di) => (
                      <button
                        key={`${vi}-${di}`}
                        type="button"
                        className="rbf-gradient-tile"
                        title={d.tip}
                        style={{ background: `${d.css}, ${v.from}, ${v.to})` }}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          onClose()
                          onPickFill({
                            gradient: {
                              from: v.from,
                              to: v.to,
                              ...(d.radial ? { radial: true } : { angleDeg: d.angleDeg! }),
                            },
                          })
                        }}
                      />
                    ))}
                  </div>
                </React.Fragment>
              ))}
              {onMoreGradient && (
                <div className="rbf-actions">
                  <button
                    type="button"
                    className="rbf-row"
                    onClick={() => {
                      onClose()
                      onMoreGradient()
                    }}
                  >
                    {t('ribbonGradientMore')}
                  </button>
                </div>
              )}
            </>
          ) : (
            <>
              <div className="rbf-textures">
                {FILL_TEXTURES.map((tex) => (
                  <button
                    key={tex.tipKey}
                    type="button"
                    className="rbf-texture-tile"
                    title={t(tex.tipKey)}
                    style={{ backgroundImage: `url(${tex.url})`, backgroundSize: '64px 64px' }}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      onClose()
                      void urlToBase64(tex.url).then((base64) =>
                        onPickImage?.('tile', { base64, ext: 'png' }),
                      )
                    }}
                  />
                ))}
              </div>
              <div className="rbf-actions">
                <button
                  type="button"
                  className="rbf-row"
                  onClick={() => {
                    onClose()
                    onPickImage?.('tile')
                  }}
                >
                  {t('ribbonTextureMore')}
                </button>
              </div>
            </>
          )}
        </div>
      )}
    </div>
  )
}

type RibbonProps = Props & {
  deckEncrypted?: boolean
  onOpenPasswordDialog?: () => void
  /** Multi-step undo/redo stacks and step-count handlers for the QAT dropdown. */
  undoStack?: readonly string[]
  redoStack?: readonly string[]
  onUndoSteps?: (steps: number) => void
  onRedoSteps?: (steps: number) => void
  /** Contextual media playback tab props (when a video/audio node is selected). */
  mediaKind?: 'audio' | 'video' | null
  mediaPlayback?: MediaPlaybackConfig | null
  mediaPreviewPlaying?: boolean
  onToggleMediaPreview?: () => void
  onMediaPlaybackChange?: (patch: Partial<MediaPlaybackConfig>) => void
  /** Design tab triggers for Theme Colors and Theme Fonts dialogs. */
  onOpenThemeColors?: () => void
  onOpenThemeFonts?: () => void
  /** Insert tab trigger for the searchable vector Icons dialog. */
  onOpenIconsDialog?: () => void
}

export function Ribbon({
  hasDoc,
  readOnlyRecommended,
  deckEncrypted,
  onOpenPasswordDialog,
  undoStack,
  redoStack,
  onUndoSteps,
  onRedoSteps,
  mediaKind,
  mediaPlayback,
  mediaPreviewPlaying,
  onToggleMediaPreview,
  onMediaPlaybackChange,
  onOpenThemeColors,
  onOpenThemeFonts,
  onOpenIconsDialog,
  locked,
  deckEmpty,
  canUndo,
  canRedo,
  dirty,
  editing,
  autoSave,
  onAutoSaveChange,
  onOpen,
  onSave,
  onUndo,
  onRedo,
  onSaveAs,
  onExportPdf,
  onPrint,
  onExportImages,
  onExportImagesJpg,
  onExportVideo,
  onFormat,
  zoom,
  onZoom,
  showThumbs,
  onToggleThumbs,
  onPickShape,
  onInsertImage,
  onFormatBackground,
  onApplyTheme,
  themeScheme,
  onApplyVariant,
  onAddSlide,
  onAddSlideWithLayout,
  onAddSection,
  layouts,
  layoutSize,
  formatOpen,
  onToggleFormat,
  hasSelection,
  hasTextSelection,
  canPaste,
  onCopy,
  onCut,
  onPaste,
  hasBrushFormat,
  brushMode,
  onFormatBrushClick,
  onFormatBrushDoubleClick,
  onTextColor,
  curBulletChar,
  curAlign,
  curRtl,
  curFontFamily,
  curFontSizePt,
  curFontSizeMixed,
  onFontFamily,
  onFontSize,
  onAlign,
  onDirection,
  onStrike,
  onTextToggle,
  onElementTextColor,
  onFindReplace,
  animSequence,
  onAnimSequence,
  animHasText,
  autoPreview,
  onToggleAutoPreview,
  onSetLayout,
  onSlideSize,
  getSlideSize,
  onCustomSlideSize,
  onParagraphFormat,
  onInsertTable,
  transition,
  onTransition,
  transitionInfo,
  onTransitionSound,
  onTransitionOptions,
  onTransitionApplyAll,
  selectedAnimEffect,
  animRowsSelected,
  selectionIsMedia,
  selectionAnimText,
  timingAnim,
  timingMixed,
  onApplyAnimation,
  onAddAnimation,
  onApplyMotionPath,
  onAnimMotionPath,
  onAnimReversePath,
  onAnimPathLocked,
  onDrawMotionPath,
  pathDrawing,
  animPathEditing,
  onAnimEditPath,
  onActiveTab,
  onAnimTiming,
  animPaneOpen,
  onToggleAnimPane,
  onAnimTrigger,
  onListObjects,
  animCount,
  animPainterOn,
  canPaintAnimation,
  onAnimPreview,
  onSlideShow,
  onPresenterView,
  onCustomShow,
  onRehearse,
  onRecord,
  onClearNarration,
  currentHidden,
  onToggleHidden,
  inkTool,
  onInkTool,
  inkPresets,
  inkActiveId,
  onInkPresets,
  onInkActivate,
  inkCount,
  inkTotal,
  inkEraser,
  inkHidden,
  viewMode,
  onViewMode,
  onSlideMaster,
  onPageMaster,
  onZoomFit,
  showRuler,
  onToggleRuler,
  showGrid,
  onToggleGrid,
  showGuides,
  onToggleGuides,
  showNotes,
  onToggleNotes,
  commentsOpen,
  onToggleComments,
  onNewComment,
  commentCount,
  onInsertIcon,
  onInsertChart,
  onInsertSmartArt,
  onInsertWordArt,
  onInsertField,
  onOpenLink,
  onOpenZoom,
  hasSections,
  currentInSection,
  slideCount,
  currentSlide,
  onOpenHeaderFooter,
  onOpenEquation,
  onInsertEquation,
  onEquationPress,
  onInsertMedia,
  onInsertModel3d,
  recording,
  onToggleScreenRecord,
  contextElementType,
  smartArt,
  smartArtPick,
  smartArtPaneOpen,
  chartPickActive,
  onModel3dView,
  tabRequest,
  contextElementId: _contextElementId,
  contextSlideIndex: _contextSlideIndex,
  contextChartStyle,
  chartColorSchemes,
  contextPictureCanCutout,
  contextPictureStroke,
  onPictureStroke,
  onChangeShape,
  onShapeStyle,
  onShapeFill,
  onShapeFillImage,
  contextShapeFill,
  onPictureCropCommand,
  onPictureTransparentColor,
  onPictureOptions,
  onPictureCompress,
  pictureFillSelected,
  pictureEffectHost,
  cropActive,
  onPictureOpacity,
  onPictureFormat,
  onPictureResetSize,
  onPictureEffects,
  onPictureAltText,
  onPictureSize,
  contextPicture,
  onShapeEffects,
  hasEffectTargets,
  onTextOutline,
  onEditPoints,
  onRerouteConnectors,
  onMergeShapes,
  onTextEffects,
  onEffectOptions,
  onObjectAltText,
  onObjectSize,
  contextObject,
  onAspectLock,
  onPictureCutout,
  onPictureReplace,
  onPictureRotate,
  onEditTableStyle,
  tableStyleFlags,
  tableActiveCell,
  tableInfo,
  tableGridlines = false,
  textBody,
  canConvertSmartArt,
  viewScale = 1,
  onTableSize,
  onEditChart,
  onOpenChartDataDialog,
  onArrange,
  onFlip,
  onCommand,
  arrange,
}: RibbonProps) {
  const { lang, t } = useI18n()
  const passwordLabel = deckEncrypted
    ? lang === 'zh'
      ? '更改密码'
      : lang === 'zh-TW'
        ? '變更密碼'
        : 'Change Password'
    : lang === 'zh'
      ? '用密码加密'
      : lang === 'zh-TW'
        ? '以密碼加密'
        : 'Encrypt with Password'
  const contextTab = contextTabForElement(contextElementType ?? null)
  const autoContextTab = autoContextTabForElement(contextElementType ?? null)
  // a real diagram has SmartArt Design before its format tab, as PowerPoint does
  const contextTabs: ContextTab[] = [
    ...(smartArt ? (['smartArtDesign'] as const) : []),
    ...contextTabsForElement(contextElementType ?? null),
    ...(pictureFillSelected && contextTab === 'shapeFormat' ? (['pictureFormat'] as const) : []),
  ]

  const [tab, setTab] = useState<MainTab | ContextTab>('home')
  const onActiveTabRef = useRef(onActiveTab)
  onActiveTabRef.current = onActiveTab
  useEffect(() => onActiveTabRef.current?.(tab), [tab])
  const [fileOpen, setFileOpen] = useState(false)
  const [colorOpen, setColorOpen] = useState(false)
  const [fontOpen, setFontOpen] = useState(false)
  const [sizeOpen, setSizeOpen] = useState(false)
  const [lineSpacingOpen, setLineSpacingOpen] = useState(false)
  const [paraOpen, setParaOpen] = useState(false)
  const [layoutPickOpen, setLayoutPickOpen] = useState(false)
  const [slideSizeOpen, setSlideSizeOpen] = useState(false)
  const variants = useMemo(() => variantsFor(themeScheme), [themeScheme])
  const shapeFx = useMemo(() => shapeEffectSections(accentColors(themeScheme)), [themeScheme])
  const picFx = useMemo(() => pictureEffectSections(accentColors(themeScheme)), [themeScheme])
  const textFx = useMemo(() => textEffectSections(accentColors(themeScheme)), [themeScheme])
  const [deckSize, setDeckSize] = useState<{ cx: number; cy: number } | null>(null)
  const [transparencyOpen, setTransparencyOpen] = useState(false)
  const [pictureBorderOpen, setPictureBorderOpen] = useState(false)
  const [changeShapeOpen, setChangeShapeOpen] = useState(false)
  const [shapeStyleOpen, setShapeStyleOpen] = useState(false)
  const [shapeFillOpen, setShapeFillOpen] = useState(false)
  // Debounced picture-border commit: color drags fire repeatedly, and a pending
  // color commit must not clobber a width click landing meanwhile
  const pictureBorderTimer = useRef<number | null>(null)
  const pictureBorderDraft = useRef<{ color: string; widthPt: number } | null>(null)
  const commitPictureBorder = (
    patch: Partial<{ color: string; widthPt: number }>,
    immediate = false,
  ) => {
    if (pictureBorderTimer.current) window.clearTimeout(pictureBorderTimer.current)
    const base = pictureBorderDraft.current ?? {
      color: toPickerHex(contextPictureStroke?.color) ?? '#000000',
      widthPt: contextPictureStroke?.widthPt ?? 1,
    }
    const draft = { ...base, ...patch }
    pictureBorderDraft.current = draft
    const fire = () => {
      pictureBorderTimer.current = null
      onPictureStroke?.({
        ...draft,
        ...(contextPictureStroke?.dashPreset ? { dash: contextPictureStroke.dashPreset } : {}),
      })
    }
    if (immediate) fire()
    else pictureBorderTimer.current = window.setTimeout(fire, 200)
  }
  const [lastColor, setLastColor] = useState('#C43E1C')
  // Bullet color "more colors" native picker echo
  const [lastBulletColor, setLastBulletColor] = useState('#C43E1C')
  // Font-size combobox draft: non-null while the input is focused (typed but not yet applied)
  const [sizeDraft, setSizeDraft] = useState<string | null>(null)
  // Font-family combobox draft: free-typed names cover weight variants absent from the list
  const [fontDraft, setFontDraft] = useState<string | null>(null)
  const [tableOpen, setTableOpen] = useState(false)
  const [tableHover, setTableHover] = useState({ r: 0, c: 0 })
  const [tableDialogOpen, setTableDialogOpen] = useState(false)
  const [layoutOpen, setLayoutOpen] = useState(false)
  const [arrangeOpen, setArrangeOpen] = useState(false)
  const [slideShowOpen, setSlideShowOpen] = useState(false)
  const [recordOpen, setRecordOpen] = useState(false)
  const [slideShowFromStart, setSlideShowFromStart] = useState(false)
  // Insert tab dropdown galleries (at most one open at a time)
  const [insertDrop, setInsertDrop] = useState<InsertDropKey | null>(null)
  const galleryWasOpen = useRef(false)
  // Chart design: dropdown panels (add chart element / change colors, at most one open at a time)
  const [chartDrop, setChartDrop] = useState<'elements' | 'layouts' | 'colors' | null>(null)
  const [penPanel, setPenPanel] = useState<PenPanel | null>(null)
  const [chartTypeDlgOpen, setChartTypeDlgOpen] = useState(false)
  // a chart of the 2014 extension keeps only its title, data and type editable
  const chartEx = isChartexKind(contextChartStyle?.kind)
  const columnsByPosition = readsColumnsByPosition(contextChartStyle?.presetKind)
  const surfaceChart = isSurfaceKind(contextChartStyle?.presetKind)
  // a stock chart's marks and a surface's bands are not coloured series by series
  const noSeriesColors =
    chartEx ||
    surfaceChart ||
    contextChartStyle?.presetKind === 'stockHLC' ||
    contextChartStyle?.presetKind === 'stockOHLC'
  const chartTitleRef = useRef<HTMLInputElement>(null)
  const catAxisRef = useRef<HTMLInputElement>(null)
  const valAxisRef = useRef<HTMLInputElement>(null)
  const [iconColor, setIconColor] = useState(ICON_COLORS[0]!)

  // One ribbon popup at a time: every dropdown trigger closes its siblings on
  // mousedown (via closeSiblingPanels) before its own click-toggle runs, so
  // popups never stack. `keep` names the popups that must survive the sweep —
  // the trigger's own (its toggle decides) and, for nested triggers, the panel
  // anchoring them.
  const closePanels = useCallback((keep: RibbonPanelKey[] = []) => {
    if (!keep.includes('file')) setFileOpen(false)
    if (!keep.includes('color')) setColorOpen(false)
    if (!keep.includes('font')) setFontOpen(false)
    if (!keep.includes('size')) setSizeOpen(false)
    if (!keep.includes('lineSpacing')) setLineSpacingOpen(false)
    if (!keep.includes('para')) setParaOpen(false)
    if (!keep.includes('layoutPick')) setLayoutPickOpen(false)
    if (!keep.includes('slideSize')) setSlideSizeOpen(false)
    if (!keep.includes('transparency')) setTransparencyOpen(false)
    if (!keep.includes('pictureBorder')) setPictureBorderOpen(false)
    if (!keep.includes('changeShape')) setChangeShapeOpen(false)
    if (!keep.includes('shapeStyle')) setShapeStyleOpen(false)
    if (!keep.includes('shapeFill')) setShapeFillOpen(false)
    if (!keep.includes('table')) setTableOpen(false)
    if (!keep.includes('layout')) setLayoutOpen(false)
    if (!keep.includes('arrange')) setArrangeOpen(false)
    if (!keep.includes('insert')) setInsertDrop(null)
    if (!keep.includes('chart')) setChartDrop(null)
    if (!keep.includes('pen')) setPenPanel(null)
    if (!keep.includes('slideShow')) setSlideShowOpen(false)
    if (!keep.includes('record')) setRecordOpen(false)
  }, [])

  // Any ribbon popup open? Drives outside-press dismissal AND suspends the
  // ribbon-tabs window drag region (drag regions swallow mousedown, so a
  // press there could never dismiss otherwise)
  // the paragraph panel can hold another menu's trigger
  const menuOpen =
    tableOpen ||
    colorOpen ||
    insertDrop != null ||
    fontOpen ||
    sizeOpen ||
    layoutOpen ||
    chartDrop != null ||
    arrangeOpen ||
    slideShowOpen ||
    pictureBorderOpen ||
    changeShapeOpen ||
    shapeStyleOpen ||
    shapeFillOpen ||
    layoutPickOpen ||
    slideSizeOpen ||
    transparencyOpen ||
    lineSpacingOpen ||
    recordOpen ||
    penPanel != null
  const anyPanelOpen = menuOpen || paraOpen

  // Clicking elsewhere collapses every popup (the font color palette uses
  // onMouseDown without stealing focus, collapsing naturally when the edit
  // commits). The shared installer covers outside mousedown, window blur and
  // the shell app:chrome-pressed relay; panels survive via stopPropagation.
  useDismissablePopover(anyPanelOpen, closePanels)
  // Escape closes the innermost: a menu before the panel it was opened from
  useEscapeLayer(anyPanelOpen || fileOpen, () => closePanels(menuOpen ? ['para'] : []))

  // ── Responsive fit (ribbon-fit.ts): the band gives up spacing, then the
  // tab's FIT_ORDER steps, then its big captions, until it fits, and takes
  // them back as it widens. Every step is CSS on the band or a group and is
  // tried before the frame paints.
  const collapse = useRibbonCollapse('ai-slides-ribbon-collapsed', {
    collapse: t('ribbonCollapse'),
    expand: t('ribbonExpand'),
    // ⌥⌘K / Ctrl+Alt+K: the icon-only middle density (docs parity, see #362)
    compact: t('ribbonCompact'),
    expandFull: t('ribbonExpand'),
  })
  const bodyRef = useRef<HTMLDivElement | null>(null)
  // a window narrower than the tab row scrolls it: keep the shown tab in view
  const tabScrollRef = useRef<HTMLDivElement | null>(null)
  const contextTabKey = contextTabs.join(',')
  useLayoutEffect(() => {
    tabScrollRef.current
      ?.querySelector('.ribbon-tab.active')
      ?.scrollIntoView({ block: 'nearest', inline: 'nearest' })
  }, [tab, contextTabKey])
  const compactBand = collapse.density === 'compact'
  useLayoutEffect(() => {
    const el = bodyRef.current
    if (!el) return
    const steps = FIT_ORDER[tab] ?? []
    const fit = () => {
      // hidden (collapsed ribbon): widths read 0 and say nothing
      if (!el.clientWidth) return
      // a step slides the controls to their new places instead of jumping them there
      withRibbonMotion(el, RIBBON_MOTION, () => fitRibbon(el, steps, compactBand))
    }
    fit()
    if (typeof ResizeObserver === 'undefined') return
    const sizes = new ResizeObserver(fit)
    sizes.observe(el)
    // group contents can change width without the body resizing (font loads,
    // locale, contextual controls): watch every group as well
    const watchGroups = () =>
      el.querySelectorAll<HTMLElement>('.ribbon-group').forEach((g) => sizes.observe(g))
    watchGroups()
    // groups come and go with the selection
    const groups = new MutationObserver(() => {
      watchGroups()
      fit()
    })
    groups.observe(el, { childList: true })
    return () => {
      sizes.disconnect()
      groups.disconnect()
    }
  }, [tab, compactBand])

  // Contextual tab auto-switch: pictures/tables/charts jump to their format
  // tab; shapes only reveal Shape Format (PowerPoint parity, so Home stays put for
  // text formatting). Leaving a tab that is no longer offered falls back to Home.
  const prevContextTab = useRef<ContextTab | null>(null)
  const previousElementType = useRef(contextElementType ?? null)
  useEffect(() => {
    const previousContextTab = prevContextTab.current
    if (contextTab !== previousContextTab) {
      if (autoContextTab) {
        setTab(autoContextTab)
      } else if (previousContextTab) {
        const offered = contextTabsForElement(previousElementType.current)
        setTab((cur) => (offered.some((tb) => tb === cur) ? 'home' : cur))
      }
    }
    prevContextTab.current = contextTab
    previousElementType.current = contextElementType ?? null
  }, [contextTab, autoContextTab, contextElementType])

  // shapes with pictures offer Shape Format beside Picture Format; a picture alone does not
  const shapeTabOffered = contextTabs.includes('shapeFormat')
  useEffect(() => {
    if (shapeTabOffered) return
    setTab((cur) => (cur === 'shapeFormat' ? (autoContextTab ?? 'home') : cur))
  }, [shapeTabOffered, autoContextTab])

  const pictureTabOffered = contextTabs.includes('pictureFormat')
  useEffect(() => {
    if (pictureTabOffered) return
    setTab((cur) => (cur === 'pictureFormat' ? (autoContextTab ?? 'home') : cur))
  }, [pictureTabOffered, autoContextTab])

  const mediaTabOffered = contextTabs.includes('mediaPlayback')
  useEffect(() => {
    if (mediaTabOffered) return
    setTab((cur) => (cur === 'mediaPlayback' ? (autoContextTab ?? 'home') : cur))
  }, [mediaTabOffered, autoContextTab])

  const hasSmartArt = !!smartArt
  useEffect(() => {
    if (!hasSmartArt) setTab((cur) => (cur === 'smartArtDesign' ? 'home' : cur))
  }, [hasSmartArt])

  // Quick Access Toolbar customizable pins persisted per app
  const qatPrefs = useQatPrefs('mifolio-slides-qat', ['save', 'play-from-start'])
  const [recentCommandIds, setRecentCommandIds] = useState<string[]>([])

  const openFontLauncher = useCallback(() => {
    if (onCommand) onCommand('font-dialog')
    else onToggleFormat()
  }, [onCommand, onToggleFormat])

  const openParagraphLauncher = useCallback(() => {
    if (onCommand) onCommand('paragraph-dialog')
    else setParaOpen(true)
  }, [onCommand])

  const openDrawingLauncher = useCallback(() => {
    if (onCommand) onCommand('format-object')
    else onToggleFormat()
  }, [onCommand, onToggleFormat])

  // Group dialog launcher portal targets inside Home tab (Font, Paragraph, Drawing)
  const [launcherTargets, setLauncherTargets] = useState<{
    font: HTMLElement | null
    paragraph: HTMLElement | null
    drawing: HTMLElement | null
  }>({ font: null, paragraph: null, drawing: null })

  useLayoutEffect(() => {
    const body = bodyRef.current
    if (!body || tab !== 'home') {
      setLauncherTargets({ font: null, paragraph: null, drawing: null })
      return
    }
    const fontGroup = body.querySelector<HTMLElement>('.ribbon-group[data-rbgroup="font"]')
    const drawingGroup = body.querySelector<HTMLElement>('.ribbon-group[data-rbgroup="drawing"]')
    const groups = Array.from(body.querySelectorAll<HTMLElement>('.ribbon-group'))
    const fontIdx = fontGroup ? groups.indexOf(fontGroup) : -1
    const paragraphGroup = fontIdx >= 0 ? (groups[fontIdx + 1] ?? null) : null
    setLauncherTargets({
      font: fontGroup,
      paragraph: paragraphGroup,
      drawing: drawingGroup,
    })
  }, [tab, hasDoc])

  const qatCommands: QatCommand[] = [
    {
      id: 'save',
      label: t('ribbonSaveTip'),
      icon: <IconSave size={15} />,
      shortcut: IS_MAC ? '⌘S' : 'Ctrl+S',
      disabled: !dirty,
      keyTip: '1',
      onClick: onSave,
    },
    {
      id: 'play-from-start',
      label: t('ribbonFromBeginning'),
      icon: <IconPlayFromStart size={15} />,
      shortcut: 'F5',
      disabled: !hasDoc,
      keyTip: '4',
      onClick: () => onSlideShow(true),
    },
    {
      id: 'new-slide',
      label: t('ribbonNewSlide'),
      icon: <IconPlus size={15} />,
      shortcut: IS_MAC ? '⇧⌘N' : 'Ctrl+M',
      disabled: !hasDoc || locked,
      onClick: onAddSlide,
    },
    {
      id: 'print',
      label: t('ribbonFilePrint'),
      icon: <IconPrintLayout size={15} />,
      shortcut: IS_MAC ? '⌘P' : 'Ctrl+P',
      disabled: !hasDoc,
      onClick: onPrint,
    },
    {
      id: 'presenter-view',
      label: t('ribbonPresenterView'),
      icon: <IconPresenterView size={15} />,
      disabled: !hasDoc,
      onClick: () => onPresenterView(true),
    },
  ]

  const invokeUndoSteps = useCallback(
    (steps: number) => {
      if (onUndoSteps) onUndoSteps(steps)
      else onUndo()
    },
    [onUndo, onUndoSteps],
  )

  const invokeRedoSteps = useCallback(
    (steps: number) => {
      if (onRedoSteps) onRedoSteps(steps)
      else onRedo()
    },
    [onRedo, onRedoSteps],
  )

  const selectTabWithPeek = useCallback(
    (nextTab: MainTab | ContextTab) => {
      setFileOpen(false)
      if (collapse.collapsed) {
        setTab(nextTab)
        collapse.openPeek(nextTab)
      } else {
        setTab(nextTab)
      }
    },
    [collapse],
  )

  // PowerPoint Alt KeyTips: root level (File + Tabs + QAT) and level-1 tab commands
  const keyTipItems: KeyTipItem[] = [
    ...(!IS_MAC
      ? [
          {
            id: 'tab-file',
            tip: MAIN_TAB_KEYTIPS.file,
            scope: 'root',
            onSelect: () => setFileOpen(true),
          },
        ]
      : []),
    ...(TABS.filter((tb) => tb !== 'file') as MainTab[]).map((tb) => ({
      id: `tab-${tb}`,
      tip: MAIN_TAB_KEYTIPS[tb],
      scope: 'root',
      targetScope: tb,
      onSelect: () => selectTabWithPeek(tb),
    })),
    {
      id: 'qat-save',
      tip: '1',
      scope: 'root',
      disabled: !dirty,
      onSelect: onSave,
    },
    {
      id: 'qat-undo',
      tip: '2',
      scope: 'root',
      disabled: !hasDoc || (!canUndo && !editing),
      onSelect: () => invokeUndoSteps(1),
    },
    {
      id: 'qat-redo',
      tip: '3',
      scope: 'root',
      disabled: !hasDoc || (!canRedo && !editing),
      onSelect: () => invokeRedoSteps(1),
    },
    {
      id: 'qat-play-from-start',
      tip: '4',
      scope: 'root',
      disabled: !hasDoc,
      onSelect: () => onSlideShow(true),
    },
    // Home level-1 KeyTips (with level-2 targetScopes on dropdown controls)
    {
      id: 'home-new-slide',
      tip: 'I',
      scope: 'home',
      ...(layouts?.length ? { targetScope: 'home-new-slide' } : {}),
      disabled: !hasDoc || locked,
      onSelect: () => {
        if (layouts?.length) {
          closePanels(['layout'])
          setLayoutOpen(true)
        } else {
          onAddSlide()
        }
      },
    },
    ...(layouts ?? []).slice(0, 9).map((lay, idx) => ({
      id: `home-new-slide-${idx + 1}`,
      tip: String(idx + 1),
      scope: 'home-new-slide',
      disabled: !hasDoc || locked,
      onSelect: () => {
        setLayoutOpen(false)
        onAddSlideWithLayout(lay.path)
      },
    })),
    {
      id: 'home-layout',
      tip: 'L',
      scope: 'home',
      targetScope: 'home-layout',
      disabled: !hasDoc || locked || !layouts?.length,
      onSelect: () => {
        closePanels(['layoutPick'])
        setLayoutPickOpen(true)
      },
    },
    ...(layouts ?? []).slice(0, 9).map((lay, idx) => ({
      id: `home-layout-${idx + 1}`,
      tip: String(idx + 1),
      scope: 'home-layout',
      disabled: !hasDoc || locked,
      onSelect: () => {
        setLayoutPickOpen(false)
        onSetLayout(lay.path)
      },
    })),
    {
      id: 'home-shapes',
      tip: 'SH',
      scope: 'home',
      targetScope: 'home-shapes',
      disabled: !hasDoc || locked,
      onSelect: () => {
        closePanels(['insert'])
        setInsertDrop('shapes')
      },
    },
    ...SHAPE_SUBMENU_KEYTIPS.map((item) => ({
      id: `home-shape-${item.prst}`,
      tip: item.tip,
      scope: 'home-shapes',
      disabled: !hasDoc || locked,
      onSelect: () => {
        setInsertDrop(null)
        onPickShape(item.prst)
      },
    })),
    {
      id: 'home-paste',
      tip: 'V',
      scope: 'home',
      disabled: !hasDoc || locked || !canPaste,
      onSelect: onPaste,
    },
    { id: 'home-cut', tip: 'X', scope: 'home', disabled: !hasSelection || locked, onSelect: onCut },
    { id: 'home-copy', tip: 'C', scope: 'home', disabled: !hasSelection, onSelect: onCopy },
    {
      id: 'home-font-family',
      tip: 'FF',
      scope: 'home',
      disabled: !editing && !hasTextSelection,
      onSelect: () => {
        closePanels(['font'])
        setFontOpen(true)
      },
    },
    {
      id: 'home-font-size',
      tip: 'FS',
      scope: 'home',
      disabled: !editing && !hasTextSelection,
      onSelect: () => {
        closePanels(['size'])
        setSizeOpen(true)
      },
    },
    {
      id: 'home-font-color',
      tip: 'FC',
      scope: 'home',
      disabled: !editing && !hasSelection,
      onSelect: () => {
        closePanels(['color'])
        setColorOpen(true)
      },
    },
    {
      id: 'home-bold',
      tip: '1',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => (editing ? onFormat('bold') : onTextToggle('bold')),
    },
    {
      id: 'home-italic',
      tip: '2',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => (editing ? onFormat('italic') : onTextToggle('italic')),
    },
    {
      id: 'home-underline',
      tip: '3',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => (editing ? onFormat('underline') : onTextToggle('underline')),
    },
    {
      id: 'home-grow',
      tip: 'FG',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => onFormat('fontSizeUp'),
    },
    {
      id: 'home-shrink',
      tip: 'FK',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => onFormat('fontSizeDown'),
    },
    {
      id: 'home-bullets',
      tip: 'U',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => onParagraphFormat({ bullet: curBulletChar ? 'none' : 'char' }),
    },
    {
      id: 'home-numbering',
      tip: 'N',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => onParagraphFormat({ bullet: 'number' }),
    },
    {
      id: 'home-align-l',
      tip: 'AL',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => onAlign('left'),
    },
    {
      id: 'home-align-c',
      tip: 'AC',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => onAlign('center'),
    },
    {
      id: 'home-align-r',
      tip: 'AR',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => onAlign('right'),
    },
    {
      id: 'home-align-j',
      tip: 'AJ',
      scope: 'home',
      disabled: !hasSelection && !editing,
      onSelect: () => onAlign('justify'),
    },
    { id: 'home-find', tip: 'FD', scope: 'home', disabled: !hasDoc, onSelect: onFindReplace },
    {
      id: 'home-font-dlg',
      tip: 'FN',
      scope: 'home',
      disabled: !hasDoc || locked,
      onSelect: openFontLauncher,
    },
    {
      id: 'home-para-dlg',
      tip: 'PG',
      scope: 'home',
      disabled: !hasDoc || locked,
      onSelect: openParagraphLauncher,
    },
    {
      id: 'home-draw-dlg',
      tip: 'DR',
      scope: 'home',
      disabled: !hasDoc || locked,
      onSelect: openDrawingLauncher,
    },
    // Insert level-1 KeyTips
    {
      id: 'insert-table',
      tip: 'T',
      scope: 'insert',
      disabled: !hasDoc || locked,
      onSelect: () => {
        closePanels(['table'])
        setTableOpen(true)
      },
    },
    {
      id: 'insert-picture',
      tip: 'P',
      scope: 'insert',
      disabled: !hasDoc || locked,
      onSelect: onInsertImage,
    },
    {
      id: 'insert-shapes',
      tip: 'SH',
      scope: 'insert',
      targetScope: 'insert-shapes',
      disabled: !hasDoc || locked,
      onSelect: () => {
        closePanels(['insert'])
        setInsertDrop('shapes')
      },
    },
    ...SHAPE_SUBMENU_KEYTIPS.map((item) => ({
      id: `insert-shape-${item.prst}`,
      tip: item.tip,
      scope: 'insert-shapes',
      disabled: !hasDoc || locked,
      onSelect: () => {
        setInsertDrop(null)
        onPickShape(item.prst)
      },
    })),
    {
      id: 'insert-textbox',
      tip: 'X',
      scope: 'insert',
      disabled: !hasDoc || locked,
      onSelect: () => onPickShape('textbox'),
    },
    {
      id: 'insert-header-footer',
      tip: 'H',
      scope: 'insert',
      disabled: !hasDoc || locked,
      onSelect: onOpenHeaderFooter,
    },
    {
      id: 'insert-equation',
      tip: 'E',
      scope: 'insert',
      disabled: !hasDoc || locked,
      onSelect: onOpenEquation,
    },
    {
      id: 'insert-symbol',
      tip: 'U',
      scope: 'insert',
      disabled: !hasDoc || locked || !editing,
      onSelect: () => onCommand('insert-symbol'),
    },
    {
      id: 'insert-video',
      tip: 'V',
      scope: 'insert',
      disabled: !hasDoc || locked,
      onSelect: () => onInsertMedia('video'),
    },
    {
      id: 'insert-audio',
      tip: 'O',
      scope: 'insert',
      disabled: !hasDoc || locked,
      onSelect: () => onInsertMedia('audio'),
    },
    // Design level-1 KeyTips
    {
      id: 'design-bg',
      tip: 'B',
      scope: 'design',
      disabled: !hasDoc || locked,
      onSelect: onFormatBackground,
    },
    {
      id: 'design-size',
      tip: 'S',
      scope: 'design',
      disabled: !hasDoc || locked,
      onSelect: onCustomSlideSize,
    },
    // Transitions & Animations level-1 KeyTips
    {
      id: 'trans-apply-all',
      tip: 'T',
      scope: 'transitions',
      disabled: !hasDoc || locked,
      onSelect: onTransitionApplyAll,
    },
    {
      id: 'anim-pane',
      tip: 'C',
      scope: 'animations',
      disabled: !hasDoc,
      onSelect: onToggleAnimPane,
    },
    {
      id: 'anim-preview',
      tip: 'P',
      scope: 'animations',
      disabled: !hasDoc,
      onSelect: onAnimPreview,
    },
    // Slide Show level-1 KeyTips
    {
      id: 'show-begin',
      tip: 'B',
      scope: 'slideShow',
      disabled: !hasDoc,
      onSelect: () => onSlideShow(true),
    },
    {
      id: 'show-current',
      tip: 'C',
      scope: 'slideShow',
      disabled: !hasDoc,
      onSelect: () => onSlideShow(false),
    },
    {
      id: 'show-hide',
      tip: 'H',
      scope: 'slideShow',
      disabled: !hasDoc || locked,
      onSelect: onToggleHidden,
    },
    { id: 'show-rehearse', tip: 'T', scope: 'slideShow', disabled: !hasDoc, onSelect: onRehearse },
    // Record & Review level-1 KeyTips
    {
      id: 'record-start',
      tip: 'R',
      scope: 'record',
      disabled: !hasDoc,
      onSelect: () => onRecord(false),
    },
    {
      id: 'record-screen',
      tip: 'S',
      scope: 'record',
      disabled: !hasDoc,
      onSelect: onToggleScreenRecord,
    },
    {
      id: 'review-spelling',
      tip: 'S',
      scope: 'review',
      disabled: !hasDoc || locked,
      onSelect: () => onCommand('spelling'),
    },
    {
      id: 'review-comment',
      tip: 'C',
      scope: 'review',
      disabled: !hasDoc || locked,
      onSelect: onNewComment,
    },
    // View level-1 KeyTips
    {
      id: 'view-normal',
      tip: 'N',
      scope: 'view',
      disabled: !hasDoc,
      onSelect: () => onViewMode('normal'),
    },
    {
      id: 'view-outline',
      tip: 'O',
      scope: 'view',
      disabled: !hasDoc,
      onSelect: () => onViewMode('outline'),
    },
    {
      id: 'view-sorter',
      tip: 'D',
      scope: 'view',
      disabled: !hasDoc,
      onSelect: () => onViewMode('sorter'),
    },
    {
      id: 'view-notes',
      tip: 'P',
      scope: 'view',
      disabled: !hasDoc,
      onSelect: () => onViewMode('notes'),
    },
    {
      id: 'view-reading',
      tip: 'V',
      scope: 'view',
      disabled: !hasDoc,
      onSelect: () => onViewMode('reading'),
    },
    {
      id: 'view-master',
      tip: 'M',
      scope: 'view',
      disabled: !hasDoc || locked,
      onSelect: onSlideMaster,
    },
    { id: 'view-ruler', tip: 'R', scope: 'view', disabled: !hasDoc, onSelect: onToggleRuler },
    { id: 'view-grid', tip: 'G', scope: 'view', disabled: !hasDoc, onSelect: onToggleGrid },
    {
      id: 'view-zoom',
      tip: 'Q',
      scope: 'view',
      disabled: !hasDoc,
      onSelect: () => onCommand('zoom-dialog'),
    },
  ]

  const keyTips = useKeyTips({
    items: keyTipItems,
    activeScope: tab,
    onStepBack: (exitedScope) => {
      if (exitedScope === 'home-shapes' || exitedScope === 'insert-shapes') {
        setInsertDrop(null)
      } else if (exitedScope === 'home-new-slide') {
        setLayoutOpen(false)
      } else if (exitedScope === 'home-layout') {
        setLayoutPickOpen(false)
      }
    },
  })

  const renderKeyTip: RibbonTabCtx['renderKeyTip'] = (scope, tip, position = 'bottom-right') => (
    <KeyTipBadge
      tip={tip}
      visible={keyTips.isTipVisible(scope, tip)}
      prefix={keyTips.prefix}
      position={position}
    />
  )

  // Global Alt+Q Tell Me command search registry across Slides commands
  const searchCommandItems: CommandSearchItem[] = [
    {
      id: 'save',
      label: t('ribbonFileSave'),
      category: t('ribbonTabFile'),
      shortcut: IS_MAC ? '⌘S' : 'Ctrl+S',
      keywords: ['save', 'file'],
      disabled: !hasDoc,
      run: onSave,
    },
    {
      id: 'save-as',
      label: t('ribbonFileSaveAs'),
      category: t('ribbonTabFile'),
      shortcut: IS_MAC ? '⇧⌘S' : 'Ctrl+Shift+S',
      keywords: ['save as', 'copy'],
      disabled: !hasDoc,
      run: onSaveAs,
    },
    {
      id: 'export-pdf',
      label: t('ribbonFileExportPdf'),
      category: t('ribbonTabFile'),
      keywords: ['pdf', 'export', 'handout'],
      disabled: !hasDoc,
      run: onExportPdf,
    },
    {
      id: 'print',
      label: t('ribbonFilePrint'),
      category: t('ribbonTabFile'),
      shortcut: IS_MAC ? '⌘P' : 'Ctrl+P',
      keywords: ['print', 'printer'],
      disabled: !hasDoc,
      run: onPrint,
    },
    {
      id: 'export-video',
      label: t('ribbonFileExportVideo'),
      category: t('ribbonTabFile'),
      keywords: ['video', 'mp4', '4k', 'export'],
      disabled: !hasDoc,
      run: onExportVideo,
    },
    {
      id: 'undo',
      label: t('ribbonUndo'),
      category: t('ribbonTabHome'),
      shortcut: IS_MAC ? '⌘Z' : 'Ctrl+Z',
      keywords: ['undo'],
      disabled: !hasDoc || (!canUndo && !editing),
      run: () => invokeUndoSteps(1),
    },
    {
      id: 'redo',
      label: t('ribbonRedo'),
      category: t('ribbonTabHome'),
      shortcut: IS_MAC ? '⇧⌘Z' : 'Ctrl+Y',
      keywords: ['redo'],
      disabled: !hasDoc || (!canRedo && !editing),
      run: () => invokeRedoSteps(1),
    },
    {
      id: 'new-slide',
      label: t('ribbonNewSlide'),
      category: t('ribbonTabHome'),
      shortcut: IS_MAC ? '⇧⌘N' : 'Ctrl+M',
      keywords: ['slide', 'add', 'insert'],
      disabled: !hasDoc || locked,
      run: onAddSlide,
    },
    {
      id: 'bold',
      label: t('ribbonBold'),
      category: t('ribbonTabHome'),
      shortcut: IS_MAC ? '⌘B' : 'Ctrl+B',
      keywords: ['font', 'weight', 'bold'],
      disabled: !hasSelection && !editing,
      run: () => (editing ? onFormat('bold') : onTextToggle('bold')),
    },
    {
      id: 'italic',
      label: t('ribbonItalic'),
      category: t('ribbonTabHome'),
      shortcut: IS_MAC ? '⌘I' : 'Ctrl+I',
      keywords: ['font', 'slant', 'italic'],
      disabled: !hasSelection && !editing,
      run: () => (editing ? onFormat('italic') : onTextToggle('italic')),
    },
    {
      id: 'underline',
      label: t('ribbonUnderline'),
      category: t('ribbonTabHome'),
      shortcut: IS_MAC ? '⌘U' : 'Ctrl+U',
      keywords: ['font', 'underline'],
      disabled: !hasSelection && !editing,
      run: () => (editing ? onFormat('underline') : onTextToggle('underline')),
    },
    {
      id: 'bullets',
      label: t('ribbonBullets'),
      category: t('ribbonTabHome'),
      keywords: ['list', 'paragraph', 'bullets'],
      disabled: !hasSelection && !editing,
      run: () => onParagraphFormat({ bullet: curBulletChar ? 'none' : 'char' }),
    },
    {
      id: 'find-replace',
      label: t('ribbonFindReplace'),
      category: t('ribbonTabHome'),
      shortcut: IS_MAC ? '⌘F' : 'Ctrl+F',
      keywords: ['find', 'search', 'replace'],
      disabled: !hasDoc,
      run: onFindReplace,
    },
    {
      id: 'insert-table',
      label: t('ribbonGroupTable'),
      category: t('ribbonTabInsert'),
      keywords: ['table', 'grid'],
      disabled: !hasDoc || locked,
      run: () => onInsertTable(3, 3),
    },
    {
      id: 'insert-image',
      label: t('ribbonPicture'),
      category: t('ribbonTabInsert'),
      keywords: ['picture', 'image', 'photo'],
      disabled: !hasDoc || locked,
      run: onInsertImage,
    },
    {
      id: 'insert-textbox',
      label: t('ribbonTextBox'),
      category: t('ribbonTabInsert'),
      keywords: ['text', 'box'],
      disabled: !hasDoc || locked,
      run: () => onPickShape('textbox'),
    },
    {
      id: 'insert-equation',
      label: t('ribbonEquation'),
      category: t('ribbonTabInsert'),
      keywords: ['math', 'latex', 'equation'],
      disabled: !hasDoc || locked,
      run: onOpenEquation,
    },
    {
      id: 'insert-video',
      label: t('ribbonVideo'),
      category: t('ribbonTabInsert'),
      keywords: ['media', 'movie', 'video'],
      disabled: !hasDoc || locked,
      run: () => onInsertMedia('video'),
    },
    {
      id: 'insert-audio',
      label: t('ribbonAudio'),
      category: t('ribbonTabInsert'),
      keywords: ['media', 'sound', 'audio'],
      disabled: !hasDoc || locked,
      run: () => onInsertMedia('audio'),
    },
    {
      id: 'format-background',
      label: t('ribbonFormatBackground'),
      category: t('ribbonTabDesign'),
      keywords: ['background', 'gradient', 'color'],
      disabled: !hasDoc || locked,
      run: onFormatBackground,
    },
    {
      id: 'slide-size',
      label: t('ribbonSlideSize'),
      category: t('ribbonTabDesign'),
      keywords: ['aspect', 'widescreen', 'size'],
      disabled: !hasDoc || locked,
      run: onCustomSlideSize,
    },
    {
      id: 'format-pane',
      label: t('ribbonFormatPane'),
      category: t('ribbonTabHome'),
      keywords: ['format', 'shape', 'shadow', 'fill'],
      disabled: !hasDoc,
      run: onToggleFormat,
    },
    {
      id: 'animation-pane',
      label: t('ribbonAnimPane'),
      category: t('ribbonTabAnimations'),
      keywords: ['animation', 'motion'],
      disabled: !hasDoc,
      run: onToggleAnimPane,
    },
    {
      id: 'play-from-start',
      label: t('ribbonFromBeginning'),
      category: t('ribbonTabSlideShow'),
      shortcut: 'F5',
      keywords: ['present', 'slideshow', 'play'],
      disabled: !hasDoc,
      run: () => onSlideShow(true),
    },
    {
      id: 'play-from-current',
      label: t('ribbonFromCurrent'),
      category: t('ribbonTabSlideShow'),
      shortcut: 'Shift+F5',
      keywords: ['present', 'slideshow', 'play'],
      disabled: !hasDoc,
      run: () => onSlideShow(false),
    },
    {
      id: 'presenter-view',
      label: t('ribbonPresenterView'),
      category: t('ribbonTabSlideShow'),
      keywords: ['presenter', 'notes', 'dual'],
      disabled: !hasDoc,
      run: () => onPresenterView(true),
    },
    {
      id: 'rehearse',
      label: t('ribbonRehearse'),
      category: t('ribbonTabSlideShow'),
      keywords: ['timing', 'rehearse'],
      disabled: !hasDoc,
      run: onRehearse,
    },
    {
      id: 'record',
      label: t('ribbonRecord'),
      category: t('ribbonRecord'),
      keywords: ['narration', 'record', 'audio'],
      disabled: !hasDoc,
      run: () => onRecord(false),
    },
    {
      id: 'new-comment',
      label: t('ribbonNewComment'),
      category: t('ribbonTabReview'),
      keywords: ['comment', 'review'],
      disabled: !hasDoc || locked,
      run: onNewComment,
    },
    {
      id: 'view-normal',
      label: t('ribbonViewNormal'),
      category: t('ribbonTabView'),
      keywords: ['view', 'edit'],
      disabled: !hasDoc,
      run: () => onViewMode('normal'),
    },
    {
      id: 'view-outline',
      label: t('ribbonViewOutline'),
      category: t('ribbonTabView'),
      keywords: ['outline', 'text'],
      disabled: !hasDoc,
      run: () => onViewMode('outline'),
    },
    {
      id: 'view-sorter',
      label: t('ribbonViewSorter'),
      category: t('ribbonTabView'),
      keywords: ['sorter', 'grid', 'thumbnails'],
      disabled: !hasDoc,
      run: () => onViewMode('sorter'),
    },
    {
      id: 'view-notes',
      label: t('ribbonViewNotesPage'),
      category: t('ribbonTabView'),
      keywords: ['notes', 'page'],
      disabled: !hasDoc,
      run: () => onViewMode('notes'),
    },
    {
      id: 'view-reading',
      label: t('ribbonViewReading'),
      category: t('ribbonTabView'),
      keywords: ['reading', 'preview'],
      disabled: !hasDoc,
      run: () => onViewMode('reading'),
    },
    {
      id: 'slide-master',
      label: t('ribbonViewMaster'),
      category: t('ribbonTabView'),
      keywords: ['master', 'layout'],
      disabled: !hasDoc || locked,
      run: onSlideMaster,
    },
    {
      id: 'toggle-ruler',
      label: t('ribbonRuler'),
      category: t('ribbonTabView'),
      keywords: ['ruler', 'guides'],
      disabled: !hasDoc,
      run: onToggleRuler,
    },
    {
      id: 'toggle-grid',
      label: t('ribbonGridlines'),
      category: t('ribbonTabView'),
      keywords: ['grid', 'snap'],
      disabled: !hasDoc,
      run: onToggleGrid,
    },
    {
      id: 'toggle-notes',
      label: t('ribbonNotes'),
      category: t('ribbonTabView'),
      keywords: ['speaker notes'],
      disabled: !hasDoc,
      run: onToggleNotes,
    },
    {
      id: 'zoom-fit',
      label: t('ribbonFitWindow'),
      category: t('ribbonTabView'),
      keywords: ['zoom', 'fit'],
      disabled: !hasDoc,
      run: onZoomFit,
    },
  ]

  const handledTabRequest = useRef(0)
  useEffect(() => {
    if (!tabRequest || tabRequest.seq === handledTabRequest.current) return
    handledTabRequest.current = tabRequest.seq
    if (tabRequest.tab === contextTab) setTab(tabRequest.tab)
  }, [tabRequest, contextTab])

  /** Insert tab dropdown big button (click toggles, content stopPropagation) */
  const dropBig = (
    key: NonNullable<typeof insertDrop>,
    icon: ReactNode,
    label: string,
    title: string,
    content: ReactNode,
    disabled = !hasDoc,
    /** one of the tall buttons PowerPoint lays out as a small row when space runs out (ribbon-fit.ts) */
    fitRow = false,
    keyTip?: { scope: string; tip: string },
  ) => (
    <div className="rb-drop-wrap">
      <button
        className={`rb-big ${insertDrop === key ? 'active' : ''}`}
        disabled={disabled}
        data-tip={title}
        data-fit-row={fitRow || undefined}
        onMouseDown={(e) => {
          e.stopPropagation()
          closeSiblingPanels(e, closePanels, 'insert')
        }}
        onClick={() => setInsertDrop((v) => (v === key ? null : key))}
      >
        <span className="rb-big-icon">
          {icon}
          <RbCaret />
        </span>
        <span>{label}</span>
        {keyTip && renderKeyTip(keyTip.scope, keyTip.tip)}
      </button>
      <PresenceWrap open={insertDrop === key}>
        <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
          {content}
        </div>
      </PresenceWrap>
    </div>
  )
  // Apply a typed font size: any positive value, 0.5pt steps, clamped to 1-999.
  // While text-editing, restore the selection saved when the input took focus so the size applies
  // to the selection instead of element-level
  const commitSizeDraft = () => {
    const v = parseFloat((sizeDraft ?? '').replace(',', '.'))
    if (!Number.isFinite(v) || v <= 0) return
    const pt = Math.min(999, Math.max(1, Math.round(v * 2) / 2))
    if (editing) restoreEditSelection()
    onFontSize(pt)
  }

  // Apply a free-typed font name, same selection dance as commitSizeDraft
  const commitFontDraft = () => {
    const v = (fontDraft ?? '').trim()
    if (!v) return
    if (editing) restoreEditSelection()
    onFontFamily(v)
  }

  // Custom font color via the native picker: debounced (the picker fires onChange
  // continuously while dragging). The picker steals focus, so while editing the
  // saved selection is restored before each apply
  const customColorTimer = useRef<number | null>(null)
  const onCustomTextColor = (value: string) => {
    const hex = value.toUpperCase()
    setLastColor(hex)
    if (customColorTimer.current) window.clearTimeout(customColorTimer.current)
    customColorTimer.current = window.setTimeout(() => {
      if (editing) {
        restoreEditSelection()
        onTextColor(hex)
      } else onElementTextColor(hex)
    }, 200)
  }

  // the strip keeps PowerPoint's first few; a transition from further down takes the last place
  const transStrip: TransitionKind[] = TRANSITION_KINDS.slice(0, TRANS_STRIP)
  if (!transStrip.includes(transition)) transStrip[TRANS_STRIP - 1] = transition
  const transButton = (kind: TransitionKind) => (
    <button
      key={kind}
      className={`rb-big ${transition === kind ? 'active' : ''}`}
      disabled={!hasDoc}
      data-transition={kind}
      onClick={() => {
        onTransition(kind, false)
        setInsertDrop(null)
      }}
      data-tip={
        kind === 'none'
          ? t('ribbonTransNoneTip')
          : t('ribbonTransApplyTip', { name: t(TRANSITION_LABEL[kind]) })
      }
    >
      <span className="rb-big-icon rb-trans-glyph">
        <IconTransition kind={kind} size={BIG} />
      </span>
      <span>{t(TRANSITION_LABEL[kind])}</span>
    </button>
  )
  const transitionMs = transitionDurationMs(transition, transitionInfo.durationMs)
  const transitionSound = transitionInfo.sound ?? { kind: 'none' as const }
  const transitionSeconds = transitionMs == null ? null : (transitionMs / 1000).toFixed(2)
  const animOptions = timingAnim ? animOptionGroups(timingAnim) : []
  const animIsPath = timingAnim?.effect === 'motionPath' && !!timingAnim.motionPath
  const animPathFamily = timingAnim ? motionPathFamilyEntry(timingAnim) : undefined
  const galleryAnimEffect = selectedAnimEffect && animGalleryKindOf(selectedAnimEffect)
  const canPickAnim = hasSelection || !!animRowsSelected
  const animButton = (cls: AnimGalleryClass, a: AnimGalleryEntry, inDrop = false) => (
    <button
      key={a.kind}
      className={`rb-big ${galleryAnimEffect === a.kind ? 'active' : ''}`}
      disabled={!hasDoc || !canPickAnim || (cls === 'media' && !selectionIsMedia)}
      data-anim-effect={a.kind}
      onClick={() => {
        onApplyAnimation(a.kind)
        if (inDrop) setInsertDrop(null)
      }}
      data-tip={t('ribbonAnimApplyTip', { cls: t(ANIM_CLS_TITLE[cls]), name: t(a.label) })}
    >
      <span className={`rb-big-icon rb-anim-glyph rb-anim-${cls}`}>
        <AnimEffectIcon kind={a.kind} size={BIG} />
      </span>
      <span>{t(a.label)}</span>
    </button>
  )
  const pathFamilyButton = (family: MotionPathFamilyEntry) => {
    const first = family.variants[0]!
    return (
      <button
        key={family.id}
        className={`rb-big${animPathFamily?.id === family.id ? ' active' : ''}`}
        disabled={!hasDoc || !canPickAnim}
        data-anim-path-family={family.id}
        onClick={() => {
          onApplyMotionPath(first.path)
          setInsertDrop(null)
        }}
        data-tip={t('ribbonMotionPathTip', { name: t(family.label) })}
      >
        <span className="rb-big-icon rb-anim-glyph rb-anim-path">
          <MotionPathIcon path={first.path} size={BIG} />
        </span>
        <span>{t(family.label)}</span>
      </button>
    )
  }

  // Custom bullet color via the native picker: same debounce as font color
  const bulletColorTimer = useRef<number | null>(null)
  const onCustomBulletColor = (value: string) => {
    const hex = value.toUpperCase()
    setLastBulletColor(hex)
    if (bulletColorTimer.current) window.clearTimeout(bulletColorTimer.current)
    bulletColorTimer.current = window.setTimeout(() => onParagraphFormat({ bulletColor: hex }), 200)
  }

  // Format buttons use onMouseDown+preventDefault, avoiding stealing contentEditable focus and triggering a commit
  const fmtBtn = (
    cmd: FormatCmd,
    label: ReactNode,
    title: string,
    className?: string,
    keyTip?: { scope: string; tip: string },
  ) => (
    <button
      className={`rb-icon${className ? ` ${className}` : ''}`}
      disabled={!editing}
      data-tip={editing ? title : t('ribbonEditableHint', { title })}
      aria-label={title}
      onMouseDown={(e) => {
        e.preventDefault()
        if (editing) onFormat(cmd)
      }}
    >
      {label}
      {keyTip && renderKeyTip(keyTip.scope, keyTip.tip)}
    </button>
  )

  /** a dropdown trigger in the big (own group) or small (stacked row) form */
  const dropTrigger = (o: {
    small: boolean
    open: boolean
    disabled: boolean
    panel: RibbonPanelKey
    onToggle: () => void
    icon: ReactNode
    label: string
    tip: string
  }) => (
    <button
      className={`${o.small ? 'rb-small' : 'rb-big'} ${o.open ? 'active' : ''}`}
      disabled={o.disabled}
      data-tip={o.tip}
      aria-label={o.label}
      onMouseDown={(e) => {
        // opening the menu leaves the caret in the text being edited
        e.preventDefault()
        e.stopPropagation()
        closeSiblingPanels(e, closePanels, o.panel)
      }}
      onClick={o.onToggle}
    >
      {o.small ? (
        <>
          {o.icon}
          <span>{o.label}</span>
          <RbCaret />
        </>
      ) : (
        <>
          <span className="rb-big-icon">
            {o.icon}
            <RbCaret />
          </span>
          <span>{o.label}</span>
        </>
      )}
    </button>
  )
  // every picture of the selection takes the galleries; a mixed selection keeps them for its pictures
  const pictureOnly = !!contextPicture
  const picDrop = (
    key: InsertDropKey,
    small: boolean,
    icon: ReactNode,
    label: string,
    content: ReactNode,
  ) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: insertDrop === key,
        disabled: !onPictureFormat || !pictureOnly,
        panel: 'insert',
        onToggle: () => setInsertDrop((v) => (v === key ? null : key)),
        icon,
        label,
        tip: label,
      })}
      <PresenceWrap open={insertDrop === key}>
        <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
          {content}
        </div>
      </PresenceWrap>
    </div>
  )
  const pickPicture = (patch: PictureFormatPatch) => {
    setInsertDrop(null)
    onPictureFormat?.(patch)
  }
  /** a keyed dropdown in the small (stacked row) or big form */
  const keyDrop = (
    key: InsertDropKey,
    small: boolean,
    icon: ReactNode,
    label: string,
    disabled: boolean,
    content: ReactNode,
    /** the shared color palette draws its own panel */
    palette = false,
  ) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: insertDrop === key,
        disabled,
        panel: 'insert',
        onToggle: () => setInsertDrop((v) => (v === key ? null : key)),
        icon,
        label,
        tip: label,
      })}
      <PresenceWrap open={insertDrop === key}>
        <div
          className={palette ? 'rb-color-pop' : 'rb-drop'}
          data-keep-edit=""
          onMouseDown={(e) => e.stopPropagation()}
        >
          {content}
        </div>
      </PresenceWrap>
    </div>
  )
  const shapeTextTarget = editing || contextElementType === 'textShape'
  const effectOptions = (text: boolean) =>
    onEffectOptions
      ? (pane: EffectPaneSection) => {
          setInsertDrop(null)
          onEffectOptions(pane, text)
        }
      : undefined
  const arrangeRows = (rows: ReadonlyArray<ArrangeEntry>, bare = false) => {
    const body = (
      <ArrangeRows
        rows={rows}
        state={arrange}
        onRun={(cmd, payload) => {
          setInsertDrop(null)
          onCommand(cmd, payload)
        }}
      />
    )
    return bare ? (
      body
    ) : (
      <div className="rb-menu rb-menu-wide" data-rb-menu="" onKeyDown={onMenuArrowKeys}>
        {body}
      </div>
    )
  }
  const arrangeRow = (cmd: string) => ARRANGE_ROWS.find((r) => r.cmd === cmd)!
  const colorStrings = {
    themeColors: t('ribbonThemeColorsSection'),
    standardColors: t('ribbonStandardColors'),
    moreColors: t('ribbonMoreColors'),
  }
  const shapeStyleControl = (small: boolean, enabled: boolean, label: string) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: shapeStyleOpen,
        disabled: !enabled,
        panel: 'shapeStyle',
        onToggle: () => setShapeStyleOpen((v) => !v),
        icon: <IconShapeStyle size={small ? STACK_ICON : BIG} />,
        label,
        tip: t('ribbonShapeStyleTip'),
      })}
      <PresenceWrap open={shapeStyleOpen}>
        <div className="rb-drop rb-menu ctx-style-grid" onMouseDown={(e) => e.stopPropagation()}>
          {RIBBON_SHAPE_STYLES.map((s, si) => (
            <button
              key={si}
              className="ctx-style-cell"
              style={{
                background: s.fill,
                borderColor: s.stroke,
                borderStyle: s.dash ? 'dashed' : 'solid',
              }}
              aria-label={`${s.fill} / ${s.stroke}${s.dash ? ` (${s.dash})` : ''}`}
              // like the fill swatches: the pick leaves the caret in the text being edited
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                setShapeStyleOpen(false)
                onShapeStyle?.(s)
              }}
            />
          ))}
        </div>
      </PresenceWrap>
    </div>
  )
  const shapeFillControl = (small: boolean, enabled: boolean, label: string) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: shapeFillOpen,
        disabled: !enabled,
        panel: 'shapeFill',
        onToggle: () => setShapeFillOpen((v) => !v),
        icon: <IconFillColor size={small ? STACK_ICON : BIG} />,
        label,
        tip: label,
      })}
      <PresenceWrap open={shapeFillOpen}>
        <ShapeFillMenu
          currentFill={contextShapeFill ?? null}
          onPickFill={(fill) => onShapeFill?.(fill)}
          onPickImage={onShapeFillImage}
          onMoreGradient={() => {
            if (!formatOpen) onToggleFormat()
          }}
          onClose={() => setShapeFillOpen(false)}
        />
      </PresenceWrap>
    </div>
  )
  const shapeOutlineControl = (small: boolean, enabled: boolean, label: string) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: pictureBorderOpen,
        disabled: !enabled,
        panel: 'pictureBorder',
        onToggle: () => {
          pictureBorderDraft.current = null
          setPictureBorderOpen((v) => !v)
        },
        icon: <IconPageBorders size={small ? STACK_ICON : BIG} />,
        label,
        tip: label,
      })}
      <PresenceWrap open={pictureBorderOpen}>
        <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
          <label className="rb-menu-input">
            {t('paneFormatOutlineColor')}
            <input
              type="color"
              defaultValue={toPickerHex(contextPictureStroke?.color) ?? '#000000'}
              onPointerDown={(e) => armColorInput(e.currentTarget)}
              onChange={(e) => commitPictureBorder({ color: e.target.value })}
            />
          </label>
          <div className="rb-menu-sep" />
          {[0.5, 1, 1.5, 2.25, 3, 4.5, 6].map((pt) => (
            <button
              key={pt}
              className={contextPictureStroke?.widthPt === pt ? 'active' : ''}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                setPictureBorderOpen(false)
                commitPictureBorder({ widthPt: pt }, true)
              }}
            >
              {pt} pt
            </button>
          ))}
          <div className="rb-menu-sep" />
          {(
            [
              ['solid', t('ribbonLineSolid')],
              ['dash', t('ribbonLineDash')],
              ['sysDot', t('ribbonLineDot')],
              ['dashDot', t('ribbonLineDashDot')],
            ] as const
          ).map(([dash, label]) => (
            <button
              key={dash}
              className={
                contextPictureStroke &&
                (dash === 'solid'
                  ? !contextPictureStroke.dashPreset
                  : contextPictureStroke.dashPreset === dash)
                  ? 'active'
                  : ''
              }
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                setPictureBorderOpen(false)
                onPictureStroke?.({
                  color: toPickerHex(contextPictureStroke?.color) ?? '#000000',
                  widthPt: contextPictureStroke?.widthPt ?? 1,
                  dash,
                })
              }}
            >
              {label}
            </button>
          ))}
          <div className="rb-menu-sep" />
          <button
            className={!contextPictureStroke ? 'active' : ''}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => {
              setPictureBorderOpen(false)
              // A pending debounced color commit still holds the prior draft
              // in its closure and would re-apply the border after the clear
              if (pictureBorderTimer.current) {
                window.clearTimeout(pictureBorderTimer.current)
                pictureBorderTimer.current = null
              }
              pictureBorderDraft.current = null
              onPictureStroke?.(null)
            }}
          >
            {t('paneFormatNoOutline')}
          </button>
        </div>
      </PresenceWrap>
    </div>
  )
  const shapeSelected = contextElementType === 'shape' || contextElementType === 'textShape'
  const outlineTarget =
    shapeSelected ||
    contextElementType === 'picture' ||
    contextElementType === 'pictures' ||
    contextElementType === 'mixed'
  const homeShapeControls =
    tab === 'home' ? (
      <>
        {shapeStyleControl(true, shapeSelected && !!onShapeStyle, t('ribbonQuickStyles'))}
        {shapeFillControl(
          true,
          (shapeSelected || !!chartPickActive) && !!onShapeFill,
          t('ribbonShapeFill'),
        )}
        {shapeOutlineControl(true, outlineTarget && !!onPictureStroke, t('ribbonShapeOutline'))}
      </>
    ) : null
  const tabCtx: RibbonTabCtx = {
    homeShapeControls,
    insertDrop,
    onCommand,
    contextElementType,
    brushMode,
    arrange,
    canPaste,
    closePanels,
    curBulletChar,
    curAlign,
    curRtl,
    textBody,
    canConvertSmartArt,
    curFontFamily,
    curFontSizeMixed,
    curFontSizePt,
    currentSlide,
    deckEmpty,
    editing,
    formatOpen,
    hasBrushFormat,
    hasDoc,
    hasSelection,
    hasTextSelection,
    layouts,
    layoutSize,
    onAddSection,
    onAddSlide,
    onAddSlideWithLayout,
    onAlign,
    onDirection,
    onArrange,
    onFlip,
    onCopy,
    onCut,
    onElementTextColor,
    onFindReplace,
    onFontFamily,
    onFontSize,
    onFormat,
    onFormatBrushClick,
    onFormatBrushDoubleClick,
    onPickShape,
    onInsertChart,
    onInsertField,
    onInsertIcon,
    onInsertImage,
    onInsertMedia,
    onInsertModel3d,
    onInsertSmartArt,
    onInsertTable,
    onInsertWordArt,
    onOpenZoom,
    hasSections,
    currentInSection,
    onNewComment,
    onOpenEquation,
    onInsertEquation,
    onEquationPress,
    onOpenHeaderFooter,
    onOpenLink,
    onParagraphFormat,
    onPaste,
    onSetLayout,
    onSlideShow,
    onStrike,
    onTextColor,
    onTextToggle,
    onToggleFormat,
    onToggleScreenRecord,
    recording,
    slideCount,
    zoom,
    arrangeOpen,
    colorOpen,
    commitFontDraft,
    commitSizeDraft,
    dropBig,
    fontDraft,
    setFontDraft,
    fmtBtn,
    renderKeyTip,
    fontOpen,
    iconColor,
    lastBulletColor,
    lastColor,
    layoutOpen,
    layoutPickOpen,
    lineSpacingOpen,
    onCustomBulletColor,
    onCustomTextColor,
    paraOpen,
    setArrangeOpen,
    setColorOpen,
    setFontOpen,
    setIconColor,
    setInsertDrop,
    setLastColor,
    setLayoutOpen,
    setLayoutPickOpen,
    setLineSpacingOpen,
    setParaOpen,
    setSizeDraft,
    setSizeOpen,
    setSlideShowFromStart,
    setSlideShowOpen,
    setTableDialogOpen,
    setTableHover,
    setTableOpen,
    sizeDraft,
    sizeOpen,
    slideShowFromStart,
    slideShowOpen,
    t,
    tableDialogOpen,
    tableHover,
    tableOpen,
  }

  return (
    <div className={`ribbon ${collapse.rootClass}`} ref={collapse.rootRef}>
      <div
        className={`ribbon-tabs ${IN_TAB ? '' : IS_MAC ? 'ribbon-tabs-mac' : 'ribbon-tabs-win'}${
          anyPanelOpen ? ' ribbon-tabs-nodrag' : ''
        }`}
        onDoubleClick={collapse.onTabsDoubleClick}
      >
        {!IS_MAC && (
          <div className="file-tab-wrap">
            <button
              className={`ribbon-tab ribbon-tab-file ${fileOpen ? 'open' : ''}`}
              onMouseDown={(e) => {
                e.stopPropagation()
                closeSiblingPanels(e, closePanels, 'file')
              }}
              onClick={() => setFileOpen((v) => !v)}
            >
              {t('ribbonTabFile')}
              <KeyTipBadge
                tip={MAIN_TAB_KEYTIPS.file}
                visible={keyTips.isTipVisible('root', MAIN_TAB_KEYTIPS.file)}
                prefix={keyTips.prefix}
              />
            </button>
            <PresenceWrap open={fileOpen}>
              <div className="file-menu">
                <button
                  onClick={() => {
                    setFileOpen(false)
                    onOpen()
                  }}
                >
                  {t('ribbonFileOpen')} <span className="file-menu-key">Ctrl+O</span>
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onSave()
                  }}
                >
                  {t('ribbonFileSave')} <span className="file-menu-key">Ctrl+S</span>
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onSaveAs()
                  }}
                >
                  {t('ribbonFileSaveAs')} <span className="file-menu-key">Ctrl+Shift+S</span>
                </button>
                {onOpenPasswordDialog && (
                  <button
                    disabled={!hasDoc || locked}
                    onClick={() => {
                      setFileOpen(false)
                      onOpenPasswordDialog()
                    }}
                  >
                    {passwordLabel}
                  </button>
                )}
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onExportPdf()
                  }}
                >
                  {t('ribbonFileExportPdf')}
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onPrint()
                  }}
                >
                  {t('ribbonFilePrint')} <span className="file-menu-key">Ctrl+P</span>
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onExportImages()
                  }}
                >
                  {t('ribbonFileExportImages')}
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onExportImagesJpg()
                  }}
                >
                  {t('ribbonFileExportImagesJpg')}
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onExportVideo()
                  }}
                >
                  {t('ribbonFileExportVideo')}
                </button>
              </div>
            </PresenceWrap>
          </div>
        )}
        <QatBar
          className="ribbon-qat"
          commands={qatCommands}
          pinnedIds={qatPrefs.pinnedIds}
          onTogglePin={qatPrefs.togglePinned}
          onResetPins={qatPrefs.reset}
          undoStack={undoStack}
          redoStack={redoStack}
          canUndo={hasDoc && (canUndo || editing)}
          canRedo={hasDoc && (canRedo || editing)}
          onUndo={invokeUndoSteps}
          onRedo={invokeRedoSteps}
          undoKeyTip="2"
          redoKeyTip="3"
          showKeyTips={keyTips.active && keyTips.level === 0}
          keyTipPrefix={keyTips.prefix}
          labels={{
            undo: t('ribbonUndo'),
            redo: t('ribbonRedo'),
            undoHistory: t('ribbonQatUndoHistory'),
            redoHistory: t('ribbonQatRedoHistory'),
            undoActions: (n) => t('ribbonQatUndoActions', { n }),
            redoActions: (n) => t('ribbonQatRedoActions', { n }),
            customize: t('ribbonQatCustomize'),
            customizeHeader: t('ribbonQatCustomize'),
            resetDefault: t('ribbonQatResetDefault'),
            toolbarAriaLabel: t('ribbonQatToolbar'),
          }}
        />
        <label
          className={`autosave-toggle ${autoSave ? 'on' : ''}`}
          data-tip={t('ribbonAutoSaveTip')}
        >
          <span className="autosave-knob" />
          <span className="autosave-text">{t('ribbonAutoSave')}</span>
          <input
            type="checkbox"
            checked={autoSave}
            onChange={(e) => onAutoSaveChange(e.target.checked)}
          />
        </label>
        <span className="qa-sep" aria-hidden="true" />
        <div className="ribbon-tab-scroller" ref={tabScrollRef}>
          <SpringTrack
            className="ribbon-seg-track"
            activeKey={
              (!collapse.collapsed || collapse.peeking) &&
              (TABS as readonly string[]).includes(tab) &&
              tab !== 'file'
                ? tab
                : null
            }
            preset="tab"
            hoverPreset="tabHover"
            itemSelector=".ribbon-tab"
            skipSelector=".active"
          >
            {TABS.filter((tb) => tb !== 'file').map((tb) => (
              <button
                key={tb}
                data-spring-key={tb}
                className={`ribbon-tab ${collapse.tabClass(tab === tb)}`}
                data-tip={collapse.tabTip(tab === tb)}
                // a tab never takes focus: the text or cell being edited stays open
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  collapse.onTabClick(tb, tab, setTab)
                  setFileOpen(false)
                }}
              >
                {tabDisplayLabel(tb, t)}
                <KeyTipBadge
                  tip={MAIN_TAB_KEYTIPS[tb]}
                  visible={keyTips.isTipVisible('root', MAIN_TAB_KEYTIPS[tb])}
                  prefix={keyTips.prefix}
                />
              </button>
            ))}
          </SpringTrack>
          {contextTabs.length > 0 && (
            <SpringTrack
              className="ribbon-ctx-track"
              activeKey={
                (!collapse.collapsed || collapse.peeking) &&
                (contextTabs as readonly string[]).includes(tab)
                  ? tab
                  : null
              }
              preset="tab"
              hoverPreset="tabHover"
              itemSelector=".ribbon-tab-context"
              skipSelector=".active"
            >
              {contextTabs.map((ctxTab) => (
                <button
                  key={ctxTab}
                  data-spring-key={ctxTab}
                  className={`ribbon-tab ribbon-tab-context ${collapse.tabClass(tab === ctxTab)}`}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => {
                    collapse.onTabClick(ctxTab, tab, setTab)
                    setFileOpen(false)
                  }}
                  data-tip={collapse.tabTip(tab === ctxTab) ?? tabDisplayLabel(ctxTab, t)}
                >
                  {tabDisplayLabel(ctxTab, t)}
                </button>
              ))}
            </SpringTrack>
          )}
        </div>
        <span className="ribbon-tabs-spacer" />
        <div className="ribbon-search-wrap" onMouseDown={(e) => e.stopPropagation()}>
          <CommandSearchBox
            commands={searchCommandItems}
            recentIds={recentCommandIds}
            placeholder={t('ribbonSearchPlaceholder')}
            emptyMessage={t('ribbonSearchEmpty')}
            ariaLabel={t('ribbonSearchPlaceholder')}
            onExecute={(item) =>
              setRecentCommandIds((prev) =>
                [item.id, ...prev.filter((id) => id !== item.id)].slice(0, 8),
              )
            }
          />
        </div>
        <button
          className="ribbon-cta-btn"
          disabled={!hasDoc}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => onSlideShow(true)}
          data-tip={t('ribbonFromBeginningTip')}
        >
          <IconPlayFromStart size={14} />
          <span>{t('ribbonFromBeginning')}</span>
        </button>
      </div>

      <div className="ribbon-body" data-ribbon-body="" ref={bodyRef} inert={locked}>
        {tab === 'home' ? (
          <RibbonHomeTab rb={tabCtx} />
        ) : tab === 'insert' ? (
          <RibbonInsertTab rb={tabCtx} onOpenIconsDialog={onOpenIconsDialog} />
        ) : tab === 'draw' ? (
          <RibbonDrawTab
            hasDoc={hasDoc}
            tool={inkTool}
            onTool={onInkTool}
            presets={inkPresets}
            activeId={inkActiveId}
            onPresets={onInkPresets}
            onActivate={onInkActivate}
            eraser={inkEraser}
            onCommand={onCommand}
            panel={penPanel}
            setPanel={setPenPanel}
            closePanels={closePanels}
          />
        ) : tab === 'design' ? (
          <>
            <Group label={t('ribbonGroupThemes')} groupId="designThemes">
              <div className="theme-gallery">
                {THEME_PRESETS.map((tp) => (
                  <button
                    key={tp.id}
                    className="theme-card"
                    disabled={!hasDoc}
                    data-tip={t('ribbonApplyThemeTip', { name: themeDisplayName(tp, t) })}
                    onClick={() => onApplyTheme(tp)}
                    style={{ background: `#${tp.colors.lt1}`, color: `#${tp.colors.dk1}` }}
                  >
                    <span className="theme-card-aa" style={{ fontFamily: tp.majorFont }}>
                      Aa
                    </span>
                    <span className="theme-card-dots">
                      {['accent1', 'accent2', 'accent3', 'accent4'].map((k) => (
                        <span
                          key={k}
                          className="theme-card-dot"
                          style={{ background: `#${tp.colors[k]}` }}
                        />
                      ))}
                    </span>
                    <span className="theme-card-name">{themeDisplayName(tp, t)}</span>
                  </button>
                ))}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupVariants')} groupId="designVariants">
              {variants.length > 0 && (
                <div className="variant-gallery">
                  {variants.map((v, i) => (
                    <button
                      key={schemeKey(v)}
                      className={`variant-card ${themeScheme && sameColors(v, themeScheme) ? 'active' : ''}`}
                      aria-label={t('ribbonVariantTip', { n: i + 1 })}
                      data-tip={t('ribbonVariantTip', { n: i + 1 })}
                      onClick={() => onApplyVariant(v)}
                    >
                      <VariantSwatch scheme={v} />
                    </button>
                  ))}
                </div>
              )}
              {onOpenThemeColors && (
                <button
                  className="rb-big"
                  data-testid="ribbon-theme-colors-btn"
                  disabled={!hasDoc}
                  onClick={onOpenThemeColors}
                  data-tip={t('ribbonThemeColorsTitle')}
                >
                  <span className="rb-big-icon">
                    <IconPalette size={BIG} />
                  </span>
                  <span>{t('ribbonThemeColorsTitle')}</span>
                </button>
              )}
              {onOpenThemeFonts && (
                <button
                  className="rb-big"
                  data-testid="ribbon-theme-fonts-btn"
                  disabled={!hasDoc}
                  onClick={onOpenThemeFonts}
                  data-tip="Theme Fonts…"
                >
                  <span className="rb-big-icon">
                    <IconTextFill size={BIG} />
                  </span>
                  <span>Theme Fonts…</span>
                </button>
              )}
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupCustomize')} groupId="designCustomize">
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${slideSizeOpen ? 'active' : ''}`}
                  disabled={!hasDoc}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'slideSize')
                  }}
                  onClick={() => {
                    if (!slideSizeOpen) void getSlideSize().then(setDeckSize)
                    setSlideSizeOpen((v) => !v)
                  }}
                  data-tip={t('ribbonSlideSizeTip')}
                >
                  <span className="rb-big-icon">
                    <IconPageSize size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonSlideSize')}</span>
                  {renderKeyTip('design', 'S')}
                </button>
                <PresenceWrap open={slideSizeOpen}>
                  <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                    {(
                      [
                        ['16:9', t('ribbonSlideSize169')],
                        ['4:3', t('ribbonSlideSize43')],
                        ['A4', t('ribbonSlideSizeA4')],
                        ['A3', t('ribbonSlideSizeA3')],
                      ] as const
                    ).map(([key, label]) => (
                      <button
                        key={key}
                        className={
                          deckSize && matchSlideSizePreset(deckSize) === key ? 'active' : ''
                        }
                        onClick={() => {
                          setSlideSizeOpen(false)
                          // a preset keeps the deck's orientation
                          const { cx, cy } = presetSize(key, !!deckSize && isPortrait(deckSize))
                          onSlideSize(cx, cy)
                        }}
                      >
                        {label}
                      </button>
                    ))}
                    <div className="rb-menu-sep" />
                    {(
                      [
                        [false, t('ribbonSlideSizeLandscape')],
                        [true, t('ribbonSlideSizePortrait')],
                      ] as const
                    ).map(([portrait, label]) => (
                      <button
                        key={label}
                        className={deckSize && isPortrait(deckSize) === portrait ? 'active' : ''}
                        disabled={!deckSize}
                        onClick={() => {
                          setSlideSizeOpen(false)
                          if (deckSize && isPortrait(deckSize) !== portrait)
                            onSlideSize(deckSize.cy, deckSize.cx)
                        }}
                      >
                        {label}
                      </button>
                    ))}
                    <div className="rb-menu-sep" />
                    <button
                      onClick={() => {
                        setSlideSizeOpen(false)
                        onCustomSlideSize()
                      }}
                    >
                      {t('ribbonSlideSizeCustom')}
                    </button>
                    <button
                      className={
                        deckSize &&
                        defaultNewSlideSize()?.cx === deckSize.cx &&
                        defaultNewSlideSize()?.cy === deckSize.cy
                          ? 'active'
                          : ''
                      }
                      disabled={!deckSize}
                      onClick={() => {
                        setSlideSizeOpen(false)
                        if (deckSize) saveDefaultNewSlideSize(deckSize)
                      }}
                    >
                      {t('ribbonSlideSizeUseForNew')}
                    </button>
                  </div>
                </PresenceWrap>
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupBackground')}>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onFormatBackground}
                data-tip={t('ribbonFormatBackgroundTip')}
              >
                <span className="rb-big-icon">
                  <IconPageColor size={BIG} />
                </span>
                <span>{t('ribbonFormatBackground')}</span>
                {renderKeyTip('design', 'B')}
              </button>
            </Group>
          </>
        ) : tab === 'transitions' ? (
          <>
            <Group label={t('ribbonPreview')}>
              <button
                className="rb-big"
                disabled={!hasDoc || transition === 'none'}
                onClick={() => onCommand('preview-transition')}
                data-tip={t('ribbonTransPreviewTip')}
              >
                <span className="rb-big-icon">
                  <IconPlayCurrent size={BIG} />
                </span>
                <span>{t('ribbonPreview')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupTransitionToThis')} groupId="transGallery">
              {transStrip.map(transButton)}
              <div className="rb-drop-wrap">
                <button
                  className={`rb-gallery-more ${insertDrop === 'transMore' ? 'active' : ''}`}
                  disabled={!hasDoc}
                  aria-label={t('ribbonTransMore')}
                  data-tip={t('ribbonTransMore')}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'insert')
                  }}
                  onClick={() => setInsertDrop((v) => (v === 'transMore' ? null : 'transMore'))}
                >
                  <RbCaret />
                </button>
                <PresenceWrap open={insertDrop === 'transMore'}>
                  <div
                    className="rb-drop rb-trans-gallery"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    {(
                      Object.keys(TRANSITION_GALLERY) as Array<keyof typeof TRANSITION_GALLERY>
                    ).map((category) => (
                      <React.Fragment key={category}>
                        <div className="rb-drop-title">
                          {t(TRANSITION_CATEGORY_LABEL[category])}
                        </div>
                        <div className="rb-trans-grid">
                          {TRANSITION_GALLERY[category].map(transButton)}
                        </div>
                      </React.Fragment>
                    ))}
                  </div>
                </PresenceWrap>
              </div>
            </Group>
            <Group label={t('ribbonEffectOptions')}>
              {dropBig(
                'transEffect',
                <IconEffectOptions size={BIG} />,
                t('ribbonEffectOptions'),
                t('ribbonEffectOptions'),
                <div className="rb-menu">
                  {transitionVariantsOf(transition).map((variant) => (
                    <button
                      key={variant}
                      className={transitionInfo.variant === variant ? 'active' : ''}
                      onClick={() => {
                        onTransitionOptions({ variant })
                        setInsertDrop(null)
                      }}
                    >
                      {t(TRANSITION_VARIANT_LABEL[variant])}
                    </button>
                  ))}
                </div>,
                !hasDoc || transitionVariantsOf(transition).length === 0,
              )}
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupTiming')}>
              <div className="rb-anim-timing rb-trans-timing">
                <label>
                  {t('ribbonTransSound')}
                  <Dropdown
                    disabled={!hasDoc}
                    ariaLabel={t('ribbonTransSound')}
                    value={transitionSound.kind === 'file' ? 'current' : transitionSound.kind}
                    options={[
                      ...(transitionSound.kind === 'file'
                        ? [
                            {
                              value: 'current' as const,
                              label: transitionSoundLabel(transitionSound.name),
                            },
                          ]
                        : []),
                      { value: 'none' as const, label: t('ribbonTransSoundNone') },
                      { value: 'stop' as const, label: t('ribbonTransSoundStop') },
                      { value: 'other' as const, label: t('ribbonTransSoundOther') },
                      // a loop belongs to a sound: without one there is nothing to offer
                      ...(transitionSound.kind === 'file'
                        ? [
                            {
                              value: 'loop' as const,
                              label: `${transitionSound.loop ? '✓ ' : ''}${t('ribbonTransSoundLoop')}`,
                            },
                          ]
                        : []),
                    ]}
                    onPick={(choice) => {
                      if (choice === 'loop') {
                        onTransitionSound({
                          loop: !(transitionSound.kind === 'file' && transitionSound.loop),
                        })
                      } else if (choice !== 'current') onTransitionSound(choice)
                    }}
                  />
                </label>
                <label>
                  {t('ribbonAnimDuration')}
                  <input
                    key={`tdur-${currentSlide}-${transition}-${transitionInfo.durationMs ?? ''}`}
                    type="number"
                    min={0}
                    step={0.25}
                    disabled={!hasDoc || transitionSeconds == null}
                    defaultValue={transitionSeconds ?? ''}
                    onBlur={(e) => {
                      const ms = Math.round(parseFloat(e.target.value) * 1000)
                      if (Number.isFinite(ms) && ms >= 0 && ms / 1000 !== Number(transitionSeconds))
                        onTransitionOptions({ durationMs: ms })
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                    }}
                  />
                  {t('ribbonSecondsUnit')}
                </label>
              </div>
              <div className="rb-anim-timing rb-trans-timing">
                <RbCheck
                  label={t('ribbonOnMouseClick')}
                  on={transitionInfo.advanceOnClick}
                  disabled={!hasDoc}
                  title={t('ribbonOnMouseClick')}
                  onClick={() =>
                    onTransitionOptions({ advanceOnClick: !transitionInfo.advanceOnClick })
                  }
                />
                <div className="rb-trans-row">
                  <RbCheck
                    label={t('ribbonAdvanceAfter')}
                    on={transitionInfo.advanceMs != null}
                    disabled={!hasDoc}
                    title={t('ribbonAdvanceAfter')}
                    onClick={() =>
                      onTransitionOptions({
                        advanceMs: transitionInfo.advanceMs == null ? 0 : null,
                      })
                    }
                  />
                  <input
                    key={`tadv-${currentSlide}-${transitionInfo.advanceMs ?? ''}`}
                    type="number"
                    min={0}
                    step={0.5}
                    disabled={!hasDoc}
                    defaultValue={
                      transitionInfo.advanceMs == null
                        ? ''
                        : (transitionInfo.advanceMs / 1000).toFixed(2)
                    }
                    onBlur={(e) => {
                      const ms = Math.round(parseFloat(e.target.value) * 1000)
                      if (Number.isFinite(ms) && ms >= 0 && ms !== transitionInfo.advanceMs)
                        onTransitionOptions({ advanceMs: ms })
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                    }}
                  />
                  {t('ribbonSecondsUnit')}
                </div>
              </div>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onTransitionApplyAll}
                data-tip={t('ribbonTransApplyAllTip')}
              >
                <span className="rb-big-icon">
                  <IconApplyAll size={BIG} />
                </span>
                <span>{t('ribbonApplyToAll')}</span>
                {renderKeyTip('transitions', 'T')}
              </button>
            </Group>
          </>
        ) : tab === 'animations' ? (
          <>
            <Group label={t('ribbonPreview')}>
              <div className="rb-drop-wrap">
                <button
                  className="rb-big rb-split"
                  disabled={!hasDoc}
                  onClick={() => {
                    if (animCount > 0) onAnimPreview()
                  }}
                  data-tip={t('ribbonAnimPreviewTip')}
                >
                  <span className="rb-big-icon">
                    <span className="rb-split-main">
                      <IconPlayCurrent size={BIG} />
                    </span>
                    <span
                      className={`rb-caret-hit${insertDrop === 'animPreview' ? ' active' : ''}`}
                      onMouseDown={(e) => {
                        e.stopPropagation()
                        closeSiblingPanels(e, closePanels, 'insert')
                      }}
                      onClick={(e) => {
                        e.stopPropagation()
                        setInsertDrop((v) => (v === 'animPreview' ? null : 'animPreview'))
                      }}
                    >
                      <RbCaret />
                    </span>
                  </span>
                  <span>{t('ribbonPreview')}</span>
                  {renderKeyTip('animations', 'P')}
                </button>
                <PresenceWrap open={insertDrop === 'animPreview'}>
                  <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
                    <div className="rb-menu" role="menu">
                      <button
                        role="menuitem"
                        disabled={animCount === 0}
                        onClick={() => {
                          onAnimPreview()
                          setInsertDrop(null)
                        }}
                      >
                        {t('ribbonPreview')}
                      </button>
                      <button
                        role="menuitemcheckbox"
                        aria-checked={autoPreview}
                        className={autoPreview ? 'active' : ''}
                        onClick={() => {
                          onToggleAutoPreview()
                          setInsertDrop(null)
                        }}
                      >
                        {t('ribbonAutoPreview')}
                      </button>
                    </div>
                  </div>
                </PresenceWrap>
              </div>
            </Group>
            <div className="ribbon-sep" />
            {(
              [
                ['entr', 'animEntr'],
                ['emph', 'animEmph'],
                ['exit', 'animExit'],
                // PowerPoint offers the media effects only for a video or sound
                ...(selectionIsMedia ? ([['media', 'animMedia']] as const) : []),
              ] as const
            ).map(([cls, groupId], i) => (
              <React.Fragment key={cls}>
                {i > 0 && <div className="ribbon-sep" />}
                <Group label={t(ANIM_CLS_TITLE[cls])} groupId={groupId}>
                  {animGalleryStrip(cls, galleryAnimEffect, selectionAnimText).map((a) =>
                    animButton(cls, a),
                  )}
                  {cls !== 'media' && (
                    <div className="rb-drop-wrap">
                      <button
                        className={`rb-gallery-more ${insertDrop === `animMore-${cls}` ? 'active' : ''}`}
                        disabled={!hasDoc || !canPickAnim}
                        aria-label={t(ANIM_CLS_TITLE[cls])}
                        data-anim-more={cls}
                        onMouseDown={(e) => {
                          e.stopPropagation()
                          closeSiblingPanels(e, closePanels, 'insert')
                        }}
                        onClick={() =>
                          setInsertDrop((v) => (v === `animMore-${cls}` ? null : `animMore-${cls}`))
                        }
                      >
                        <RbCaret />
                      </button>
                      <PresenceWrap open={insertDrop === `animMore-${cls}`}>
                        <div
                          className="rb-drop rb-trans-gallery rb-anim-gallery"
                          data-anim-gallery={cls}
                          onMouseDown={(e) => e.stopPropagation()}
                        >
                          {animGalleryFor(cls, selectionAnimText).map((section, si) => (
                            <React.Fragment key={si}>
                              {section.title && (
                                <div className="rb-drop-title">{t(section.title)}</div>
                              )}
                              <div className="rb-trans-grid">
                                {section.entries.map((a) => animButton(cls, a, true))}
                              </div>
                            </React.Fragment>
                          ))}
                        </div>
                      </PresenceWrap>
                    </div>
                  )}
                </Group>
              </React.Fragment>
            ))}
            <div className="ribbon-sep" />
            <Group label={t('ribbonPathAnimation')} groupId="motionPaths">
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${insertDrop === 'animMore-path' ? 'active' : ''}`}
                  disabled={!hasDoc || !canPickAnim}
                  data-anim-more="path"
                  data-tip={t('ribbonPathAnimation')}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'insert')
                  }}
                  onClick={() =>
                    setInsertDrop((v) => (v === 'animMore-path' ? null : 'animMore-path'))
                  }
                >
                  <span className="rb-big-icon rb-anim-glyph rb-anim-path">
                    <IconPathDiagonal size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonPathAnimation')}</span>
                </button>
                <PresenceWrap open={insertDrop === 'animMore-path'}>
                  <div
                    className="rb-drop rb-trans-gallery rb-anim-gallery"
                    data-anim-gallery="path"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    <div className="rb-drop-title">{t('ribbonPathCatCustom')}</div>
                    <div className="rb-trans-grid">
                      {MOTION_PATH_CUSTOM.map((c) => (
                        <button
                          key={c.kind}
                          className={`rb-big${pathDrawing === c.kind ? ' active' : ''}`}
                          disabled={!onDrawMotionPath}
                          data-anim-path-draw={c.kind}
                          onClick={() => {
                            onDrawMotionPath?.(c.kind)
                            setInsertDrop(null)
                          }}
                          data-tip={t(c.label)}
                        >
                          <span className="rb-big-icon rb-anim-glyph rb-anim-path">
                            <MotionPathIcon path={c.icon} size={BIG} />
                          </span>
                          <span>{t(c.label)}</span>
                        </button>
                      ))}
                    </div>
                    {MOTION_PATH_GALLERY.map((section) => (
                      <React.Fragment key={section.title}>
                        <div className="rb-drop-title">{t(section.title)}</div>
                        <div className="rb-trans-grid">{section.entries.map(pathFamilyButton)}</div>
                      </React.Fragment>
                    ))}
                  </div>
                </PresenceWrap>
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupAdvancedAnim')} groupId="animAdvanced">
              {dropBig(
                'addanim',
                <IconSparkle size={BIG} />,
                t('ribbonAddAnimation'),
                t('ribbonAddAnimationTip'),
                <div className="rb-menu rb-anim-menu">
                  {(
                    [
                      'entr',
                      'emph',
                      'exit',
                      ...(selectionIsMedia ? (['media'] as const) : []),
                    ] as const
                  ).map((cls) => (
                    <React.Fragment key={cls}>
                      <div className="rb-drop-title">{t(ANIM_CLS_TITLE[cls])}</div>
                      {animGalleryFor(cls, selectionAnimText)
                        .flatMap((section) => section.entries)
                        .map((a) => (
                          <button
                            key={a.kind}
                            data-anim-add={a.kind}
                            onClick={() => {
                              onAddAnimation(a.kind)
                              setInsertDrop(null)
                            }}
                          >
                            <span className={`rb-anim-glyph rb-anim-${cls}`}>
                              <AnimEffectIcon kind={a.kind} size={15} />
                            </span>{' '}
                            {t(a.label)}
                          </button>
                        ))}
                    </React.Fragment>
                  ))}
                </div>,
                !hasDoc || !canPickAnim,
              )}
              {dropBig(
                'animEffect',
                <IconEffectOptions size={BIG} />,
                t('ribbonEffectOptions'),
                t('ribbonEffectOptions'),
                <div className="rb-menu" data-anim-effect-options>
                  {animPathFamily && (
                    <>
                      <div className="rb-drop-title">{t(animPathFamily.heading)}</div>
                      {animPathFamily.variants.map((mp) => (
                        <button
                          key={mp.id}
                          data-anim-path={mp.id}
                          className={timingAnim?.pathPreset === mp.id ? 'active' : ''}
                          onClick={() => {
                            onAnimMotionPath(mp.path)
                            setInsertDrop(null)
                          }}
                        >
                          {t(mp.label)}
                        </button>
                      ))}
                      <div className="rb-menu-sep" />
                    </>
                  )}
                  {animIsPath && (
                    <>
                      <div className="rb-drop-title">{t('ribbonPathHeadOrigin')}</div>
                      {([true, false] as const).map((locked) => (
                        <button
                          key={String(locked)}
                          data-anim-path-origin={locked ? 'locked' : 'unlocked'}
                          className={!!timingAnim?.pathLocked === locked ? 'active' : ''}
                          onClick={() => {
                            onAnimPathLocked(locked)
                            setInsertDrop(null)
                          }}
                        >
                          {t(locked ? 'ribbonPathLocked' : 'ribbonPathUnlocked')}
                        </button>
                      ))}
                      <div className="rb-menu-sep" />
                      <div className="rb-drop-title">{t('ribbonPathHeadPath')}</div>
                      <button
                        data-anim-path-edit
                        className={animPathEditing ? 'active' : ''}
                        onClick={() => {
                          onAnimEditPath()
                          setInsertDrop(null)
                        }}
                      >
                        {t('appCtxEditPoints')}
                      </button>
                      <button
                        data-anim-path-reverse
                        onClick={() => {
                          onAnimReversePath()
                          setInsertDrop(null)
                        }}
                      >
                        {t('ribbonPathReverse')}
                      </button>
                      {animHasText && <div className="rb-menu-sep" />}
                    </>
                  )}
                  {animOptions.map((group, i) => (
                    <React.Fragment key={group.id}>
                      <div className="rb-drop-title">{t(group.title)}</div>
                      {group.rows.map((row) => (
                        <button
                          key={row.id}
                          data-anim-option={`${group.id}:${row.id}`}
                          className={row.active ? 'active' : ''}
                          onClick={() => {
                            onAnimTiming(row.patch)
                            setInsertDrop(null)
                          }}
                        >
                          {row.label ? t(row.label) : row.text}
                        </button>
                      ))}
                      {(animHasText || i < animOptions.length - 1) && (
                        <div className="rb-menu-sep" />
                      )}
                    </React.Fragment>
                  ))}
                  {animHasText && (
                    <>
                      <div className="rb-drop-title">{t('ribbonEffectSequence')}</div>
                      {(
                        [
                          ['asOne', 'ribbonSeqAsOneObject'],
                          ['allAtOnce', 'ribbonSeqAllAtOnce'],
                          ['byParagraph', 'ribbonAnimByPara'],
                        ] as const
                      ).map(([mode, label]) => (
                        <button
                          key={mode}
                          className={animSequence === mode ? 'active' : ''}
                          onClick={() => {
                            onAnimSequence(mode)
                            setInsertDrop(null)
                          }}
                        >
                          {t(label)}
                        </button>
                      ))}
                    </>
                  )}
                </div>,
                !hasDoc || (animOptions.length === 0 && !animHasText && !animIsPath),
              )}
              <button
                className={`rb-big ${animPaneOpen ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleAnimPane}
                data-tip={t('ribbonAnimPaneTip')}
                data-fit-row
              >
                <span className="rb-big-icon">
                  <IconNavPane size={BIG} />
                </span>
                <span>{t('ribbonAnimPane')}</span>
                {renderKeyTip('animations', 'C')}
              </button>
              {dropBig(
                'animTrigger',
                <IconCursor size={BIG} />,
                t('ribbonAnimTrigger'),
                t('ribbonAnimTrigger'),
                <TriggerMenu
                  current={timingMixed?.triggerId ? null : (timingAnim?.triggerId ?? null)}
                  listObjects={onListObjects}
                  onPick={(id) => {
                    onAnimTrigger(id)
                    setInsertDrop(null)
                  }}
                />,
                !hasDoc || !timingAnim || animClassOf(timingAnim.effect) === 'media',
                true,
              )}
              <button
                className={`rb-big ${animPainterOn ? 'active' : ''}`}
                disabled={!hasDoc || !canPaintAnimation}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('animation-painter')}
                data-tip={t('ribbonAnimPainterTip')}
                data-fit-row
              >
                <span className="rb-big-icon">
                  <IconFormatPainter size={BIG} />
                </span>
                <span>{t('ribbonAnimPainter')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupTiming')} groupId="animTiming">
              <div className="rb-anim-timing">
                <label>
                  {t('ribbonAnimStart')}
                  <Dropdown
                    disabled={!timingAnim}
                    value={timingMixed?.trigger ? '' : (timingAnim?.trigger ?? 'onClick')}
                    tip={t('ribbonAnimTriggerTip')}
                    options={(
                      [
                        ['onClick', t('ribbonAnimOnClick')],
                        ['withPrev', t('ribbonAnimWithPrev')],
                        ['afterPrev', t('ribbonAnimAfterPrev')],
                      ] as const
                    ).map(([k, label]) => ({ value: k, label }))}
                    onPick={(trigger) => trigger && onAnimTiming({ trigger })}
                  />
                </label>
                <label>
                  {t('ribbonAnimDuration')}
                  <input
                    key={`dur-${timingAnim?.sourceId ?? ''}-${timingMixed?.durationMs ? 'mixed' : (timingAnim?.durationMs ?? '')}`}
                    type="number"
                    min={0}
                    step={0.1}
                    disabled={!timingAnim}
                    defaultValue={
                      timingAnim && !timingMixed?.durationMs
                        ? (timingAnim.durationMs / 1000).toFixed(2)
                        : ''
                    }
                    onBlur={(e) => {
                      const v = parseFloat(e.target.value)
                      if (
                        timingAnim &&
                        Number.isFinite(v) &&
                        (timingMixed?.durationMs || Math.round(v * 1000) !== timingAnim.durationMs)
                      )
                        onAnimTiming({ durationMs: Math.max(0, Math.round(v * 1000)) })
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                    }}
                    title={t('ribbonAnimDurationTip')}
                  />
                  {t('ribbonSecondsUnit')}
                </label>
                <label>
                  {t('ribbonAnimDelay')}
                  <input
                    key={`delay-${timingAnim?.sourceId ?? ''}-${timingMixed?.delayMs ? 'mixed' : (timingAnim?.delayMs ?? '')}`}
                    type="number"
                    min={0}
                    step={0.1}
                    disabled={!timingAnim}
                    defaultValue={
                      timingAnim && !timingMixed?.delayMs
                        ? (timingAnim.delayMs / 1000).toFixed(2)
                        : ''
                    }
                    onBlur={(e) => {
                      const v = parseFloat(e.target.value)
                      if (
                        timingAnim &&
                        Number.isFinite(v) &&
                        (timingMixed?.delayMs || Math.round(v * 1000) !== timingAnim.delayMs)
                      )
                        onAnimTiming({ delayMs: Math.max(0, Math.round(v * 1000)) })
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                    }}
                    title={t('ribbonAnimDelayTip')}
                  />
                  {t('ribbonSecondsUnit')}
                </label>
              </div>
            </Group>
          </>
        ) : tab === 'slideShow' ? (
          <>
            <Group label={t('ribbonGroupStartShow')} groupId="showStart">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onSlideShow(true)}
                data-tip={t('ribbonFromBeginningTip')}
              >
                <span className="rb-big-icon">
                  <IconPlayFromStart size={BIG} />
                </span>
                <span>{t('ribbonFromBeginning')}</span>
                {renderKeyTip('slideShow', 'B')}
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onSlideShow(false)}
                data-tip={t('ribbonFromCurrentTip')}
              >
                <span className="rb-big-icon">
                  <IconPlayCurrent size={BIG} />
                </span>
                <span>{t('ribbonFromCurrent')}</span>
                {renderKeyTip('slideShow', 'C')}
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onPresenterView(true)}
                data-tip={t('ribbonPresenterViewTip')}
              >
                <span className="rb-big-icon">
                  <IconPresenterView size={BIG} />
                </span>
                <span>{t('ribbonPresenterView')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onCustomShow}
                data-tip={t('ribbonCustomShowTip')}
                // the one row of its column: centred on the group, not at its top
                data-fit-row="alone"
              >
                <span className="rb-big-icon">
                  <IconCustomShow size={BIG} />
                </span>
                <span>{t('ribbonCustomShow')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupSetUp')} groupId="showSetUp">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onCommand('set-up-show')}
                data-tip={t('ribbonSetUpShowTip')}
              >
                <span className="rb-big-icon">
                  <IconSetupShow size={BIG} />
                </span>
                <span>{t('ribbonSetUpShow')}</span>
              </button>
              <button
                className={`rb-big ${currentHidden ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleHidden}
                data-tip={currentHidden ? t('ribbonUnhideSlideTip') : t('ribbonHideSlideTip')}
                data-fit-row
              >
                <span className="rb-big-icon">
                  <IconHideSlide size={BIG} />
                </span>
                <span>{t('ribbonHideSlide')}</span>
                {renderKeyTip('slideShow', 'H')}
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onRehearse}
                data-tip={t('ribbonRehearseTip')}
                data-fit-row
              >
                <span className="rb-big-icon">
                  <IconRehearse size={BIG} />
                </span>
                <span>{t('ribbonRehearse')}</span>
                {renderKeyTip('slideShow', 'T')}
              </button>
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big${recordOpen ? ' active' : ''}`}
                  disabled={!hasDoc}
                  onMouseDown={(e) => closeSiblingPanels(e, closePanels, 'record')}
                  onClick={() => setRecordOpen((v) => !v)}
                  data-tip={t('ribbonRecordTip')}
                  data-fit-row
                >
                  <span className="rb-big-icon">
                    <IconRecord size={BIG} />
                  </span>
                  <span>{t('ribbonRecord')}</span>
                </button>
                <PresenceWrap open={recordOpen}>
                  <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                    <button
                      onClick={() => {
                        setRecordOpen(false)
                        onRecord(true)
                      }}
                    >
                      <span className="rb-menu-glyph">
                        <IconPlayFromStart size={20} />
                      </span>
                      {t('ribbonRecordFromBeginning')}
                    </button>
                    <button
                      onClick={() => {
                        setRecordOpen(false)
                        onRecord(false)
                      }}
                    >
                      <span className="rb-menu-glyph">
                        <IconPlayCurrent size={20} />
                      </span>
                      {t('ribbonRecordFromCurrent')}
                    </button>
                    <div className="rb-menu-sep" />
                    <button
                      onClick={() => {
                        setRecordOpen(false)
                        onClearNarration(false)
                      }}
                    >
                      {t('ribbonClearNarrationCurrent')}
                    </button>
                    <button
                      onClick={() => {
                        setRecordOpen(false)
                        onClearNarration(true)
                      }}
                    >
                      {t('ribbonClearNarrationAll')}
                    </button>
                  </div>
                </PresenceWrap>
              </div>
            </Group>
          </>
        ) : tab === 'record' ? (
          <Group label={t('ribbonRecord')}>
            <button
              className="rb-big"
              disabled={!hasDoc}
              onClick={() => onRecord(true)}
              data-tip={t('ribbonRecordTip')}
            >
              <span className="rb-big-icon">
                <IconPlayFromStart size={BIG} />
              </span>
              <span>{t('ribbonRecFromBeginning')}</span>
            </button>
            <button
              className="rb-big"
              disabled={!hasDoc}
              onClick={() => onRecord(false)}
              data-tip={t('ribbonRecordTip')}
            >
              <span className="rb-big-icon">
                <IconPlayCurrent size={BIG} />
              </span>
              <span>{t('ribbonRecFromCurrent')}</span>
              {renderKeyTip('record', 'R')}
            </button>
            {dropBig(
              'clearRecording',
              <IconEraser size={BIG} />,
              t('ribbonClearRecording'),
              t('ribbonClearRecording'),
              <div className="rb-menu">
                <button
                  onClick={() => {
                    setInsertDrop(null)
                    onClearNarration(false)
                  }}
                >
                  {t('ribbonClearNarrationCurrent')}
                </button>
                <button
                  onClick={() => {
                    setInsertDrop(null)
                    onClearNarration(true)
                  }}
                >
                  {t('ribbonClearNarrationAll')}
                </button>
              </div>,
            )}
          </Group>
        ) : tab === 'review' ? (
          <>
            <Group label={t('ribbonGroupProofing')} groupId="reviewProofing">
              <button
                className="rb-big"
                disabled={!hasDoc}
                data-tip={`${t('ribbonSpellCheck')} (F7)`}
                onClick={() => onCommand('spelling')}
              >
                <span className="rb-big-icon">
                  <IconSpellcheck size={BIG} />
                </span>
                <span>{t('ribbonSpellCheck')}</span>
                {renderKeyTip('review', 'S')}
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                data-keep-edit=""
                data-tip={t('appThesaurusTitle')}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('thesaurus')}
              >
                <span className="rb-big-icon">
                  <IconBook size={BIG} />
                </span>
                <span>{t('appThesaurusTitle')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('appLangTitle')} groupId="reviewLanguage">
              <button
                className="rb-big"
                disabled={!hasDoc}
                data-keep-edit=""
                data-tip={t('appLangTitle')}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('proofing-language')}
              >
                <span className="rb-big-icon">
                  <IconTranslate size={BIG} />
                </span>
                <span>{t('appLangTitle')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupComments')} groupId="reviewComments">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onNewComment}
                data-tip={t('ribbonNewCommentTip')}
              >
                <span className="rb-big-icon">
                  <IconComment size={BIG} />
                </span>
                <span>{t('ribbonNewComment')}</span>
                {renderKeyTip('review', 'C')}
              </button>
              <button
                className={`rb-big ${commentsOpen ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleComments}
                data-tip={t('ribbonCommentsPaneTip')}
              >
                <span className="rb-big-icon">
                  <IconNavPane size={BIG} />
                </span>
                <span>
                  {t('ribbonCommentsPane')}
                  {commentCount > 0 ? t('ribbonCountSuffix', { n: commentCount }) : ''}
                </span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupProtect')} groupId="reviewProtect">
              <button
                className={`rb-big ${readOnlyRecommended ? 'active' : ''}`}
                role="checkbox"
                aria-checked={!!readOnlyRecommended}
                disabled={!hasDoc}
                data-tip={t('ribbonAlwaysReadOnly')}
                onClick={() => onCommand('always-read-only')}
              >
                <span className="rb-big-icon">
                  <IconLock size={BIG} />
                </span>
                <span>{t('ribbonAlwaysReadOnly')}</span>
              </button>
              {onOpenPasswordDialog && (
                <button
                  className={`rb-big ${deckEncrypted ? 'active' : ''}`}
                  disabled={!hasDoc || locked}
                  data-tip={passwordLabel}
                  onClick={onOpenPasswordDialog}
                >
                  <span className="rb-big-icon">
                    <IconLock size={BIG} />
                  </span>
                  <span>{passwordLabel}</span>
                </button>
              )}
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupInk')}>
              {dropBig(
                'hideInk',
                <IconPen size={BIG} />,
                t('ribbonHideInk'),
                t('ribbonHideInkTip'),
                <div className="rb-menu" role="menu">
                  <button
                    role="menuitemcheckbox"
                    aria-checked={inkHidden}
                    className={inkHidden ? 'active' : ''}
                    onClick={() => {
                      setInsertDrop(null)
                      onCommand('hide-ink')
                    }}
                  >
                    {t('ribbonHideInk')}
                  </button>
                  <button
                    role="menuitem"
                    disabled={inkCount === 0}
                    onClick={() => {
                      setInsertDrop(null)
                      onCommand('delete-ink', 'slide')
                    }}
                  >
                    {t('ribbonDeleteInkSlide')}
                  </button>
                  <button
                    role="menuitem"
                    disabled={inkTotal === 0}
                    onClick={() => {
                      setInsertDrop(null)
                      onCommand('delete-ink', 'presentation')
                    }}
                  >
                    {t('ribbonDeleteInkPresentation')}
                  </button>
                </div>,
              )}
            </Group>
          </>
        ) : tab === 'view' ? (
          <>
            <Group label={t('ribbonGroupPresentationViews')}>
              {(
                [
                  [
                    'normal',
                    <IconPrintLayout key="n" size={BIG} />,
                    t('ribbonViewNormal'),
                    t('ribbonViewNormalTip'),
                    'N',
                  ],
                  [
                    'outline',
                    <IconOutlineView key="o" size={BIG} />,
                    t('ribbonViewOutline'),
                    t('ribbonViewOutlineTip'),
                    'O',
                  ],
                  [
                    'sorter',
                    <IconArrangeAll key="s" size={BIG} />,
                    t('ribbonViewSorter'),
                    t('ribbonViewSorterTip'),
                    'D',
                  ],
                  [
                    'notes',
                    <IconNotesPage key="p" size={BIG} />,
                    t('ribbonViewNotesPage'),
                    t('ribbonViewNotesPageTip'),
                    'P',
                  ],
                  [
                    'reading',
                    <IconReadMode key="r" size={BIG} />,
                    t('ribbonViewReading'),
                    t('ribbonViewReadingTip'),
                    'V',
                  ],
                ] as const
              ).map(([mode, icon, label, title, tip]) => (
                <button
                  key={mode}
                  className={`rb-big ${viewMode === mode ? 'active' : ''}`}
                  disabled={!hasDoc}
                  onClick={() => onViewMode(mode)}
                  data-tip={title}
                >
                  <span className="rb-big-icon">{icon}</span>
                  <span>{label}</span>
                  {renderKeyTip('view', tip)}
                </button>
              ))}
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('appMasterThumbMaster')} groupId="viewMaster">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onSlideMaster}
                data-tip={t('ribbonViewMasterTip')}
              >
                <span className="rb-big-icon">
                  <IconSlideMaster size={BIG} />
                </span>
                <span>{t('ribbonViewMaster')}</span>
                {renderKeyTip('view', 'M')}
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onPageMaster('handout')}
                data-tip={t('ribbonViewHandoutMaster')}
              >
                <span className="rb-big-icon">
                  <IconHandoutMaster size={BIG} />
                </span>
                <span>{t('ribbonViewHandoutMaster')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onPageMaster('notes')}
                data-tip={t('ribbonViewNotesMaster')}
              >
                <span className="rb-big-icon">
                  <IconNotesMaster size={BIG} />
                </span>
                <span>{t('ribbonViewNotesMaster')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupShow')} groupId="viewShow">
              <div className="rb-check-grid">
                <RbCheck
                  label={t('ribbonRuler')}
                  on={showRuler}
                  disabled={!hasDoc}
                  title={t('ribbonRulerTip')}
                  onClick={onToggleRuler}
                  keyTipBadge={renderKeyTip('view', 'R')}
                />
                <RbCheck
                  label={t('ribbonGridlines')}
                  on={showGrid}
                  disabled={!hasDoc}
                  title={t('ribbonGridlinesTip')}
                  onClick={onToggleGrid}
                  keyTipBadge={renderKeyTip('view', 'G')}
                />
                <RbCheck
                  label={t('ribbonGuides')}
                  on={showGuides}
                  disabled={!hasDoc}
                  title={t('ribbonGuidesTip')}
                  onClick={onToggleGuides}
                />
                <RbCheck
                  label={t('ribbonNotes')}
                  on={showNotes}
                  disabled={!hasDoc}
                  title={t('ribbonNotesTip')}
                  onClick={onToggleNotes}
                />
                <RbCheck
                  label={t('ribbonThumbnailPane')}
                  on={showThumbs}
                  title={t('ribbonThumbnailPaneTip')}
                  onClick={onToggleThumbs}
                />
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupZoom')} groupId="viewZoom">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onCommand('zoom-dialog')}
              >
                <span className="rb-big-icon">
                  <IconZoomIn size={BIG} />
                </span>
                <span>{t('ribbonGroupZoom')}</span>
                {renderKeyTip('view', 'Q')}
              </button>
              {/* where no menu bar shows, these are the only visible zoom steps */}
              {!IS_MAC && (
                <div className="rb-col">
                  <button
                    className="rb-small"
                    disabled={!hasDoc}
                    onClick={() => onZoom(nextPreset)}
                  >
                    <IconZoomIn size={18} />
                    <span>{t('ribbonZoomIn')}</span>
                  </button>
                  <button
                    className="rb-small"
                    disabled={!hasDoc}
                    onClick={() => onZoom(prevPreset)}
                  >
                    <IconZoomOut size={18} />
                    <span>{t('ribbonZoomOut')}</span>
                  </button>
                  <button className="rb-small" disabled={!hasDoc} onClick={() => onZoom(1)}>
                    <IconZoom100 size={18} />
                    <span>100%</span>
                  </button>
                </div>
              )}
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onZoomFit}
                data-tip={t('ribbonFitWindowTip')}
              >
                <span className="rb-big-icon">
                  <IconFitWindow size={BIG} />
                </span>
                <span>{t('ribbonFitWindow')}</span>
              </button>
            </Group>
          </>
        ) : tab === 'tableDesign' ? (
          <>
            <Group label={t('ribbonGroupTableStyles')} groupId="tblStyles">
              {TABLE_STYLE_PRESETS_UI.map((p) => (
                <button
                  key={p.key}
                  className="rb-table-style-card"
                  data-tip={t(p.label)}
                  disabled={!onEditTableStyle}
                  onClick={() => onEditTableStyle?.({ styleName: p.key })}
                >
                  <span className="rb-table-style-preview">
                    <TableMiniPreview {...p.preview} />
                  </span>
                  <span className="rb-table-style-label">{t(p.label)}</span>
                </button>
              ))}
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupTableOptions')}>
              <TableToggleBtn
                label={t('ribbonHeaderRow')}
                on={tableStyleFlags?.firstRow ?? false}
                disabled={!onEditTableStyle}
                onClick={() => onEditTableStyle?.({ firstRow: true })}
                offClick={() => onEditTableStyle?.({ firstRow: false })}
              />
              <TableToggleBtn
                label={t('ribbonBandedRows')}
                on={tableStyleFlags?.bandRow ?? false}
                disabled={!onEditTableStyle}
                onClick={() => onEditTableStyle?.({ bandRow: true })}
                offClick={() => onEditTableStyle?.({ bandRow: false })}
              />
              <TableToggleBtn
                label={t('ribbonTableRtl')}
                on={tableStyleFlags?.rtl ?? false}
                disabled={!onEditTableStyle}
                onClick={() => onEditTableStyle?.({ rtl: true })}
                offClick={() => onEditTableStyle?.({ rtl: false })}
              />
            </Group>
            <div className="ribbon-sep" />
            <Group label={tableActiveCell ? t('ribbonGroupShadingCell') : t('ribbonGroupShading')}>
              <div className="rb-table-shading">
                {TABLE_SHADING_COLORS.map((c) => (
                  <button
                    key={c}
                    className="rb-color-swatch"
                    style={{ background: c }}
                    data-tip={c}
                    aria-label={c}
                    disabled={!onEditTableStyle}
                    // preventDefault keeps a cell text-edit session alive so shading targets that cell
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() =>
                      onEditTableStyle?.({
                        shadingColor: c,
                        ...(tableInfo?.cells ? { cells: tableInfo.cells } : {}),
                      })
                    }
                  />
                ))}
                <button
                  className="rb-color-swatch rb-color-none"
                  data-tip={t('ribbonNoShading')}
                  aria-label={t('ribbonNoShading')}
                  disabled={!onEditTableStyle}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() =>
                    onEditTableStyle?.({
                      shadingColor: 'none',
                      ...(tableInfo?.cells ? { cells: tableInfo.cells } : {}),
                    })
                  }
                >
                  <IconNoneX size={12} />
                </button>
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupBorders')} groupId="tblBorders">
              <div className="rb-table-border-row">
                <button
                  className="rb-icon"
                  data-tip={t('ribbonAllBordersTip')}
                  aria-label={t('ribbonAllBordersTip')}
                  disabled={!onEditTableStyle}
                  onClick={() =>
                    onEditTableStyle?.({
                      borderPreset: 'all',
                      borderColor: '#000000',
                      borderWidthPt: 1,
                    })
                  }
                >
                  <IconBordersAll size={18} />
                </button>
                <button
                  className="rb-icon"
                  data-tip={t('ribbonClearBordersTip')}
                  aria-label={t('ribbonClearBordersTip')}
                  disabled={!onEditTableStyle}
                  onClick={() => onEditTableStyle?.({ borderPreset: 'none' })}
                >
                  <IconBordersNone size={18} />
                </button>
              </div>
              <div className="rb-table-border-row">
                <span className="rb-label">{t('ribbonBorderColorLabel')}</span>
                <input
                  type="color"
                  defaultValue="#000000"
                  className="rb-color-input"
                  data-tip={t('ribbonBorderColorTip')}
                  onPointerDown={(e) => armColorInput(e.currentTarget)}
                  onChange={(e) => onEditTableStyle?.({ borderColor: e.target.value })}
                />
                <span className="rb-label">{t('ribbonBorderWeightLabel')}</span>
                <BorderWeightDropdown
                  tip={t('ribbonBorderWeightTip')}
                  onPick={(pt) => onEditTableStyle?.({ borderWidthPt: pt })}
                />
              </div>
            </Group>
          </>
        ) : tab === 'tableLayout' ? (
          <>
            {/* the cell being edited or the picked cells are the target; mousedown keeps an editor open until the click */}
            <Group label={t('ribbonTblSelect')}>
              {dropBig(
                'tableSelect',
                <IconCursor size={BIG} />,
                t('ribbonTblSelect'),
                t('ribbonTblSelect'),
                <div className="rb-menu">
                  {(
                    [
                      ['table', 'ribbonTblSelectTable'],
                      ['cols', 'ribbonTblSelectColumn'],
                      ['rows', 'ribbonTblSelectRow'],
                    ] as const
                  ).map(([what, key]) => (
                    <button
                      key={what}
                      disabled={what !== 'table' && !tableActiveCell}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-select', what)
                      }}
                    >
                      {t(key)}
                    </button>
                  ))}
                </div>,
                !tableInfo,
              )}
              <div className="rb-check-grid">
                <RbCheck
                  label={t('ribbonTblViewGridlines')}
                  on={tableGridlines}
                  disabled={!hasDoc}
                  onClick={() => onCommand('table-view-gridlines')}
                />
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupRowsCols')} groupId="tblRows">
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${insertDrop === 'tableDelete' ? 'active' : ''}`}
                  disabled={!hasDoc}
                  data-tip={t('appCtxDelete')}
                  onMouseDown={(e) => {
                    e.preventDefault()
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'insert')
                  }}
                  onClick={() => setInsertDrop((v) => (v === 'tableDelete' ? null : 'tableDelete'))}
                >
                  <span className="rb-big-icon">
                    <IconTrash size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('appCtxDelete')}</span>
                </button>
                <PresenceWrap open={insertDrop === 'tableDelete'}>
                  <div
                    className="rb-drop rb-menu"
                    onMouseDown={(e) => {
                      e.preventDefault()
                      e.stopPropagation()
                    }}
                  >
                    <button
                      disabled={!tableActiveCell}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-delete-col')
                      }}
                    >
                      {t('ribbonTblDeleteCols')}
                    </button>
                    <button
                      disabled={!tableActiveCell}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-delete-row')
                      }}
                    >
                      {t('ribbonTblDeleteRows')}
                    </button>
                    <button
                      disabled={false}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-delete')
                      }}
                    >
                      {t('ribbonTblDeleteTable')}
                    </button>
                  </div>
                </PresenceWrap>
              </div>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-insert-row-above')}
                data-tip={t('appCtxInsertRowAbove')}
              >
                <span className="rb-big-icon">
                  <IconRowAbove size={BIG} />
                </span>
                <span>{t('appCtxInsertRowAbove')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-insert-row-below')}
                data-tip={t('appCtxInsertRowBelow')}
              >
                <span className="rb-big-icon">
                  <IconRowBelow size={BIG} />
                </span>
                <span>{t('appCtxInsertRowBelow')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-insert-col-left')}
                data-tip={t('ribbonTblInsertColLeft')}
              >
                <span className="rb-big-icon">
                  <IconColLeft size={BIG} />
                </span>
                <span>{t('ribbonTblInsertColLeft')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-insert-col-right')}
                data-tip={t('ribbonTblInsertColRight')}
              >
                <span className="rb-big-icon">
                  <IconColRight size={BIG} />
                </span>
                <span>{t('ribbonTblInsertColRight')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupMerge')} groupId="tblMerge">
              <button
                className="rb-big"
                disabled={!tableInfo?.canMerge}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-merge-cells')}
                data-tip={t('ribbonTblMergeCells')}
              >
                <span className="rb-big-icon">
                  <IconMergeRight size={BIG} />
                </span>
                <span>{t('ribbonTblMergeCells')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-split-cell')}
                data-tip={t('ribbonTblSplitCells')}
              >
                <span className="rb-big-icon">
                  <IconSplit size={BIG} />
                </span>
                <span>{t('ribbonTblSplitCells')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupTblCellSize')} groupId="tblCellSize">
              <div className="rb-col">
                <TableSizeField
                  label={t('ribbonTblRowSize')}
                  icon={<IconRowHeight size={STACK_ICON} />}
                  px={tableInfo?.rowHeightPx ?? null}
                  viewScale={viewScale}
                  onCommit={(px) => onTableSize?.('rows', px)}
                />
                <TableSizeField
                  label={t('ribbonTblColSize')}
                  icon={<IconColWidth size={STACK_ICON} />}
                  px={tableInfo?.colWidthPx ?? null}
                  viewScale={viewScale}
                  onCommit={(px) => onTableSize?.('cols', px)}
                />
              </div>
              <div className="rb-col">
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-distribute-rows')}
                  data-tip={t('ribbonTblDistributeRows')}
                  aria-label={t('ribbonTblDistributeRows')}
                >
                  <IconObjDistributeV size={STACK_ICON} />
                  <span>{t('ribbonTblDistributeRows')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-distribute-cols')}
                  data-tip={t('ribbonTblDistributeCols')}
                  aria-label={t('ribbonTblDistributeCols')}
                >
                  <IconObjDistributeH size={STACK_ICON} />
                  <span>{t('ribbonTblDistributeCols')}</span>
                </button>
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupAlignment')} groupId="tblAlign">
              <div className="rb-col rb-stack3">
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('align-left')}
                  data-tip={t('ribbonAlignLeft')}
                  aria-label={t('ribbonAlignLeft')}
                >
                  <IconAlignLeft size={STACK_ICON} />
                  <span>{t('ribbonAlignLeft')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('align-center')}
                  data-tip={t('ribbonAlignCenter')}
                  aria-label={t('ribbonAlignCenter')}
                >
                  <IconAlignCenter size={STACK_ICON} />
                  <span>{t('ribbonAlignCenter')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('align-right')}
                  data-tip={t('ribbonAlignRight')}
                  aria-label={t('ribbonAlignRight')}
                >
                  <IconAlignRight size={STACK_ICON} />
                  <span>{t('ribbonAlignRight')}</span>
                </button>
              </div>
              <div className="rb-col rb-stack3">
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-cell-top')}
                  data-tip={t('ribbonAlignTop')}
                  aria-label={t('ribbonAlignTop')}
                >
                  <IconObjAlignTop size={STACK_ICON} />
                  <span>{t('ribbonAlignTop')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-cell-middle')}
                  data-tip={t('ribbonTblCenterVertically')}
                  aria-label={t('ribbonTblCenterVertically')}
                >
                  <IconObjAlignMiddle size={STACK_ICON} />
                  <span>{t('ribbonTblCenterVertically')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-cell-bottom')}
                  data-tip={t('ribbonAlignBottom')}
                  aria-label={t('ribbonAlignBottom')}
                >
                  <IconObjAlignBottom size={STACK_ICON} />
                  <span>{t('ribbonAlignBottom')}</span>
                </button>
              </div>
              {keyDrop(
                'textDirection',
                false,
                <IconTextDirection size={BIG} />,
                t('ribbonTextDirection'),
                !tableInfo,
                <TextDirectionMenu
                  vert={textBody?.vert ?? null}
                  onPick={(payload) => {
                    setInsertDrop(null)
                    onCommand('text-direction', payload)
                  }}
                />,
              )}
              {keyDrop(
                'cellMargins',
                false,
                <IconMargins size={BIG} />,
                t('ribbonCellMargins'),
                !tableInfo,
                <div className="rb-menu" role="menu">
                  {CELL_MARGIN_PRESETS.map((p) => (
                    <button
                      key={p.key}
                      role="menuitemradio"
                      aria-checked={tableInfo?.cellMargins === p.key}
                      className={tableInfo?.cellMargins === p.key ? 'active' : ''}
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-cell-margins', p.key)
                      }}
                    >
                      {t(CELL_MARGIN_LABELS[p.key])}
                    </button>
                  ))}
                  <div className="rb-menu-sep" />
                  <button
                    role="menuitem"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      setInsertDrop(null)
                      onCommand('table-cell-margins', 'custom')
                    }}
                  >
                    {t('ribbonCustomMargins')}
                  </button>
                </div>,
              )}
            </Group>
          </>
        ) : tab === 'smartArtDesign' ? (
          smartArt && (
            <RibbonSmartArtTab
              node={smartArt}
              pick={smartArtPick ?? null}
              paneOpen={!!smartArtPaneOpen}
              accents={accentColors(themeScheme)}
              theme={themeScheme?.colors ?? {}}
              onCommand={onCommand}
              insertDrop={insertDrop}
              setInsertDrop={setInsertDrop}
              closePanels={closePanels}
            />
          )
        ) : tab === 'chartDesign' ? (
          <>
            {/* Chart Design group order: chart layout | chart styles | data | type */}
            <Group label={t('ribbonGroupChartLayouts')}>
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${chartDrop === 'elements' ? 'active' : ''}`}
                  disabled={!onEditChart}
                  data-tip={t('ribbonAddChartElementTip')}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'chart')
                  }}
                  onClick={() => setChartDrop((v) => (v === 'elements' ? null : 'elements'))}
                >
                  <span className="rb-big-icon">
                    <IconPlus size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonAddChartElement')}</span>
                </button>
                <PresenceWrap open={chartDrop === 'elements'}>
                  <div
                    className="rb-drop rb-chart-elem-drop"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    <div className="rb-drop-title">{t('ribbonChartTitle')}</div>
                    <div className="rb-row">
                      <input
                        ref={chartTitleRef}
                        className="rb-input-sm"
                        defaultValue={contextChartStyle?.title ?? ''}
                        placeholder={t('ribbonEmptyHidden')}
                      />
                      <button
                        className="rb-icon"
                        onClick={() =>
                          onEditChart?.({ title: chartTitleRef.current?.value.trim() ?? '' })
                        }
                      >
                        {t('ribbonApply')}
                      </button>
                    </div>
                    <div className="rb-drop-title">{t('ribbonAxisTitles')}</div>
                    <label className="rb-row">
                      <span className="rb-label">{t('ribbonCatAxis')}</span>
                      <input
                        ref={catAxisRef}
                        className="rb-input-sm"
                        defaultValue={contextChartStyle?.catAxisTitle ?? ''}
                        placeholder={t('ribbonEmptyHidden')}
                      />
                    </label>
                    <label className="rb-row">
                      <span className="rb-label">{t('ribbonValAxis')}</span>
                      <input
                        ref={valAxisRef}
                        className="rb-input-sm"
                        defaultValue={contextChartStyle?.valAxisTitle ?? ''}
                        placeholder={t('ribbonEmptyHidden')}
                      />
                    </label>
                    <div className="rb-row">
                      <button
                        className="rb-icon"
                        disabled={chartEx}
                        onClick={() =>
                          onEditChart?.({
                            catAxisTitle: catAxisRef.current?.value.trim() ?? '',
                            valAxisTitle: valAxisRef.current?.value.trim() ?? '',
                          })
                        }
                      >
                        {t('ribbonApply')}
                      </button>
                    </div>
                    <div className="rb-drop-title">{t('ribbonLegend')}</div>
                    <SpringTrack
                      className="rb-row rb-align-track rb-legend-track"
                      activeKey={contextChartStyle?.legendPos ?? 'b'}
                      preset="segmented"
                      hoverPreset="tabHover"
                      itemSelector=".rb-icon"
                      skipSelector=".active"
                      indicatorClassName="spring-active-pill spring-active-align"
                      hoverClassName="spring-hover-pill spring-hover-align"
                    >
                      {(
                        [
                          ['none', t('ribbonNone')],
                          ['b', t('ribbonLegendBottom')],
                          ['t', t('ribbonLegendTop')],
                          ['r', t('ribbonLegendRight')],
                          ['l', t('ribbonLegendLeft')],
                        ] as const
                      ).map(([pos, label]) => (
                        <button
                          key={pos}
                          data-spring-key={pos}
                          className={`rb-icon ${(contextChartStyle?.legendPos ?? 'b') === pos ? 'active' : ''}`}
                          disabled={chartEx}
                          onClick={() => onEditChart?.({ legendPos: pos })}
                        >
                          {label}
                        </button>
                      ))}
                    </SpringTrack>
                    <div className="rb-drop-title">{t('ribbonElementToggles')}</div>
                    <div className="rb-row">
                      <button
                        className={`rb-icon ${contextChartStyle?.dataLabels ? 'active' : ''}`}
                        disabled={chartEx || surfaceChart}
                        onClick={() =>
                          onEditChart?.({ dataLabels: !contextChartStyle?.dataLabels })
                        }
                      >
                        {t('ribbonDataLabels')}
                      </button>
                      <button
                        className={`rb-icon ${contextChartStyle?.gridlines ? 'active' : ''}`}
                        disabled={chartEx}
                        onClick={() => onEditChart?.({ gridlines: !contextChartStyle?.gridlines })}
                      >
                        {t('ribbonGridlines')}
                      </button>
                    </div>
                  </div>
                </PresenceWrap>
              </div>
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${chartDrop === 'layouts' ? 'active' : ''}`}
                  disabled={!onEditChart || chartEx || surfaceChart}
                  data-tip={t('ribbonQuickLayout')}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'chart')
                  }}
                  onClick={() => setChartDrop((v) => (v === 'layouts' ? null : 'layouts'))}
                >
                  <span className="rb-big-icon">
                    <IconChangeChartType size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonQuickLayout')}</span>
                </button>
                <PresenceWrap open={chartDrop === 'layouts'}>
                  <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                    {quickLayoutsFor(contextChartStyle ?? null).map((layout) => (
                      <button
                        key={layout.n}
                        onClick={() => {
                          setChartDrop(null)
                          onEditChart?.(
                            quickLayoutOp(layout, contextChartStyle ?? null, {
                              title: t('ribbonChartTitle'),
                              axisTitle: t('ribbonAxisTitlePlaceholder'),
                            }),
                          )
                        }}
                      >
                        <span className="rb-menu-glyph">
                          {quickLayoutActive(layout, contextChartStyle ?? null) ? '✓' : ''}
                        </span>
                        {t('ribbonQuickLayoutN', { n: layout.n })}
                      </button>
                    ))}
                  </div>
                </PresenceWrap>
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupChartStyles')} groupId="chartStyles">
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${chartDrop === 'colors' ? 'active' : ''}`}
                  disabled={!onEditChart || noSeriesColors}
                  data-tip={t('ribbonChangeColorsTip')}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'chart')
                  }}
                  onClick={() => setChartDrop((v) => (v === 'colors' ? null : 'colors'))}
                >
                  <span className="rb-big-icon">
                    <IconPalette size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonChangeColors')}</span>
                </button>
                <PresenceWrap open={chartDrop === 'colors'}>
                  <div
                    className="rb-drop rb-chart-colors-drop"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    {(
                      chartColorSchemes ??
                      CHART_COLOR_SCHEME_UI.map((s) => ({ ...s, label: t(s.label) }))
                    ).map((s) => (
                      <button
                        key={s.key}
                        className="rb-chart-scheme-card"
                        data-tip={s.label}
                        onClick={() => {
                          setChartDrop(null)
                          onEditChart?.({ colorScheme: s.key })
                        }}
                      >
                        <span className="rb-chart-scheme-swatches">
                          {s.colors.slice(0, 4).map((c) => (
                            <span
                              key={c}
                              className="rb-chart-scheme-dot"
                              style={{ background: c }}
                            />
                          ))}
                        </span>
                        <span className="rb-chart-scheme-label">{s.label}</span>
                      </button>
                    ))}
                  </div>
                </PresenceWrap>
              </div>
              <div className="rb-chart-style-row">
                {CHART_STYLE_PRESETS.map((p) => (
                  <button
                    key={p.key}
                    className={`rb-chart-style-card ${chartPresetActive(contextChartStyle, p) ? 'active' : ''}`}
                    data-tip={t(p.label)}
                    disabled={!onEditChart || chartEx || surfaceChart}
                    onClick={() => onEditChart?.({ ...p.style })}
                  >
                    <ChartStyleThumb kind={contextChartStyle?.kind} style={p.style} />
                    <span className="rb-chart-scheme-label">{t(p.label)}</span>
                  </button>
                ))}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupData')}>
              <button
                className="rb-big"
                data-tip={t('ribbonSwitchRowColTip')}
                disabled={!onEditChart || chartEx || columnsByPosition}
                onClick={() => onEditChart?.({ switchRowCol: true })}
              >
                <span className="rb-big-icon">
                  <IconSwitchRowCol size={BIG} />
                </span>
                <span>{t('ribbonSwitchRowCol')}</span>
              </button>
              <button
                className="rb-big"
                data-tip={t('ribbonEditDataTip')}
                disabled={!onOpenChartDataDialog}
                onClick={onOpenChartDataDialog}
              >
                <span className="rb-big-icon">
                  <IconEditChartData size={BIG} />
                </span>
                <span>{t('ribbonEditData')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupType')}>
              <button
                className="rb-big"
                disabled={!onEditChart}
                data-tip={t('ribbonChangeChartType')}
                onClick={() => setChartTypeDlgOpen(true)}
              >
                <span className="rb-big-icon">
                  <IconChangeChartType size={BIG} />
                </span>
                <span>{t('ribbonChangeChartType')}</span>
              </button>
            </Group>
            {chartTypeDlgOpen && (
              <ChartTypeDialog
                info={contextChartStyle}
                onClose={() => setChartTypeDlgOpen(false)}
                onConfirm={(kind) => {
                  setChartTypeDlgOpen(false)
                  onEditChart?.({ kind })
                }}
              />
            )}
          </>
        ) : tab === 'pictureFormat' ? (
          <>
            <Group label={t('ribbonGroupAdjust')} groupId="picAdjust">
              <button
                className="rb-big"
                data-tip={
                  contextPictureCanCutout ? t('ribbonRemoveBgTip') : t('ribbonRemoveBgDisabledTip')
                }
                disabled={!onPictureCutout || !contextPictureCanCutout}
                onClick={onPictureCutout}
              >
                <span className="rb-big-icon">
                  {/* BIG, not BIG+2: the shared 28px glyph size keeps this button's
                      icon-row height (and label line) identical to its neighbors */}
                  <IconRemoveBg size={BIG} />
                </span>
                <span>{t('ribbonRemoveBg')}</span>
              </button>
              {picDrop(
                'picCorrections',
                false,
                <IconBrightness size={BIG} />,
                t('ribbonPicCorrections'),
                <CorrectionsMenu
                  url={contextPicture?.url}
                  current={contextPicture?.lum}
                  onPick={(lum) => pickPicture({ lum })}
                />,
              )}
              {picDrop(
                'picColor',
                false,
                <IconPalette size={BIG} />,
                t('ribbonPicColor'),
                pictureEffectHost && (
                  <ColorMenu
                    url={contextPicture?.url}
                    host={{
                      ...pictureEffectHost,
                      onPick: (change) => {
                        setInsertDrop(null)
                        pictureEffectHost.onPick(change)
                      },
                    }}
                    onRecolor={(recolor) => pickPicture({ recolor })}
                    onMoreVariations={(color) =>
                      onPictureFormat?.({ recolor: { kind: 'custom', color } })
                    }
                    single={!!contextPicture?.single}
                    onSetTransparent={() => {
                      setInsertDrop(null)
                      onPictureTransparentColor?.()
                    }}
                    onOptions={() => {
                      setInsertDrop(null)
                      onPictureOptions?.()
                    }}
                  />
                ),
              )}
              {picDrop(
                'picArtistic',
                false,
                <IconPictureEffects size={BIG} />,
                t('ribbonPicArtistic'),
                pictureEffectHost && (
                  <ArtisticEffectsMenu
                    host={{
                      ...pictureEffectHost,
                      onPick: (change) => {
                        setInsertDrop(null)
                        pictureEffectHost.onPick(change)
                      },
                    }}
                    onOptions={() => {
                      setInsertDrop(null)
                      onPictureOptions?.()
                    }}
                  />
                ),
              )}
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${transparencyOpen ? 'active' : ''}`}
                  disabled={!onPictureOpacity || !pictureOnly}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'transparency')
                  }}
                  onClick={() => setTransparencyOpen((v) => !v)}
                  data-tip={t('ribbonTransparency')}
                  aria-label={t('ribbonTransparency')}
                >
                  <span className="rb-big-icon">
                    <IconTransparency size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonTransparency')}</span>
                </button>
                <PresenceWrap open={transparencyOpen}>
                  <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
                    <TransparencyMenu
                      url={contextPicture?.url}
                      current={contextPicture?.opacity}
                      onPick={(opacity) => {
                        setTransparencyOpen(false)
                        onPictureOpacity?.(opacity)
                      }}
                      onOptions={() => {
                        setTransparencyOpen(false)
                        onPictureOptions?.()
                      }}
                    />
                  </div>
                </PresenceWrap>
              </div>
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'picQuality',
                  true,
                  <IconPageSize size={STACK_ICON} />,
                  t('ribbonPicQuality'),
                  !onPictureCompress,
                  <PictureQualityMenu
                    onCompress={() => {
                      setInsertDrop(null)
                      onPictureCompress?.()
                    }}
                  />,
                )}
                {keyDrop(
                  'picChange',
                  true,
                  <IconReplacePicture size={STACK_ICON} />,
                  t('ribbonReplacePicture'),
                  !onPictureReplace || !contextPicture?.single,
                  <ChangePictureMenu
                    onPick={(from) => {
                      setInsertDrop(null)
                      onPictureReplace?.(from)
                    }}
                  />,
                )}
                {picDrop(
                  'picReset',
                  true,
                  <IconRefresh size={STACK_ICON} />,
                  t('ribbonPicReset'),
                  <div className="rb-menu">
                    <button onClick={() => pickPicture({ reset: true })}>
                      {t('ribbonPicReset')}
                    </button>
                    <button
                      disabled={!contextPicture?.single}
                      onClick={() => {
                        setInsertDrop(null)
                        onPictureResetSize?.()
                      }}
                    >
                      {t('ribbonPicResetSize')}
                    </button>
                  </div>,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonPicStyles')} groupId="picStyles">
              {picDrop(
                'picStyles',
                false,
                <IconShapeStyle size={BIG} />,
                t('ribbonQuickStyles'),
                <PictureStylesMenu
                  url={contextPicture?.url}
                  onPick={(style) => pickPicture({ style })}
                />,
              )}
              <div className="rb-col">
                <div className="rb-drop-wrap">
                  {dropTrigger({
                    small: true,
                    open: pictureBorderOpen,
                    disabled: !onPictureStroke,
                    panel: 'pictureBorder',
                    onToggle: () => {
                      pictureBorderDraft.current = null
                      setPictureBorderOpen((v) => !v)
                    },
                    icon: <IconPageBorders size={STACK_ICON} />,
                    label: t('ribbonPicBorder'),
                    tip: t('ribbonPicBorder'),
                  })}
                  <PresenceWrap open={pictureBorderOpen}>
                    <div
                      className="rb-drop rb-menu rb-pic-border"
                      onMouseDown={(e) => e.stopPropagation()}
                    >
                      <ColorPicker
                        value={toPickerHex(contextPictureStroke?.color) ?? null}
                        strings={{ ...colorStrings, auto: t('paneFormatNoOutline') }}
                        moreInputProps={{
                          onPointerDown: (e) => armColorInput(e.currentTarget),
                          onChange: (e) => commitPictureBorder({ color: e.currentTarget.value }),
                        }}
                        onPick={(hex) => {
                          setPictureBorderOpen(false)
                          // A pending debounced color commit still holds the prior draft
                          // in its closure and would re-apply the border after the clear
                          if (pictureBorderTimer.current) {
                            window.clearTimeout(pictureBorderTimer.current)
                            pictureBorderTimer.current = null
                          }
                          pictureBorderDraft.current = null
                          if (hex) commitPictureBorder({ color: hex }, true)
                          else onPictureStroke?.(null)
                        }}
                      />
                      <div className="rb-drop-title">{t('ribbonPicBorderWeight')}</div>
                      {[0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((pt) => (
                        <button
                          key={pt}
                          className={contextPictureStroke?.widthPt === pt ? 'active' : ''}
                          onClick={() => {
                            setPictureBorderOpen(false)
                            commitPictureBorder({ widthPt: pt }, true)
                          }}
                        >
                          {pt} pt
                        </button>
                      ))}
                      <div className="rb-drop-title">{t('ribbonPicBorderDashes')}</div>
                      {(
                        [
                          ['solid', t('ribbonLineSolid')],
                          ['dash', t('ribbonLineDash')],
                          ['sysDot', t('ribbonLineDot')],
                          ['dashDot', t('ribbonLineDashDot')],
                        ] as const
                      ).map(([dash, label]) => (
                        <button
                          key={dash}
                          className={
                            contextPictureStroke &&
                            (dash === 'solid'
                              ? !contextPictureStroke.dashPreset
                              : contextPictureStroke.dashPreset === dash)
                              ? 'active'
                              : ''
                          }
                          onClick={() => {
                            setPictureBorderOpen(false)
                            // a colour still waiting to be sent would land after this and undo the dash
                            if (pictureBorderTimer.current) {
                              window.clearTimeout(pictureBorderTimer.current)
                              pictureBorderTimer.current = null
                            }
                            onPictureStroke?.({
                              color:
                                pictureBorderDraft.current?.color ??
                                toPickerHex(contextPictureStroke?.color) ??
                                '#000000',
                              widthPt:
                                pictureBorderDraft.current?.widthPt ??
                                contextPictureStroke?.widthPt ??
                                1,
                              dash,
                            })
                          }}
                        >
                          {label}
                        </button>
                      ))}
                    </div>
                  </PresenceWrap>
                </div>
                {keyDrop(
                  'picEffects',
                  true,
                  <IconPictureEffects size={STACK_ICON} />,
                  t('ribbonPicEffects'),
                  !onPictureEffects || !hasEffectTargets,
                  <EffectsMenu
                    sections={picFx}
                    onPick={(effects) => {
                      setInsertDrop(null)
                      onPictureEffects?.(effects)
                    }}
                    onOptions={effectOptions(false)}
                  />,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonPicAccessibility')}>
              <button
                className="rb-big"
                disabled={!onPictureAltText || !contextPicture?.single}
                onClick={onPictureAltText}
              >
                <span className="rb-big-icon">
                  <IconAltText size={BIG} />
                </span>
                <span>{t('ribbonPicAltText')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupArrange')} groupId="picArrange">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onCommand('selection-pane')}
              >
                <span className="rb-big-icon">
                  <IconSelectionPane size={BIG} />
                </span>
                <span>{t('paneSelTitle')}</span>
              </button>
              <div className="rb-col">
                {(
                  [
                    [90, 'ribbonRotateRight', IconRotateRight],
                    [-90, 'ribbonRotateLeft', IconRotateLeft],
                  ] as const
                ).map(([delta, key, Icon]) => (
                  <button
                    key={key}
                    className="rb-small"
                    disabled={!onPictureRotate || contextElementType !== 'picture'}
                    onClick={() => onPictureRotate?.(delta)}
                  >
                    <Icon size={18} />
                    <span>{t(key)}</span>
                  </button>
                ))}
              </div>
              <div className="rb-col">
                {(
                  [
                    ['h', 'ribbonFlipH', IconObjFlipH],
                    ['v', 'ribbonFlipV', IconObjFlipV],
                  ] as const
                ).map(([axis, key, Icon]) => (
                  <button
                    key={key}
                    className="rb-small"
                    disabled={!onFlip || contextElementType !== 'picture'}
                    onClick={() => onFlip?.(axis)}
                  >
                    <Icon size={18} />
                    <span>{t(key)}</span>
                  </button>
                ))}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupSize')}>
              {keyDrop(
                'picCrop',
                false,
                <IconCrop size={BIG} />,
                t('ribbonCrop'),
                !onPictureCropCommand || !pictureOnly,
                <CropMenu
                  cropping={!!cropActive}
                  cropped={!!contextPicture?.cropped}
                  single={!!contextPicture?.cropSingle}
                  croppable={!!contextPicture?.croppable}
                  onCommand={(cmd) => {
                    setInsertDrop(null)
                    onPictureCropCommand?.(cmd)
                  }}
                />,
              )}
              <PictureSizeFields
                box={contextPicture?.box ?? null}
                scale={contextPicture?.scale ?? 1}
                disabled={!onPictureSize || !contextPicture?.single}
                aspectLocked={!!contextPicture?.aspectLocked}
                onAspectLock={(locked) =>
                  contextPicture && onAspectLock?.(contextPicture.sourceId, locked)
                }
                onCommit={(size) => onPictureSize?.(size)}
              />
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupPanes')}>
              <button
                className={`rb-big ${formatOpen ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleFormat}
              >
                <span className="rb-big-icon">
                  <IconPosition size={BIG} />
                </span>
                <span>{t('ribbonFormatPane')}</span>
              </button>
            </Group>
          </>
        ) : tab === 'mediaPlayback' ? (
          <RibbonMediaTab
            kind={mediaKind ?? 'video'}
            playback={mediaPlayback ?? DEFAULT_MEDIA_PLAYBACK_CONFIG}
            previewPlaying={mediaPreviewPlaying}
            disabled={!hasDoc || locked}
            onTogglePreview={() => onToggleMediaPreview?.()}
            onChange={(patch) => onMediaPlaybackChange?.(patch)}
          />
        ) : tab === 'model3dFormat' ? (
          <Group label={t('ribbonModel3dViews')}>
            <button
              className="rb-big"
              disabled={!onModel3dView}
              onClick={() => onModel3dView?.(NO_ROTATION)}
            >
              <span className="rb-big-icon">
                <Icon3d size={BIG} />
              </span>
              <span>{t('ribbonModel3dReset')}</span>
            </button>
            {[0, 3, 6].map((start) => (
              <div key={start} className="rb-col">
                {MODEL3D_VIEWS.slice(start, start + 3).map(({ label, rot }) => (
                  <button
                    key={label}
                    className="rb-small"
                    disabled={!onModel3dView}
                    onClick={() => onModel3dView?.(rot)}
                  >
                    <Icon3d size={18} />
                    <span>{t(label)}</span>
                  </button>
                ))}
              </div>
            ))}
          </Group>
        ) : tab === 'shapeFormat' ? (
          <>
            <Group label={t('ribbonShapes')} groupId="shpInsert">
              <div className="rb-col rb-stack3">
                <button
                  className="rb-small"
                  disabled={!hasDoc}
                  onClick={() => onPickShape('textbox')}
                >
                  <IconTextBox size={STACK_ICON} />
                  <span>{t('ribbonTextBox')}</span>
                </button>
                <div
                  className="rb-drop-wrap"
                  // the trigger's mousedown sweeps the gallery shut before its click runs
                  onMouseDownCapture={() => (galleryWasOpen.current = changeShapeOpen)}
                >
                  {dropTrigger({
                    small: true,
                    open: insertDrop === 'shpEdit' || changeShapeOpen,
                    disabled: !onChangeShape && !onEditPoints && !onRerouteConnectors,
                    panel: 'insert',
                    onToggle: () => {
                      setChangeShapeOpen(false)
                      setInsertDrop((v) =>
                        v === 'shpEdit' || galleryWasOpen.current ? null : 'shpEdit',
                      )
                    },
                    icon: <IconShapes size={STACK_ICON} />,
                    label: t('ribbonEditShape'),
                    tip: t('ribbonEditShape'),
                  })}
                  <PresenceWrap open={insertDrop === 'shpEdit'}>
                    <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                      <button
                        disabled={!onChangeShape}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          setChangeShapeOpen(true)
                        }}
                      >
                        {t('ribbonChangeShape')}
                      </button>
                      <button
                        disabled={!onEditPoints}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          onEditPoints?.()
                        }}
                      >
                        {t('appCtxEditPoints')}
                      </button>
                      <button
                        disabled={!onRerouteConnectors}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          onRerouteConnectors?.()
                        }}
                      >
                        {t('ribbonRerouteConnectors')}
                      </button>
                    </div>
                  </PresenceWrap>
                  <PresenceWrap open={changeShapeOpen}>
                    <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
                      <ShapeGalleryContent
                        onPick={(prst) => {
                          setChangeShapeOpen(false)
                          onChangeShape?.(prst)
                        }}
                      />
                    </div>
                  </PresenceWrap>
                </div>
                {keyDrop(
                  'mergeShapes',
                  true,
                  <IconMergeShapes size={STACK_ICON} />,
                  t('ribbonMergeShapes'),
                  !onMergeShapes,
                  <div className="rb-menu">
                    {MERGE_MODES.map(([mode, label]) => (
                      <button
                        key={mode}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          onMergeShapes?.(mode)
                        }}
                      >
                        {t(label)}
                      </button>
                    ))}
                  </div>,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupShapeStyle')} groupId="shpStyles">
              {shapeStyleControl(false, !!onShapeStyle, t('ribbonQuickStyles'))}
              <div className="rb-col rb-stack3">
                {shapeFillControl(true, !!onShapeFill, t('ribbonShapeFill'))}
                {shapeOutlineControl(true, !!onPictureStroke, t('ribbonShapeOutline'))}
                {keyDrop(
                  'shapeEffects',
                  true,
                  <IconPictureEffects size={STACK_ICON} />,
                  t('ribbonShapeEffects'),
                  !onShapeEffects || !hasEffectTargets,
                  <EffectsMenu
                    sections={shapeFx}
                    onPick={(effects) => {
                      setInsertDrop(null)
                      onShapeEffects?.(effects)
                    }}
                    onOptions={effectOptions(false)}
                  />,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupWordArt')} groupId="shpWordArt">
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'textFill',
                  true,
                  <IconTextFill size={STACK_ICON} />,
                  t('ribbonTextFill'),
                  !shapeTextTarget,
                  <ColorPicker
                    value={null}
                    strings={colorStrings}
                    onPick={(hex, theme) => {
                      if (!hex) return
                      setInsertDrop(null)
                      if (editing) onTextColor(hex, theme)
                      else onElementTextColor(hex, theme)
                    }}
                  />,
                  true,
                )}
                {keyDrop(
                  'textOutline',
                  true,
                  <IconWordArt size={STACK_ICON} />,
                  t('ribbonTextOutline'),
                  !onTextOutline || !shapeTextTarget,
                  <div className="rb-menu">
                    <button
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() => {
                        setInsertDrop(null)
                        onTextOutline?.(null)
                      }}
                    >
                      {t('paneFormatNoOutline')}
                    </button>
                    <div className="rb-menu-sep" />
                    <ColorPicker
                      value={null}
                      strings={colorStrings}
                      onPick={(hex) => {
                        if (!hex) return
                        setInsertDrop(null)
                        onTextOutline?.({ color: hex })
                      }}
                    />
                    <div className="rb-menu-sep" />
                    {[0.75, 1, 1.5, 2.25, 3].map((pt) => (
                      <button
                        key={pt}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          onTextOutline?.({ widthPt: pt })
                        }}
                      >
                        {pt} pt
                      </button>
                    ))}
                  </div>,
                )}
                {keyDrop(
                  'textEffects',
                  true,
                  <IconTextEffects size={STACK_ICON} />,
                  t('ribbonTextEffects'),
                  !onTextEffects || !shapeTextTarget,
                  <EffectsMenu
                    sections={textFx}
                    onPick={({ shadow, glow, reflection, warp, camera, bevel, extrusion }) => {
                      setInsertDrop(null)
                      onTextEffects?.({
                        ...(shadow !== undefined ? { shadow } : {}),
                        ...(glow !== undefined ? { glow } : {}),
                        ...(reflection !== undefined ? { reflection } : {}),
                        ...(warp !== undefined ? { warp } : {}),
                        ...(camera !== undefined ? { camera } : {}),
                        ...(bevel !== undefined ? { bevel } : {}),
                        ...(extrusion !== undefined ? { extrusion } : {}),
                      })
                    }}
                    onOptions={effectOptions(true)}
                  />,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonPicAccessibility')}>
              <button
                className="rb-big"
                disabled={!onObjectAltText || !contextObject}
                onClick={onObjectAltText}
              >
                <span className="rb-big-icon">
                  <IconAltText size={BIG} />
                </span>
                <span>{t('ribbonPicAltText')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupArrange')} groupId="shpArrange">
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'shpForward',
                  true,
                  <IconBringForward size={STACK_ICON} />,
                  t('appCtxBringForward'),
                  !hasDoc,
                  arrangeRows([arrangeRow('bring-forward'), arrangeRow('bring-to-front')]),
                )}
                {keyDrop(
                  'shpBackward',
                  true,
                  <IconSendBackward size={STACK_ICON} />,
                  t('appCtxSendBackward'),
                  !hasDoc,
                  arrangeRows([arrangeRow('send-backward'), arrangeRow('send-to-back')]),
                )}
                <button
                  className="rb-small"
                  disabled={!hasDoc}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('selection-pane')}
                >
                  <IconSelectionPane size={STACK_ICON} />
                  <span>{t('paneSelTitle')}</span>
                </button>
              </div>
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'shpReorder',
                  true,
                  <IconArrange size={STACK_ICON} />,
                  t('ribbonReorderObjects'),
                  !hasDoc,
                  arrangeRows(REORDER_ROWS),
                )}
                {keyDrop(
                  'shpAlign',
                  true,
                  <IconObjAlignLeft size={STACK_ICON} />,
                  t('ribbonAlignMenu'),
                  !hasDoc,
                  <div className="rb-menu rb-menu-wide" data-rb-menu="" onKeyDown={onMenuArrowKeys}>
                    {(
                      [
                        ['paneTextDirH', ALIGN_ROWS.slice(0, 3)],
                        ['paneTextDirV', ALIGN_ROWS.slice(3, 6)],
                        ['ribbonShpDistribute', ALIGN_ROWS.slice(6, 8)],
                      ] as const
                    ).map(([title, rows]) => (
                      <React.Fragment key={title}>
                        <div className="rb-drop-title">{t(title)}</div>
                        {arrangeRows(rows, true)}
                      </React.Fragment>
                    ))}
                    <div className="rb-menu-div" />
                    {arrangeRows(ALIGN_TARGET_ROWS, true)}
                  </div>,
                )}
                {keyDrop(
                  'shpGroup',
                  true,
                  <IconObjGroup size={STACK_ICON} />,
                  t('appCtxGroup'),
                  !hasDoc,
                  arrangeRows([arrangeRow('group'), arrangeRow('regroup'), arrangeRow('ungroup')]),
                )}
              </div>
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'shpRotate',
                  true,
                  <IconRotateRight size={STACK_ICON} />,
                  t('appCtxRotate'),
                  !hasDoc,
                  arrangeRows(ROTATE_ROWS),
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupSize')} groupId="shpSize">
              <PictureSizeFields
                box={contextObject?.box ?? null}
                scale={contextObject?.scale ?? 1}
                disabled={!onObjectSize || !contextObject}
                aspectLocked={!!contextObject?.aspectLocked}
                onAspectLock={(locked) =>
                  contextObject && onAspectLock?.(contextObject.sourceId, locked)
                }
                onCommit={(size) => onObjectSize?.(size)}
              />
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupPanes')}>
              <button
                className={`rb-big ${formatOpen ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleFormat}
              >
                <span className="rb-big-icon">
                  <IconPosition size={BIG} />
                </span>
                <span>{t('ribbonFormatPane')}</span>
              </button>
            </Group>
          </>
        ) : null}
      </div>
      {tab === 'home' &&
        launcherTargets.font &&
        createPortal(
          <DialogLauncherBtn
            group="font"
            label={t('ribbonGroupFont')}
            keyTip="FN"
            showKeyTip={keyTips.isTipVisible('home', 'FN')}
            keyTipPrefix={keyTips.prefix}
            disabled={!hasDoc || locked}
            onClick={openFontLauncher}
          />,
          launcherTargets.font,
        )}
      {tab === 'home' &&
        launcherTargets.paragraph &&
        createPortal(
          <DialogLauncherBtn
            group="paragraph"
            label={t('ribbonGroupParagraph')}
            keyTip="PG"
            showKeyTip={keyTips.isTipVisible('home', 'PG')}
            keyTipPrefix={keyTips.prefix}
            disabled={!hasDoc || locked}
            onClick={openParagraphLauncher}
          />,
          launcherTargets.paragraph,
        )}
      {tab === 'home' &&
        launcherTargets.drawing &&
        createPortal(
          <DialogLauncherBtn
            group="drawing"
            label={t('ribbonGroupDrawing')}
            keyTip="DR"
            showKeyTip={keyTips.isTipVisible('home', 'DR')}
            keyTipPrefix={keyTips.prefix}
            disabled={!hasDoc || locked}
            onClick={openDrawingLauncher}
          />,
          launcherTargets.drawing,
        )}
      <RibbonEdgeScroll />
    </div>
  )
}
