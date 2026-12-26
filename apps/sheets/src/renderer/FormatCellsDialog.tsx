import { useEffect, useRef, useState } from 'react'

import { Dropdown } from '@mifolio/ui'

import { ColorDropdown } from './ColorDropdown'
import {
  draftFromSelection,
  formatCellsCommands,
  type FormatCellsDraft,
  type TriState,
} from './format-cells'
import { useI18n, type StringKey } from './i18n/locale'
import {
  clampDecimals,
  categoryPatch,
  currencySymbols,
  datePatterns,
  FRACTION_PATTERNS,
  NEGATIVE_STYLES,
  NUMFMT_CATEGORIES,
  numfmtOptionsOf,
  numfmtPattern,
  numfmtPreview,
  previewSerial,
  sampleValue,
  TIME_PATTERNS,
  type NumfmtCategory,
  type NumfmtOptions,
} from './numfmt-dialog'

import type { SelectionFormat } from './selection-format'
import { fontFamilyGroups, useSystemFontFamilies } from './system-fonts'
import { useModalDialog } from './modal-dialog'
import { SpringTabTrack } from './SpringTabTrack'
import './FormatCellsDialog.css'

/// Excel's Format Cells dialog (Ctrl+1 / Cmd+1) with full Excel-parity controls:
/// Number (including Special & Custom template gallery), Alignment (Center Across
/// Selection, Fill, Shrink to fit, Merge cells, Text direction, arbitrary -90..+90
/// angle dial), Font (live preview, Double/Accounting underline, Super/Subscript),
/// Border (interactive per-edge diagram including diagonals), Fill (Pattern &
/// 2-color Gradient), and Protection.

const TABS = ['Number', 'Alignment', 'Font', 'Border', 'Fill', 'Protection'] as const
type Tab = (typeof TABS)[number]

const TAB_LABELS: Record<Tab, StringKey> = {
  Number: 'dlgFcTabNumber',
  Alignment: 'dlgFcTabAlignment',
  Font: 'dlgFcTabFont',
  Border: 'dlgFcTabBorder',
  Fill: 'dlgFcTabFill',
  Protection: 'dlgFcTabProtection',
}

export type DialogNumfmtCategory = NumfmtCategory | 'special'

export interface SpecialNumfmtPattern {
  readonly id: string
  readonly label: string
  readonly pattern: string
  readonly sample: number
}

export const SPECIAL_NUMFMT_PATTERNS: readonly SpecialNumfmtPattern[] = [
  { id: 'zip', label: 'Zip Code', pattern: '00000', sample: 2139 },
  { id: 'zip4', label: 'Zip Code + 4', pattern: '00000-0000', sample: 21391234 },
  {
    id: 'phone',
    label: 'Phone Number',
    pattern: '[<=9999999]###-####;(###) ###-####',
    sample: 5551234567,
  },
  { id: 'ssn', label: 'Social Security Number', pattern: '000-00-0000', sample: 123456789 },
]

export const CUSTOM_NUMFMT_TEMPLATES: readonly string[] = [
  'General',
  '0',
  '0.00',
  '#,##0',
  '#,##0.00',
  '#,##0;(#,##0);"-"',
  '#,##0;[Red](#,##0);"-"',
  '#,##0.00;(#,##0.00);"-"',
  '$#,##0;($#,##0);"-"',
  '$#,##0.00;[Red]($#,##0.00)',
  '0%',
  '0.0%',
  '0.00%',
  '0.00E+00',
  'yyyy-mm-dd',
  'yyyy/m/d h:mm',
  'm/d/yyyy',
  'd-mmm-yy',
  'h:mm AM/PM',
  'h:mm:ss AM/PM',
  '[h]:mm:ss',
  '@',
]

const DIALOG_NUMFMT_CATEGORIES: readonly DialogNumfmtCategory[] = [
  ...NUMFMT_CATEGORIES.slice(0, -1),
  'special',
  'custom',
]

const H_ALIGNMENTS = [
  'left',
  'center',
  'right',
  'fill',
  'justify',
  'centerContinuous',
  'distributed',
] as const

const V_ALIGNMENTS = ['top', 'middle', 'bottom'] as const

const H_ALIGN_FALLBACK_LABELS: Record<(typeof H_ALIGNMENTS)[number], string> = {
  left: 'Left',
  center: 'Center',
  right: 'Right',
  fill: 'Fill',
  justify: 'Justify',
  centerContinuous: 'Center Across Selection',
  distributed: 'Distributed',
}

const H_ALIGN_KEYS: Partial<Record<(typeof H_ALIGNMENTS)[number], StringKey>> = {
  left: 'dlgFcAlignLeft',
  center: 'dlgFcAlignCenter',
  right: 'dlgFcAlignRight',
  justify: 'dlgFcAlignJustify',
  distributed: 'dlgFcAlignDistributed',
}

const V_ALIGN_LABELS: Record<(typeof V_ALIGNMENTS)[number], StringKey> = {
  top: 'dlgFcAlignTop',
  middle: 'dlgFcAlignMiddle',
  bottom: 'dlgFcAlignBottom',
}

export type TextDirectionOption = '' | 'context' | 'ltr' | 'rtl'

export type UnderlineOption = '' | 'off' | 'on' | 'double' | 'singleAccounting' | 'doubleAccounting'

export type BorderEdgeKey =
  'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV' | 'diagonalUp' | 'diagonalDown'

export const BORDER_EDGES: readonly { readonly key: BorderEdgeKey; readonly label: string }[] = [
  { key: 'top', label: 'Top' },
  { key: 'bottom', label: 'Bottom' },
  { key: 'left', label: 'Left' },
  { key: 'right', label: 'Right' },
  { key: 'insideH', label: 'Inside H' },
  { key: 'insideV', label: 'Inside V' },
  { key: 'diagonalUp', label: 'Diag /' },
  { key: 'diagonalDown', label: 'Diag \\' },
]

export interface BorderEdgeStyle {
  readonly style: string
  readonly color: string
}

export type BorderEdgeMap = Partial<Record<BorderEdgeKey, BorderEdgeStyle>>

export type FillMode = 'solid' | 'gradient'

export type GradientDirection =
  'horizontal' | 'vertical' | 'diagonalUp' | 'diagonalDown' | 'fromCorner' | 'fromCenter'

export const GRADIENT_DIRECTIONS: readonly {
  readonly value: GradientDirection
  readonly label: string
}[] = [
  { value: 'horizontal', label: 'Horizontal' },
  { value: 'vertical', label: 'Vertical' },
  { value: 'diagonalUp', label: 'Diagonal Up' },
  { value: 'diagonalDown', label: 'Diagonal Down' },
  { value: 'fromCorner', label: 'From Corner' },
  { value: 'fromCenter', label: 'From Center' },
]

export const FILL_PATTERN_STYLES: readonly { readonly value: string; readonly label: string }[] = [
  { value: 'solid', label: 'Solid' },
  { value: 'darkGray', label: '75% Gray' },
  { value: 'mediumGray', label: '50% Gray' },
  { value: 'lightGray', label: '25% Gray' },
  { value: 'gray125', label: '12.5% Gray' },
  { value: 'gray0625', label: '6.25% Gray' },
  { value: 'darkHorizontal', label: 'Horizontal Stripe' },
  { value: 'darkVertical', label: 'Vertical Stripe' },
  { value: 'darkDown', label: 'Reverse Diagonal Stripe' },
  { value: 'darkUp', label: 'Diagonal Stripe' },
  { value: 'darkGrid', label: 'Diagonal Crosshatch' },
  { value: 'darkTrellis', label: 'Thick Diagonal Crosshatch' },
  { value: 'lightHorizontal', label: 'Thin Horizontal Stripe' },
  { value: 'lightVertical', label: 'Thin Vertical Stripe' },
  { value: 'lightDown', label: 'Thin Reverse Diagonal' },
  { value: 'lightUp', label: 'Thin Diagonal Stripe' },
  { value: 'lightGrid', label: 'Thin Crosshatch' },
]

const NUMFMT_CATEGORY_LABELS: Record<NumfmtCategory, StringKey> = {
  general: 'dlgFcNumGeneral',
  number: 'dlgFcNumNumber',
  currency: 'dlgFcNumCurrency',
  accounting: 'appNumFmtAccounting',
  date: 'dlgFcNumDate',
  time: 'dlgFcNumTime',
  percentage: 'dlgFcNumPercent',
  fraction: 'appNumFmtFraction',
  scientific: 'dlgFcNumScientific',
  text: 'dlgFcNumText',
  custom: 'dlgFcNumCustomName',
}

const FRACTION_LABELS: readonly StringKey[] = [
  'dlgFcFracD1',
  'dlgFcFracD2',
  'dlgFcFracD3',
  'dlgFcFracHalf',
  'dlgFcFracQuarter',
  'dlgFcFracEighth',
  'dlgFcFracSixteenth',
  'dlgFcFracTenth',
]

const DECIMAL_CATEGORIES: readonly NumfmtCategory[] = [
  'number',
  'currency',
  'accounting',
  'percentage',
  'scientific',
]

const FONT_SIZES = [
  '8',
  '9',
  '10',
  '11',
  '12',
  '14',
  '16',
  '18',
  '20',
  '22',
  '24',
  '26',
  '28',
  '36',
]

const BORDER_LINE_STYLES: { readonly labelKey: StringKey; readonly value: string }[] = [
  { labelKey: 'dlgFcStyleThin', value: 'thin' },
  { labelKey: 'dlgFcStyleMedium', value: 'medium' },
  { labelKey: 'dlgFcStyleThick', value: 'thick' },
  { labelKey: 'dlgFcStyleDouble', value: 'double' },
  { labelKey: 'dlgFcStyleHair', value: 'hair' },
  { labelKey: 'dlgFcStyleDashed', value: 'dashed' },
  { labelKey: 'dlgFcStyleDotted', value: 'dotted' },
]

export interface ExtendedFormatDraft {
  readonly base: FormatCellsDraft
  readonly shrinkToFit: TriState
  readonly mergeCells: TriState
  readonly textDirection: TextDirectionOption
  readonly underlineStyle: UnderlineOption
  readonly superscript: boolean
  readonly subscript: boolean
  readonly borderEdges: BorderEdgeMap
  readonly bordersTouched: boolean
  readonly fillMode: FillMode
  readonly patternStyle: string
  readonly patternColor: string
  readonly gradientColor1: string
  readonly gradientColor2: string
  readonly gradientDirection: GradientDirection
  readonly gradientTouched: boolean
}

/// Converts OOXML rotation (0..90 CCW, 91..180 CW as 90-angle, 255 vertical)
/// to signed degrees in [-90..+90] or 'vertical'.
export function decodeRotationAngle(textRotation: number | null | undefined): string {
  if (textRotation == null) return ''
  if (textRotation === 255) return 'vertical'
  if (textRotation >= 0 && textRotation <= 90) return String(textRotation)
  if (textRotation > 90 && textRotation <= 180) return String(90 - textRotation)
  return ''
}

export function clampRotationAngle(degrees: number): number {
  if (!Number.isFinite(degrees)) return 0
  return Math.max(-90, Math.min(90, Math.round(degrees)))
}

export function createExtendedFormatDraft(format: SelectionFormat | null): ExtendedFormatDraft {
  const base = draftFromSelection(format)
  const decodedRotation = decodeRotationAngle(format?.textRotation)
  const underlineStyle: UnderlineOption =
    format == null ? '' : format.doubleUnderline ? 'double' : format.underline ? 'on' : 'off'
  return {
    base: decodedRotation !== '' ? { ...base, rotation: decodedRotation } : base,
    shrinkToFit: '',
    mergeCells: '',
    textDirection: '',
    underlineStyle,
    superscript: format?.vertAlign === 'superscript',
    subscript: format?.vertAlign === 'subscript',
    borderEdges: {},
    bordersTouched: false,
    fillMode: 'solid',
    patternStyle: 'solid',
    patternColor: '#000000',
    gradientColor1: format?.fillColor?.toLowerCase() || '#ffffff',
    gradientColor2: '#4fa16b',
    gradientDirection: 'horizontal',
    gradientTouched: false,
  }
}

/// Toggles an edge in the interactive border diagram:
/// - If the edge is unset, or set with a different style/color, applies `{ style, color }`.
/// - If already set with the identical style and color, removes the edge.
export function toggleBorderEdge(
  edges: BorderEdgeMap,
  edge: BorderEdgeKey,
  style: string,
  color: string,
): BorderEdgeMap {
  const existing = edges[edge]
  const next: BorderEdgeMap = { ...edges }
  if (
    existing &&
    existing.style === style &&
    existing.color.toLowerCase() === color.toLowerCase()
  ) {
    delete next[edge]
  } else {
    next[edge] = { style, color }
  }
  return next
}

/// Applies one of Excel's border diagram presets (`none` | `outline` | `inside`).
export function applyBorderPreset(
  edges: BorderEdgeMap,
  preset: 'none' | 'outline' | 'inside',
  style: string,
  color: string,
): BorderEdgeMap {
  if (preset === 'none') return {}
  if (preset === 'outline') {
    return {
      ...edges,
      top: { style, color },
      bottom: { style, color },
      left: { style, color },
      right: { style, color },
    }
  }
  return {
    ...edges,
    insideH: { style, color },
    insideV: { style, color },
  }
}

/// Builds the full list of commands emitted when OK is clicked in FormatCellsDialog.
/// Keeps full compatibility with `formatCellsCommands` for standard settings while
/// emitting granular commands for Center Across Selection, Shrink to fit, Merge,
/// Text direction, arbitrary angles, Double/Accounting underline, Super/Subscript,
/// per-edge borders (including diagonals), pattern fill, and 2-color gradient fill.
export function buildExtendedFormatCommands(
  initial: ExtendedFormatDraft,
  edited: ExtendedFormatDraft,
): string[] {
  // Handle underline via underlineStyle so double/accounting are not overshadowed.
  const baseInitial: FormatCellsDraft = { ...initial.base, underline: '', border: '' }
  const baseEdited: FormatCellsDraft = { ...edited.base, underline: '', border: '' }
  const commands = formatCellsCommands(baseInitial, baseEdited)

  if (edited.underlineStyle && edited.underlineStyle !== initial.underlineStyle) {
    commands.push(`underline:${edited.underlineStyle}`)
  }

  if (edited.superscript !== initial.superscript) {
    commands.push(`superscript:${edited.superscript ? 'on' : 'off'}`)
  }
  if (edited.subscript !== initial.subscript) {
    commands.push(`subscript:${edited.subscript ? 'on' : 'off'}`)
  }

  if (edited.shrinkToFit && edited.shrinkToFit !== initial.shrinkToFit) {
    commands.push(`shrink:${edited.shrinkToFit}`)
  }
  if (edited.mergeCells && edited.mergeCells !== initial.mergeCells) {
    commands.push(`merge:${edited.mergeCells}`)
  }
  if (edited.textDirection && edited.textDirection !== initial.textDirection) {
    commands.push(`text-dir:${edited.textDirection}`)
  }

  if (edited.bordersTouched) {
    const entries = Object.entries(edited.borderEdges) as [BorderEdgeKey, BorderEdgeStyle][]
    if (entries.length === 0) {
      commands.push('border:none:#000000:thin')
    } else {
      for (const [edge, spec] of entries) {
        commands.push(`border:${edge}:${spec.color}:${spec.style}`)
      }
    }
  }

  if (!edited.base.noFill) {
    if (edited.fillMode === 'gradient' && edited.gradientTouched) {
      commands.push(
        `fill-gradient:${edited.gradientDirection}:${edited.gradientColor1}:${edited.gradientColor2}`,
      )
    } else if (
      edited.fillMode === 'solid' &&
      edited.patternStyle !== 'solid' &&
      (edited.patternStyle !== initial.patternStyle || edited.patternColor !== initial.patternColor)
    ) {
      commands.push(`fill-pattern:${edited.patternStyle}:${edited.patternColor}`)
    }
  }

  return commands
}

function strokeDashForStyle(style: string): string | undefined {
  switch (style) {
    case 'dashed':
      return '6 3'
    case 'dotted':
    case 'hair':
      return '2 2'
    default:
      return undefined
  }
}

function strokeWidthForStyle(style: string): number {
  switch (style) {
    case 'thick':
      return 3.5
    case 'medium':
      return 2.2
    case 'double':
      return 3
    case 'hair':
      return 0.75
    default:
      return 1.4
  }
}

function gradientCss(direction: GradientDirection, c1: string, c2: string): string {
  switch (direction) {
    case 'horizontal':
      return `linear-gradient(90deg, ${c1}, ${c2})`
    case 'vertical':
      return `linear-gradient(180deg, ${c1}, ${c2})`
    case 'diagonalUp':
      return `linear-gradient(45deg, ${c1}, ${c2})`
    case 'diagonalDown':
      return `linear-gradient(135deg, ${c1}, ${c2})`
    case 'fromCorner':
      return `radial-gradient(circle at top left, ${c1}, ${c2})`
    case 'fromCenter':
      return `radial-gradient(circle at center, ${c1}, ${c2})`
  }
}

function patternPreviewBackground(bg: string, patternStyle: string, fg: string): string {
  const base = bg || 'transparent'
  switch (patternStyle) {
    case 'solid':
      return base
    case 'darkHorizontal':
    case 'lightHorizontal':
      return `repeating-linear-gradient(0deg, ${fg} 0 1px, ${base} 1px 5px)`
    case 'darkVertical':
    case 'lightVertical':
      return `repeating-linear-gradient(90deg, ${fg} 0 1px, ${base} 1px 5px)`
    case 'darkUp':
    case 'lightUp':
      return `repeating-linear-gradient(-45deg, ${fg} 0 1px, ${base} 1px 6px)`
    case 'darkDown':
    case 'lightDown':
      return `repeating-linear-gradient(45deg, ${fg} 0 1px, ${base} 1px 6px)`
    case 'darkGrid':
    case 'lightGrid':
    case 'darkTrellis':
      return `repeating-linear-gradient(45deg, ${fg} 0 1px, transparent 1px 6px), repeating-linear-gradient(-45deg, ${fg} 0 1px, ${base} 1px 6px)`
    default:
      return `radial-gradient(${fg} 1px, ${base} 1px)`
  }
}

export function FormatCellsDialog({
  selectionFormat,
  anchorValue,
  onCommand,
  onClose,
}: {
  readonly selectionFormat: SelectionFormat | null
  /// Value of the selection's top-left cell, for the number-format preview.
  readonly anchorValue: number | string | null
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t, lang } = useI18n()
  const [tab, setTab] = useState<Tab>('Number')
  // Freeze open-time selection format as change baseline.
  const initialRef = useRef<ExtendedFormatDraft>(createExtendedFormatDraft(selectionFormat))
  const initial = initialRef.current
  const [ext, setExt] = useState<ExtendedFormatDraft>(initial)

  const draft = ext.base
  const setBase = <K extends keyof FormatCellsDraft>(key: K, value: FormatCellsDraft[K]): void =>
    setExt((prev) => ({ ...prev, base: { ...prev.base, [key]: value } }))

  const initialSpecial = SPECIAL_NUMFMT_PATTERNS.find((p) => p.pattern === initial.base.pattern)
  const [dialogCategory, setDialogCategory] = useState<DialogNumfmtCategory>(() =>
    initialSpecial ? 'special' : numfmtOptionsOf(initial.base.pattern).category,
  )
  const [specialId, setSpecialId] = useState<string>(initialSpecial?.id ?? 'zip')
  const [numOptions, setNumOptions] = useState<NumfmtOptions>(() =>
    numfmtOptionsOf(initial.base.pattern),
  )

  const updateNumfmt = (patch: Partial<NumfmtOptions>): void => {
    const next = { ...numOptions, ...patch }
    setNumOptions(next)
    setBase('pattern', numfmtPattern(next))
  }

  const selectDialogCategory = (category: DialogNumfmtCategory): void => {
    setDialogCategory(category)
    if (category === 'special') {
      const picked =
        SPECIAL_NUMFMT_PATTERNS.find((entry) => entry.id === specialId) ??
        SPECIAL_NUMFMT_PATTERNS[0]!
      setBase('pattern', picked.pattern)
      return
    }
    updateNumfmt(categoryPatch(numOptions, category, draft.pattern))
  }

  // Freeze preview inputs at open time so sample does not tick.
  const previewBase = useRef({ anchor: anchorValue, serial: previewSerial() })
  const activeSpecial = SPECIAL_NUMFMT_PATTERNS.find((entry) => entry.id === specialId)
  const sample =
    dialogCategory === 'special'
      ? typeof previewBase.current.anchor === 'number'
        ? previewBase.current.anchor
        : (activeSpecial?.sample ?? 2139)
      : sampleValue(numOptions.category, previewBase.current.anchor, previewBase.current.serial)
  const negativeSample = -Math.abs(typeof sample === 'number' ? sample : 1234.56)

  const { families: systemFontFamilies, load: loadSystemFonts } = useSystemFontFamilies()
  useEffect(() => loadSystemFonts(), [loadSystemFonts])
  const fontGroups = fontFamilyGroups(lang, systemFontFamilies, draft.family)
  const sizeOptions =
    !draft.size || FONT_SIZES.includes(draft.size)
      ? FONT_SIZES
      : [...FONT_SIZES, draft.size].sort((a, b) => Number(a) - Number(b))

  const rotationDegrees =
    draft.rotation === '' || draft.rotation === 'vertical'
      ? 0
      : clampRotationAngle(Number(draft.rotation))
  const isVerticalText = draft.rotation === 'vertical'

  const handleDialClick = (event: React.MouseEvent<SVGSVGElement>): void => {
    const rect = event.currentTarget.getBoundingClientRect()
    const cx = rect.left + 16
    const cy = rect.top + rect.height / 2
    const dx = Math.max(1, event.clientX - cx)
    const dy = cy - event.clientY
    const deg = clampRotationAngle((Math.atan2(dy, dx) * 180) / Math.PI)
    setBase('rotation', String(deg))
  }

  const handleToggleEdge = (edge: BorderEdgeKey): void => {
    setExt((prev) => ({
      ...prev,
      bordersTouched: true,
      borderEdges: toggleBorderEdge(
        prev.borderEdges,
        edge,
        prev.base.borderStyle,
        prev.base.borderColor,
      ),
    }))
  }

  const handleBorderPreset = (preset: 'none' | 'outline' | 'inside'): void => {
    setExt((prev) => ({
      ...prev,
      bordersTouched: true,
      borderEdges: applyBorderPreset(
        prev.borderEdges,
        preset,
        prev.base.borderStyle,
        prev.base.borderColor,
      ),
    }))
  }

  function handleApply(): void {
    for (const command of buildExtendedFormatCommands(initial, ext)) onCommand(command)
    onClose()
  }

  const modal = useModalDialog(onClose)

  const fontPreviewDecoration = (() => {
    const parts: string[] = []
    if (
      ext.underlineStyle === 'on' ||
      ext.underlineStyle === 'double' ||
      ext.underlineStyle === 'singleAccounting' ||
      ext.underlineStyle === 'doubleAccounting'
    ) {
      parts.push('underline')
    }
    if (draft.strike === 'on') parts.push('line-through')
    return parts.join(' ') || 'none'
  })()

  const renderEdgeLine = (
    edge: BorderEdgeKey,
    x1: number,
    y1: number,
    x2: number,
    y2: number,
  ): React.JSX.Element => {
    const active = ext.borderEdges[edge]
    return (
      <g key={edge} onClick={() => handleToggleEdge(edge)} data-border-edge={edge}>
        <line
          x1={x1}
          y1={y1}
          x2={x2}
          y2={y2}
          className={active ? undefined : 'fc-border-guide'}
          stroke={active ? active.color : undefined}
          strokeWidth={active ? strokeWidthForStyle(active.style) : undefined}
          strokeDasharray={active ? strokeDashForStyle(active.style) : undefined}
        />
        <line x1={x1} y1={y1} x2={x2} y2={y2} className="fc-border-hit" />
      </g>
    )
  }

  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog"
        role="dialog"
        {...modal}
        aria-label={t('dlgFcTitle')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t('dlgFcTitle')}</header>
        <SpringTabTrack
          as="nav"
          className="dialog-tabs"
          activeKey={tab}
          axis="x"
          activePreset="segmented"
          hoverPreset="tabHover"
          skipSelector=".active"
        >
          {TABS.map((candidate) => (
            <button
              key={candidate}
              type="button"
              data-spring-key={candidate}
              className={candidate === tab ? 'active' : ''}
              onClick={() => setTab(candidate)}
            >
              {t(TAB_LABELS[candidate])}
            </button>
          ))}
        </SpringTabTrack>
        <section className="dialog-body">
          {tab === 'Number' && (
            <div className="numfmt-tab">
              <SpringTabTrack
                className="numfmt-cats"
                role="listbox"
                aria-label={t('dlgFcCategory')}
                activeKey={dialogCategory}
                axis="y"
                activePreset="treeActive"
                hoverPreset="treeHover"
                skipSelector=".active"
                hoverClassName="numfmt-cats-hover-indicator"
                activeClassName="numfmt-cats-active-indicator"
              >
                {DIALOG_NUMFMT_CATEGORIES.map((category) => (
                  <button
                    key={category}
                    type="button"
                    role="option"
                    data-spring-key={category}
                    aria-selected={category === dialogCategory}
                    className={category === dialogCategory ? 'active' : ''}
                    onClick={() => selectDialogCategory(category)}
                  >
                    {category === 'special' ? 'Special' : t(NUMFMT_CATEGORY_LABELS[category])}
                  </button>
                ))}
              </SpringTabTrack>
              <div className="numfmt-body">
                <div className="numfmt-field numfmt-sample">
                  {t('dlgFcSample')}
                  <output>{numfmtPreview(draft.pattern, sample)}</output>
                </div>
                {dialogCategory !== 'special' && DECIMAL_CATEGORIES.includes(dialogCategory) && (
                  <div className="numfmt-row">
                    <label className="numfmt-field">
                      {t('dlgFcDecimals')}
                      <input
                        type="number"
                        min={0}
                        max={30}
                        value={numOptions.decimals}
                        onChange={(e) =>
                          updateNumfmt({ decimals: clampDecimals(Number(e.target.value)) })
                        }
                      />
                    </label>
                    {(dialogCategory === 'currency' || dialogCategory === 'accounting') && (
                      <label className="numfmt-field">
                        {t('dlgFcCurrencySymbol')}
                        <Dropdown
                          ariaLabel={t('dlgFcCurrencySymbol')}
                          value={numOptions.symbol}
                          options={[
                            { value: '', label: t('dlgFcSymbolNone') },
                            ...currencySymbols().map((symbol) => ({
                              value: symbol,
                              label: symbol,
                            })),
                          ]}
                          onPick={(v) => updateNumfmt({ symbol: v })}
                        />
                      </label>
                    )}
                  </div>
                )}
                {dialogCategory === 'number' && (
                  <label className="dialog-check">
                    <input
                      type="checkbox"
                      checked={numOptions.thousands}
                      onChange={(e) => updateNumfmt({ thousands: e.target.checked })}
                    />
                    {t('dlgFcThousandsSep')}
                  </label>
                )}
                {(dialogCategory === 'number' || dialogCategory === 'currency') && (
                  <div className="numfmt-field">
                    {t('dlgFcNegNumbers')}
                    <div className="numfmt-list" role="listbox" aria-label={t('dlgFcNegNumbers')}>
                      {NEGATIVE_STYLES.map((style) => (
                        <button
                          key={style}
                          type="button"
                          role="option"
                          aria-selected={style === numOptions.negative}
                          className={`${style === numOptions.negative ? 'active' : ''} ${
                            style.includes('red') ? 'red' : ''
                          }`.trim()}
                          onClick={() => updateNumfmt({ negative: style })}
                        >
                          {numfmtPreview(
                            numfmtPattern({ ...numOptions, negative: style }),
                            negativeSample,
                          )}
                        </button>
                      ))}
                    </div>
                  </div>
                )}
                {(dialogCategory === 'date' || dialogCategory === 'time') && (
                  <div className="numfmt-field">
                    {t('dlgFcTypeLabel')}
                    <div className="numfmt-list" role="listbox" aria-label={t('dlgFcTypeLabel')}>
                      {(dialogCategory === 'date' ? datePatterns() : TIME_PATTERNS).map(
                        (candidate) => {
                          const key = dialogCategory === 'date' ? 'datePattern' : 'timePattern'
                          return (
                            <button
                              key={candidate}
                              type="button"
                              role="option"
                              aria-selected={candidate === numOptions[key]}
                              className={candidate === numOptions[key] ? 'active' : ''}
                              onClick={() => updateNumfmt({ [key]: candidate })}
                            >
                              {numfmtPreview(candidate, sample)}
                            </button>
                          )
                        },
                      )}
                    </div>
                  </div>
                )}
                {dialogCategory === 'fraction' && (
                  <div className="numfmt-field">
                    {t('dlgFcTypeLabel')}
                    <div className="numfmt-list" role="listbox" aria-label={t('dlgFcTypeLabel')}>
                      {FRACTION_PATTERNS.map((candidate, index) => (
                        <button
                          key={candidate}
                          type="button"
                          role="option"
                          aria-selected={candidate === numOptions.fractionPattern}
                          className={candidate === numOptions.fractionPattern ? 'active' : ''}
                          onClick={() => updateNumfmt({ fractionPattern: candidate })}
                        >
                          {t(FRACTION_LABELS[index] ?? 'dlgFcFracD1')}
                        </button>
                      ))}
                    </div>
                  </div>
                )}
                {dialogCategory === 'special' && (
                  <div className="numfmt-field">
                    {t('dlgFcTypeLabel')}
                    <div className="numfmt-list" role="listbox" aria-label="Special format type">
                      {SPECIAL_NUMFMT_PATTERNS.map((entry) => (
                        <button
                          key={entry.id}
                          type="button"
                          role="option"
                          aria-selected={entry.id === specialId}
                          className={entry.id === specialId ? 'active' : ''}
                          onClick={() => {
                            setSpecialId(entry.id)
                            setBase('pattern', entry.pattern)
                          }}
                        >
                          {entry.label}
                        </button>
                      ))}
                    </div>
                  </div>
                )}
                {dialogCategory === 'general' && (
                  <p className="numfmt-note">{t('dlgFcGeneralNote')}</p>
                )}
                {dialogCategory === 'text' && <p className="numfmt-note">{t('dlgFcTextNote')}</p>}
                {dialogCategory === 'custom' && (
                  <div className="fc-section-group">
                    <label className="numfmt-field">
                      {t('dlgFcCustomCode')}
                      <input
                        value={draft.pattern}
                        placeholder="#,##0.00"
                        onChange={(e) => {
                          setNumOptions({ ...numOptions, custom: e.target.value })
                          setBase('pattern', e.target.value)
                        }}
                      />
                    </label>
                    <div
                      className="fc-custom-template-list"
                      role="listbox"
                      aria-label="Custom format templates"
                    >
                      {CUSTOM_NUMFMT_TEMPLATES.map((template) => (
                        <button
                          key={template}
                          type="button"
                          role="option"
                          aria-selected={draft.pattern === template}
                          className={`fc-custom-template-btn ${draft.pattern === template ? 'active' : ''}`}
                          onClick={() => {
                            setNumOptions({ ...numOptions, custom: template })
                            setBase('pattern', template)
                          }}
                        >
                          {template}
                        </button>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            </div>
          )}

          {tab === 'Alignment' && (
            <div className="fc-alignment-layout">
              <div className="dialog-grid">
                <label>
                  {t('dlgFcHorizontal')}
                  <Dropdown
                    ariaLabel={t('dlgFcHorizontal')}
                    value={draft.hAlign}
                    options={[
                      { value: '', label: t('dlgFcUnchanged') },
                      ...H_ALIGNMENTS.map((h) => ({
                        value: h,
                        label: H_ALIGN_KEYS[h] ? t(H_ALIGN_KEYS[h]!) : H_ALIGN_FALLBACK_LABELS[h],
                      })),
                    ]}
                    onPick={(v) => setBase('hAlign', v)}
                  />
                </label>
                <label>
                  {t('dlgFcVertical')}
                  <Dropdown
                    ariaLabel={t('dlgFcVertical')}
                    value={draft.vAlign}
                    options={[
                      { value: '', label: t('dlgFcUnchanged') },
                      ...V_ALIGNMENTS.map((v) => ({ value: v, label: t(V_ALIGN_LABELS[v]) })),
                    ]}
                    onPick={(v) => setBase('vAlign', v)}
                  />
                </label>
                <label>
                  {t('dlgFcIndent')}
                  <input
                    type="number"
                    min="0"
                    max="250"
                    value={draft.indent}
                    placeholder={t('dlgFcUnchanged')}
                    onChange={(e) => setBase('indent', e.target.value)}
                  />
                </label>
                <label>
                  Text direction
                  <Dropdown
                    ariaLabel="Text direction"
                    value={ext.textDirection}
                    options={[
                      { value: '', label: t('dlgFcUnchanged') },
                      { value: 'context', label: 'Context' },
                      { value: 'ltr', label: 'Left-to-Right' },
                      { value: 'rtl', label: 'Right-to-Left' },
                    ]}
                    onPick={(v) =>
                      setExt((prev) => ({ ...prev, textDirection: v as TextDirectionOption }))
                    }
                  />
                </label>
                <div className="fc-check-row" style={{ gridColumn: '1 / -1' }}>
                  <label className="dialog-check">
                    <input
                      type="checkbox"
                      checked={draft.wrapText === 'on'}
                      onChange={(e) => setBase('wrapText', e.target.checked ? 'on' : 'off')}
                    />
                    {t('dlgFcWrapText')}
                  </label>
                  <label className="dialog-check">
                    <input
                      type="checkbox"
                      checked={ext.shrinkToFit === 'on'}
                      onChange={(e) =>
                        setExt((prev) => ({
                          ...prev,
                          shrinkToFit: e.target.checked ? 'on' : 'off',
                        }))
                      }
                    />
                    Shrink to fit
                  </label>
                  <label className="dialog-check">
                    <input
                      type="checkbox"
                      checked={ext.mergeCells === 'on'}
                      onChange={(e) =>
                        setExt((prev) => ({
                          ...prev,
                          mergeCells: e.target.checked ? 'on' : 'off',
                        }))
                      }
                    />
                    Merge cells
                  </label>
                </div>
              </div>

              <div className="fc-orientation-card">
                <span className="fc-orientation-title">{t('dlgFcOrientation')}</span>
                <button
                  type="button"
                  className={`fc-vertical-toggle ${isVerticalText ? 'active' : ''}`}
                  aria-pressed={isVerticalText}
                  onClick={() => setBase('rotation', isVerticalText ? '0' : 'vertical')}
                >
                  Stacked Text
                </button>
                <svg
                  className="fc-angle-dial"
                  viewBox="0 0 96 104"
                  role="slider"
                  aria-label="Orientation degrees"
                  aria-valuemin={-90}
                  aria-valuemax={90}
                  aria-valuenow={rotationDegrees}
                  onClick={handleDialClick}
                >
                  <path d="M 16 10 A 42 42 0 0 1 16 94" className="fc-angle-dial-arc" />
                  {[-90, -60, -45, -30, 0, 30, 45, 60, 90].map((deg) => {
                    const rad = (-deg * Math.PI) / 180
                    const dx = 16 + Math.cos(rad) * 42
                    const dy = 52 + Math.sin(rad) * 42
                    return (
                      <circle
                        key={deg}
                        cx={dx}
                        cy={dy}
                        r={deg === rotationDegrees && !isVerticalText ? 3.5 : 2}
                        className={`fc-angle-dial-dot ${
                          deg === rotationDegrees && !isVerticalText ? 'active' : ''
                        }`}
                      />
                    )
                  })}
                  {!isVerticalText && (
                    <line
                      x1={16}
                      y1={52}
                      x2={76}
                      y2={52}
                      className="fc-angle-dial-hand"
                      style={{
                        transform: `rotate(${-rotationDegrees}deg)`,
                        transformOrigin: '16px 52px',
                      }}
                    />
                  )}
                  <text
                    x={28}
                    y={56}
                    className="fc-angle-dial-text"
                    style={
                      isVerticalText
                        ? undefined
                        : {
                            transform: `rotate(${-rotationDegrees}deg)`,
                            transformOrigin: '16px 52px',
                          }
                    }
                  >
                    Text
                  </text>
                </svg>
                <label className="fc-angle-spinner">
                  <input
                    type="number"
                    min={-90}
                    max={90}
                    value={rotationDegrees}
                    aria-label="Degrees"
                    onChange={(e) =>
                      setBase('rotation', String(clampRotationAngle(Number(e.target.value))))
                    }
                  />
                  <span>°</span>
                </label>
              </div>
            </div>
          )}

          {tab === 'Font' && (
            <div className="dialog-grid">
              <label>
                {t('dlgFcFont')}
                <Dropdown
                  ariaLabel={t('dlgFcFont')}
                  value={draft.family}
                  options={[
                    { value: '', label: t('dlgFcUnchanged') },
                    ...[
                      ...fontGroups.common,
                      ...fontGroups.system.filter((f) => !fontGroups.common.includes(f)),
                    ].map((f) => ({ value: f, label: f })),
                  ]}
                  onPick={(v) => setBase('family', v)}
                />
              </label>
              <label>
                {t('dlgFcSize')}
                <Dropdown
                  ariaLabel={t('dlgFcSize')}
                  value={draft.size}
                  options={[
                    { value: '', label: t('dlgFcUnchanged') },
                    ...sizeOptions.map((s) => ({ value: s, label: s })),
                  ]}
                  onPick={(v) => setBase('size', v)}
                />
              </label>
              {(
                [
                  ['dlgFcBold', 'bold'],
                  ['dlgFcItalic', 'italic'],
                  ['dlgFcStrikethrough', 'strike'],
                ] as const
              ).map(([labelKey, key]) => (
                <label key={key}>
                  {t(labelKey)}
                  <Dropdown
                    ariaLabel={t(labelKey)}
                    value={draft[key]}
                    options={[
                      { value: '', label: t('dlgFcUnchanged') },
                      { value: 'on', label: t('dlgFcOn') },
                      { value: 'off', label: t('dlgFcOff') },
                    ]}
                    onPick={(v) => setBase(key, v as FormatCellsDraft[typeof key])}
                  />
                </label>
              ))}
              <label>
                {t('dlgFcUnderline')}
                <Dropdown
                  ariaLabel={t('dlgFcUnderline')}
                  value={ext.underlineStyle}
                  options={[
                    { value: '', label: t('dlgFcUnchanged') },
                    { value: 'off', label: 'None' },
                    { value: 'on', label: 'Single' },
                    { value: 'double', label: 'Double' },
                    { value: 'singleAccounting', label: 'Single Accounting' },
                    { value: 'doubleAccounting', label: 'Double Accounting' },
                  ]}
                  onPick={(v) =>
                    setExt((prev) => ({ ...prev, underlineStyle: v as UnderlineOption }))
                  }
                />
              </label>
              <label>
                {t('dlgFcColor')}
                <ColorDropdown
                  label={t('dlgFcColor')}
                  value={draft.fontColor || '#000000'}
                  onPick={(hex) => {
                    if (hex) setBase('fontColor', hex)
                  }}
                />
              </label>
              <div className="fc-check-row" style={{ gridColumn: '1 / -1' }}>
                <label className="dialog-check">
                  <input
                    type="checkbox"
                    checked={ext.superscript}
                    onChange={(e) =>
                      setExt((prev) => ({
                        ...prev,
                        superscript: e.target.checked,
                        subscript: e.target.checked ? false : prev.subscript,
                      }))
                    }
                  />
                  Superscript
                </label>
                <label className="dialog-check">
                  <input
                    type="checkbox"
                    checked={ext.subscript}
                    onChange={(e) =>
                      setExt((prev) => ({
                        ...prev,
                        subscript: e.target.checked,
                        superscript: e.target.checked ? false : prev.superscript,
                      }))
                    }
                  />
                  Subscript
                </label>
              </div>
              <div className="fc-font-preview-box" aria-label="Font preview">
                <span className="fc-preview-label">Preview</span>
                <div className="fc-font-preview-sample">
                  <span
                    style={{
                      fontFamily: draft.family || undefined,
                      fontSize: draft.size ? `${Math.min(28, Number(draft.size))}px` : '14px',
                      fontWeight: draft.bold === 'on' ? 700 : 400,
                      fontStyle: draft.italic === 'on' ? 'italic' : 'normal',
                      color: draft.fontColor || undefined,
                      textDecorationLine: fontPreviewDecoration,
                      textDecorationStyle:
                        ext.underlineStyle === 'double' || ext.underlineStyle === 'doubleAccounting'
                          ? 'double'
                          : 'solid',
                      verticalAlign: ext.superscript ? 'super' : ext.subscript ? 'sub' : 'baseline',
                    }}
                  >
                    AaBbCcYyZz 123
                  </span>
                </div>
              </div>
            </div>
          )}

          {tab === 'Border' && (
            <div className="fc-border-layout">
              <div className="fc-border-controls">
                <label>
                  {t('dlgFcBorderStyle')}
                  <Dropdown
                    ariaLabel={t('dlgFcBorderStyle')}
                    value={draft.borderStyle}
                    options={BORDER_LINE_STYLES.map((style) => ({
                      value: style.value,
                      label: t(style.labelKey),
                    }))}
                    onPick={(v) => setBase('borderStyle', v)}
                  />
                </label>
                <label>
                  {t('dlgFcColor')}
                  <ColorDropdown
                    label={t('dlgFcColor')}
                    value={draft.borderColor}
                    onPick={(hex) => {
                      if (hex) setBase('borderColor', hex)
                    }}
                  />
                </label>
                <div className="fc-border-presets-row">
                  <button
                    type="button"
                    className="fc-border-preset-btn"
                    onClick={() => handleBorderPreset('none')}
                  >
                    None
                  </button>
                  <button
                    type="button"
                    className="fc-border-preset-btn"
                    onClick={() => handleBorderPreset('outline')}
                  >
                    Outline
                  </button>
                  <button
                    type="button"
                    className="fc-border-preset-btn"
                    onClick={() => handleBorderPreset('inside')}
                  >
                    Inside
                  </button>
                </div>
              </div>

              <div className="fc-border-diagram-wrap">
                <svg
                  className="fc-border-diagram"
                  viewBox="0 0 210 132"
                  role="img"
                  aria-label="Interactive border preview diagram"
                >
                  <text x="52" y="42" textAnchor="middle" className="fc-border-sample-text">
                    Text
                  </text>
                  <text x="158" y="42" textAnchor="middle" className="fc-border-sample-text">
                    Text
                  </text>
                  <text x="52" y="96" textAnchor="middle" className="fc-border-sample-text">
                    Text
                  </text>
                  <text x="158" y="96" textAnchor="middle" className="fc-border-sample-text">
                    Text
                  </text>
                  {renderEdgeLine('top', 18, 16, 192, 16)}
                  {renderEdgeLine('bottom', 18, 116, 192, 116)}
                  {renderEdgeLine('left', 18, 16, 18, 116)}
                  {renderEdgeLine('right', 192, 16, 192, 116)}
                  {renderEdgeLine('insideH', 18, 66, 192, 66)}
                  {renderEdgeLine('insideV', 105, 16, 105, 116)}
                  {renderEdgeLine('diagonalUp', 18, 116, 192, 16)}
                  {renderEdgeLine('diagonalDown', 18, 16, 192, 116)}
                </svg>

                <div className="fc-border-edge-grid">
                  {BORDER_EDGES.map((edge) => {
                    const isActive = ext.borderEdges[edge.key] !== undefined
                    return (
                      <button
                        key={edge.key}
                        type="button"
                        aria-pressed={isActive}
                        className={`fc-border-edge-btn ${isActive ? 'active' : ''}`}
                        onClick={() => handleToggleEdge(edge.key)}
                      >
                        {edge.label}
                      </button>
                    )
                  })}
                </div>
              </div>
            </div>
          )}

          {tab === 'Fill' && (
            <div className="dialog-grid">
              <div className="fc-fill-mode-row">
                <button
                  type="button"
                  className={`fc-fill-mode-btn ${ext.fillMode === 'solid' ? 'active' : ''}`}
                  onClick={() => setExt((prev) => ({ ...prev, fillMode: 'solid' }))}
                >
                  Solid / Pattern
                </button>
                <button
                  type="button"
                  className={`fc-fill-mode-btn ${ext.fillMode === 'gradient' ? 'active' : ''}`}
                  onClick={() =>
                    setExt((prev) => ({
                      ...prev,
                      fillMode: 'gradient',
                      gradientTouched: true,
                      base: { ...prev.base, noFill: false },
                    }))
                  }
                >
                  2-Color Gradient
                </button>
              </div>

              {ext.fillMode === 'solid' ? (
                <>
                  <label>
                    {t('dlgFcBackground')}
                    <ColorDropdown
                      label={t('dlgFcBackground')}
                      value={draft.fill || '#ffffff'}
                      disabled={draft.noFill}
                      onPick={(hex) => {
                        if (hex) setBase('fill', hex)
                      }}
                    />
                  </label>
                  <label>
                    Pattern Style
                    <Dropdown
                      ariaLabel="Pattern Style"
                      value={ext.patternStyle}
                      options={FILL_PATTERN_STYLES.map((p) => ({ value: p.value, label: p.label }))}
                      onPick={(v) =>
                        setExt((prev) => ({
                          ...prev,
                          patternStyle: v,
                          base: { ...prev.base, noFill: false },
                        }))
                      }
                    />
                  </label>
                  <label>
                    Pattern Color
                    <ColorDropdown
                      label="Pattern Color"
                      value={ext.patternColor}
                      disabled={draft.noFill || ext.patternStyle === 'solid'}
                      onPick={(hex) => {
                        if (hex) setExt((prev) => ({ ...prev, patternColor: hex }))
                      }}
                    />
                  </label>
                  <label className="dialog-check">
                    <input
                      type="checkbox"
                      checked={draft.noFill}
                      onChange={(e) => setBase('noFill', e.target.checked)}
                    />
                    {t('dlgFcNoFill')}
                  </label>
                </>
              ) : (
                <>
                  <label>
                    Color 1
                    <ColorDropdown
                      label="Color 1"
                      value={ext.gradientColor1}
                      onPick={(hex) => {
                        if (hex) {
                          setExt((prev) => ({
                            ...prev,
                            gradientColor1: hex,
                            gradientTouched: true,
                          }))
                        }
                      }}
                    />
                  </label>
                  <label>
                    Color 2
                    <ColorDropdown
                      label="Color 2"
                      value={ext.gradientColor2}
                      onPick={(hex) => {
                        if (hex) {
                          setExt((prev) => ({
                            ...prev,
                            gradientColor2: hex,
                            gradientTouched: true,
                          }))
                        }
                      }}
                    />
                  </label>
                  <label style={{ gridColumn: '1 / -1' }}>
                    Shading Style
                    <Dropdown
                      ariaLabel="Shading Style"
                      value={ext.gradientDirection}
                      options={GRADIENT_DIRECTIONS.map((d) => ({ value: d.value, label: d.label }))}
                      onPick={(v) =>
                        setExt((prev) => ({
                          ...prev,
                          gradientDirection: v as GradientDirection,
                          gradientTouched: true,
                        }))
                      }
                    />
                  </label>
                </>
              )}

              <div
                className="fc-fill-preview"
                aria-label="Fill preview"
                style={{
                  background: draft.noFill
                    ? 'transparent'
                    : ext.fillMode === 'gradient'
                      ? gradientCss(ext.gradientDirection, ext.gradientColor1, ext.gradientColor2)
                      : patternPreviewBackground(
                          draft.fill || '#ffffff',
                          ext.patternStyle,
                          ext.patternColor,
                        ),
                  backgroundSize:
                    !draft.noFill &&
                    ext.fillMode === 'solid' &&
                    ext.patternStyle !== 'solid' &&
                    ext.patternStyle.includes('Gray')
                      ? '4px 4px'
                      : undefined,
                }}
              />
            </div>
          )}

          {tab === 'Protection' && (
            <div className="dialog-grid">
              <label>
                {t('dlgFcLocked')}
                <Dropdown
                  ariaLabel={t('dlgFcLocked')}
                  value={draft.locked}
                  options={[
                    { value: '', label: t('dlgFcUnchanged') },
                    { value: 'on', label: t('dlgFcOn') },
                    { value: 'off', label: t('dlgFcOff') },
                  ]}
                  onPick={(v) => setBase('locked', v as FormatCellsDraft['locked'])}
                />
              </label>
              <label>
                {t('dlgFcHidden')}
                <Dropdown
                  ariaLabel={t('dlgFcHidden')}
                  value={draft.hidden}
                  options={[
                    { value: '', label: t('dlgFcUnchanged') },
                    { value: 'on', label: t('dlgFcOn') },
                    { value: 'off', label: t('dlgFcOff') },
                  ]}
                  onPick={(v) => setBase('hidden', v as FormatCellsDraft['hidden'])}
                />
              </label>
              <p className="dialog-note">{t('dlgFcProtectionNote')}</p>
            </div>
          )}
        </section>
        <footer className="dialog-actions">
          <button type="button" className="secondary" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary-action" onClick={handleApply}>
            {t('dlgOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}
