import type { StyleDisplay, StyleInfo } from '@genoffice/docx-engine'
import { useI18n, type StringKey } from '../i18n/locale'
import { useMeasurement } from '../use-measurement'
import { useModalKeys } from './modal-keys'
import { FALLBACK_STYLES } from '../style-gallery'
import type { RibbonFormatState } from './ribbon-format-state'
import './RevealFormattingDialog.css'

const ALIGN_LABELS: Record<string, StringKey> = {
  left: 'appAlignLeft',
  center: 'appAlignCenter',
  right: 'appAlignRight',
  justify: 'appAlignJustify',
  distribute: 'ribbonDistributed',
}

/** the font style as the Font dialog names it */
export function fontStyleKey(format: Pick<RibbonFormatState, 'bold' | 'italic'>): StringKey {
  if (format.bold && format.italic) return 'appFontBoldItalic'
  if (format.bold) return 'appFontBold'
  return format.italic ? 'appFontItalic' : 'appFontRegular'
}

/** a style's name: the document's, else the built-in one's, else its id (a file without styles.xml) */
export function revealedStyleName(
  styleId: string,
  styles: ReadonlyMap<string, { name: string }> | null | undefined,
): string {
  return styles?.get(styleId)?.name ?? FALLBACK_STYLES.get(styleId)?.name ?? styleId
}

/** the formatting at the caret as label and value pairs: the font, then the paragraph */
export function revealedFormatting(
  format: RibbonFormatState,
  styleName: string,
  length: (twips: number) => string,
): {
  font: Array<[StringKey, string | StringKey[]]>
  paragraph: Array<[StringKey, string | StringKey[]]>
} {
  const align = format.align ?? (format.bidi ? 'right' : 'left')
  return {
    font: [
      ['appFontDialogTitle', format.fontFamily],
      ['appFontSizeLabel', `${format.fontSizePt} pt`],
      ['appFontStyleLabel', [fontStyleKey(format)]],
      ...(format.underline ? ([['appUnderline', '✓']] as Array<[StringKey, string]>) : []),
      ...(format.textColor
        ? ([['appFontColor', `#${format.textColor}`]] as Array<[StringKey, string]>)
        : []),
    ],
    paragraph: [
      ['ribbonPbStyle', styleName],
      ['appAlignment', [ALIGN_LABELS[align] ?? 'appAlignLeft']],
      ['appIndentLeft', length(format.indentLeft)],
      ['appIndentRight', length(format.indentRight)],
      ['appSpaceBefore', `${format.spaceBefore / 20} pt`],
      ['appSpaceAfter', `${format.spaceAfter / 20} pt`],
      ...(format.lineSpacing
        ? ([['appLineSpacingLabel', `${format.lineSpacing}`]] as Array<[StringKey, string]>)
        : []),
    ],
  }
}

export interface InspectorPropRow {
  key: string
  label: string
  value: string
}

export interface LayeredFormatting {
  paragraphStyle: {
    styleId: string | null
    name: string
    props: InspectorPropRow[]
  }
  directParagraph: {
    props: InspectorPropRow[]
    hasDirect: boolean
  }
  characterStyle: {
    styleId: string | null
    name: string
    props: InspectorPropRow[]
  }
  directText: {
    props: InspectorPropRow[]
    hasDirect: boolean
  }
}

export interface LayeredFormattingOptions {
  styles?: ReadonlyMap<string, StyleInfo> | null
  charStyleName?: string | null
  translate?: (key: StringKey) => string
}

const normHex = (v: string | null | undefined): string | null => {
  if (!v || v === 'auto') return null
  return v.replace(/^#/, '').toUpperCase()
}

const normFont = (v: string | null | undefined): string => (v ?? '').trim().toLowerCase()

function styleDisplayRunProps(
  d: StyleDisplay | undefined,
  label: (k: StringKey, fallback: string) => string,
): InspectorPropRow[] {
  if (!d) return []
  const rows: InspectorPropRow[] = []
  const font = d.fontAscii ?? d.font
  if (font) rows.push({ key: 'font', label: label('appFontDialogTitle', 'Font'), value: font })
  if (d.sizeHalfPoints !== undefined) {
    rows.push({
      key: 'size',
      label: label('appFontSizeLabel', 'Size'),
      value: `${d.sizeHalfPoints / 2} pt`,
    })
  }
  if (d.bold) rows.push({ key: 'bold', label: label('appFontBold', 'Bold'), value: '✓' })
  if (d.italic) rows.push({ key: 'italic', label: label('appFontItalic', 'Italic'), value: '✓' })
  if (d.underline)
    rows.push({ key: 'underline', label: label('appUnderline', 'Underline'), value: '✓' })
  if (d.strike)
    rows.push({ key: 'strike', label: label('appStrikethrough', 'Strikethrough'), value: '✓' })
  if (d.caps === 'all')
    rows.push({ key: 'caps', label: label('appAllCaps', 'All caps'), value: '✓' })
  else if (d.caps === 'small')
    rows.push({ key: 'smallCaps', label: label('appSmallCaps', 'Small caps'), value: '✓' })
  const color = normHex(d.color)
  if (color) rows.push({ key: 'color', label: label('appFontColor', 'Color'), value: `#${color}` })
  if (d.shading) rows.push({ key: 'shading', label: 'Shading', value: `#${normHex(d.shading)}` })
  return rows
}

function styleDisplayParaProps(
  d: StyleDisplay | undefined,
  length: (twips: number) => string,
  label: (k: StringKey, fallback: string) => string,
): InspectorPropRow[] {
  if (!d) return []
  const rows: InspectorPropRow[] = []
  if (d.align) {
    const ak = ALIGN_LABELS[d.align]
    rows.push({
      key: 'align',
      label: label('appAlignment', 'Alignment'),
      value: ak ? label(ak, d.align) : d.align,
    })
  }
  if (d.indentLeftTwips) {
    rows.push({
      key: 'indentLeft',
      label: label('appIndentLeft', 'Left indent'),
      value: length(d.indentLeftTwips),
    })
  }
  if (d.indentRightTwips) {
    rows.push({
      key: 'indentRight',
      label: label('appIndentRight', 'Right indent'),
      value: length(d.indentRightTwips),
    })
  }
  if (d.indentFirstLineTwips) {
    rows.push({
      key: 'firstLine',
      label:
        d.indentFirstLineTwips < 0
          ? 'Hanging indent'
          : label('appIndentFirstLine', 'First line indent'),
      value: length(Math.abs(d.indentFirstLineTwips)),
    })
  }
  if (d.spaceBeforeTwips !== undefined) {
    rows.push({
      key: 'spaceBefore',
      label: label('appSpaceBefore', 'Space before'),
      value: `${d.spaceBeforeTwips / 20} pt`,
    })
  }
  if (d.spaceAfterTwips !== undefined) {
    rows.push({
      key: 'spaceAfter',
      label: label('appSpaceAfter', 'Space after'),
      value: `${d.spaceAfterTwips / 20} pt`,
    })
  }
  if (d.lineSpacing !== undefined) {
    rows.push({
      key: 'lineSpacing',
      label: label('appLineSpacingLabel', 'Line spacing'),
      value: `${d.lineSpacing}`,
    })
  }
  if (d.keepNext)
    rows.push({
      key: 'keepNext',
      label: label('appParaKeepWithNext', 'Keep with next'),
      value: '✓',
    })
  if (d.keepLines)
    rows.push({
      key: 'keepLines',
      label: label('appParaKeepLines', 'Keep lines together'),
      value: '✓',
    })
  const shading = normHex(d.shadingFill)
  if (shading) rows.push({ key: 'shadingFill', label: 'Shading', value: `#${shading}` })
  return rows
}

/**
 * Separate formatting at the caret into Word's 4 Style Inspector layers:
 * 1. Paragraph Style
 * 2. Direct Paragraph Formatting (paragraph overrides over the paragraph style)
 * 3. Character Style
 * 4. Direct Text Formatting (run overrides over paragraph + character styles)
 */
export function layeredFormatting(
  format: RibbonFormatState,
  styleName: string,
  length: (twips: number) => string,
  opts: LayeredFormattingOptions = {},
): LayeredFormatting {
  const label = (key: StringKey, fallback: string): string =>
    opts.translate ? opts.translate(key) : fallback

  const styles = opts.styles
  const paraStyleId = format.paraStyleId ?? null
  const paraInfo =
    (paraStyleId ? styles?.get(paraStyleId) : undefined) ??
    (styles ? [...styles.values()].find((s) => s.isDefault && s.type === 'paragraph') : undefined)
  const pd = paraInfo?.display

  const charStyleId = format.charStyleId ?? null
  const charInfo = charStyleId ? styles?.get(charStyleId) : undefined
  const cd = charInfo?.display
  const charStyleName =
    opts.charStyleName ??
    (charStyleId ? revealedStyleName(charStyleId, styles) : 'Default Paragraph Font')

  // Layer 1: Paragraph Style
  const paraStyleProps: InspectorPropRow[] = [
    ...styleDisplayRunProps(pd, label),
    ...styleDisplayParaProps(pd, length, label),
  ]
  if (paraStyleProps.length === 0) {
    const baseAlign = pd?.align ?? (format.bidi ? 'right' : 'left')
    const alignKey = ALIGN_LABELS[baseAlign]
    if (format.fontFamily) {
      paraStyleProps.push({
        key: 'font',
        label: label('appFontDialogTitle', 'Font'),
        value: format.fontFamily,
      })
    }
    paraStyleProps.push({
      key: 'size',
      label: label('appFontSizeLabel', 'Size'),
      value: `${format.fontSizePt} pt`,
    })
    paraStyleProps.push({
      key: 'align',
      label: label('appAlignment', 'Alignment'),
      value: alignKey ? label(alignKey, baseAlign) : baseAlign,
    })
  }

  // Layer 2: Direct Paragraph Formatting (overrides over paragraph style)
  const directParaProps: InspectorPropRow[] = []
  const effAlign = format.align ?? (format.bidi ? 'right' : 'left')
  const baseAlign = pd?.align ?? (format.bidi ? 'right' : 'left')
  if (format.align && effAlign !== baseAlign) {
    const ak = ALIGN_LABELS[effAlign]
    directParaProps.push({
      key: 'align',
      label: label('appAlignment', 'Alignment'),
      value: ak ? label(ak, effAlign) : effAlign,
    })
  }
  const baseIndentL = pd?.indentLeftTwips ?? 0
  if (format.indentLeft !== baseIndentL) {
    directParaProps.push({
      key: 'indentLeft',
      label: label('appIndentLeft', 'Left indent'),
      value: length(format.indentLeft),
    })
  }
  const baseIndentR = pd?.indentRightTwips ?? 0
  if (format.indentRight !== baseIndentR) {
    directParaProps.push({
      key: 'indentRight',
      label: label('appIndentRight', 'Right indent'),
      value: length(format.indentRight),
    })
  }
  const baseBefore = pd?.spaceBeforeTwips ?? 0
  if (format.spaceBefore !== baseBefore) {
    directParaProps.push({
      key: 'spaceBefore',
      label: label('appSpaceBefore', 'Space before'),
      value: `${format.spaceBefore / 20} pt`,
    })
  }
  const baseAfter = pd?.spaceAfterTwips ?? 0
  if (format.spaceAfter !== baseAfter) {
    directParaProps.push({
      key: 'spaceAfter',
      label: label('appSpaceAfter', 'Space after'),
      value: `${format.spaceAfter / 20} pt`,
    })
  }
  if (format.lineSpacing !== null && format.lineSpacing !== (pd?.lineSpacing ?? null)) {
    directParaProps.push({
      key: 'lineSpacing',
      label: label('appLineSpacingLabel', 'Line spacing'),
      value: `${format.lineSpacing}`,
    })
  }
  const effParaShading = normHex(format.shadingFill)
  const baseParaShading = normHex(pd?.shadingFill)
  if (effParaShading && effParaShading !== baseParaShading) {
    directParaProps.push({
      key: 'shadingFill',
      label: 'Shading',
      value: `#${effParaShading}`,
    })
  }
  if (format.paraBorders && !pd?.borderSides) {
    directParaProps.push({
      key: 'paraBorders',
      label: 'Borders',
      value: 'Custom',
    })
  }

  // Layer 3: Character Style
  const charStyleProps: InspectorPropRow[] = charStyleId ? styleDisplayRunProps(cd, label) : []

  // Layer 4: Direct Text Formatting (overrides over merged paragraph + character style)
  const directTextProps: InspectorPropRow[] = []
  const baseFont = cd?.fontAscii ?? cd?.font ?? pd?.fontAscii ?? pd?.font ?? null
  if (baseFont && format.fontFamily && normFont(format.fontFamily) !== normFont(baseFont)) {
    directTextProps.push({
      key: 'font',
      label: label('appFontDialogTitle', 'Font'),
      value: format.fontFamily,
    })
  }
  const baseSizeHalf = cd?.sizeHalfPoints ?? pd?.sizeHalfPoints
  if (baseSizeHalf !== undefined && Math.abs(format.fontSizePt * 2 - baseSizeHalf) > 0.01) {
    directTextProps.push({
      key: 'size',
      label: label('appFontSizeLabel', 'Size'),
      value: `${format.fontSizePt} pt`,
    })
  }
  const baseBold = cd?.bold ?? pd?.bold ?? false
  if (format.bold !== baseBold) {
    directTextProps.push({
      key: 'bold',
      label: label('appFontBold', 'Bold'),
      value: format.bold ? '✓' : 'Off',
    })
  }
  const baseItalic = cd?.italic ?? pd?.italic ?? false
  if (format.italic !== baseItalic) {
    directTextProps.push({
      key: 'italic',
      label: label('appFontItalic', 'Italic'),
      value: format.italic ? '✓' : 'Off',
    })
  }
  const baseUnderline = cd?.underline ?? pd?.underline ?? false
  if (format.underline !== baseUnderline) {
    directTextProps.push({
      key: 'underline',
      label: label('appUnderline', 'Underline'),
      value: format.underline ? '✓' : 'Off',
    })
  }
  const baseStrike = cd?.strike ?? pd?.strike ?? false
  if (format.strike !== baseStrike) {
    directTextProps.push({
      key: 'strike',
      label: label('appStrikethrough', 'Strikethrough'),
      value: format.strike ? '✓' : 'Off',
    })
  }
  if (format.vertAlign) {
    directTextProps.push({
      key: 'vertAlign',
      label: 'Position',
      value: format.vertAlign === 'superscript' ? 'Superscript' : 'Subscript',
    })
  }
  const effColor = normHex(format.textColor)
  const baseColor = normHex(cd?.color ?? pd?.color)
  if (effColor && effColor !== baseColor) {
    directTextProps.push({
      key: 'color',
      label: label('appFontColor', 'Color'),
      value: `#${effColor}`,
    })
  }
  if (format.highlight) {
    directTextProps.push({
      key: 'highlight',
      label: 'Highlight',
      value: format.highlight,
    })
  }
  if (format.charShading && !cd?.shading && !pd?.shading) {
    directTextProps.push({ key: 'charShading', label: 'Character shading', value: '✓' })
  }
  if (format.charBorder && !cd?.bdr && !pd?.bdr) {
    directTextProps.push({ key: 'charBorder', label: 'Character border', value: '✓' })
  }

  return {
    paragraphStyle: {
      styleId: paraStyleId,
      name: styleName,
      props: paraStyleProps,
    },
    directParagraph: {
      props: directParaProps,
      hasDirect: directParaProps.length > 0,
    },
    characterStyle: {
      styleId: charStyleId,
      name: charStyleName,
      props: charStyleProps,
    },
    directText: {
      props: directTextProps,
      hasDirect: directTextProps.length > 0,
    },
  }
}

export interface RevealFormattingDialogProps {
  format: RibbonFormatState
  /** the name of the paragraph's style, as the Styles gallery shows it */
  styleName: string
  onClose: () => void
  /** Optional document style map for exact style-vs-direct diffing */
  styles?: ReadonlyMap<string, StyleInfo> | null
  /** Optional character style display name */
  charStyleName?: string | null
  /** Clear direct paragraph formatting (Word Ctrl+Q) */
  onClearDirectParagraph?: () => void
  /** Clear direct character formatting (Word Ctrl+Space) */
  onClearDirectCharacter?: () => void
  /** Quick link to open Font dialog */
  onEditFont?: () => void
  /** Quick link to open Paragraph dialog */
  onEditParagraph?: () => void
  /** Quick link to open Modify Style for a style id */
  onModifyStyle?: (styleId: string | null) => void
}

/** Word's Style Inspector & Reveal Formatting: 4-layer breakdown with clear actions and edit links */
export function RevealFormattingDialog({
  format,
  styleName,
  onClose,
  styles,
  charStyleName,
  onClearDirectParagraph,
  onClearDirectCharacter,
  onEditFont,
  onEditParagraph,
  onModifyStyle,
}: RevealFormattingDialogProps) {
  const { t } = useI18n()
  const measure = useMeasurement()
  const keys = useModalKeys(onClose)
  const layers = layeredFormatting(format, styleName, measure.format, {
    styles,
    charStyleName,
    translate: t,
  })

  const renderRows = (list: InspectorPropRow[], emptyText: string) =>
    list.length > 0 ? (
      list.map((row) => (
        <div key={row.key} className="reveal-formatting-row">
          <span>{row.label}</span>
          <span>{row.value}</span>
        </div>
      ))
    ) : (
      <div className="reveal-empty-note">{emptyText}</div>
    )

  const hasQuickLinks = !!(onEditFont || onEditParagraph || onModifyStyle)

  return (
    <div
      className="modal-backdrop"
      ref={keys.ref}
      onKeyDown={keys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal gs-form tco-dialog hlc-dialog reveal-formatting-dialog">
        <h2>{t('ribbonRevealFormatting')}</h2>

        <div className="reveal-inspector-layers">
          {/* Layer 1: Paragraph Style */}
          <section className="reveal-layer-card" data-layer="paragraph-style">
            <div className="reveal-layer-header">
              <div className="reveal-layer-title-group">
                <span className="reveal-layer-title">Paragraph Style</span>
                <span className="reveal-style-badge">{layers.paragraphStyle.name}</span>
              </div>
            </div>
            {renderRows(layers.paragraphStyle.props, 'Inherited defaults')}
          </section>

          {/* Layer 2: Direct Paragraph Formatting */}
          <section className="reveal-layer-card" data-layer="direct-paragraph">
            <div className="reveal-layer-header">
              <span className="reveal-layer-title">Direct Paragraph Formatting</span>
              <button
                type="button"
                className="reveal-clear-btn"
                title="Clear Direct Paragraph Formatting (Ctrl+Q)"
                disabled={!onClearDirectParagraph || !layers.directParagraph.hasDirect}
                onClick={() => onClearDirectParagraph?.()}
              >
                <span>Clear Direct Paragraph Formatting</span>
                <kbd className="reveal-kbd">Ctrl+Q</kbd>
              </button>
            </div>
            {renderRows(layers.directParagraph.props, 'None')}
          </section>

          {/* Layer 3: Character Style */}
          <section className="reveal-layer-card" data-layer="character-style">
            <div className="reveal-layer-header">
              <div className="reveal-layer-title-group">
                <span className="reveal-layer-title">Character Style</span>
                <span className="reveal-style-badge">{layers.characterStyle.name}</span>
              </div>
            </div>
            {renderRows(layers.characterStyle.props, 'Inherits from paragraph style')}
          </section>

          {/* Layer 4: Direct Text Formatting */}
          <section className="reveal-layer-card" data-layer="direct-text">
            <div className="reveal-layer-header">
              <span className="reveal-layer-title">Direct Text Formatting</span>
              <button
                type="button"
                className="reveal-clear-btn"
                title="Clear Direct Character Formatting (Ctrl+Space)"
                disabled={!onClearDirectCharacter || !layers.directText.hasDirect}
                onClick={() => onClearDirectCharacter?.()}
              >
                <span>Clear Direct Character Formatting</span>
                <kbd className="reveal-kbd">Ctrl+Space</kbd>
              </button>
            </div>
            {renderRows(layers.directText.props, 'None')}
          </section>
        </div>

        {hasQuickLinks && (
          <div className="reveal-quick-links">
            {onEditFont && (
              <button type="button" className="reveal-quick-link" onClick={onEditFont}>
                Font…
              </button>
            )}
            {onEditParagraph && (
              <button type="button" className="reveal-quick-link" onClick={onEditParagraph}>
                Paragraph…
              </button>
            )}
            {onModifyStyle && (
              <button
                type="button"
                className="reveal-quick-link"
                onClick={() => onModifyStyle(layers.paragraphStyle.styleId)}
              >
                Modify Style…
              </button>
            )}
          </div>
        )}

        <div className="modal-actions">
          <span />
          <div className="tco-actions-right">
            <button type="button" className="primary" onClick={onClose}>
              {t('ribbonClose')}
            </button>
          </div>
        </div>
      </div>
    </div>
  )
}
