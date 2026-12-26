import { useMemo, useState, type CSSProperties } from 'react'
import type {
  StyleInfo,
  StyleParaProps,
  StyleRunProps,
  StyleUpsert,
  TabStop,
} from '@mifolio/docx-engine'
import { useI18n } from '../i18n/locale'
import { fontFamiliesFor } from '../font-list'
import { cssFontFamily } from '../text-layout/font-rules'
import { styleLabel, type StyleMap } from '../style-gallery'
import { useModalKeys } from './modal-keys'
import { MotionCaret, SmoothCollapse, useDocsPresence } from './motion-helpers'
import { SpringTrack } from './SpringTrack'
import './StyleDialog.css'

type Align = NonNullable<StyleParaProps['align']>
const ALIGNS: Align[] = ['left', 'center', 'right', 'justify']
const LINE_SPACINGS = [1, 1.15, 1.5, 2, 2.5, 3]
type TabAlign = Exclude<TabStop['val'], 'clear'>
const TAB_ALIGNS: TabAlign[] = ['left', 'center', 'right', 'decimal', 'bar']
const TAB_LEADERS: Array<'none' | 'dot' | 'hyphen' | 'underscore'> = [
  'none',
  'dot',
  'hyphen',
  'underscore',
]

export type StyleDialogType = 'paragraph' | 'character' | 'linked' | 'table'
export type IndentSpecial = 'none' | 'firstLine' | 'hanging'
export type StyleBorderPreset = 'none' | 'box' | 'bottom' | 'topBottom'
export type FormatSection = 'paragraph' | 'tabs' | 'borders' | 'numbering'

/** Extended StyleUpsert carrying Linked, Automatically Update and Borders/Shading metadata */
export interface StyleDialogUpsert extends StyleUpsert {
  /** True when the style is a Linked (paragraph and character) style */
  linked?: boolean
  /** Word w:autoRedefine (Automatically update style from direct edits) */
  autoRedefine?: boolean
  /** Optional style-level borders and shading captured by the Borders & Shading sub-section */
  bordersShading?: {
    borderStyle: StyleBorderPreset
    borderColor?: string
    shadingFill?: string
  }
}

/** The formatting the dialog edits; `undefined` / `null` = the style does not set it */
export interface StyleFormValues {
  name: string
  type: StyleDialogType
  basedOn: string | null
  /** Style for following paragraph (w:next); null = same style / unset */
  next?: string | null
  /** Automatically update style (w:autoRedefine) */
  autoRedefine?: boolean
  font: string
  /** East Asian face (w:rFonts w:eastAsia); empty = the style does not set one */
  eastAsiaFont: string
  sizePt: number | null
  bold: boolean
  italic: boolean
  underline?: boolean
  strike?: boolean
  allCaps?: boolean
  smallCaps?: boolean
  /** hex without '#'; empty = automatic */
  color: string
  align: Align | null
  spaceBeforePt: number | null
  spaceAfterPt: number | null
  lineSpacing: number | null
  indentLeftPt?: number | null
  indentRightPt?: number | null
  indentSpecial?: IndentSpecial
  indentSpecialPt?: number | null
  keepNext?: boolean
  keepLines?: boolean
  widowControl?: boolean
  tabStops?: TabStop[]
  borderStyle?: StyleBorderPreset
  /** hex without '#' */
  borderColor?: string
  /** hex without '#'; empty = no fill */
  shadingFill?: string
  /** Linked numbering id (e.g. 'bullet', 'decimal', numeric id, or null for none) */
  numId?: string | null
  /** Numbering indent level (0-8) */
  numLevel?: number
}

type Field = keyof StyleFormValues

const toPt = (twips: number | undefined): number | null =>
  twips === undefined ? null : Math.round((twips / 20) * 10) / 10

const hasParagraphFormatting = (type: StyleDialogType): boolean =>
  type === 'paragraph' || type === 'linked' || type === 'table'

const hasFollowingParagraph = (type: StyleDialogType): boolean =>
  type === 'paragraph' || type === 'linked'

function inferBorderPreset(info: StyleInfo): { preset: StyleBorderPreset; color: string } {
  const sides = info.display?.borderSides
  if (!sides) return { preset: 'none', color: '' }
  const hasTop = !!sides.t && !sides.t.none
  const hasBottom = !!sides.b && !sides.b.none
  const hasLeft = !!sides.l && !sides.l.none
  const hasRight = !!sides.r && !sides.r.none
  const color = (sides.b?.color ?? sides.t?.color ?? sides.l?.color ?? sides.r?.color ?? '')
    .replace(/^#/, '')
    .toUpperCase()
  if (hasTop && hasBottom && hasLeft && hasRight) return { preset: 'box', color }
  if (hasTop && hasBottom) return { preset: 'topBottom', color }
  if (hasBottom) return { preset: 'bottom', color }
  return { preset: 'none', color: '' }
}

/** Initial form state from a style's resolved display (modify) */
export function formValuesOf(info: StyleInfo): StyleFormValues {
  const d = info.display ?? {}
  const firstLine = d.indentFirstLineTwips
  let indentSpecial: IndentSpecial = 'none'
  let indentSpecialPt: number | null = null
  if (typeof firstLine === 'number' && firstLine > 0) {
    indentSpecial = 'firstLine'
    indentSpecialPt = toPt(firstLine)
  } else if (typeof firstLine === 'number' && firstLine < 0) {
    indentSpecial = 'hanging'
    indentSpecialPt = toPt(Math.abs(firstLine))
  }
  const borders = inferBorderPreset(info)
  const numPr = info.numPr && info.numPr !== 'none' ? info.numPr : null
  const styleType: StyleDialogType =
    info.type === 'character' ? 'character' : info.type === 'table' ? 'table' : 'paragraph'

  return {
    name: info.name,
    type: styleType,
    basedOn: info.basedOn ?? null,
    next: null,
    autoRedefine: false,
    font: d.fontAscii ?? d.font ?? '',
    eastAsiaFont: d.eastAsiaFont ?? '',
    sizePt: d.sizeHalfPoints !== undefined ? d.sizeHalfPoints / 2 : null,
    bold: !!d.bold,
    italic: !!d.italic,
    underline: !!d.underline,
    strike: !!d.strike,
    allCaps: d.caps === 'all',
    smallCaps: d.caps === 'small',
    color: d.color && d.color !== 'auto' ? d.color.toUpperCase() : '',
    align: d.align && d.align !== 'distribute' ? d.align : null,
    spaceBeforePt: toPt(d.spaceBeforeTwips),
    spaceAfterPt: toPt(d.spaceAfterTwips),
    lineSpacing: d.lineSpacing ?? null,
    indentLeftPt: toPt(d.indentLeftTwips),
    indentRightPt: toPt(d.indentRightTwips),
    indentSpecial,
    indentSpecialPt,
    keepNext: !!d.keepNext,
    keepLines: !!d.keepLines,
    widowControl: d.widowControl ?? true,
    tabStops: d.tabStops ? d.tabStops.map((ts) => ({ ...ts })) : [],
    borderStyle: borders.preset,
    borderColor: borders.color,
    shadingFill: d.shadingFill && d.shadingFill !== 'auto' ? d.shadingFill.toUpperCase() : '',
    numId: numPr?.numId ?? null,
    numLevel: numPr?.ilvl ?? 0,
  }
}

/** Word writes the id as the name without spaces; ids must stay ASCII and unique */
export function styleIdFor(name: string, taken: (id: string) => boolean): string {
  const base = name.replace(/[^A-Za-z0-9_-]/g, '') || 'Style'
  let id = base
  for (let n = 1; taken(id); n++) id = `${base}${n}`
  return id
}

/** The w:style patch for the fields the user changed (or every field for a new style) */
export function upsertFromForm(
  styleId: string,
  values: StyleFormValues,
  touched: ReadonlySet<Field> | 'all',
  creating: boolean,
): StyleDialogUpsert {
  const has = (f: Field) => touched === 'all' || touched.has(f)
  const up: StyleDialogUpsert = { styleId }
  if (creating) {
    up.type = values.type === 'linked' ? 'paragraph' : values.type
    if (values.type === 'linked') up.linked = true
  } else if (values.type === 'linked') {
    up.linked = true
  }
  if (has('name')) up.name = values.name.trim()
  if (has('basedOn')) up.basedOn = values.basedOn
  if (hasFollowingParagraph(values.type) && has('next')) {
    up.next = values.next ?? null
  }
  if (has('autoRedefine') && values.autoRedefine !== undefined) {
    up.autoRedefine = values.autoRedefine
  }

  const rPr: StyleRunProps = {}
  if (has('font')) rPr.font = values.font.trim() || null
  if (has('eastAsiaFont')) rPr.eastAsiaFont = values.eastAsiaFont.trim() || null
  if (has('sizePt')) rPr.sizeHalfPoints = values.sizePt ? Math.round(values.sizePt * 2) : null
  if (has('bold')) rPr.bold = values.bold
  if (has('italic')) rPr.italic = values.italic
  if (has('underline') && values.underline !== undefined) rPr.underline = values.underline
  if (has('strike') && values.strike !== undefined) rPr.strike = values.strike
  if (has('allCaps') && values.allCaps !== undefined) rPr.caps = values.allCaps
  if (has('smallCaps') && values.smallCaps !== undefined) rPr.smallCaps = values.smallCaps
  if (has('color')) rPr.color = values.color || null
  if (Object.keys(rPr).length) up.rPr = rPr

  if (hasParagraphFormatting(values.type)) {
    const pPr: StyleParaProps = {}
    if (has('align')) pPr.align = values.align
    if (has('spaceBeforePt'))
      pPr.spaceBeforeTwips =
        values.spaceBeforePt === null ? null : Math.round(values.spaceBeforePt * 20)
    if (has('spaceAfterPt'))
      pPr.spaceAfterTwips =
        values.spaceAfterPt === null ? null : Math.round(values.spaceAfterPt * 20)
    if (has('lineSpacing')) pPr.lineSpacing = values.lineSpacing
    if (has('indentLeftPt') && values.indentLeftPt !== undefined) {
      pPr.indentLeftTwips =
        values.indentLeftPt === null ? null : Math.round(values.indentLeftPt * 20)
    }
    if (has('indentRightPt') && values.indentRightPt !== undefined) {
      pPr.indentRightTwips =
        values.indentRightPt === null ? null : Math.round(values.indentRightPt * 20)
    }
    if (has('indentSpecial') || has('indentSpecialPt')) {
      const special = values.indentSpecial ?? 'none'
      const specialPt = values.indentSpecialPt ?? null
      if (special === 'none' || specialPt === null || specialPt <= 0) {
        if (values.indentSpecial !== undefined || values.indentSpecialPt !== undefined) {
          pPr.firstLineTwips = null
        }
      } else {
        const twips = Math.round(specialPt * 20)
        pPr.firstLineTwips = special === 'hanging' ? -twips : twips
      }
    }
    if (has('keepNext') && values.keepNext !== undefined) pPr.keepNext = values.keepNext
    if (has('keepLines') && values.keepLines !== undefined) pPr.keepLines = values.keepLines
    if (has('widowControl') && values.widowControl !== undefined)
      pPr.widowControl = values.widowControl
    if (has('tabStops') && values.tabStops !== undefined) {
      pPr.tabStops = values.tabStops.length > 0 ? values.tabStops : null
    }
    if (has('numId') || has('numLevel')) {
      if (values.numId !== undefined) {
        pPr.numPr = values.numId
          ? { numId: values.numId, ilvl: Math.max(0, Math.min(8, values.numLevel ?? 0)) }
          : null
      }
    }
    if (Object.keys(pPr).length) up.pPr = pPr
  }

  if (has('borderStyle') || has('borderColor') || has('shadingFill')) {
    const borderStyle = values.borderStyle ?? 'none'
    const shadingFill = values.shadingFill || undefined
    if (borderStyle !== 'none' || shadingFill || touched !== 'all') {
      up.bordersShading = {
        borderStyle,
        ...(values.borderColor ? { borderColor: values.borderColor } : {}),
        ...(shadingFill ? { shadingFill } : {}),
      }
    }
  }

  return up
}

interface Props {
  /** null = new style */
  target: StyleInfo | null
  initial: StyleFormValues
  styles: StyleMap
  /** definitions queued for the save that the live map may not show yet */
  pending: Readonly<Record<string, StyleUpsert>>
  onSubmit: (up: StyleDialogUpsert) => void
  onClose: () => void
}

/** Word's Modify Style / New Style dialog with full paragraph, character, linked and table options */
export function StyleDialog({ target, initial, styles, pending, onSubmit, onClose }: Props) {
  const { t, lang } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const [values, setValues] = useState<StyleFormValues>(() => ({
    next: null,
    autoRedefine: false,
    underline: false,
    strike: false,
    allCaps: false,
    smallCaps: false,
    indentLeftPt: null,
    indentRightPt: null,
    indentSpecial: 'none',
    indentSpecialPt: null,
    keepNext: false,
    keepLines: false,
    widowControl: true,
    tabStops: [],
    borderStyle: 'none',
    borderColor: '',
    shadingFill: '',
    numId: null,
    numLevel: 0,
    ...initial,
  }))
  const [touched, setTouched] = useState<Set<Field>>(() => new Set())
  const [formatMenuOpen, setFormatMenuOpen] = useState(false)
  const formatMenuPresence = useDocsPresence(formatMenuOpen)
  const [activeFormatSection, setActiveFormatSection] = useState<FormatSection | null>(null)
  const [newTabPosPt, setNewTabPosPt] = useState('36')
  const [newTabAlign, setNewTabAlign] = useState<TabAlign>('left')
  const [newTabLeader, setNewTabLeader] = useState<'none' | 'dot' | 'hyphen' | 'underscore'>('none')

  const set = <F extends Field>(f: F, v: StyleFormValues[F]) => {
    setValues((prev) => ({ ...prev, [f]: v }))
    setTouched((prev) => new Set(prev).add(f))
  }
  const creating = target === null
  const fontList = (picked: string) => {
    const list = [...fontFamiliesFor(lang)]
    if (picked && !list.includes(picked)) list.unshift(picked)
    return list
  }
  const fonts = useMemo(() => fontList(values.font), [lang, values.font])
  const eastAsiaFonts = useMemo(() => fontList(values.eastAsiaFont), [lang, values.eastAsiaFont])
  const baseFilterType = values.type === 'linked' ? 'paragraph' : values.type
  const bases = useMemo(
    () =>
      [...styles.values()].filter(
        (s) => s.type === baseFilterType && !s.linkedCharShell && s.styleId !== target?.styleId,
      ),
    [styles, baseFilterType, target],
  )
  const followingStyles = useMemo(
    () => [...styles.values()].filter((s) => s.type === 'paragraph' && !s.linkedCharShell),
    [styles],
  )

  const name = values.name.trim()
  const lower = name.toLowerCase()
  const nameTaken =
    !!name &&
    ([...styles.values()].some(
      (s) => s.styleId !== target?.styleId && s.name.toLowerCase() === lower,
    ) ||
      Object.values(pending).some(
        (up) =>
          !up.remove &&
          up.styleId !== target?.styleId &&
          (up.name ?? styles.get(up.styleId)?.name ?? up.styleId).toLowerCase() === lower,
      ))
  const canSubmit = !!name && !nameTaken
  const submit = () => {
    if (!canSubmit) return
    const id = creating
      ? styleIdFor(name, (candidate) => styles.has(candidate) || candidate in pending)
      : target.styleId
    onSubmit(upsertFromForm(id, values, creating ? 'all' : touched, creating))
  }

  const textDecorations = [values.underline ? 'underline' : '', values.strike ? 'line-through' : '']
    .filter(Boolean)
    .join(' ')
  const previewBorderColor = values.borderColor ? `#${values.borderColor}` : 'var(--border-strong)'
  const preview: CSSProperties = {
    fontFamily:
      [values.font, values.eastAsiaFont]
        .filter(Boolean)
        .map((f) => cssFontFamily(f))
        .join(', ') || undefined,
    fontSize: values.sizePt ? `${Math.min(28, Math.max(9, values.sizePt))}px` : undefined,
    fontWeight: values.bold ? 700 : 400,
    fontStyle: values.italic ? 'italic' : 'normal',
    textDecoration: textDecorations || undefined,
    textTransform: values.allCaps ? 'uppercase' : undefined,
    fontVariant: values.smallCaps ? 'small-caps' : undefined,
    color: values.color ? `#${values.color}` : undefined,
    backgroundColor: values.shadingFill ? `#${values.shadingFill}` : undefined,
    textAlign: values.align ?? undefined,
    borderStyle: values.borderStyle === 'box' ? 'solid' : undefined,
    borderTop:
      values.borderStyle === 'topBottom' || values.borderStyle === 'box'
        ? `1px solid ${previewBorderColor}`
        : undefined,
    borderBottom:
      values.borderStyle === 'bottom' ||
      values.borderStyle === 'topBottom' ||
      values.borderStyle === 'box'
        ? `1px solid ${previewBorderColor}`
        : undefined,
    borderLeft: values.borderStyle === 'box' ? `1px solid ${previewBorderColor}` : undefined,
    borderRight: values.borderStyle === 'box' ? `1px solid ${previewBorderColor}` : undefined,
  }
  const num = (v: string): number | null => (v.trim() === '' ? null : Math.max(0, Number(v) || 0))

  const toggleFormatSection = (section: FormatSection) => {
    setFormatMenuOpen(true)
    setActiveFormatSection((prev) => (prev === section ? null : section))
  }

  const addTabStop = () => {
    const pt = Number(newTabPosPt)
    if (!Number.isFinite(pt) || pt <= 0) return
    const pos = Math.round(pt * 20)
    const entry: TabStop = {
      pos,
      val: newTabAlign,
      ...(newTabLeader !== 'none' ? { leader: newTabLeader } : {}),
    }
    const next = [...(values.tabStops ?? []).filter((ts) => ts.pos !== pos), entry].sort(
      (a, b) => a.pos - b.pos,
    )
    set('tabStops', next)
  }

  const removeTabStop = (pos: number) => {
    set(
      'tabStops',
      (values.tabStops ?? []).filter((ts) => ts.pos !== pos),
    )
  }

  const paraEnabled = hasParagraphFormatting(values.type)

  return (
    <div
      className="modal-backdrop"
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal style-dialog">
        <h2>{t(creating ? 'ribbonStyleDialogNew' : 'ribbonStyleDialogModify')}</h2>
        <div className="font-dialog-row">
          <label>
            {t('ribbonStyleDialogName')}
            <input
              value={values.name}
              autoFocus
              onChange={(e) => set('name', e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && submit()}
            />
          </label>
          <label>
            {t('ribbonStyleDialogType')}
            <select
              aria-label={t('ribbonStyleDialogType')}
              value={values.type}
              disabled={!creating}
              onChange={(e) => {
                const nextType = e.target.value as StyleDialogType
                set('type', nextType)
                set('basedOn', null)
                if (!hasFollowingParagraph(nextType)) set('next', null)
              }}
            >
              <option value="paragraph">{t('ribbonStyleTypeParagraph')}</option>
              <option value="character">{t('ribbonStyleTypeCharacter')}</option>
              <option value="linked">Linked (paragraph and character)</option>
              <option value="table">Table</option>
            </select>
          </label>
        </div>
        {nameTaken && <div className="style-dialog-error">{t('ribbonStyleDialogNameTaken')}</div>}

        <div className="font-dialog-row">
          <label>
            {t('ribbonStyleDialogBasedOn')}
            <select
              value={values.basedOn ?? ''}
              onChange={(e) => set('basedOn', e.target.value || null)}
            >
              <option value="">{t('ribbonStyleDialogNoBase')}</option>
              {bases.map((s) => (
                <option key={s.styleId} value={s.styleId}>
                  {styleLabel(s, t)}
                </option>
              ))}
            </select>
          </label>
          {hasFollowingParagraph(values.type) && (
            <label>
              Style for following paragraph
              <select
                aria-label="Style for following paragraph"
                value={values.next ?? ''}
                onChange={(e) => set('next', e.target.value || null)}
              >
                <option value="">(Same style)</option>
                {followingStyles.map((s) => (
                  <option key={s.styleId} value={s.styleId}>
                    {styleLabel(s, t)}
                  </option>
                ))}
              </select>
            </label>
          )}
        </div>

        <div className="font-dialog-row">
          <label>
            {t('ribbonFontLatin')}
            <select value={values.font} onChange={(e) => set('font', e.target.value)}>
              <option value="">{'\u2014'}</option>
              {fonts.map((f) => (
                <option key={f} value={f}>
                  {f}
                </option>
              ))}
            </select>
          </label>
          <label>
            {t('ribbonFontEastAsia')}
            <select
              value={values.eastAsiaFont}
              onChange={(e) => set('eastAsiaFont', e.target.value)}
            >
              <option value="">{'\u2014'}</option>
              {eastAsiaFonts.map((f) => (
                <option key={f} value={f}>
                  {f}
                </option>
              ))}
            </select>
          </label>
          <label className="style-dialog-num">
            {t('appFontSizeLabel')}
            <input
              type="number"
              min={1}
              max={1638}
              step={0.5}
              value={values.sizePt ?? ''}
              onChange={(e) => set('sizePt', num(e.target.value))}
            />
          </label>
          <label className="style-dialog-color">
            {t('appFontColor')}
            <input
              type="color"
              className="font-color-input"
              value={`#${values.color || '000000'}`}
              onChange={(e) => set('color', e.target.value.slice(1).toUpperCase())}
            />
          </label>
        </div>

        <div className="style-dialog-checks">
          <label className="font-check">
            <input
              type="checkbox"
              checked={values.bold}
              onChange={(e) => set('bold', e.target.checked)}
            />
            {t('appFontBold')}
          </label>
          <label className="font-check">
            <input
              type="checkbox"
              checked={values.italic}
              onChange={(e) => set('italic', e.target.checked)}
            />
            {t('appFontItalic')}
          </label>
          <label className="font-check">
            <input
              type="checkbox"
              checked={!!values.underline}
              onChange={(e) => set('underline', e.target.checked)}
            />
            {t('appUnderline')}
          </label>
          <label className="font-check">
            <input
              type="checkbox"
              checked={!!values.strike}
              onChange={(e) => set('strike', e.target.checked)}
            />
            {t('appStrikethrough')}
          </label>
          <label className="font-check">
            <input
              type="checkbox"
              checked={!!values.allCaps}
              onChange={(e) => {
                set('allCaps', e.target.checked)
                if (e.target.checked && values.smallCaps) set('smallCaps', false)
              }}
            />
            {t('appAllCaps')}
          </label>
          <label className="font-check">
            <input
              type="checkbox"
              checked={!!values.smallCaps}
              onChange={(e) => {
                set('smallCaps', e.target.checked)
                if (e.target.checked && values.allCaps) set('allCaps', false)
              }}
            />
            {t('appSmallCaps')}
          </label>
        </div>

        {paraEnabled && (
          <div className="font-dialog-row">
            <label>
              {t('appAlignment')}
              <select
                value={values.align ?? ''}
                onChange={(e) => set('align', (e.target.value || null) as Align | null)}
              >
                <option value="">{'\u2014'}</option>
                {ALIGNS.map((a) => (
                  <option key={a} value={a}>
                    {t(
                      a === 'left'
                        ? 'appAlignLeft'
                        : a === 'center'
                          ? 'appAlignCenter'
                          : a === 'right'
                            ? 'appAlignRight'
                            : 'appAlignJustify',
                    )}
                  </option>
                ))}
              </select>
            </label>
            <label className="style-dialog-num">
              {t('appSpaceBefore')}
              <input
                type="number"
                min={0}
                step={1}
                value={values.spaceBeforePt ?? ''}
                onChange={(e) => set('spaceBeforePt', num(e.target.value))}
              />
            </label>
            <label className="style-dialog-num">
              {t('appSpaceAfter')}
              <input
                type="number"
                min={0}
                step={1}
                value={values.spaceAfterPt ?? ''}
                onChange={(e) => set('spaceAfterPt', num(e.target.value))}
              />
            </label>
            <label className="style-dialog-num">
              {t('appLineSpacingLabel')}
              <select
                value={values.lineSpacing ?? ''}
                onChange={(e) =>
                  set('lineSpacing', e.target.value === '' ? null : Number(e.target.value))
                }
              >
                <option value="">{'\u2014'}</option>
                {LINE_SPACINGS.map((v) => (
                  <option key={v} value={v}>
                    {v}
                  </option>
                ))}
              </select>
            </label>
          </div>
        )}

        <div className="style-dialog-preview" style={preview}>
          AaBbCcYyZz
        </div>

        <div className="style-dialog-footer-bar">
          <div className="style-dialog-format-wrap">
            <button
              type="button"
              className="style-dialog-format-btn"
              aria-expanded={formatMenuOpen}
              onClick={() => {
                setFormatMenuOpen((open) => {
                  const nextOpen = !open
                  if (!nextOpen) setActiveFormatSection(null)
                  return nextOpen
                })
              }}
            >
              <span>Format</span>
              <MotionCaret open={formatMenuOpen} size={8} />
            </button>
            {formatMenuPresence.present && (
              <SpringTrack
                className="style-dialog-format-menu ui-motion-pop ui-motion-pop--right"
                data-state={formatMenuPresence.dataState}
                role="tablist"
                aria-label="Format sections"
                activeKey={activeFormatSection}
                preset="segmented"
                hoverPreset="tabHover"
                itemSelector=".style-dialog-format-tab"
                skipSelector=".is-active"
              >
                {paraEnabled && (
                  <button
                    type="button"
                    role="tab"
                    data-spring-key="paragraph"
                    aria-selected={activeFormatSection === 'paragraph'}
                    className={`style-dialog-format-tab${activeFormatSection === 'paragraph' ? ' is-active' : ''}`}
                    onClick={() => toggleFormatSection('paragraph')}
                  >
                    {t('appParagraph')}
                  </button>
                )}
                {paraEnabled && (
                  <button
                    type="button"
                    role="tab"
                    data-spring-key="tabs"
                    aria-selected={activeFormatSection === 'tabs'}
                    className={`style-dialog-format-tab${activeFormatSection === 'tabs' ? ' is-active' : ''}`}
                    onClick={() => toggleFormatSection('tabs')}
                  >
                    Tabs
                  </button>
                )}
                <button
                  type="button"
                  role="tab"
                  data-spring-key="borders"
                  aria-selected={activeFormatSection === 'borders'}
                  className={`style-dialog-format-tab${activeFormatSection === 'borders' ? ' is-active' : ''}`}
                  onClick={() => toggleFormatSection('borders')}
                >
                  Borders &amp; Shading
                </button>
                {paraEnabled && (
                  <button
                    type="button"
                    role="tab"
                    data-spring-key="numbering"
                    aria-selected={activeFormatSection === 'numbering'}
                    className={`style-dialog-format-tab${activeFormatSection === 'numbering' ? ' is-active' : ''}`}
                    onClick={() => toggleFormatSection('numbering')}
                  >
                    Numbering
                  </button>
                )}
              </SpringTrack>
            )}
          </div>

          <label className="font-check">
            <input
              type="checkbox"
              checked={!!values.autoRedefine}
              onChange={(e) => set('autoRedefine', e.target.checked)}
            />
            Automatically update
          </label>
        </div>

        <SmoothCollapse open={formatMenuOpen && activeFormatSection === 'paragraph' && paraEnabled}>
          <div className="style-dialog-subpanel" data-format-panel="paragraph">
            <div className="style-dialog-subpanel-title">{t('appParagraph')}</div>
            <div className="font-dialog-row">
              <label className="style-dialog-num">
                {t('appIndentLeft')}
                <input
                  type="number"
                  min={0}
                  step={1}
                  aria-label={t('appIndentLeft')}
                  value={values.indentLeftPt ?? ''}
                  onChange={(e) => set('indentLeftPt', num(e.target.value))}
                />
              </label>
              <label className="style-dialog-num">
                {t('appIndentRight')}
                <input
                  type="number"
                  min={0}
                  step={1}
                  aria-label={t('appIndentRight')}
                  value={values.indentRightPt ?? ''}
                  onChange={(e) => set('indentRightPt', num(e.target.value))}
                />
              </label>
              <label>
                Special indent
                <select
                  aria-label="Special indent"
                  value={values.indentSpecial ?? 'none'}
                  onChange={(e) => set('indentSpecial', e.target.value as IndentSpecial)}
                >
                  <option value="none">(none)</option>
                  <option value="firstLine">{t('appIndentFirstLine')}</option>
                  <option value="hanging">Hanging</option>
                </select>
              </label>
              {values.indentSpecial && values.indentSpecial !== 'none' && (
                <label className="style-dialog-num">
                  By (pt)
                  <input
                    type="number"
                    min={0}
                    step={1}
                    aria-label="Special indent amount"
                    value={values.indentSpecialPt ?? ''}
                    onChange={(e) => set('indentSpecialPt', num(e.target.value))}
                  />
                </label>
              )}
            </div>
            <div className="style-dialog-checks">
              <label className="font-check">
                <input
                  type="checkbox"
                  checked={!!values.keepNext}
                  onChange={(e) => set('keepNext', e.target.checked)}
                />
                {t('appParaKeepWithNext')}
              </label>
              <label className="font-check">
                <input
                  type="checkbox"
                  checked={!!values.keepLines}
                  onChange={(e) => set('keepLines', e.target.checked)}
                />
                {t('appParaKeepLines')}
              </label>
              <label className="font-check">
                <input
                  type="checkbox"
                  checked={values.widowControl !== false}
                  onChange={(e) => set('widowControl', e.target.checked)}
                />
                {t('appParaWidowControl')}
              </label>
            </div>
          </div>
        </SmoothCollapse>

        <SmoothCollapse open={formatMenuOpen && activeFormatSection === 'tabs' && paraEnabled}>
          <div className="style-dialog-subpanel" data-format-panel="tabs">
            <div className="style-dialog-subpanel-title">Tabs</div>
            <div className="font-dialog-row">
              <label className="style-dialog-num">
                Position (pt)
                <input
                  type="number"
                  min={1}
                  step={6}
                  aria-label="Tab stop position"
                  value={newTabPosPt}
                  onChange={(e) => setNewTabPosPt(e.target.value)}
                />
              </label>
              <label>
                {t('appAlignment')}
                <select
                  aria-label="Tab alignment"
                  value={newTabAlign}
                  onChange={(e) => setNewTabAlign(e.target.value as TabAlign)}
                >
                  {TAB_ALIGNS.map((a) => (
                    <option key={a} value={a}>
                      {t(
                        a === 'left'
                          ? 'appTabLeft'
                          : a === 'center'
                            ? 'appTabCenter'
                            : a === 'right'
                              ? 'appTabRight'
                              : a === 'decimal'
                                ? 'appTabDecimal'
                                : 'appTabBar',
                      )}
                    </option>
                  ))}
                </select>
              </label>
              <label>
                Leader
                <select
                  aria-label="Tab leader"
                  value={newTabLeader}
                  onChange={(e) =>
                    setNewTabLeader(e.target.value as 'none' | 'dot' | 'hyphen' | 'underscore')
                  }
                >
                  {TAB_LEADERS.map((l) => (
                    <option key={l} value={l}>
                      {l}
                    </option>
                  ))}
                </select>
              </label>
              <button type="button" className="btn-ghost" onClick={addTabStop}>
                Set
              </button>
              {(values.tabStops?.length ?? 0) > 0 && (
                <button type="button" className="btn-ghost" onClick={() => set('tabStops', [])}>
                  {t('appTabClear')}
                </button>
              )}
            </div>
            {(values.tabStops?.length ?? 0) > 0 ? (
              <div className="style-dialog-tabs-list">
                {values.tabStops!.map((ts) => (
                  <div key={ts.pos} className="style-dialog-tab-item">
                    <span>
                      {(ts.pos / 20).toFixed(1)} pt &middot; {ts.val}
                      {ts.leader && ts.leader !== 'none' ? ` (${ts.leader})` : ''}
                    </span>
                    <button
                      type="button"
                      className="style-dialog-tab-remove"
                      onClick={() => removeTabStop(ts.pos)}
                    >
                      {t('appTabClear')}
                    </button>
                  </div>
                ))}
              </div>
            ) : (
              <div className="style-dialog-empty-hint">No custom tab stops</div>
            )}
          </div>
        </SmoothCollapse>

        <SmoothCollapse open={formatMenuOpen && activeFormatSection === 'borders'}>
          <div className="style-dialog-subpanel" data-format-panel="borders">
            <div className="style-dialog-subpanel-title">Borders &amp; Shading</div>
            <div className="font-dialog-row">
              <label>
                Border
                <select
                  aria-label="Border preset"
                  value={values.borderStyle ?? 'none'}
                  onChange={(e) => set('borderStyle', e.target.value as StyleBorderPreset)}
                >
                  <option value="none">None</option>
                  <option value="box">Box</option>
                  <option value="bottom">Bottom</option>
                  <option value="topBottom">Top &amp; Bottom</option>
                </select>
              </label>
              <label className="style-dialog-color">
                Border color
                <input
                  type="color"
                  className="font-color-input"
                  aria-label="Border color"
                  value={`#${values.borderColor || '000000'}`}
                  onChange={(e) => set('borderColor', e.target.value.slice(1).toUpperCase())}
                />
              </label>
              <label className="style-dialog-color">
                Shading
                <input
                  type="color"
                  className="font-color-input"
                  aria-label="Shading fill"
                  value={`#${values.shadingFill || 'FFFFFF'}`}
                  onChange={(e) => set('shadingFill', e.target.value.slice(1).toUpperCase())}
                />
              </label>
              {values.shadingFill && (
                <button type="button" className="btn-ghost" onClick={() => set('shadingFill', '')}>
                  No fill
                </button>
              )}
            </div>
          </div>
        </SmoothCollapse>

        <SmoothCollapse open={formatMenuOpen && activeFormatSection === 'numbering' && paraEnabled}>
          <div className="style-dialog-subpanel" data-format-panel="numbering">
            <div className="style-dialog-subpanel-title">Numbering</div>
            <div className="font-dialog-row">
              <label>
                List numbering
                <select
                  aria-label="List numbering"
                  value={values.numId ?? ''}
                  onChange={(e) => set('numId', e.target.value || null)}
                >
                  <option value="">None</option>
                  <option value="bullet">Bulleted list</option>
                  <option value="decimal">Numbered list</option>
                  {values.numId && values.numId !== 'bullet' && values.numId !== 'decimal' && (
                    <option value={values.numId}>List #{values.numId}</option>
                  )}
                </select>
              </label>
              {values.numId && (
                <label className="style-dialog-num">
                  Level
                  <input
                    type="number"
                    min={1}
                    max={9}
                    step={1}
                    aria-label="Numbering level"
                    value={(values.numLevel ?? 0) + 1}
                    onChange={(e) =>
                      set('numLevel', Math.max(0, Math.min(8, (Number(e.target.value) || 1) - 1)))
                    }
                  />
                </label>
              )}
            </div>
          </div>
        </SmoothCollapse>

        <div className="modal-actions">
          <button className="btn-ghost" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button className="btn-primary" disabled={!canSubmit} onClick={submit}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
