import { useCallback, useRef, type ReactNode } from 'react'
import { useSpringActiveGlide } from '@mifolio/ui'
import type { Shape } from '../shared/board'
import { Icon, type IconName } from './icons'
import { useI18n } from './i18n/locale'
import { styleOf, styleScope, type StylePatch, type StyleScope } from './style'

const SIZES = [10, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48, 64]
const WIDTHS = [0.5, 1, 2, 3, 4, 6, 8, 12]
const OPACITIES = [1, 0.8, 0.6, 0.4, 0.2]
const DASHES = { solid: '────', dash: '— — —', dot: '· · · · ·', dashDot: '— · — ·' }
const ENDS = { none: '──', end: '─→', both: '←→' }
const HEADS = { open: '→', triangle: '▶', oval: '●', diamond: '◆' }
/** The look of a line jump, drawn over a crossing, for its menus. */
export const JUMP_GLYPHS = { arc: '──⌒──', gap: '── ──', square: '──⊓──', sharp: '──∧──' }

function AlignButtons({
  align,
  apply,
}: {
  align: 'left' | 'center' | 'right'
  apply(patch: StylePatch): void
}) {
  const { t } = useI18n()
  const trackRef = useRef<HTMLSpanElement>(null)
  const indicatorRef = useRef<HTMLSpanElement>(null)

  const findAlignBtn = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.icon-button[data-align-key]')
    for (const el of items) {
      if (el.dataset.alignKey === key) return el
    }
    return null
  }, [])

  useSpringActiveGlide({
    containerRef: trackRef,
    indicatorRef,
    activeKey: align,
    findElement: findAlignBtn,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })

  const items = [
    ['left', 'textLeft', 'alignLeft'],
    ['center', 'textCenter', 'alignCenter'],
    ['right', 'textRight', 'alignRight'],
  ] as const

  return (
    <span
      className="style-buttons style-align-seg"
      role="group"
      aria-label={t('alignHeading')}
      ref={trackRef}
    >
      <span className="style-align-indicator" ref={indicatorRef} aria-hidden="true" />
      {items.map(([value, icon, labelKey]) => (
        <button
          className="icon-button"
          type="button"
          key={value}
          data-align-key={value}
          data-tip={t(labelKey)}
          aria-label={t(labelKey)}
          aria-pressed={align === value}
          onClick={() => apply({ align: value })}
        >
          <Icon name={icon} />
        </button>
      ))}
    </span>
  )
}

function CollapseBlock({ open, children }: { open: boolean; children: ReactNode }) {
  return (
    <div
      className={`ui-motion-collapse${open ? ' is-open' : ''}`}
      data-open={open ? 'true' : 'false'}
      aria-hidden={!open || undefined}
      inert={!open}
    >
      <div className="ui-motion-collapse-inner">{children}</div>
    </div>
  )
}

/** The look of the selected objects; each control shows the first object that has that part. */
export function StylePanel({
  shapes,
  colors,
  apply,
}: {
  shapes: readonly Shape[]
  colors: readonly string[]
  apply(patch: StylePatch): void
}) {
  const { t } = useI18n()
  const open = shapes.filter((shape) => !shape.locked)
  const selectionKey = open.map((shape) => shape.id).join(',')
  const scopes = open.map(styleScope)
  const first = (part: keyof StyleScope) => {
    const at = scopes.findIndex((scope) => scope[part])
    return at < 0 ? undefined : styleOf(open[at]!)
  }
  const text = first('text')
  const size = first('size')
  const side = first('align')
  const outline = first('outline')
  const width = first('width')
  const dash = first('dash')
  const fill = first('fill')
  const arrow = first('arrow')

  // Cache the last non-empty style snapshot per capability so conditional sections
  // collapse smoothly via Grid 0fr <-> 1fr without emptying mid-transition.
  const lastRef = useRef<{
    text?: ReturnType<typeof styleOf>
    size?: ReturnType<typeof styleOf>
    side?: ReturnType<typeof styleOf>
    outline?: ReturnType<typeof styleOf>
    width?: ReturnType<typeof styleOf>
    dash?: ReturnType<typeof styleOf>
    fill?: ReturnType<typeof styleOf>
    arrow?: ReturnType<typeof styleOf>
  }>({})
  if (text) lastRef.current.text = text
  if (size) lastRef.current.size = size
  if (side) lastRef.current.side = side
  if (outline) lastRef.current.outline = outline
  if (width) lastRef.current.width = width
  if (dash) lastRef.current.dash = dash
  if (fill) lastRef.current.fill = fill
  if (arrow) lastRef.current.arrow = arrow

  const shownText = text ?? lastRef.current.text
  const shownSize = size ?? lastRef.current.size
  const shownSide = side ?? lastRef.current.side
  const shownOutline = outline ?? lastRef.current.outline
  const shownWidth = width ?? lastRef.current.width
  const shownDash = dash ?? lastRef.current.dash
  const shownFill = fill ?? lastRef.current.fill
  const shownArrow = arrow ?? lastRef.current.arrow

  const toggle = (icon: IconName, label: string, pressed: boolean, patch: StylePatch) => (
    <button
      className="icon-button"
      type="button"
      key={icon}
      data-tip={label}
      aria-label={label}
      aria-pressed={pressed}
      onClick={() => apply(patch)}
    >
      <Icon name={icon} />
    </button>
  )
  const chips = (
    label: string,
    now: string,
    pick: (color: string) => StylePatch,
    more?: ReactNode,
  ) => (
    <div className="style-row style-colors" role="group" aria-label={label}>
      <span>{label}</span>
      <span className="style-chips">
        {colors.map((color) => (
          <button
            className="color-chip"
            type="button"
            key={color}
            style={{ backgroundColor: color }}
            title={color}
            aria-label={`${label} ${color}`}
            aria-pressed={now.toLowerCase() === color}
            onClick={() => apply(pick(color))}
          />
        ))}
        {more}
      </span>
    </div>
  )
  const choice = <Value extends string | number>(
    label: string,
    now: Value | undefined,
    values: readonly Value[],
    show: (value: Value) => string,
    pick: (value: Value) => StylePatch,
  ) => (
    <label className="setting-row">
      {label}
      <select
        value={now === undefined ? '' : String(now)}
        onChange={(event) => {
          const value = values.find((item) => String(item) === event.target.value)
          if (value !== undefined) apply(pick(value))
        }}
      >
        {now === undefined ? (
          <option value="" />
        ) : (
          !values.includes(now) && <option value={String(now)}>{show(now)}</option>
        )}
        {values.map((value) => (
          <option key={value} value={String(value)}>
            {show(value)}
          </option>
        ))}
      </select>
    </label>
  )
  const keys = <Key extends string>(table: Record<Key, string>) => Object.keys(table) as Key[]
  const number = (value: number) => String(Math.round(value * 10) / 10)

  return (
    <>
      {shownSize && (
        <CollapseBlock open={Boolean(size)}>
          {choice(t('fontSize'), shownSize.fontSize, SIZES, number, (fontSize) => ({ fontSize }))}
        </CollapseBlock>
      )}
      {shownText && (
        <CollapseBlock open={Boolean(text)}>
          <div className="style-row">
            <span className="style-buttons">
              {toggle('bold', t('bold'), shownText.bold, { bold: !shownText.bold })}
              {toggle('italic', t('italic'), shownText.italic, { italic: !shownText.italic })}
            </span>
            {side && shownSide && (
              <AlignButtons key={selectionKey} align={shownSide.align} apply={apply} />
            )}
          </div>
          {chips(t('textColor'), shownText.textColor, (textColor) => ({ textColor }))}
        </CollapseBlock>
      )}
      {shownOutline && (
        <CollapseBlock open={Boolean(outline)}>
          {chips(
            t('lineColor'),
            shownOutline.stroke,
            (stroke) => ({ stroke }),
            <button
              className="color-chip color-none"
              type="button"
              title={t('lineNone')}
              aria-label={t('lineNone')}
              aria-pressed={shownOutline.stroke === 'none'}
              onClick={() => apply({ stroke: 'none' })}
            />,
          )}
        </CollapseBlock>
      )}
      {shownWidth && (
        <CollapseBlock open={Boolean(width)}>
          {choice(t('lineWidth'), shownWidth.strokeWidth, WIDTHS, number, (strokeWidth) => ({
            strokeWidth,
          }))}
        </CollapseBlock>
      )}
      {shownDash && (
        <CollapseBlock open={Boolean(dash)}>
          {choice(
            t('lineDash'),
            shownDash.dash,
            keys(DASHES),
            (value) => DASHES[value],
            (value) => ({ dash: value }),
          )}
        </CollapseBlock>
      )}
      {shownArrow && (
        <CollapseBlock open={Boolean(arrow)}>
          {choice(
            t('arrowEnds'),
            shownArrow.ends,
            keys(ENDS),
            (value) => ENDS[value],
            (ends) => ({ ends }),
          )}
          <CollapseBlock open={Boolean(arrow && arrow.ends !== 'none')}>
            {choice(
              t('arrowHead'),
              shownArrow.head,
              keys(HEADS),
              (value) => HEADS[value],
              (head) => ({ head }),
            )}
          </CollapseBlock>
          {choice(
            t('lineJumps'),
            shownArrow.jump,
            ['board', 'never', ...keys(JUMP_GLYPHS)] as const,
            (value) =>
              value === 'board'
                ? t('jumpFollowBoard')
                : value === 'never'
                  ? t('jumpNever')
                  : JUMP_GLYPHS[value],
            (jump) => ({ jump }),
          )}
        </CollapseBlock>
      )}
      {shownFill && (
        <CollapseBlock open={Boolean(fill)}>
          <label className="setting-row">
            {t('noFill')}
            <input
              type="checkbox"
              checked={shownFill.noFill}
              onChange={(event) => apply({ noFill: event.target.checked })}
            />
          </label>
          <CollapseBlock open={Boolean(fill && !fill.noFill)}>
            {choice(
              t('fillOpacity'),
              shownFill.fillOpacity,
              OPACITIES,
              (value) => `${Math.round(value * 100)}%`,
              (fillOpacity) => ({ fillOpacity }),
            )}
          </CollapseBlock>
        </CollapseBlock>
      )}
    </>
  )
}

/** Whether any of the objects has a look to set. */
export function styleable(shapes: readonly Shape[]): boolean {
  return shapes.some(
    (shape) => !shape.locked && Object.values(styleScope(shape)).some((part) => part),
  )
}
