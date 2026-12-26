import { useLayoutEffect, useRef, useState } from 'react'
import type { ReactNode, Ref } from 'react'
import { createPortal } from 'react-dom'
import { ColorPicker, useDismissablePopover, usePresence } from '@mifolio/ui'
import { useI18n, type StringKey } from '../i18n/locale'

const POP_WIDTH = 264

/** The palette's named swatches (`ColorSwatch.name`), named in the user's language as Word names them */
export const COLOR_NAME_KEYS: Record<string, StringKey> = {
  White: 'colorWhite',
  Black: 'colorBlack',
  'Light Gray': 'colorLightGray',
  'Blue Gray': 'colorBlueGray',
  Blue: 'colorBlue',
  'Sky Blue': 'colorSkyBlue',
  'Light Blue': 'colorLightBlue',
  'Dark Blue': 'colorDarkBlue',
  Orange: 'colorOrange',
  Green: 'colorGreen',
  'Light Green': 'colorLightGreen',
  Purple: 'colorPurple',
  'Dark Red': 'colorDarkRed',
  Red: 'colorRed',
  Yellow: 'colorYellow',
}

interface PopProps {
  /** current #rrggbb, '' when unset / transparent */
  value: string
  /** show the "None" button (emits null) */
  none?: boolean
  onPick: (hex: string | null) => void
  onClose: () => void
  anchor: HTMLElement | null
  /** the popover root, for the caller's outside-press guard */
  popRef?: Ref<HTMLDivElement>
  /** any value that changes when the anchor is repositioned by its owner (e.g. toolbar coordinates) */
  track?: unknown
  /** lifecycle state when driven by `usePresence` */
  dataState?: 'open' | 'closing'
  children?: ReactNode
}

/** the shared Word-style palette, portaled to <body> and fixed under `anchor`: it escapes the toolbar's
    and panel's stacking contexts and clipping, and follows the anchor on scroll / resize / `track` */
export function ColorPop(p: PopProps) {
  const { t } = useI18n()
  const ref = useRef<HTMLDivElement>(null)
  const [pos, setPos] = useState<{ left: number; top: number; placement: 'above' | 'below' }>({
    left: 0,
    top: 0,
    placement: 'below',
  })
  useLayoutEffect(() => {
    const place = () => {
      const r = p.anchor?.getBoundingClientRect()
      const w = ref.current?.offsetWidth || POP_WIDTH
      const h = ref.current?.offsetHeight ?? 0
      if (!r) return
      const pad = 8
      const left = Math.max(pad, Math.min(r.left, window.innerWidth - w - pad))
      // below the anchor by default; flip above when the palette would run off the bottom
      const below = r.bottom + 4
      const flipped = below + h > window.innerHeight - pad
      const top = flipped
        ? Math.max(pad, r.top - 4 - h)
        : Math.max(pad, Math.min(below, window.innerHeight - h - pad))
      setPos({ left, top, placement: flipped ? 'above' : 'below' })
    }
    place()
    window.addEventListener('resize', place)
    // capture: the style panel scrolls itself, not the window
    window.addEventListener('scroll', place, true)
    return () => {
      window.removeEventListener('resize', place)
      window.removeEventListener('scroll', place, true)
    }
    // `none` toggles the None row, so the height (and thus the flip) changes with it
  }, [p.anchor, p.none, p.track])

  const state = p.dataState ?? 'open'

  return createPortal(
    <div
      ref={(el) => {
        ref.current = el
        if (typeof p.popRef === 'function') p.popRef(el)
        else if (p.popRef) p.popRef.current = el
      }}
      className="hx-color-pop ui-motion-pop"
      data-placement={pos.placement}
      data-state={state}
      aria-hidden={state === 'closing' || undefined}
      style={{ left: pos.left, top: pos.top }}
      onMouseDown={(e) => e.stopPropagation()}
    >
      {p.children}
      <ColorPicker
        value={p.value || null}
        strings={{
          auto: p.none ? t('colorNone') : undefined,
          themeColors: t('themeColors'),
          standardColors: t('standardColors'),
          moreColors: t('moreColors'),
          shadeTip: (r, c) => t('themeColorShade', { r, c }),
          colorName: (swatch) => {
            const key = COLOR_NAME_KEYS[swatch.name]
            return key ? t(key) : swatch.name
          },
        }}
        onPick={(hex) => {
          if (state === 'closing') return
          p.onPick(hex ? hex.toLowerCase() : null)
          p.onClose()
        }}
        moreInputProps={{
          // apply live without closing: unmounting the hidden input would tear down the open OS dialog
          onChange: (e) => p.onPick(e.currentTarget.value.toLowerCase()),
        }}
      />
    </div>,
    document.body,
  )
}

interface FieldProps {
  label: string
  value: string
  /** what the swatch paints when it differs from the pickable colour (a gradient layer) */
  swatch?: string
  none?: boolean
  onPick: (hex: string | null) => void
}

/** style-panel field: a wide swatch button that opens the shared palette */
export function ColorField(p: FieldProps) {
  const swatch = p.swatch ?? p.value
  const [open, setOpen] = useState(false)
  const popPresence = usePresence(open)
  const btnRef = useRef<HTMLButtonElement>(null)
  const popRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(open, () => setOpen(false), {
    inside: () => [btnRef.current, popRef.current],
  })

  return (
    <>
      <label>
        <span>{p.label}</span>
        <button
          ref={btnRef}
          type="button"
          className="hx-color-field"
          aria-label={p.label}
          aria-expanded={open}
          onClick={() => setOpen((v) => !v)}
        >
          <span
            className={`hx-color-swatch${swatch ? '' : ' none'}`}
            style={swatch ? { background: swatch } : undefined}
          />
        </button>
      </label>
      {popPresence.present && (
        <ColorPop
          dataState={popPresence.dataState}
          popRef={popRef}
          anchor={btnRef.current}
          value={p.value}
          none={p.none}
          onPick={p.onPick}
          onClose={() => setOpen(false)}
        />
      )}
    </>
  )
}
