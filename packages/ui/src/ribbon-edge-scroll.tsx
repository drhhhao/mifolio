/**
 * Edge arrows for a ribbon band that is wider than its window.
 *
 * The band (`data-ribbon-body`) scrolls sideways once nothing more can be
 * compressed. A thin scrollbar under it used to be the only sign of that, and
 * the only way to get there with a plain mouse. Instead, the edge that still
 * hides commands fades out under an arrow: pressing it moves the band most of
 * a window further, and the opposite arrow appears to come back. Trackpad and
 * wheel scrolling work as before.
 *
 * Markup contract: render `<RibbonEdgeScroll />` as a sibling of the band,
 * inside the ribbon root, and import `ribbon-edge-scroll.css`, which anchors
 * the arrows to the band's edges. The arrows are a pointer affordance only:
 * the keyboard already reaches every command, and focusing one scrolls it
 * into view, so they stay out of the tab order and the accessibility tree.
 */
import { useEffect, useRef, useState, type MouseEvent, type ReactElement } from 'react'
import { clampFixedPopover, computePopoverClampX } from './popover-clamp'
import { ribbonMotionRunning } from './ribbon-fit-motion'

export { computePopoverClampX }

export interface RibbonEdges {
  /** commands are hidden before the visible part */
  readonly start: boolean
  /** commands are hidden after the visible part */
  readonly end: boolean
}

/**
 * Which sides of a sideways-scrolled band still hide content. `scrollLeft`
 * runs negative in a right-to-left band, so only its size matters.
 */
export function ribbonEdges(
  scrollLeft: number,
  clientWidth: number,
  scrollWidth: number,
): RibbonEdges {
  const scrolled = Math.abs(scrollLeft)
  // 1px slack: fractional layout and the interface zoom round these apart
  return { start: scrolled > 1, end: scrolled + clientWidth < scrollWidth - 1 }
}

const NONE: RibbonEdges = { start: false, end: false }

/** the share of the visible band one press moves by */
const STEP = 0.6

/** safe viewport padding (px) for fixed popovers anchored inside a scrolled ribbon */
const VIEWPORT_MARGIN = 8

/** safe horizontal clearance (px) inside the band so controls clear the 40px edge arrows */
const EDGE_CLEARANCE = 44

/**
 * All fixed/CSS-anchored ribbon popovers across the suite.
 * Chromium evaluates `anchor(left)` in unscrolled layout space and applies
 * `-scrollLeft` after `position-try-fallbacks`, so a trigger scrolled partially
 * off the left edge pushes its dropdown into negative `x` (clipped at `x = 0`).
 * Clamping `marginLeft` keeps every popover fully inside the viewport without
 * touching `transform` (used by entrance/exit keyframes) or creating a containing block.
 */
const RIBBON_POPOVER_SELECTOR = [
  '[data-rb-panel]',
  '.gs-dd-pop',
  '.gcp-palette',
  '.rb-drop',
  '.rb-menu',
  '.rb-link-pop',
  '.md-theme-menu',
  '.sheets-color-pop',
  '.menu-select-drop',
  '.table-style-panel',
  '.rb-color-pop',
  '.pdf-color-well-pop',
  '.table-picker',
  '.color-palette',
  '.docs-color-pop',
  '.spacing-menu',
  '.cover-gallery',
  '.symbol-palette',
  '.shape-palette',
  '.wordart-palette',
  '.dropcap-menu',
  '.equation-gallery',
  '.layout-menu',
  '.style-set-menu',
  '.theme-gallery',
  '.style-gallery-menu',
  '.hf-menu',
  '.tbl-gallery-panel',
  '.tbl-pen-panel',
  '.ribbon-group.ribbon-collapsed[data-group-open] > .ribbon-group-content',
].join(', ')

function clampRibbonPopovers(band: HTMLElement): void {
  const candidates = band.querySelectorAll<HTMLElement>(RIBBON_POPOVER_SELECTOR)
  if (candidates.length === 0) return
  for (const el of candidates) {
    if (getComputedStyle(el).display === 'contents') {
      for (const child of Array.from(el.children)) {
        if (child instanceof HTMLElement) clampFixedPopover(child, { margin: VIEWPORT_MARGIN })
      }
    } else {
      clampFixedPopover(el, { margin: VIEWPORT_MARGIN })
    }
  }
}

function uncoverRibbonTrigger(band: HTMLElement, target: EventTarget | null): void {
  if (!(target instanceof HTMLElement)) return
  // Ignore clicks inside an already-open fixed popover.
  if (target.closest(RIBBON_POPOVER_SELECTOR)) return
  const trigger = target.closest<HTMLElement>(
    '.rb-split-wrap, .rb-drop-wrap, .gs-dd, .md-theme-wrap, .menu-select, button, input, select',
  )
  if (!trigger || !band.contains(trigger)) return

  const edges = ribbonEdges(band.scrollLeft, band.clientWidth, band.scrollWidth)
  if (!edges.start && !edges.end) return

  const bandRect = band.getBoundingClientRect()
  const trigRect = trigger.getBoundingClientRect()
  if (trigRect.width <= 0 || bandRect.width <= 0) return

  const isRtl = getComputedStyle(band).direction === 'rtl'
  const leftClear = (isRtl ? edges.end : edges.start) ? EDGE_CLEARANCE : 8
  const rightClear = (isRtl ? edges.start : edges.end) ? EDGE_CLEARANCE : 8

  if (trigRect.left < bandRect.left + leftClear) {
    const delta = trigRect.left - (bandRect.left + leftClear)
    band.scrollBy({ left: delta, behavior: 'smooth' })
  } else if (trigRect.right > bandRect.right - rightClear) {
    const delta = trigRect.right - (bandRect.right - rightClear)
    band.scrollBy({ left: delta, behavior: 'smooth' })
  }
}

function Chevron(): ReactElement {
  return (
    <svg viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="M9.5 5.5 16 12l-6.5 6.5"
        stroke="currentColor"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

/** pressing an arrow must not take the caret out of the document */
function keepFocus(event: MouseEvent): void {
  event.preventDefault()
}

export function RibbonEdgeScroll(): ReactElement {
  const first = useRef<HTMLButtonElement>(null)
  const band = useRef<HTMLElement | null>(null)
  const [edges, setEdges] = useState<RibbonEdges>(NONE)

  useEffect(() => {
    const host = first.current?.parentElement
    // no layout to watch (a test DOM): the arrows simply stay hidden
    if (!host || typeof ResizeObserver === 'undefined') return undefined
    let frame = 0
    const schedule = (): void => {
      if (!frame) frame = requestAnimationFrame(read)
    }
    const onResize = (): void => {
      // Flush synchronously inside ResizeObserver when the shell sidebar
      // settles a constant-width glide so overflow chevrons update on the
      // exact same frame as the ribbon fit instead of 1-2 rAFs later.
      if (document.documentElement?.hasAttribute('data-mifolio-curtain-resize')) {
        if (frame) {
          cancelAnimationFrame(frame)
          frame = 0
        }
        read()
        return
      }
      schedule()
    }
    const onBandScroll = (): void => {
      if (band.current) clampRibbonPopovers(band.current)
      schedule()
    }
    const onBandPointerDown = (event: PointerEvent): void => {
      if (band.current) uncoverRibbonTrigger(band.current, event.target)
    }
    const onBandAnimationEnd = (): void => {
      if (band.current) clampRibbonPopovers(band.current)
    }
    const onWindowResize = (): void => {
      if (band.current) clampRibbonPopovers(band.current)
    }
    const detachBand = (prev: HTMLElement | null): void => {
      if (!prev) return
      prev.removeEventListener('scroll', onBandScroll)
      prev.removeEventListener('pointerdown', onBandPointerDown, true)
      prev.removeEventListener('animationend', onBandAnimationEnd, true)
    }
    const attachBand = (next: HTMLElement | null): void => {
      if (!next) return
      next.addEventListener('scroll', onBandScroll, { passive: true })
      next.addEventListener('pointerdown', onBandPointerDown, true)
      next.addEventListener('animationend', onBandAnimationEnd, true)
      size.observe(next)
    }
    const size = new ResizeObserver(onResize)
    const read = (): void => {
      frame = 0
      // a tab switch or a density change can swap the band element
      const now = host.querySelector<HTMLElement>('[data-ribbon-body]')
      if (now !== band.current) {
        detachBand(band.current)
        size.disconnect()
        band.current = now
        attachBand(now)
      }
      if (now) clampRibbonPopovers(now)
      // controls sliding to their new places widen what the band reports: ask again when they land
      if (now && ribbonMotionRunning(now)) {
        schedule()
        return
      }
      const next = now ? ribbonEdges(now.scrollLeft, now.clientWidth, now.scrollWidth) : NONE
      setEdges((was) => (was.start === next.start && was.end === next.end ? was : next))
    }
    // content that changes width without resizing the band: tabs, fit steps, labels, open popovers
    const onMutate = (): void => {
      const now = band.current ?? host.querySelector<HTMLElement>('[data-ribbon-body]')
      if (now) clampRibbonPopovers(now)
      schedule()
    }
    const content = new MutationObserver(onMutate)
    content.observe(host, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['class', 'data-group-open', 'data-state'],
    })
    window.addEventListener('resize', onWindowResize, { passive: true })
    schedule()
    return () => {
      if (frame) cancelAnimationFrame(frame)
      content.disconnect()
      size.disconnect()
      window.removeEventListener('resize', onWindowResize)
      detachBand(band.current)
      band.current = null
    }
  }, [])

  const move = (toward: 1 | -1) => (): void => {
    const el = band.current
    if (!el) return
    const reading = getComputedStyle(el).direction === 'rtl' ? -1 : 1
    el.scrollBy({
      left: toward * reading * Math.max(120, el.clientWidth * STEP),
      behavior: 'smooth',
    })
  }

  return (
    <>
      <button
        ref={first}
        type="button"
        className="ribbon-edge ribbon-edge-start"
        hidden={!edges.start}
        tabIndex={-1}
        aria-hidden="true"
        onMouseDown={keepFocus}
        onClick={move(-1)}
      >
        <Chevron />
      </button>
      <button
        type="button"
        className="ribbon-edge ribbon-edge-end"
        hidden={!edges.end}
        tabIndex={-1}
        aria-hidden="true"
        onMouseDown={keepFocus}
        onClick={move(1)}
      >
        <Chevron />
      </button>
    </>
  )
}
