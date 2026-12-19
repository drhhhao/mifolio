import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { Editor } from '@tiptap/core'
import type { SectionSettings, TabStop } from '@genoffice/docx-engine'
import { Ruler, rulerClientXToTwips, snapTabTwips } from '../src/renderer/components/Ruler'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

afterEach(() => {
  vi.restoreAllMocks()
})

const SECTION: SectionSettings = {
  pageWidth: 12240, // 8.5in = 816px at 100%
  pageHeight: 15840,
  orientation: 'portrait',
  marginTop: 1440,
  marginRight: 1440,
  marginBottom: 1440,
  marginLeft: 1440,
  pageBorder: false,
  columns: 1,
}

const BASE_PX = (SECTION.pageWidth / 1440) * 96 // 816

function mockRulerRect(zoom: number, left = 100): DOMRect {
  const width = BASE_PX * zoom
  return {
    left,
    top: 0,
    right: left + width,
    bottom: 20,
    width,
    height: 20,
    x: left,
    y: 0,
    toJSON: () => ({}),
  } as DOMRect
}

function mountRuler(stops: TabStop[] = []) {
  const onTabStopsChange = vi.fn()
  const editor = {
    isActive: (name: string) => name === 'docParagraph',
    getAttributes: () => ({ tabStops: stops.length ? JSON.stringify(stops) : null }),
  } as unknown as Editor
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root: Root = createRoot(container)
  act(() => {
    root.render(createElement(Ruler, { section: SECTION, editor, onTabStopsChange }))
  })
  return {
    container,
    onTabStopsChange,
    cleanup: () => {
      act(() => root.unmount())
      container.remove()
    },
  }
}

describe('rulerClientXToTwips', () => {
  it.each([0.5, 0.75, 1, 1.25, 1.5, 2])(
    'maps pointer coordinates accurately at %dx zoom',
    (zoom) => {
      const left = 120
      const rect = mockRulerRect(zoom, left)
      // 3 inches = 4320 twips -> 288px unzoomed -> 288 * zoom on screen
      const targetTwips = 4320
      const clientX = left + (targetTwips / SECTION.pageWidth) * rect.width
      expect(rulerClientXToTwips(clientX, rect, SECTION.pageWidth)).toBe(targetTwips)
    },
  )

  it('returns null for degenerate dimensions', () => {
    expect(rulerClientXToTwips(50, { left: 0, width: 0 }, 12240)).toBeNull()
    expect(rulerClientXToTwips(50, { left: 0, width: 816 }, 0)).toBeNull()
  })
})

describe('Ruler tab-stop click and drag under zoom', () => {
  it.each([0.5, 0.75, 1.25, 1.5, 2])(
    'adds a tab stop at the exact twip coordinate at %dx zoom',
    (zoom) => {
      const left = 80
      const rect = mockRulerRect(zoom, left)
      vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue(rect)
      const { container, onTabStopsChange, cleanup } = mountRuler()
      try {
        const ruler = container.querySelector('.ruler') as HTMLElement
        // Click at 5 inches = 7200 twips (inside content area even at 200% zoom)
        const targetTwips = 7200
        const clientX = left + (targetTwips / SECTION.pageWidth) * rect.width
        act(() => {
          ruler.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, clientX }))
        })
        expect(onTabStopsChange).toHaveBeenCalledTimes(1)
        expect(onTabStopsChange).toHaveBeenLastCalledWith([{ pos: targetTwips, val: 'left' }])

        // Clicking inside the right margin zone at any zoom is ignored
        const rightMarginX = left + ((SECTION.pageWidth - 720) / SECTION.pageWidth) * rect.width
        act(() => {
          ruler.dispatchEvent(
            new MouseEvent('click', { bubbles: true, cancelable: true, clientX: rightMarginX }),
          )
        })
        expect(onTabStopsChange).toHaveBeenCalledTimes(1)
      } finally {
        cleanup()
      }
    },
  )

  it('drags a tab stop accurately at 150% zoom, supports Alt unsnap, and deletes in margins', () => {
    const zoom = 1.5
    const left = 50
    const rect = mockRulerRect(zoom, left)
    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue(rect)
    const { container, onTabStopsChange, cleanup } = mountRuler([{ pos: 2880, val: 'left' }])
    try {
      const stop = container.querySelector('[data-ruler-stop="0"]') as HTMLElement
      const startX = left + (2880 / SECTION.pageWidth) * rect.width
      const targetTwips = 5760 // 4 inches
      const moveX = left + (targetTwips / SECTION.pageWidth) * rect.width

      act(() => {
        stop.dispatchEvent(
          new MouseEvent('mousedown', { bubbles: true, cancelable: true, clientX: startX }),
        )
      })
      expect(document.querySelector('.ruler-drag-guide')).not.toBeNull()
      act(() => {
        document.dispatchEvent(
          new MouseEvent('mousemove', { bubbles: true, cancelable: true, clientX: moveX }),
        )
      })
      expect(stop.style.left).toBe(`${(targetTwips / 1440) * 96}px`)
      act(() => {
        document.dispatchEvent(
          new MouseEvent('mouseup', { bubbles: true, cancelable: true, clientX: moveX }),
        )
      })
      expect(document.querySelector('.ruler-drag-guide')).toBeNull()
      expect(onTabStopsChange).toHaveBeenLastCalledWith([{ pos: targetTwips, val: 'left' }])

      // Alt-drag disables snapping
      const unsnappedTwips = 4345
      const altX = left + (unsnappedTwips / SECTION.pageWidth) * rect.width
      expect(snapTabTwips(unsnappedTwips, true)).toBe(4320)
      expect(snapTabTwips(unsnappedTwips, false)).toBe(4345)
      act(() => {
        stop.dispatchEvent(
          new MouseEvent('mousedown', { bubbles: true, cancelable: true, clientX: startX }),
        )
        document.dispatchEvent(
          new MouseEvent('mouseup', {
            bubbles: true,
            cancelable: true,
            clientX: altX,
            altKey: true,
          }),
        )
      })
      expect(onTabStopsChange).toHaveBeenLastCalledWith([{ pos: unsnappedTwips, val: 'left' }])

      // Dropping into the left margin zone at 150% zoom deletes the stop
      const leftMarginX = left + (720 / SECTION.pageWidth) * rect.width
      act(() => {
        stop.dispatchEvent(
          new MouseEvent('mousedown', { bubbles: true, cancelable: true, clientX: startX }),
        )
        document.dispatchEvent(
          new MouseEvent('mouseup', { bubbles: true, cancelable: true, clientX: leftMarginX }),
        )
      })
      expect(onTabStopsChange).toHaveBeenLastCalledWith(null)
    } finally {
      cleanup()
    }
  })
})
