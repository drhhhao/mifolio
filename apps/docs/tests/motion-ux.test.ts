import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { LocaleProvider, setModuleLang } from '../src/renderer/i18n/locale'
import {
  ModalPresence,
  MotionCaret,
  MotionChevron,
  SmoothCollapse,
  SmoothDrawer,
  SmoothDrawerY,
  quadrantOrigin,
} from '../src/renderer/components/motion-helpers'
import { AccessibilityCheckerPane } from '../src/renderer/components/AccessibilityCheckerPane'
import { TablePropertiesDialog } from '../src/renderer/components/TablePropertiesDialog'
import { CompareDocumentsDialog } from '../src/renderer/components/CompareDocumentsDialog'

Object.assign(window, { desktop: { onLanguageChanged: () => () => undefined } })
setModuleLang('en')

function stubMatchMedia(reduced: boolean) {
  vi.stubGlobal('matchMedia', (query: string) => ({
    matches: reduced && query.includes('prefers-reduced-motion: reduce'),
    media: query,
    onchange: null,
    addListener: () => {},
    removeListener: () => {},
    addEventListener: () => {},
    removeEventListener: () => {},
    dispatchEvent: () => false,
  }))
}

describe('Docs smooth damped UX motion primitives', () => {
  let host: HTMLDivElement
  let root: Root

  beforeEach(() => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
    vi.stubGlobal(
      'ResizeObserver',
      class {
        observe() {}
        disconnect() {}
        unobserve() {}
      },
    )
    host = document.createElement('div')
    document.body.appendChild(host)
    root = createRoot(host)
  })

  afterEach(() => {
    act(() => root.unmount())
    host.remove()
    vi.useRealTimers()
    vi.unstubAllGlobals()
  })

  it('SmoothDrawer starts closed on first mount frame (0px -> width expand) and delays unmount during exit', () => {
    vi.useFakeTimers()
    stubMatchMedia(false)
    const render = (open: boolean, resizing = false) =>
      act(() =>
        root.render(
          createElement(SmoothDrawer, {
            open,
            side: 'left',
            width: 248,
            resizing,
            children: createElement('aside', { className: 'nav-pane' }, 'Nav'),
          }),
        ),
      )

    // Initially closed, then opened: frame 0 must NOT hit [data-open='true'] or [data-state='open']
    render(false, false)
    expect(host.querySelector('.ui-motion-drawer')).toBeNull()

    render(true, false)
    const drawer = host.querySelector<HTMLElement>('.ui-motion-drawer.ui-motion-drawer--left')!
    expect(drawer).not.toBeNull()
    expect(drawer.style.getPropertyValue('--ui-drawer-width')).toBe('248px')
    expect(drawer.dataset.open).toBe('false')
    expect(drawer.dataset.state).not.toBe('open')

    // After double-rAF, drawer transitions to open
    act(() => {
      vi.advanceTimersByTime(40)
    })
    expect(drawer.dataset.open).toBe('true')
    expect(drawer.dataset.state).toBe('open')
    expect(drawer.dataset.resizing).toBeUndefined()

    render(true, true)
    expect(drawer.dataset.resizing).toBe('true')

    render(false, false)
    expect(host.querySelector('.ui-motion-drawer')).not.toBeNull()
    expect(drawer.dataset.open).toBe('false')
    expect(drawer.dataset.state).toBe('closing')

    act(() => {
      vi.advanceTimersByTime(220)
    })
    expect(host.querySelector('.ui-motion-drawer')).toBeNull()
  })

  it('SmoothDrawerY also starts collapsed on first mount frame before expanding via rAF', () => {
    vi.useFakeTimers()
    stubMatchMedia(false)
    const render = (open: boolean) =>
      act(() =>
        root.render(
          createElement(SmoothDrawerY, {
            open,
            height: 280,
            children: createElement('section', null, 'Split'),
          }),
        ),
      )

    render(false)
    expect(host.querySelector('.ui-motion-drawer-y')).toBeNull()

    render(true)
    const drawer = host.querySelector<HTMLElement>('.ui-motion-drawer-y')!
    expect(drawer.dataset.open).toBe('false')
    expect(drawer.dataset.state).not.toBe('open')

    act(() => {
      vi.advanceTimersByTime(40)
    })
    expect(drawer.dataset.open).toBe('true')
    expect(drawer.dataset.state).toBe('open')
  })

  it('SmoothDrawer unmounts immediately under prefers-reduced-motion: reduce', () => {
    vi.useFakeTimers()
    stubMatchMedia(true)
    const render = (open: boolean) =>
      act(() =>
        root.render(
          createElement(SmoothDrawer, {
            open,
            side: 'right',
            width: 264,
            children: createElement('aside', null, 'Comments'),
          }),
        ),
      )

    render(true)
    expect(host.querySelector('.ui-motion-drawer')).not.toBeNull()
    render(false)
    expect(host.querySelector('.ui-motion-drawer')).toBeNull()
  })

  it('SmoothDrawerY sets vertical drawer height and resizing flag cleanly', () => {
    stubMatchMedia(true)
    act(() =>
      root.render(
        createElement(SmoothDrawerY, {
          open: true,
          height: 280,
          resizing: true,
          children: createElement('section', null, 'Split'),
        }),
      ),
    )
    const drawer = host.querySelector<HTMLElement>('.ui-motion-drawer-y')!
    expect(drawer).not.toBeNull()
    expect(drawer.style.getPropertyValue('--ui-drawer-height')).toBe('280px')
    expect(drawer.dataset.resizing).toBe('true')
  })

  it('SmoothCollapse, MotionChevron, MotionCaret, and ModalPresence follow open/closing states', () => {
    vi.useFakeTimers()
    stubMatchMedia(false)
    const render = (open: boolean) =>
      act(() =>
        root.render(
          createElement(
            'div',
            null,
            createElement(MotionChevron, { open }),
            createElement(MotionCaret, { open }),
            createElement(SmoothCollapse, {
              open,
              children: createElement('p', null, 'Body'),
            }),
            createElement(ModalPresence, {
              open,
              children: open
                ? createElement(
                    'div',
                    { className: 'modal-backdrop' },
                    createElement('div', { className: 'modal' }, 'Dialog'),
                  )
                : null,
            }),
          ),
        ),
      )

    render(true)
    expect(host.querySelector<HTMLElement>('.ui-motion-chevron')?.dataset.open).toBe('true')
    expect(host.querySelector<HTMLElement>('.ui-motion-caret')?.dataset.open).toBe('true')
    expect(host.querySelector<HTMLElement>('.ui-motion-collapse')?.dataset.open).toBe('true')
    expect(host.querySelector<HTMLElement>('.docs-modal-slot')?.dataset.state).toBe('open')

    render(false)
    expect(host.querySelector<HTMLElement>('.ui-motion-chevron')?.dataset.open).toBeUndefined()
    expect(host.querySelector<HTMLElement>('.ui-motion-collapse')?.dataset.open).toBe('false')
    expect(host.querySelector<HTMLElement>('.docs-modal-slot')?.dataset.state).toBe('closing')

    act(() => {
      vi.advanceTimersByTime(220)
    })
    expect(host.querySelector('.docs-modal-slot')).toBeNull()
    expect(host.querySelector('.ui-motion-collapse')).toBeNull()
  })

  it('quadrantOrigin selects the correct corner when clamped/flipped', () => {
    expect(quadrantOrigin(100, 100, 100, 100)).toBe('top-left')
    expect(quadrantOrigin(900, 100, 680, 100)).toBe('top-right')
    expect(quadrantOrigin(100, 700, 100, 460)).toBe('bottom-left')
    expect(quadrantOrigin(900, 700, 680, 460)).toBe('bottom-right')
  })

  it('AccessibilityCheckerPane and CompareDocumentsDialog use SVG chevron/caret + SmoothCollapse without triangle text glyphs', () => {
    act(() =>
      root.render(
        createElement(LocaleProvider, {
          initial: 'en',
          children: createElement(AccessibilityCheckerPane, {
            issues: [
              {
                id: 'e1',
                ruleId: 'missing-alt-text',
                severity: 'error',
                category: 'Images',
                title: 'Missing alt text',
                detail: 'Add alt text',
                pos: 1,
                endPos: 2,
                nodeType: 'image',
              },
            ],
            onSelectPos: () => {},
            onClose: () => {},
          }),
        }),
      ),
    )
    const toggle = host.querySelector<HTMLButtonElement>('.a11y-group-toggle')!
    expect(toggle.textContent).not.toMatch(/[▸▾▴]/)
    expect(toggle.querySelector('.ui-motion-chevron svg')).not.toBeNull()
    expect(host.querySelector('.ui-motion-collapse')).not.toBeNull()

    act(() =>
      root.render(
        createElement(LocaleProvider, {
          initial: 'en',
          children: createElement(CompareDocumentsDialog, {
            mode: 'compare',
            currentName: 'a.docx',
            userName: 'Tester',
            canWrite: true,
            onPick: async () => null,
            hasTracked: async () => false,
            onRun: () => {},
            onClose: () => {},
          }),
        }),
      ),
    )
    const moreBtn = host.querySelector<HTMLButtonElement>('.cmp-more')!
    expect(moreBtn.textContent).not.toMatch(/[▸▾▴]/)
    expect(moreBtn.querySelector('.ui-motion-caret svg')).not.toBeNull()
  })

  it('TablePropertiesDialog wires all three segmented controls to SpringTrack', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docTable',
            content: [
              {
                type: 'docTableRow',
                content: [
                  {
                    type: 'docTableCell',
                    content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'A' }] }],
                  },
                ],
              },
            ],
          },
        ],
      },
    })
    editor.commands.setTextSelection(4)

    act(() =>
      root.render(
        createElement(LocaleProvider, {
          initial: 'en',
          children: createElement(TablePropertiesDialog, {
            editor,
            sectionContentWidthPx: 600,
            onClose: () => {},
          }),
        }),
      ),
    )
    const tracks = host.querySelectorAll('.table-properties-segments.spring-track')
    expect(tracks).toHaveLength(3)
    expect(host.querySelectorAll('.table-properties-segment[data-spring-key]').length).toBe(9)
    editor.destroy()
  })
})
