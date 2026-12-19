import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor, Node } from '@tiptap/core'
import { EditableSplitPane, clampSplitHeight } from '../src/renderer/components/EditableSplitPane'
import { strings } from '../src/renderer/i18n/strings'

const mounted: Array<{ root: Root; host: HTMLElement }> = []
const editors: Editor[] = []

afterEach(async () => {
  for (const { root, host } of mounted.splice(0)) {
    await act(async () => root.unmount())
    host.remove()
  }
  for (const ed of editors.splice(0)) {
    ed.destroy()
  }
})

function createSimpleEditor(initialParagraphs: string[]): Editor {
  const Doc = Node.create({ name: 'doc', topNode: true, content: 'block+' })
  const Text = Node.create({ name: 'text', group: 'inline' })
  const Paragraph = Node.create({
    name: 'paragraph',
    group: 'block',
    content: 'inline*',
    renderHTML() {
      return ['p', 0]
    },
  })
  const editor = new Editor({
    extensions: [Doc, Text, Paragraph],
    content: {
      type: 'doc',
      content: initialParagraphs.map((text) => ({
        type: 'paragraph',
        content: text ? [{ type: 'text', text }] : [],
      })),
    },
  })
  editors.push(editor)
  return editor
}

function makePointerEvent(
  type: 'pointerdown' | 'pointermove' | 'pointerup',
  init: { clientY: number; pointerId?: number; button?: number },
): Event {
  const ev = new Event(type, { bubbles: true, cancelable: true })
  Object.defineProperties(ev, {
    clientY: { value: init.clientY },
    pointerId: { value: init.pointerId ?? 1 },
    button: { value: init.button ?? 0 },
  })
  return ev
}

describe('EditableSplitPane', () => {
  it('clamps split heights cleanly within bounds', () => {
    expect(clampSplitHeight(80, 120, 600)).toBe(120)
    expect(clampSplitHeight(300, 120, 600)).toBe(300)
    expect(clampSplitHeight(900, 120, 600)).toBe(600)
  })

  it('syncs edits bidirectionally between primary editor and split EditorView while keeping independent scroll', async () => {
    const primary = createSimpleEditor(['First paragraph', 'Second paragraph'])
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    mounted.push({ root, host })

    let capturedSplitView: typeof primary.view | null = null
    const onSplitViewReady = (v: typeof primary.view | null) => {
      capturedSplitView = v
    }

    await act(async () => {
      root.render(
        createElement(EditableSplitPane, {
          primaryEditor: primary,
          onClose: vi.fn(),
          initialHeightPx: 260,
          onSplitViewReady,
        }),
      )
    })

    const splitPm = host.querySelector<HTMLElement>('.editable-split-host .ProseMirror')!
    const splitScroll = host.querySelector<HTMLElement>('.editable-split-scroll')!
    expect(splitPm).not.toBeNull()
    expect(splitPm.textContent).toContain('First paragraph')
    expect(splitPm.textContent).toContain('Second paragraph')

    // Simulate independent scroll position in the bottom pane
    splitScroll.scrollTop = 185

    // Primary -> Split sync
    await act(async () => {
      primary.view.dispatch(primary.state.tr.insertText(' updated', 16))
    })
    expect(splitPm.textContent).toContain('First paragraph updated')
    expect(splitScroll.scrollTop).toBe(185)

    // Split -> Primary sync via the live secondary ProseMirror EditorView
    expect(capturedSplitView).not.toBeNull()

    await act(async () => {
      capturedSplitView!.dispatch(
        capturedSplitView!.state.tr.insertText(
          ' [from split]',
          capturedSplitView!.state.doc.content.size - 1,
        ),
      )
    })

    expect(primary.state.doc.textContent).toContain('[from split]')
    expect(splitPm.textContent).toContain('[from split]')
  })

  it('resizes via horizontal divider pointer drag and keyboard arrows', async () => {
    const primary = createSimpleEditor(['Resizable pane'])
    const onHeightChange = vi.fn()
    const onClose = vi.fn()
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    mounted.push({ root, host })

    await act(async () => {
      root.render(
        createElement(EditableSplitPane, {
          primaryEditor: primary,
          onClose,
          initialHeightPx: 260,
          minHeightPx: 120,
          maxHeightPx: 600,
          onHeightChange,
        }),
      )
    })

    const pane = host.querySelector<HTMLElement>('.editable-split-pane')!
    const divider = host.querySelector<HTMLElement>('.editable-split-divider')!
    divider.setPointerCapture = vi.fn()
    divider.hasPointerCapture = vi.fn(() => true)
    divider.releasePointerCapture = vi.fn()

    expect(pane.style.height).toBe('260px')

    // Drag divider upward by 80px -> bottom pane grows to 340px
    await act(async () => {
      divider.dispatchEvent(makePointerEvent('pointerdown', { clientY: 400, pointerId: 3 }))
      divider.dispatchEvent(makePointerEvent('pointermove', { clientY: 320, pointerId: 3 }))
      divider.dispatchEvent(makePointerEvent('pointerup', { clientY: 320, pointerId: 3 }))
    })
    expect(pane.style.height).toBe('340px')
    expect(onHeightChange).toHaveBeenLastCalledWith(340)

    // Keyboard ArrowDown shrinks by 16px -> 324px
    await act(async () => {
      divider.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true }))
    })
    expect(pane.style.height).toBe('324px')

    // Close button calls onClose
    await act(async () => {
      host.querySelector<HTMLButtonElement>('.editable-split-close')!.click()
    })
    expect(onClose).toHaveBeenCalledTimes(1)
  })

  it('keeps split-doc interactive in CSS and describes live editing in i18n labels', () => {
    const stylesCss = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
    const splitCss = readFileSync(
      join(__dirname, '../src/renderer/components/EditableSplitPane.css'),
      'utf8',
    )
    expect(stylesCss).not.toMatch(/\.split-doc\s*\{[^}]*pointer-events\s*:\s*none/)
    expect(splitCss).toMatch(/\.editable-split-host\s+\.ProseMirror\.split-doc/)
    expect(splitCss).toContain('pointer-events: auto;')
    expect(splitCss).toContain('user-select: text;')
    expect(splitCss).toContain('cursor: text;')
    expect(strings.en.appSplitPaneLabel.toLowerCase()).not.toContain('read-only')
    expect(strings.zh.appSplitPaneLabel).not.toContain('只读')
  })
})
