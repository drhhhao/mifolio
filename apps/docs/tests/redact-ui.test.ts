import { describe, expect, it, vi } from 'vitest'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { act } from 'react'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { hasRedactionIn } from '../src/renderer/editor/redaction'
import { LocaleProvider, setModuleLang } from '../src/renderer/i18n/locale'
import { EditorContextMenu } from '../src/renderer/components/ContextMenu'
import { RedactDialog } from '../src/renderer/editor/RedactDialog'

/**
 * The user-facing half of withholding a span: the right-click item that asks for
 * a label, and the dialog that shows the resulting marker before committing.
 *
 * The two halves are tested together at the end, because the point of the item
 * is what it does to the document, not that it renders.
 */

const LABEL = 'Hide the selection from AI'
const SHOW_LABEL = 'Show the selection to AI again'

function createEditor(): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { docxIndex: 0 },
          content: [{ type: 'text', text: 'call the client about the order' }],
        },
      ],
    },
  })
}

function select(editor: Editor, from: number, to: number) {
  editor.view.dispatch(
    editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to)),
  )
}

/** Put the redaction mark over a stretch of the fixture, as the menu would. */
function withhold(editor: Editor, from: number, to: number) {
  select(editor, from, to)
  editor.commands.setRedaction('client phone')
}

function render(element: React.ReactElement): { container: HTMLElement; unmount: () => void } {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  act(() => root.render(createElement(LocaleProvider, { initial: 'en', children: element })))
  return {
    container,
    unmount: () => {
      act(() => root.unmount())
      container.remove()
    },
  }
}

const noop = () => {}

function menuProps(editor: Editor, overrides: Record<string, unknown> = {}) {
  return {
    editor,
    menu: { x: 10, y: 10 },
    onClose: noop,
    onCommand: noop,
    onViewImage: noop,
    onSaveImageAs: noop,
    ...overrides,
  }
}

const item = (container: Element, label: string) =>
  container.querySelector<HTMLButtonElement>(`.ctx-item:has(.ctx-label)`) &&
  [...container.querySelectorAll<HTMLButtonElement>('.ctx-item')].find(
    (b) => b.querySelector('.ctx-label')?.textContent === label,
  )

Object.assign(window, { desktop: { onLanguageChanged: () => () => undefined } })
setModuleLang('en')

describe('RedactDialog', () => {
  function open(overrides: Partial<React.ComponentProps<typeof RedactDialog>> = {}) {
    const onSubmit = vi.fn()
    const onCancel = vi.fn()
    const view = render(
      createElement(RedactDialog, { seed: 'client phone', onSubmit, onCancel, ...overrides }),
    )
    const input = view.container.querySelector<HTMLInputElement>('input')!
    const primary = [...view.container.querySelectorAll('button')].find((b) =>
      b.classList.contains('primary'),
    )!
    return { ...view, input, primary, onSubmit, onCancel }
  }

  it('offers the selected text as a starting label', () => {
    const { input, unmount } = open()
    expect(input.value).toBe('client phone')
    unmount()
  })

  it('shows the marker the model will see, and follows what is typed', () => {
    // the reader must know what is about to be exposed before committing
    const { container, input, unmount } = open()
    const preview = () => container.querySelector('.redact-preview')!.textContent
    expect(preview()).toBe('{{client phone}}')
    act(() => {
      const setter = Object.getOwnPropertyDescriptor(
        window.HTMLInputElement.prototype,
        'value',
      )!.set!
      setter.call(input, 'order number')
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
    expect(preview()).toBe('{{order number}}')
    unmount()
  })

  it('previews the neutral fallback for an empty label', () => {
    const { container, input, unmount } = open({ seed: '' })
    expect(container.querySelector('.redact-preview')!.textContent).toBe('{{private}}')
    act(() => {
      const setter = Object.getOwnPropertyDescriptor(
        window.HTMLInputElement.prototype,
        'value',
      )!.set!
      setter.call(input, '')
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
    expect(container.querySelector('.redact-preview')!.textContent).toBe('{{private}}')
    unmount()
  })

  it('submits the sanitized label, dropping characters that would blur the marker', () => {
    const { input, primary, onSubmit, unmount } = open({ seed: '' })
    act(() => {
      const setter = Object.getOwnPropertyDescriptor(
        window.HTMLInputElement.prototype,
        'value',
      )!.set!
      setter.call(input, 'a{b}c')
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
    act(() => primary.click())
    expect(onSubmit).toHaveBeenCalledWith('abc')
    unmount()
  })

  it('cannot be committed while the label is empty', () => {
    const { primary, onSubmit, unmount } = open({ seed: '' })
    expect(primary.disabled).toBe(true)
    act(() => primary.click())
    expect(onSubmit).not.toHaveBeenCalled()
    unmount()
  })

  it('submits on Enter and cancels on Escape', () => {
    const key = (input: HTMLInputElement, k: string) =>
      act(() => input.dispatchEvent(new KeyboardEvent('keydown', { key: k, bubbles: true })))
    const enter = open()
    key(enter.input, 'Enter')
    expect(enter.onSubmit).toHaveBeenCalledWith('client phone')
    enter.unmount()

    const esc = open()
    key(esc.input, 'Escape')
    expect(esc.onCancel).toHaveBeenCalledOnce()
    expect(esc.onSubmit).not.toHaveBeenCalled()
    esc.unmount()
  })

  it('cancels without submitting when the backdrop is dismissed', () => {
    const { container, onSubmit, onCancel, unmount } = open()
    act(() => {
      const backdrop = container.querySelector<HTMLElement>('.modal-backdrop')!
      backdrop.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, clientX: 0, clientY: 0 }))
    })
    expect(onCancel).toHaveBeenCalledOnce()
    expect(onSubmit).not.toHaveBeenCalled()
    unmount()
  })
})

describe('EditorContextMenu — built-in AI withholding items omitted', () => {
  it('omits both redact and unredact items while built-in AI is offloaded', () => {
    const editor = createEditor()
    withhold(editor, 10, 16)
    select(editor, 10, 16)
    const { container, unmount } = render(createElement(EditorContextMenu, menuProps(editor)))
    expect(item(container, LABEL)).toBeUndefined()
    expect(item(container, SHOW_LABEL)).toBeUndefined()
    unmount()
    editor.destroy()
  })
})

describe('hasRedactionIn — is there something to stop withholding here', () => {
  it('sees a range that lies wholly inside a withheld span', () => {
    const editor = createEditor()
    withhold(editor, 10, 16) // "client"
    expect(hasRedactionIn(editor, 11, 14)).toBe(true)
    editor.destroy()
  })

  it('sees a range that only clips the edge of a span', () => {
    // `unsetRedaction` clears the whole selection, so a partial selection is
    // still a reason to offer the entry rather than a reason to hide it
    const editor = createEditor()
    withhold(editor, 10, 16)
    expect(hasRedactionIn(editor, 5, 12)).toBe(true)
    editor.destroy()
  })

  it('reports plain text as withheld by nothing', () => {
    const editor = createEditor()
    expect(hasRedactionIn(editor, 10, 16)).toBe(false)
    editor.destroy()
  })

  it('reports an empty range as nothing, so a bare caret is not an offer', () => {
    // the mark is `inclusive: false`, so a caret inside the span carries no
    // mark of its own and clearing "here" would be a control that does nothing
    const editor = createEditor()
    withhold(editor, 10, 16)
    expect(hasRedactionIn(editor, 12, 12)).toBe(false)
    editor.destroy()
  })
})

describe('the redaction styles', () => {
  // jsdom never applies the stylesheet, so nothing above can catch a class
  // that was never written or a colour that ignores the theme.
  const css = readFileSync(join(__dirname, '..', 'src', 'renderer', 'styles.css'), 'utf8')
  const rule = (selector: string) => {
    const at = css.indexOf(`\n${selector} {`)
    expect(at, `${selector} is not defined in styles.css`).toBeGreaterThan(-1)
    return css.slice(at, css.indexOf('}', at))
  }

  it('defines every class the dialog and the mark render', () => {
    for (const selector of ['.redact-span', '.redact-desc', '.redact-preview']) {
      expect(rule(selector).length).toBeGreaterThan(0)
    }
  })

  it('draws the mark with theme variables, not colours of its own', () => {
    const span = rule('.redact-span')
    expect(span).toContain('var(--accent)')
    expect(span).not.toMatch(/#[0-9a-fA-F]{3,8}\b/)
    expect(span).not.toMatch(/\brgba?\(|\bhsla?\(/)
  })

  it('underlines the withheld span, so it reads differently from a highlight', () => {
    // every other decoration here is a fill or a style; a rule is what says
    // "the model cannot see this" at a glance
    expect(rule('.redact-span')).toMatch(/border-bottom:\s*2px solid/)
  })
})
