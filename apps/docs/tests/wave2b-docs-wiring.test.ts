import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { Ribbon } from '../src/renderer/components/Ribbon'
import {
  DEFAULT_STATUS_BAR_PREFS,
  STATUS_BAR_PREFS_KEY,
  extractPdfHeadingBookmarks,
  readStatusBarPrefs,
  writeStatusBarPrefs,
} from '../src/renderer/App'
import { ribbonProps } from './helpers/ribbon-props'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'

describe('Wave 2B Docs wiring', () => {
  let editor: Editor
  let root: Root
  let container: HTMLElement
  const onCommand = vi.fn()

  beforeEach(() => {
    localStorage.clear()
    editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docHeading',
            attrs: { level: 1 },
            content: [{ type: 'text', text: 'Chapter 1' }],
          },
          { type: 'docParagraph', content: [{ type: 'text', text: 'Body paragraph' }] },
          {
            type: 'docHeading',
            attrs: { level: 2 },
            content: [{ type: 'text', text: 'Section 1.1' }],
          },
        ],
      },
    })
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
  })

  afterEach(() => {
    act(() => root.unmount())
    container.remove()
    editor.destroy()
    onCommand.mockClear()
    localStorage.clear()
  })

  function renderRibbon(extra: Record<string, unknown> = {}) {
    act(() =>
      root.render(
        createElement(Ribbon, {
          ...ribbonProps(editor, computeFormatState(editor)),
          hasDoc: true,
          onCommand,
          ...extra,
        }),
      ),
    )
  }

  it('registers ColumnSelect directly in editorExtensions', () => {
    const names = editorExtensions.map((ext) => ext.name)
    expect(names).toContain('columnSelect')
  })

  it('mounts Ribbon with data-ribbon-root, peek overlay on collapsed tab click, CommandSearchBox, and Group Dialog Launchers', () => {
    localStorage.setItem('aidocs.ribbonCollapsed', 'collapsed')
    renderRibbon()

    const ribbonRoot = container.querySelector<HTMLElement>('[data-ribbon-root]')
    expect(ribbonRoot).not.toBeNull()
    expect(ribbonRoot!.classList.contains('ribbon-collapsed')).toBe(true)
    expect(ribbonRoot!.classList.contains('ribbon-peeking')).toBe(false)

    // Clicking a tab while collapsed opens the peek overlay without permanently expanding
    const homeTab = container.querySelector<HTMLButtonElement>('[data-tab="home"]')!
    act(() => homeTab.click())
    expect(ribbonRoot!.classList.contains('ribbon-collapsed')).toBe(true)
    expect(ribbonRoot!.classList.contains('ribbon-peeking')).toBe(true)

    // Group Dialog Launchers on Home tab (Font, Paragraph, Styles)
    const fontLauncher = container.querySelector<HTMLButtonElement>(
      '[data-dialog-launcher="format-font"]',
    )
    const paraLauncher = container.querySelector<HTMLButtonElement>(
      '[data-dialog-launcher="format-paragraph"]',
    )
    const stylesLauncher = container.querySelector<HTMLButtonElement>(
      '[data-dialog-launcher="view-styles-pane"]',
    )
    expect(fontLauncher).not.toBeNull()
    expect(paraLauncher).not.toBeNull()
    expect(stylesLauncher).not.toBeNull()

    act(() => fontLauncher!.click())
    expect(onCommand).toHaveBeenCalledWith('font-dialog')

    // Re-open peek and verify Paragraph and Styles launchers
    act(() => homeTab.click())
    act(() => paraLauncher!.click())
    expect(onCommand).toHaveBeenCalledWith('paragraph-dialog')

    act(() => homeTab.click())
    act(() => stylesLauncher!.click())
    expect(onCommand).toHaveBeenCalledWith('styles-pane')

    // Switch to Layout tab and verify Page Setup dialog launcher
    const layoutTab = container.querySelector<HTMLButtonElement>('[data-tab="layout"]')!
    act(() => layoutTab.click())
    const pageSetupLauncher = container.querySelector<HTMLButtonElement>(
      '[data-dialog-launcher="page-setup"]',
    )
    expect(pageSetupLauncher).not.toBeNull()
    act(() => pageSetupLauncher!.click())
    expect(onCommand).toHaveBeenCalledWith('format-document')

    // Switch to References tab and verify Footnotes dialog launcher
    const refTab = container.querySelector<HTMLButtonElement>('[data-tab="references"]')!
    act(() => refTab.click())
    const footnotesLauncher = container.querySelector<HTMLButtonElement>(
      '[data-dialog-launcher="footnote-options"]',
    )
    expect(footnotesLauncher).not.toBeNull()
    act(() => footnotesLauncher!.click())
    expect(onCommand).toHaveBeenCalledWith('insert-footnote-dialog')

    // CommandSearchBox mounted in tab strip and executes via onCommand
    const searchInput = container.querySelector<HTMLInputElement>(
      '.ribbon-cmd-search input[role="combobox"]',
    )
    expect(searchInput).not.toBeNull()
    act(() => {
      searchInput!.focus()
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
      setter.call(searchInput, 'bold')
      searchInput!.dispatchEvent(new Event('input', { bubbles: true }))
    })
    const boldOpt = container.querySelector<HTMLButtonElement>('[data-command-id="bold"]')
    expect(boldOpt).not.toBeNull()
    act(() => boldOpt!.click())
    expect(onCommand).toHaveBeenCalledWith('bold')
  })

  it('activates Alt KeyTips badges on tabs and forwards KeyTip state to renderQuickActions', () => {
    const qatSnapshots: Array<{ show: boolean; prefix: string }> = []
    renderRibbon({
      renderQuickActions: (kt: { show: boolean; prefix: string }) => {
        qatSnapshots.push(kt)
        return createElement('div', { 'data-test-qat': kt.show ? 'tips-on' : 'tips-off' })
      },
    })

    expect(container.querySelector('[data-keytip="H"]')).toBeNull()

    // Standalone Alt press + release activates level-0 KeyTips
    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Alt', bubbles: true }))
      window.dispatchEvent(new KeyboardEvent('keyup', { key: 'Alt', bubbles: true }))
    })
    expect(container.querySelector('[data-keytip="H"]')).not.toBeNull()
    expect(container.querySelector('[data-keytip="N"]')).not.toBeNull()
    expect(container.querySelector('[data-keytip="JI"]')).not.toBeNull()
    expect(qatSnapshots.at(-1)?.show).toBe(true)

    // Pressing H enters Home level-1 scope and exposes Font/Paragraph launcher badges
    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'h', bubbles: true }))
    })
    expect(container.querySelector('[data-keytip="FN"]')).not.toBeNull()
    expect(container.querySelector('[data-keytip="PG"]')).not.toBeNull()
  })

  it('extracts Heading 1-6 PDF bookmarks with 0-based page index and vertical fraction from PageCut layout', () => {
    const h1El = document.createElement('h1')
    const h2El = document.createElement('h2')
    const domByPos = new Map<number, HTMLElement>()
    editor.state.doc.forEach((node, offset) => {
      if (node.type.name === 'docHeading' && node.attrs.level === 1) domByPos.set(offset, h1El)
      if (node.type.name === 'docHeading' && node.attrs.level === 2) domByPos.set(offset, h2El)
    })

    const layout = {
      blocks: [
        {
          el: h1El,
          top: 100,
          height: 30,
          bottom: 130,
          marginBottom: 0,
          keepNext: false,
          keepLines: false,
          pageBreakBefore: false,
          section: 0,
          text: 'Chapter 1',
        },
        {
          el: h2El,
          top: 1200,
          height: 24,
          bottom: 1224,
          marginBottom: 0,
          keepNext: false,
          keepLines: false,
          pageBreakBefore: false,
          section: 0,
          text: 'Section 1.1',
        },
      ],
      slices: [
        { start: 0, end: 1000, section: 0 },
        { start: 1000, end: 2000, section: 0 },
      ],
      cuts: [
        { start: 0, end: 1000 },
        { start: 1000, end: 2000 },
      ],
    } as unknown as Parameters<typeof extractPdfHeadingBookmarks>[2]

    const bookmarks = extractPdfHeadingBookmarks(
      editor.state.doc,
      undefined,
      layout,
      (pos) => domByPos.get(pos) ?? null,
    )

    expect(bookmarks).toEqual([
      { title: 'Chapter 1', level: 1, page: 0, y: 0.1 },
      { title: 'Section 1.1', level: 2, page: 1, y: 0.2 },
    ])
  })

  it('persists Status Bar customization preferences in localStorage', () => {
    expect(readStatusBarPrefs()).toEqual(DEFAULT_STATUS_BAR_PREFS)
    const updated = { ...DEFAULT_STATUS_BAR_PREFS, language: false, zoom: false }
    writeStatusBarPrefs(updated)
    expect(JSON.parse(localStorage.getItem(STATUS_BAR_PREFS_KEY)!)).toEqual(updated)
    expect(readStatusBarPrefs()).toEqual(updated)
  })

  it('forwards optional bookmarks arg in preload exportPdf and saveMergedPdf wrappers', () => {
    const preloadSrc = readFileSync(resolve(__dirname, '../src/preload/index.ts'), 'utf8')
    expect(preloadSrc).toContain("ipcRenderer.invoke(\n      'docs:export-pdf',")
    expect(preloadSrc).toContain('bookmarks ?? pendingPdfBookmarks')
    expect(preloadSrc).toContain("'docs:save-merged-pdf',")
    expect(preloadSrc).toContain("exposeInMainWorld('docsPdfBookmarks'")
  })
})
