import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { GraphView } from '../src/renderer/components/GraphView'
import type { WikiGraph } from '../src/shared/ipc'

/**
 * GraphView mount, close, Escape, legend, and sidebar smoke tests.
 * The overlay covers the ribbon strip, whose native drag region swallows
 * clicks unless <html> carries `markdown-graph-open` (mifolio#2134).
 */

const onClose = vi.fn()
const onOpen = vi.fn()

async function renderGraph(current: string | null = null): Promise<void> {
  const container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
  await act(async () => root!.render(createElement(GraphView, { current, onClose, onOpen })))
}

let root: Root | null = null
let origMarkdownApi: typeof window.markdownApi

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  onClose.mockClear()
  onOpen.mockClear()
  origMarkdownApi = window.markdownApi
})

afterEach(() => {
  if (root) act(() => root!.unmount())
  root = null
  document.body.innerHTML = ''
  window.markdownApi = origMarkdownApi
  vi.unstubAllGlobals()
})

describe('GraphView close paths (mifolio#2134)', () => {
  it('a press on the close button calls onClose', async () => {
    await renderGraph()
    const button = document.querySelector<HTMLButtonElement>('.graph-close')
    expect(button).not.toBeNull()
    await act(async () => {
      button!.dispatchEvent(new MouseEvent('click', { bubbles: true }))
    })
    expect(onClose).toHaveBeenCalledTimes(1)
  })

  it('Escape closes when no node is selected', async () => {
    await renderGraph()
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }))
    })
    expect(onClose).toHaveBeenCalledTimes(1)
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }))
    })
    expect(onClose).toHaveBeenCalledTimes(1)
  })

  it('marks the graph open on <html> while mounted, and clears it on unmount', async () => {
    await renderGraph()
    expect(document.documentElement.classList.contains('markdown-graph-open')).toBe(true)
    act(() => root!.unmount())
    root = null
    expect(document.documentElement.classList.contains('markdown-graph-open')).toBe(false)
  })
})

describe('GraphView legend and structured navigator', () => {
  it('renders count chip, collapsible legend pill, and topic/folder navigator', async () => {
    const sample: WikiGraph = {
      nodes: [
        { path: '/v/design/a.md', name: 'a', relPath: 'design/a.md' },
        { path: '/v/design/b.md', name: 'b', relPath: 'design/b.md' },
        { path: '/v/orphan.md', name: 'orphan', relPath: 'orphan.md' },
      ],
      edges: [
        { from: '/v/design/a.md', to: '/v/design/b.md' },
        { from: '/v/design/b.md', to: '/v/design/a.md' },
      ],
      truncated: false,
      totalNotes: 3,
    }
    window.markdownApi = {
      ...origMarkdownApi,
      wikiGraph: vi.fn().mockResolvedValue(sample),
    } as typeof window.markdownApi

    await renderGraph('/v/design/a.md')

    expect(document.querySelector('.md-count-chip')?.textContent).toBe('3')
    expect(document.querySelector('.graph-side')).not.toBeNull()
    expect(document.querySelectorAll('.graph-seg-btn').length).toBe(2)

    // In unselected overview, legend starts collapsed as a pill and opens on click
    expect(document.querySelector('.graph-legend')).toBeNull()
    const reopenBtn = document.querySelector<HTMLButtonElement>('.graph-legend-pill')
    expect(reopenBtn).not.toBeNull()
    await act(async () => {
      reopenBtn!.click()
    })
    expect(document.querySelector('.graph-legend')).not.toBeNull()
    expect(document.querySelector('.graph-legend-foot')?.textContent).toContain('1')

    const hideBtn = document.querySelector<HTMLButtonElement>('.graph-legend-close')
    expect(hideBtn).not.toBeNull()
    await act(async () => {
      hideBtn!.click()
    })
    // Bidirectional exit keeps the legend mounted in data-state="closing" briefly before unmount
    const closingLegend = document.querySelector('.graph-legend')
    if (closingLegend) {
      expect(closingLegend.getAttribute('data-state')).toBe('closing')
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 180))
      })
    }
    expect(document.querySelector('.graph-legend')).toBeNull()

    // Switching to Folder tab lists real folders
    const folderTab = document.querySelectorAll<HTMLButtonElement>('.graph-seg-btn')[1]!
    await act(async () => {
      folderTab.click()
    })
    expect(document.querySelector('.graph-f-sec')).not.toBeNull()
  })
})
