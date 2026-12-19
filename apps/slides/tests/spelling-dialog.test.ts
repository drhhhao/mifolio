/**
 * Unit & component tests for Slides Wave 1B wiring:
 * - P0-08: Offline SpellingDialog (shapes, groups, tables, speaker notes) + spellCheck={true}
 * - P0-04: SlideSizeDialog scaleMode pass-through in App.tsx
 * - P0-05: EncryptedDeckPasswordDialog & ChangeDeckPasswordDialog wiring
 * - P0-16: ExternalReloadToast localized lang prop wiring
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { flushSync } from 'react-dom'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import { LocaleProvider } from '../src/renderer/i18n/locale'
import {
  SLIDES_SPELL_DICTIONARY_KEY,
  SpellingDialog,
  collectSlidesTextEntries,
  loadSlidesLearnedWords,
  replaceWholeWord,
  runSlidesSpellCheck,
  tokenizeSpellText,
  type SlidesSpellEngine,
} from '../src/renderer/components/SpellingDialog'

const here = dirname(fileURLToPath(import.meta.url))
const read = (rel: string) => readFileSync(join(here, '..', rel), 'utf8')

function textLayout(text: string, opts?: { noProof?: boolean; equation?: boolean }) {
  return {
    lines: [
      {
        paraStart: true,
        align: 'left' as const,
        top: 0,
        height: 20,
        baselineY: 16,
        runs: [
          {
            text,
            fontFamily: 'Arial',
            fontSizePx: 16,
            color: '#000000',
            x: 0,
            baselineY: 16,
            widthPx: 80,
            ...(opts?.noProof ? { noProof: true } : {}),
            ...(opts?.equation ? { equation: { mathml: '<math/>' } } : {}),
          },
        ],
      },
    ],
    insets: { l: 0, t: 0, r: 0, b: 0 },
    anchor: 'top' as const,
    fontScale: 1,
    contentHeight: 20,
    wrap: true,
  }
}

function sampleSlides(): RenderSlide[] {
  return [
    {
      widthPx: 960,
      heightPx: 540,
      scale: 1,
      background: { kind: 'solid', color: '#ffffff' },
      nodes: [
        {
          type: 'shape',
          sourceId: 's1',
          box: { x: 10, y: 10, w: 300, h: 60, rotationDeg: 0 },
          text: textLayout('Helo world from teh slide'),
        },
        {
          type: 'shape',
          sourceId: 's-noproof',
          box: { x: 10, y: 80, w: 200, h: 40, rotationDeg: 0 },
          text: textLayout('XyzzyNoProof', { noProof: true }),
        },
        {
          type: 'group',
          sourceId: 'g1',
          box: { x: 10, y: 140, w: 300, h: 80, rotationDeg: 0 },
          children: [
            {
              type: 'text',
              sourceId: 'g1-child',
              box: { x: 0, y: 0, w: 200, h: 40, rotationDeg: 0 },
              text: textLayout('Grouped wrd'),
            },
          ],
        },
      ],
    } as unknown as RenderSlide,
    {
      widthPx: 960,
      heightPx: 540,
      scale: 1,
      background: { kind: 'solid', color: '#ffffff' },
      nodes: [
        {
          type: 'table',
          sourceId: 'tbl1',
          box: { x: 20, y: 20, w: 400, h: 120, rotationDeg: 0 },
          cells: [
            {
              x: 0,
              y: 0,
              w: 200,
              h: 60,
              row: 0,
              col: 0,
              fill: { kind: 'none' },
              text: textLayout('Quaterly revenue'),
            },
            {
              x: 200,
              y: 0,
              w: 200,
              h: 60,
              row: 0,
              col: 1,
              fill: { kind: 'none' },
              text: textLayout('teh total'),
            },
          ],
          gridX: [0, 200, 400],
          gridY: [0, 60],
        },
      ],
    } as unknown as RenderSlide,
  ]
}

const mockEngine: SlidesSpellEngine = {
  isWordMisspelled: (w) => ['Helo', 'teh', 'wrd', 'Quaterly', 'Notebad'].includes(w),
  getWordSuggestions: (w) => {
    const map: Record<string, string[]> = {
      Helo: ['Hello', 'Help'],
      teh: ['the', 'ten'],
      wrd: ['word', 'ward'],
      Quaterly: ['Quarterly'],
      Notebad: ['Notepad', 'Notebook'],
    }
    return map[w] ?? []
  },
}

describe('P0-08: Slides offline spellcheck pure helpers', () => {
  it('collects shapes, group descendants, table cells, and speaker notes while skipping noProof', () => {
    const entries = collectSlidesTextEntries(sampleSlides(), ['Speaker Notebad reminder', ''])
    expect(
      entries.map((e) => [e.slideIndex, e.sourceKind, e.sourceId, e.topLevelSourceId]),
    ).toEqual([
      [0, 'shape', 's1', 's1'],
      [0, 'shape', 'g1-child', 'g1'],
      [0, 'notes', 'notes', ''],
      [1, 'table', 'tbl1', 'tbl1'],
      [1, 'table', 'tbl1', 'tbl1'],
    ])
  })

  it('tokenizes words while ignoring URLs and emails', () => {
    expect(tokenizeSpellText('Visit https://exampel.com or user@exampel.org for Helo wrd')).toEqual(
      ['Visit', 'or', 'for', 'Helo', 'wrd'],
    )
  })

  it('replaces standalone words with case preservation', () => {
    expect(replaceWholeWord('Helo world, Helo!', 'Helo', 'hello', false)).toBe('Hello world, Helo!')
    expect(replaceWholeWord('teh cat and teh dog', 'teh', 'the', true)).toBe('the cat and the dog')
    expect(replaceWholeWord('TEH cat', 'TEH', 'the', false)).toBe('THE cat')
  })

  it('filters out learned and session-ignored words', () => {
    const entries = collectSlidesTextEntries(sampleSlides(), ['Speaker Notebad reminder', ''])
    const findings = runSlidesSpellCheck(entries, mockEngine, new Set(['helo']), new Set(['wrd']))
    expect(findings.map((f) => [f.slideIndex, f.sourceKind, f.word])).toEqual([
      [0, 'shape', 'teh'],
      [0, 'notes', 'Notebad'],
      [1, 'table', 'Quaterly'],
      [1, 'table', 'teh'],
    ])
  })
})

describe('P0-08: SpellingDialog component interactions', () => {
  let mounted: { root: Root; container: HTMLElement } | null = null

  beforeEach(() => {
    localStorage.clear()
  })

  afterEach(() => {
    mounted?.root.unmount()
    mounted?.container.remove()
    mounted = null
    document.body.innerHTML = ''
    vi.restoreAllMocks()
  })

  function mountDialog(
    opts: {
      notes?: string[]
      ignored?: Set<string>
    } = {},
  ) {
    const notes = opts.notes ?? ['Speaker Notebad teh reminder', '']
    const findReplace = vi.fn(async () => ({ count: 1, update: { slides: [], order: [] } }))
    const setNotes = vi.fn(async () => true)
    const addSpellWord = vi.fn(async () => true)
    const onNavigate =
      vi.fn<
        (slideIndex: number, sourceId: string, sourceKind: 'shape' | 'table' | 'notes') => void
      >()
    const onSlideUpdate = vi.fn<(update: unknown) => void>()
    const onNotesUpdated = vi.fn<(slideIndex: number, nextText: string) => void>()
    const onClose = vi.fn<() => void>()
    const ignored = opts.ignored ?? new Set<string>()

    ;(window as unknown as { slidesApi: unknown }).slidesApi = {
      onLanguageChanged: () => () => {},
      getNotes: vi.fn(async (idx: number) => notes[idx] ?? ''),
      setNotes,
      findReplace,
      addSpellWord,
      beginHistoryBatch: vi.fn(async () => {}),
      endHistoryBatch: vi.fn(async () => {}),
    }

    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    mounted = { root, container }

    const dialogEl = createElement(SpellingDialog, {
      slides: sampleSlides(),
      sessionIgnoredRef: { current: ignored },
      onNavigate,
      onSlideUpdate,
      onNotesUpdated,
      spellEngine: mockEngine,
      onClose,
    })

    flushSync(() => {
      root.render(createElement(LocaleProvider, { initial: 'en', children: dialogEl }))
    })

    return {
      container,
      findReplace,
      setNotes,
      addSpellWord,
      onNavigate,
      onSlideUpdate,
      onNotesUpdated,
      onClose,
      ignored,
    }
  }

  const buttonByText = (container: HTMLElement, text: string): HTMLButtonElement => {
    const btn = [...container.querySelectorAll('button')].find(
      (b) => b.textContent?.trim() === text,
    )
    if (!btn) throw new Error(`Button not found: ${text}`)
    return btn
  }

  it('auto-navigates to the first finding and supports Ignore Once, Ignore All, Add to Dictionary, Change, and Change All', async () => {
    const ctx = mountDialog()

    await vi.waitFor(() => {
      expect(ctx.container.textContent).toContain('1 of 7')
      expect(ctx.onNavigate).toHaveBeenCalledWith(0, 's1', 'shape')
    })

    // 1. Change "Helo" -> "Hello" (first suggestion pre-filled)
    flushSync(() => {
      buttonByText(ctx.container, 'Change').click()
    })
    await vi.waitFor(() => {
      expect(ctx.findReplace).toHaveBeenCalledWith({
        find: 'Helo',
        replace: 'Hello',
        matchCase: true,
        firstOnly: true,
        slideIndex: 0,
        elementId: 's1',
      })
      expect(ctx.onSlideUpdate).toHaveBeenCalledTimes(1)
    })

    // Next finding is "teh" (appears in shape, notes, and table -> 3 occurrences out of 6 remaining)
    await vi.waitFor(() => {
      expect(ctx.container.textContent).toContain('1 of 6')
    })

    // 2. Change All "teh" -> "the" (updates both slides and speaker notes!)
    flushSync(() => {
      buttonByText(ctx.container, 'Change All').click()
    })
    await vi.waitFor(() => {
      expect(ctx.setNotes).toHaveBeenCalledWith({
        slideIndex: 0,
        text: 'Speaker Notebad the reminder',
      })
      expect(ctx.onNotesUpdated).toHaveBeenCalledWith(0, 'Speaker Notebad the reminder')
    })

    // Remaining findings: "wrd" (group), "Notebad" (notes), "Quaterly" (table) -> 3 left
    await vi.waitFor(() => {
      expect(ctx.container.textContent).toContain('1 of 3')
    })

    // 3. Ignore All on "wrd"
    flushSync(() => {
      buttonByText(ctx.container, 'Ignore All').click()
    })
    expect(ctx.ignored.has('wrd')).toBe(true)
    await vi.waitFor(() => {
      expect(ctx.container.textContent).toContain('1 of 2')
    })

    // 4. Add to Dictionary on "Notebad"
    flushSync(() => {
      buttonByText(ctx.container, 'Add to Dictionary').click()
    })
    await vi.waitFor(() => {
      expect(ctx.addSpellWord).toHaveBeenCalledWith('Notebad')
    })
    expect(loadSlidesLearnedWords()).toContain('notebad')
    expect(localStorage.getItem(SLIDES_SPELL_DICTIONARY_KEY)).toContain('notebad')

    // 5. Ignore Once on "Quaterly" -> completes spellcheck
    await vi.waitFor(() => {
      expect(ctx.container.textContent).toContain('1 of 1')
    })
    flushSync(() => {
      buttonByText(ctx.container, 'Ignore Once').click()
    })
    await vi.waitFor(() => {
      expect(ctx.container.textContent).toContain('Spell check complete')
    })
  })
})

describe('Wave 1B Slides wiring checks (P0-04, P0-05, P0-08, P0-16)', () => {
  it('P0-04: forwards scaleMode from SlideSizeDialog onApply to window.slidesApi.setSlideSize', () => {
    const app = read('src/renderer/App.tsx')
    expect(app).toContain('onApply={(cx, cy, scaleMode) => {')
    expect(app).toContain('applySlideSize(cx, cy, scaleMode)')
    expect(app).toContain('.setSlideSize({ cx, cy, ...(scaleMode ? { scaleMode } : {}) })')
  })

  it('P0-05: mounts EncryptedDeckPasswordDialog & ChangeDeckPasswordDialog and wires Ribbon Protect + File menu', () => {
    const app = read('src/renderer/App.tsx')
    expect(app).toContain("result.errorCode === 'ENCRYPTED'")
    expect(app).toContain('window.slidesApi.openWithPassword(')
    expect(app).toContain('window.slidesApi.getEncryptionState')
    expect(app).toContain('window.slidesApi.setPassword({ password, saveNow: false })')
    expect(app).toContain('<EncryptedDeckPasswordDialog')
    expect(app).toContain('<ChangeDeckPasswordDialog')

    const ribbon = read('src/renderer/components/Ribbon.tsx')
    expect(ribbon).toContain('onOpenPasswordDialog')
    expect(ribbon).toContain('deckEncrypted')
  })

  it('P0-08: enables spellCheck={true} in NotesText, SmartArtInlineEdit, SmartArtTextPane and wires Spelling button', () => {
    expect(read('src/renderer/components/NotesText.tsx')).toContain('spellCheck={true}')
    expect(read('src/renderer/components/SmartArtInlineEdit.tsx')).toContain('spellCheck={true}')
    expect(read('src/renderer/components/SmartArtTextPane.tsx')).toContain('spellCheck={true}')
    expect(read('src/renderer/App.tsx')).not.toContain('spelling: () => {}')
    expect(read('src/renderer/App.tsx')).toContain('<SpellingDialog')
    expect(read('src/renderer/components/Ribbon.tsx')).toContain("onCommand('spelling')")
  })

  it('P0-16: removes hardcoded zh/en ExternalReloadToast label in Slides App.tsx and passes lang', () => {
    const app = read('src/renderer/App.tsx')
    expect(app).toContain('<ExternalReloadToast reloadedAt={externalReloadedAt} lang={lang} />')
    expect(app).not.toContain("lang.startsWith('zh') ? '已自动更新' : 'Auto-updated'")
  })
})
