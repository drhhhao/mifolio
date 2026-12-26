/**
 * Offline Spelling dialog (F7 / Review -> Proofing -> Spelling / Tools -> Spelling).
 *
 * Walks every slide's text shapes (including group members), table cells, and
 * speaker notes, checks words locally through Electron's native spellchecker
 * (`webFrame.isWordMisspelled` / `webFrame.getWordSuggestions`), and offers
 * Suggestions, Ignore Once, Ignore All, Add to Dictionary, Change, and Change All
 * while jumping to and selecting the slide/object containing each finding.
 * Nothing leaves the machine.
 */
import { useCallback, useEffect, useMemo, useRef, useState, type CSSProperties } from 'react'
import type {
  GroupRenderNode,
  RenderNode,
  RenderSlide,
  RenderTextLayout,
  ShapeRenderNode,
  TableRenderNode,
} from '@mifolio/pptx-render'
import type { SlideUpdate } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'

/** Native spellchecker bridge exposed by preload (`window.nativeSpell` / `window.slidesApi`). */
export interface SlidesSpellEngine {
  isWordMisspelled(word: string): boolean
  getWordSuggestions(word: string): string[]
}

export type SlidesSpellSourceKind = 'shape' | 'table' | 'notes'

export interface SlidesSpellEntry {
  readonly slideIndex: number
  readonly sourceKind: SlidesSpellSourceKind
  /** Node id (or `'notes'` for speaker notes). */
  readonly sourceId: string
  /** Top-level slide node id to select & target in `findReplace` (empty for notes). */
  readonly topLevelSourceId: string
  readonly cell?: { readonly row: number; readonly col: number }
  readonly text: string
}

export interface SlidesSpellFinding {
  readonly id: string
  readonly slideIndex: number
  readonly sourceKind: SlidesSpellSourceKind
  readonly sourceId: string
  readonly topLevelSourceId: string
  readonly cell?: { readonly row: number; readonly col: number }
  readonly word: string
  readonly context: string
  readonly suggestions: readonly string[]
}

const MAX_SUGGESTIONS = 8
const MAX_WORD_CHARS = 64
const DICTIONARY_CAP = 500
const HAS_LETTER = /\p{L}/u

export const SLIDES_SPELL_DICTIONARY_KEY = 'aislides.spell-dictionary'

export type StringStorage = Pick<Storage, 'getItem' | 'setItem'>

export function loadSlidesLearnedWords(
  storage: StringStorage | undefined = globalThis.localStorage,
): string[] {
  if (!storage) return []
  try {
    const raw = storage.getItem(SLIDES_SPELL_DICTIONARY_KEY)
    if (!raw) return []
    const parsed: unknown = JSON.parse(raw)
    if (!Array.isArray(parsed)) return []
    return parsed.filter((w): w is string => typeof w === 'string' && w.length > 0)
  } catch {
    return []
  }
}

export function saveSlidesLearnedWords(
  words: readonly string[],
  storage: StringStorage | undefined = globalThis.localStorage,
): void {
  if (!storage) return
  const trimmed = [...new Set(words)].slice(-DICTIONARY_CAP)
  try {
    storage.setItem(SLIDES_SPELL_DICTIONARY_KEY, JSON.stringify(trimmed))
  } catch {
    // Ignore storage quota errors; in-memory dictionary still holds the word for this session.
  }
}

function layoutCheckableText(text?: RenderTextLayout): string {
  if (!text) return ''
  let out = ''
  text.lines.forEach((line, i) => {
    if (i > 0 && line.paraStart !== false) out += '\n'
    out += line.runs
      .map((run) => {
        if (run.isBullet || run.equation || run.noProof) return ' '
        return run.text
      })
      .join('')
    if (line.trailingSpace) out += line.trailingText ?? ' '
  })
  return out
}

/**
 * Collect all checkable text entries across slides (shapes, text boxes, group
 * descendants, table cells) and speaker notes in slide order.
 */
export function collectSlidesTextEntries(
  slides: readonly RenderSlide[],
  notesBySlide: readonly string[],
): SlidesSpellEntry[] {
  const entries: SlidesSpellEntry[] = []

  const visitNode = (slideIndex: number, node: RenderNode, topLevelSourceId: string): void => {
    if (node.decoration) return
    if (node.type === 'text' || node.type === 'shape') {
      const text = layoutCheckableText((node as ShapeRenderNode).text)
      if (text.trim().length > 0 && HAS_LETTER.test(text)) {
        entries.push({
          slideIndex,
          sourceKind: 'shape',
          sourceId: node.sourceId,
          topLevelSourceId,
          text,
        })
      }
      return
    }
    if (node.type === 'table') {
      const table = node as TableRenderNode
      for (const cell of table.cells) {
        const text = layoutCheckableText(cell.text)
        if (text.trim().length > 0 && HAS_LETTER.test(text)) {
          entries.push({
            slideIndex,
            sourceKind: 'table',
            sourceId: node.sourceId,
            topLevelSourceId,
            cell: { row: cell.row, col: cell.col },
            text,
          })
        }
      }
      return
    }
    if (node.type === 'group') {
      for (const child of (node as GroupRenderNode).children) {
        visitNode(slideIndex, child, topLevelSourceId)
      }
    }
  }

  slides.forEach((slide, slideIndex) => {
    for (const node of slide.nodes) {
      visitNode(slideIndex, node, node.sourceId)
    }
    const notes = notesBySlide[slideIndex] ?? ''
    if (notes.trim().length > 0 && HAS_LETTER.test(notes)) {
      entries.push({
        slideIndex,
        sourceKind: 'notes',
        sourceId: 'notes',
        topLevelSourceId: '',
        text: notes,
      })
    }
  })

  return entries
}

/** Strip URLs and email addresses before tokenizing so domains are not flagged as typos. */
const SKIP_SPAN = /\b(?:https?:\/\/\S+|www\.\S+|\S+@\S+\.\S+)\b/gi

/**
 * Extract distinct candidate words in first-seen order. Preserves original
 * casing because Hunspell treats capitalized words differently.
 */
export function tokenizeSpellText(text: string): string[] {
  const cleaned = text.replace(SKIP_SPAN, ' ')
  const seen = new Set<string>()
  const words: string[] = []
  for (const match of cleaned.matchAll(/\p{L}[\p{L}\p{M}'’-]*/gu)) {
    const raw = match[0].replace(/^['’-]+|['’-]+$/g, '')
    if (raw.length < 2 || raw.length > MAX_WORD_CHARS) continue
    const key = raw.toLowerCase()
    if (seen.has(key)) continue
    seen.add(key)
    words.push(raw)
  }
  return words
}

function isWordChar(ch: string | undefined): boolean {
  return ch !== undefined && /[\p{L}\p{N}\p{M}'’_-]/u.test(ch)
}

/** Index of the first standalone occurrence of `word` in `text`, or -1. */
export function indexOfWholeWord(text: string, word: string, fromIndex = 0): number {
  if (!word) return -1
  let at = text.indexOf(word, fromIndex)
  while (at !== -1) {
    if (!isWordChar(text[at - 1]) && !isWordChar(text[at + word.length])) return at
    at = text.indexOf(word, at + 1)
  }
  return -1
}

/** Preserve obvious capitalization shape (Title Case / ALL CAPS) when applying a suggestion. */
export function matchWordCase(original: string, suggestion: string): string {
  if (/^[\p{Lu}][\p{Ll}]*$/u.test(original) && /^[\p{Ll}]/u.test(suggestion)) {
    return suggestion[0]!.toUpperCase() + suggestion.slice(1)
  }
  if (/^[\p{Lu}\p{Lt}]+$/u.test(original) && /^[\p{Ll}]/u.test(suggestion)) {
    return suggestion.toUpperCase()
  }
  return suggestion
}

/** Replace the first (or all) standalone occurrences of `word` in `text`. */
export function replaceWholeWord(
  text: string,
  word: string,
  replacement: string,
  all = false,
): string {
  if (!word) return text
  const adjusted = matchWordCase(word, replacement)
  let out = ''
  let cursor = 0
  let at = indexOfWholeWord(text, word, cursor)
  if (at === -1) return text
  while (at !== -1) {
    out += text.slice(cursor, at) + adjusted
    cursor = at + word.length
    if (!all) break
    at = indexOfWholeWord(text, word, cursor)
  }
  return out + text.slice(cursor)
}

function makeExcerpt(text: string, word: string, keep = 96): string {
  const flat = text.replace(/\s+/g, ' ').trim()
  if (flat.length <= keep) return flat
  const at = Math.max(0, indexOfWholeWord(flat, word))
  const start = Math.max(0, Math.min(at - Math.floor(keep / 3), flat.length - keep))
  const end = Math.min(flat.length, start + keep)
  return `${start > 0 ? '…' : ''}${flat.slice(start, end)}${end < flat.length ? '…' : ''}`
}

function isWhiteListed(
  word: string,
  learned: ReadonlySet<string>,
  ignored: ReadonlySet<string>,
): boolean {
  const key = word.toLowerCase()
  for (const entry of learned) {
    if (entry.toLowerCase() === key) return true
  }
  for (const entry of ignored) {
    if (entry.toLowerCase() === key) return true
  }
  return false
}

/** Run offline spellcheck across all collected slide entries with per-word caching. */
export function runSlidesSpellCheck(
  entries: readonly SlidesSpellEntry[],
  engine: SlidesSpellEngine,
  learnedWords: ReadonlySet<string>,
  ignoredWords: ReadonlySet<string>,
): SlidesSpellFinding[] {
  const verdicts = new Map<string, string[] | null>()
  const findings: SlidesSpellFinding[] = []

  entries.forEach((entry, entryIdx) => {
    for (const word of tokenizeSpellText(entry.text)) {
      if (isWhiteListed(word, learnedWords, ignoredWords)) continue
      let cached = verdicts.get(word)
      if (cached === undefined) {
        if (!engine.isWordMisspelled(word)) {
          verdicts.set(word, null)
          continue
        }
        const seen = new Set<string>([word])
        const suggestions: string[] = []
        for (const item of engine.getWordSuggestions(word)) {
          if (!item || seen.has(item)) continue
          seen.add(item)
          suggestions.push(item)
          if (suggestions.length >= MAX_SUGGESTIONS) break
        }
        cached = suggestions
        verdicts.set(word, cached)
      }
      if (cached === null) continue
      const cellPart = entry.cell ? `:${entry.cell.row},${entry.cell.col}` : ''
      findings.push({
        id: `${entry.slideIndex}:${entry.sourceKind}:${entry.sourceId}${cellPart}:${entryIdx}:${word}`,
        slideIndex: entry.slideIndex,
        sourceKind: entry.sourceKind,
        sourceId: entry.sourceId,
        topLevelSourceId: entry.topLevelSourceId,
        ...(entry.cell ? { cell: entry.cell } : {}),
        word,
        context: makeExcerpt(entry.text, word),
        suggestions: cached,
      })
    }
  })

  return findings
}

interface SpellCopy {
  title: string
  checking: string
  unavailable: string
  complete: string
  countLabel: (i: number, n: number) => string
  slideShape: (n: number) => string
  slideTable: (n: number, row: number, col: number) => string
  slideNotes: (n: number) => string
  notInDict: string
  changeTo: string
  suggestions: string
  noSuggestions: string
  ignoreOnce: string
  ignoreAll: string
  addToDict: string
  change: string
  changeAll: string
  recheck: string
  close: string
  ignoredAllStatus: (word: string) => string
  addedToDictStatus: (word: string) => string
  changedStatus: (from: string, to: string) => string
  changedAllStatus: (from: string, to: string, count: number) => string
}

function copyFor(lang: string): SpellCopy {
  if (lang === 'zh') {
    return {
      title: '拼写检查',
      checking: '正在检查演示文稿…',
      unavailable: '当前环境不可用本地拼写检查词典。',
      complete: '拼写检查完成，未发现拼写错误。',
      countLabel: (i, n) => `第 ${i} / ${n} 处`,
      slideShape: (n) => `幻灯片 ${n} · 文本`,
      slideTable: (n, r, c) => `幻灯片 ${n} · 表格 (${r},${c})`,
      slideNotes: (n) => `幻灯片 ${n} · 备注`,
      notInDict: '不在词典中',
      changeTo: '更改为',
      suggestions: '建议',
      noSuggestions: '无拼写建议',
      ignoreOnce: '忽略一次',
      ignoreAll: '全部忽略',
      addToDict: '添加到词典',
      change: '更改',
      changeAll: '全部更改',
      recheck: '重新检查',
      close: '关闭',
      ignoredAllStatus: (word) => `已全部忽略“${word}”`,
      addedToDictStatus: (word) => `已将“${word}”添加到词典`,
      changedStatus: (from, to) => `已将“${from}”更改为“${to}”`,
      changedAllStatus: (from, to, count) => `已将 ${count} 处“${from}”更改为“${to}”`,
    }
  }
  if (lang === 'zh-TW') {
    return {
      title: '拼字檢查',
      checking: '正在檢查簡報…',
      unavailable: '目前環境無法使用本機拼字檢查詞典。',
      complete: '拼字檢查完成，未發現拼字錯誤。',
      countLabel: (i, n) => `第 ${i} / ${n} 處`,
      slideShape: (n) => `投影片 ${n} · 文字`,
      slideTable: (n, r, c) => `投影片 ${n} · 表格 (${r},${c})`,
      slideNotes: (n) => `投影片 ${n} · 備忘稿`,
      notInDict: '不在詞典中',
      changeTo: '變更為',
      suggestions: '建議',
      noSuggestions: '無拼字建議',
      ignoreOnce: '略過一次',
      ignoreAll: '全部略過',
      addToDict: '新增至詞典',
      change: '變更',
      changeAll: '全部變更',
      recheck: '重新檢查',
      close: '關閉',
      ignoredAllStatus: (word) => `已全部略過「${word}」`,
      addedToDictStatus: (word) => `已將「${word}」新增至詞典`,
      changedStatus: (from, to) => `已將「${from}」變更為「${to}」`,
      changedAllStatus: (from, to, count) => `已將 ${count} 處「${from}」變更為「${to}」`,
    }
  }
  return {
    title: 'Spelling',
    checking: 'Checking presentation…',
    unavailable: 'Local spellchecker is unavailable in this environment.',
    complete: 'Spell check complete. No misspellings found.',
    countLabel: (i, n) => `${i} of ${n}`,
    slideShape: (n) => `Slide ${n} · Text`,
    slideTable: (n, r, c) => `Slide ${n} · Table (R${r}, C${c})`,
    slideNotes: (n) => `Slide ${n} · Notes`,
    notInDict: 'Not in dictionary',
    changeTo: 'Change to',
    suggestions: 'Suggestions',
    noSuggestions: 'No suggestions',
    ignoreOnce: 'Ignore Once',
    ignoreAll: 'Ignore All',
    addToDict: 'Add to Dictionary',
    change: 'Change',
    changeAll: 'Change All',
    recheck: 'Recheck',
    close: 'Close',
    ignoredAllStatus: (word) => `Ignored all occurrences of "${word}"`,
    addedToDictStatus: (word) => `Added "${word}" to dictionary`,
    changedStatus: (from, to) => `Changed "${from}" to "${to}"`,
    changedAllStatus: (from, to, count) => `Changed ${count} occurrences of "${from}" to "${to}"`,
  }
}

function resolveDefaultEngine(): SlidesSpellEngine | null {
  const win = window as unknown as {
    nativeSpell?: SlidesSpellEngine
    slidesApi?: {
      isWordMisspelled?: (word: string) => boolean
      getWordSuggestions?: (word: string) => string[]
    }
  }
  if (
    win.nativeSpell &&
    typeof win.nativeSpell.isWordMisspelled === 'function' &&
    typeof win.nativeSpell.getWordSuggestions === 'function'
  ) {
    return win.nativeSpell
  }
  if (
    win.slidesApi &&
    typeof win.slidesApi.isWordMisspelled === 'function' &&
    typeof win.slidesApi.getWordSuggestions === 'function'
  ) {
    return {
      isWordMisspelled: win.slidesApi.isWordMisspelled,
      getWordSuggestions: win.slidesApi.getWordSuggestions,
    }
  }
  return null
}

function renderHighlightedContext(context: string, word: string) {
  const at = indexOfWholeWord(context, word)
  if (at === -1) return context
  return (
    <>
      {context.slice(0, at)}
      <mark
        style={{
          background: 'var(--danger-bg)',
          color: 'var(--danger)',
          borderBottom: '1.5px solid var(--danger)',
          padding: '0 2px',
          borderRadius: 2,
          fontWeight: 600,
        }}
      >
        {context.slice(at, at + word.length)}
      </mark>
      {context.slice(at + word.length)}
    </>
  )
}

export interface SpellingDialogProps {
  slides: readonly RenderSlide[]
  /** Session-scoped Ignore All set (lower-cased words). */
  sessionIgnoredRef: { readonly current: Set<string> }
  /** Navigate to the slide and highlight/select the element (or focus notes). */
  onNavigate: (slideIndex: number, sourceId: string, sourceKind: SlidesSpellSourceKind) => void
  /** Apply a slide update returned by `findReplace`. */
  onSlideUpdate: (update: SlideUpdate) => void
  /** Notify parent when speaker notes on a slide were edited by the dialog. */
  onNotesUpdated?: (slideIndex: number, nextText: string) => void
  /** Optional status bar / toast callback. */
  onStatus?: (message: string) => void
  /** Optional override for unit testing without Electron `webFrame`. */
  spellEngine?: SlidesSpellEngine | null
  onClose: () => void
  dataState?: 'open' | 'closing'
}

export function SpellingDialog({
  slides,
  sessionIgnoredRef,
  onNavigate,
  onSlideUpdate,
  onNotesUpdated,
  onStatus,
  spellEngine,
  onClose,
  dataState = 'open',
}: SpellingDialogProps) {
  const { lang } = useI18n()
  const copy = useMemo(() => copyFor(lang), [lang])
  const [phase, setPhase] = useState<'scanning' | 'ready' | 'unavailable'>('scanning')
  const [findings, setFindings] = useState<readonly SlidesSpellFinding[]>([])
  const [activeIndex, setActiveIndex] = useState(0)
  const [replacement, setReplacement] = useState('')
  const [busy, setBusy] = useState(false)
  const notesMapRef = useRef<Map<number, string>>(new Map())
  const learnedRef = useRef<Set<string>>(new Set())
  const slidesRef = useRef(slides)
  slidesRef.current = slides
  const onNavigateRef = useRef(onNavigate)
  onNavigateRef.current = onNavigate

  const scanDeck = useCallback(async () => {
    const engine = spellEngine !== undefined ? spellEngine : resolveDefaultEngine()
    if (!engine) {
      setPhase('unavailable')
      setFindings([])
      return
    }
    setPhase('scanning')
    learnedRef.current = new Set(loadSlidesLearnedWords().map((w) => w.toLowerCase()))
    const currentSlides = slidesRef.current
    const notesBySlide = await Promise.all(
      currentSlides.map((_, idx) =>
        Promise.resolve(window.slidesApi?.getNotes?.(idx) ?? '')
          .then((text) => (typeof text === 'string' ? text : ''))
          .catch(() => ''),
      ),
    )
    notesMapRef.current = new Map(notesBySlide.map((txt, idx) => [idx, txt]))
    const entries = collectSlidesTextEntries(currentSlides, notesBySlide)
    const nextFindings = runSlidesSpellCheck(
      entries,
      engine,
      learnedRef.current,
      sessionIgnoredRef.current,
    )
    setFindings(nextFindings)
    setActiveIndex(0)
    setPhase('ready')
  }, [sessionIgnoredRef, spellEngine])

  useEffect(() => {
    void scanDeck()
  }, [scanDeck])

  const active = findings[activeIndex] ?? null

  // Sync the Change To input and jump/highlight the slide whenever the active finding changes.
  useEffect(() => {
    if (!active) {
      setReplacement('')
      return
    }
    setReplacement(active.suggestions[0] ?? active.word)
    onNavigateRef.current(active.slideIndex, active.topLevelSourceId, active.sourceKind)
  }, [active])

  const locationLabel = (f: SlidesSpellFinding): string => {
    const page = f.slideIndex + 1
    if (f.sourceKind === 'notes') return copy.slideNotes(page)
    if (f.sourceKind === 'table' && f.cell) {
      return copy.slideTable(page, f.cell.row + 1, f.cell.col + 1)
    }
    return copy.slideShape(page)
  }

  const removeFindingAt = (idx: number) => {
    setFindings((prev) => {
      const next = prev.filter((_, i) => i !== idx)
      setActiveIndex((cur) => (next.length === 0 ? 0 : Math.min(cur, next.length - 1)))
      return next
    })
  }

  const removeFindingsForWord = (word: string) => {
    const key = word.toLowerCase()
    setFindings((prev) => {
      const next = prev.filter((f) => f.word.toLowerCase() !== key)
      setActiveIndex((cur) => (next.length === 0 ? 0 : Math.min(cur, next.length - 1)))
      return next
    })
  }

  const handleIgnoreOnce = () => {
    if (!active || busy) return
    removeFindingAt(activeIndex)
  }

  const handleIgnoreAll = () => {
    if (!active || busy) return
    sessionIgnoredRef.current.add(active.word.toLowerCase())
    removeFindingsForWord(active.word)
    onStatus?.(copy.ignoredAllStatus(active.word))
  }

  const handleAddToDictionary = async () => {
    if (!active || busy) return
    const word = active.word
    learnedRef.current.add(word.toLowerCase())
    saveSlidesLearnedWords([...learnedRef.current])
    await Promise.resolve(window.slidesApi?.addSpellWord?.(word)).catch(() => false)
    removeFindingsForWord(word)
    onStatus?.(copy.addedToDictStatus(word))
  }

  const handleChangeOnce = async (overrideWord?: string) => {
    if (!active || busy) return
    const target = (overrideWord ?? replacement).trim()
    if (!target) return
    const adjusted = matchWordCase(active.word, target)
    setBusy(true)
    try {
      if (active.sourceKind === 'notes') {
        const currentNotes =
          notesMapRef.current.get(active.slideIndex) ??
          (await Promise.resolve(window.slidesApi?.getNotes?.(active.slideIndex) ?? ''))
        const nextNotes = replaceWholeWord(currentNotes, active.word, adjusted, false)
        if (nextNotes !== currentNotes) {
          const ok = await window.slidesApi.setNotes({
            slideIndex: active.slideIndex,
            text: nextNotes,
          })
          if (ok) {
            notesMapRef.current.set(active.slideIndex, nextNotes)
            onNotesUpdated?.(active.slideIndex, nextNotes)
          }
        }
      } else {
        const res = await window.slidesApi.findReplace({
          find: active.word,
          replace: adjusted,
          matchCase: true,
          firstOnly: true,
          slideIndex: active.slideIndex,
          elementId: active.topLevelSourceId,
        })
        if (res?.update) onSlideUpdate(res.update)
      }
      removeFindingAt(activeIndex)
      onStatus?.(copy.changedStatus(active.word, adjusted))
    } finally {
      setBusy(false)
    }
  }

  const handleChangeAll = async (overrideWord?: string) => {
    if (!active || busy) return
    const target = (overrideWord ?? replacement).trim()
    if (!target) return
    const word = active.word
    const wordKey = word.toLowerCase()
    const matching = findings.filter((f) => f.word.toLowerCase() === wordKey)
    if (matching.length === 0) return

    setBusy(true)
    let totalChanged = 0
    try {
      await Promise.resolve(window.slidesApi?.beginHistoryBatch?.()).catch(() => undefined)
      try {
        // Group exact-cased variants on slide objects so each case form keeps its own casing.
        const slideVariants = new Set<string>()
        const notesSlides = new Map<number, Set<string>>()
        for (const f of matching) {
          if (f.sourceKind === 'notes') {
            let words = notesSlides.get(f.slideIndex)
            if (!words) {
              words = new Set()
              notesSlides.set(f.slideIndex, words)
            }
            words.add(f.word)
          } else {
            slideVariants.add(f.word)
          }
        }

        for (const variant of slideVariants) {
          const adjusted = matchWordCase(variant, target)
          const res = await window.slidesApi.findReplace({
            find: variant,
            replace: adjusted,
            matchCase: true,
          })
          if (res?.count) totalChanged += res.count
          if (res?.update) onSlideUpdate(res.update)
        }

        for (const [slideIndex, words] of notesSlides.entries()) {
          const currentNotes =
            notesMapRef.current.get(slideIndex) ??
            (await Promise.resolve(window.slidesApi?.getNotes?.(slideIndex) ?? ''))
          let updatedNotes = currentNotes
          for (const variant of words) {
            updatedNotes = replaceWholeWord(updatedNotes, variant, target, true)
          }
          if (updatedNotes !== currentNotes) {
            const ok = await window.slidesApi.setNotes({ slideIndex, text: updatedNotes })
            if (ok) {
              notesMapRef.current.set(slideIndex, updatedNotes)
              onNotesUpdated?.(slideIndex, updatedNotes)
              totalChanged += 1
            }
          }
        }
      } finally {
        await Promise.resolve(window.slidesApi?.endHistoryBatch?.()).catch(() => undefined)
      }
      removeFindingsForWord(word)
      onStatus?.(
        copy.changedAllStatus(word, matchWordCase(word, target), Math.max(totalChanged, 1)),
      )
    } finally {
      setBusy(false)
    }
  }

  const panelStyle: CSSProperties = {
    position: 'fixed',
    top: 76,
    right: 20,
    zIndex: 1200,
    width: 390,
    maxWidth: 'calc(100vw - 32px)',
    maxHeight: 'calc(100vh - 104px)',
    display: 'flex',
    flexDirection: 'column',
    gap: 10,
    padding: 16,
    borderRadius: 'var(--radius-12)',
    background: 'var(--surface)',
    color: 'var(--text)',
    border: '1px solid var(--border-strong)',
    boxShadow: 'var(--shadow-menu)',
    fontSize: 13,
  }

  const btnStyle = (primary = false): CSSProperties => ({
    padding: '6px 10px',
    borderRadius: 'var(--radius-6)',
    border: primary ? '1px solid var(--accent)' : '1px solid var(--border-strong)',
    background: primary ? 'var(--accent)' : 'var(--surface-subtle)',
    color: primary ? 'var(--color-btn-primary-text)' : 'var(--text)',
    fontSize: 12,
    fontWeight: primary ? 600 : 500,
    cursor: busy ? 'default' : 'pointer',
    whiteSpace: 'nowrap',
    minWidth: 0,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
  })

  return (
    <div
      className="spelling-panel"
      data-state={dataState}
      role="dialog"
      aria-label={copy.title}
      style={panelStyle}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.stopPropagation()
          onClose()
        }
      }}
    >
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 8,
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <strong style={{ fontSize: 14, color: 'var(--text)' }}>{copy.title}</strong>
          {phase === 'ready' && findings.length > 0 && (
            <span style={{ fontSize: 12, color: 'var(--text-dim)' }}>
              {copy.countLabel(activeIndex + 1, findings.length)}
            </span>
          )}
        </div>
        <button
          type="button"
          aria-label={copy.close}
          onClick={onClose}
          style={{
            border: 'none',
            background: 'transparent',
            color: 'var(--text-dim)',
            fontSize: 18,
            lineHeight: 1,
            cursor: 'pointer',
            padding: '2px 6px',
            borderRadius: 'var(--radius-6)',
          }}
        >
          ×
        </button>
      </div>

      {phase === 'scanning' && (
        <div role="status" style={{ padding: '12px 0', color: 'var(--text-dim)' }}>
          {copy.checking}
        </div>
      )}

      {phase === 'unavailable' && (
        <div role="status" style={{ padding: '12px 0', color: 'var(--text-dim)' }}>
          {copy.unavailable}
        </div>
      )}

      {phase === 'ready' && !active && (
        <div
          role="status"
          style={{
            padding: '12px 10px',
            borderRadius: 'var(--radius-8)',
            background: 'var(--success-bg)',
            border: '1px solid var(--success-border)',
            color: 'var(--success)',
            fontSize: 12,
          }}
        >
          {copy.complete}
        </div>
      )}

      {phase === 'ready' && active && (
        <>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                fontSize: 11,
                color: 'var(--text-dim)',
              }}
            >
              <span>{copy.notInDict}</span>
              <span>{locationLabel(active)}</span>
            </div>
            <div
              style={{
                padding: '8px 10px',
                borderRadius: 'var(--radius-8)',
                background: 'var(--surface-subtle)',
                border: '1px solid var(--border)',
                lineHeight: 1.45,
                wordBreak: 'break-word',
              }}
            >
              {renderHighlightedContext(active.context, active.word)}
            </div>
          </div>

          <label style={{ display: 'flex', flexDirection: 'column', gap: 4, fontSize: 12 }}>
            <span style={{ color: 'var(--text-dim)' }}>{copy.changeTo}</span>
            <input
              type="text"
              value={replacement}
              disabled={busy}
              onChange={(e) => setReplacement(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') void handleChangeOnce()
              }}
              style={{
                width: '100%',
                boxSizing: 'border-box',
                padding: '6px 8px',
                borderRadius: 'var(--radius-6)',
                border: '1px solid var(--border-strong)',
                background: 'var(--surface)',
                color: 'var(--text)',
                fontSize: 13,
              }}
            />
          </label>

          <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
            <span style={{ fontSize: 12, color: 'var(--text-dim)' }}>{copy.suggestions}</span>
            <div
              role="listbox"
              aria-label={copy.suggestions}
              style={{
                maxHeight: 132,
                overflowY: 'auto',
                borderRadius: 'var(--radius-6)',
                border: '1px solid var(--border)',
                background: 'var(--surface-subtle)',
                padding: 4,
                display: 'flex',
                flexDirection: 'column',
                gap: 2,
              }}
            >
              {active.suggestions.length === 0 ? (
                <div style={{ padding: '6px 8px', fontSize: 12, color: 'var(--text-muted)' }}>
                  {copy.noSuggestions}
                </div>
              ) : (
                active.suggestions.map((suggestion) => {
                  const selected = replacement === suggestion
                  return (
                    <button
                      key={suggestion}
                      type="button"
                      role="option"
                      aria-selected={selected}
                      disabled={busy}
                      onClick={() => setReplacement(suggestion)}
                      onDoubleClick={() => void handleChangeOnce(suggestion)}
                      style={{
                        textAlign: 'left',
                        padding: '5px 8px',
                        borderRadius: 'var(--radius-6)',
                        border: 'none',
                        background: selected ? 'var(--accent-soft)' : 'transparent',
                        color: 'var(--text)',
                        fontWeight: selected ? 600 : 400,
                        cursor: 'pointer',
                        fontSize: 12,
                      }}
                    >
                      {suggestion}
                    </button>
                  )
                })
              )}
            </div>
          </div>

          <div
            style={{
              display: 'grid',
              gridTemplateColumns: 'repeat(3, minmax(0, 1fr))',
              gap: 6,
            }}
          >
            <button type="button" disabled={busy} style={btnStyle()} onClick={handleIgnoreOnce}>
              {copy.ignoreOnce}
            </button>
            <button type="button" disabled={busy} style={btnStyle()} onClick={handleIgnoreAll}>
              {copy.ignoreAll}
            </button>
            <button
              type="button"
              disabled={busy}
              style={btnStyle()}
              onClick={() => void handleAddToDictionary()}
            >
              {copy.addToDict}
            </button>
            <button
              type="button"
              disabled={busy || !replacement.trim()}
              style={btnStyle(true)}
              onClick={() => void handleChangeOnce()}
            >
              {copy.change}
            </button>
            <button
              type="button"
              disabled={busy || !replacement.trim()}
              style={{ ...btnStyle(), gridColumn: 'span 2' }}
              onClick={() => void handleChangeAll()}
            >
              {copy.changeAll}
            </button>
          </div>

          {findings.length > 1 && (
            <div
              style={{
                maxHeight: 108,
                overflowY: 'auto',
                borderTop: '1px solid var(--border)',
                paddingTop: 6,
                display: 'flex',
                flexDirection: 'column',
                gap: 2,
              }}
            >
              {findings.map((f, idx) => (
                <button
                  key={f.id}
                  type="button"
                  onClick={() => setActiveIndex(idx)}
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    gap: 8,
                    width: '100%',
                    minWidth: 0,
                    padding: '4px 6px',
                    borderRadius: 'var(--radius-6)',
                    border: 'none',
                    background: idx === activeIndex ? 'var(--accent-soft)' : 'transparent',
                    color: 'var(--text)',
                    fontSize: 11,
                    cursor: 'pointer',
                    textAlign: 'left',
                  }}
                >
                  <span
                    style={{
                      fontWeight: 600,
                      color: 'var(--danger)',
                      minWidth: 0,
                      overflow: 'hidden',
                      textOverflow: 'ellipsis',
                      whiteSpace: 'nowrap',
                    }}
                  >
                    {f.word}
                  </span>
                  <span style={{ color: 'var(--text-dim)', flexShrink: 0 }}>
                    {locationLabel(f)}
                  </span>
                </button>
              ))}
            </div>
          )}
        </>
      )}

      <div
        style={{
          display: 'flex',
          justifyContent: 'flex-end',
          gap: 8,
          borderTop: '1px solid var(--border)',
          paddingTop: 8,
        }}
      >
        <button type="button" disabled={busy} style={btnStyle()} onClick={() => void scanDeck()}>
          {copy.recheck}
        </button>
        <button type="button" style={btnStyle()} onClick={onClose}>
          {copy.close}
        </button>
      </div>
    </div>
  )
}
