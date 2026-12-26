import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { Editor } from '@tiptap/core'
import type { Transaction } from '@tiptap/pm/state'
import { useI18n, type StringKey } from '../i18n/locale'
import { searchPluginKey } from '../editor/extensions'
import { HEADING_BODY_KEEP } from '../editor/heading-collapse'
import { selectRanges } from '../editor/multi-select'
import {
  HIGHLIGHT_CAP,
  RESULTS_LIST_CAP,
  SCAN_THRESHOLD,
  SPECIAL_TOKENS,
  applyReplaceFormat,
  compileFind,
  expandReplacement,
  extractTextboxStories,
  findInDoc,
  findInDocAsync,
  hasFormatFilter,
  matchContext,
  searchExtraStories,
  type CrossStoryMatch,
  type ExtraStoryItem,
  type FindMatch,
  type FindMode,
  type FindOptions,
  type FormatFilter,
} from '../editor/find'
import './FindPanelExtra.css'
import { MotionCaret, SmoothCollapse, useDocsPresence } from './motion-helpers'
import { SpringTrack } from './SpringTrack'
import {
  GOTO_TARGETS,
  goToPosition,
  jumpTo,
  listGoToItems,
  setBrowseObject,
  type GoToTarget,
  type PageLayout,
} from '../editor/goto'

export { foldCase } from '../editor/find'

interface Range {
  from: number
  to: number
}

/** literal search over the editor (kept for callers that only need ranges) */
export function findMatches(
  editor: Editor,
  query: string,
  opts: Pick<FindOptions, 'matchCase' | 'wholeWord'>,
): Range[] {
  const compiled = compileFind(query, { ...opts, mode: 'literal', matchWidth: true })
  if (!compiled.ok) return []
  return findInDoc(editor.state.doc, compiled.query, { ...opts, matchWidth: true })
}

export type FindTab = 'find' | 'replace' | 'goto'

export interface FindPanelProps {
  editor: Editor
  onClose: () => void
  /** Ctrl+F / menu Find bump this to put focus back in the find field while the panel is already open */
  focusFindNonce?: number
  /** Ctrl+H bumps this to land focus on the replace field (falls back to find when read-only) */
  focusReplaceNonce?: number
  /** Go To shortcut / menu: switch to the Go To tab */
  focusGoToNonce?: number
  /** Find Next / Find Previous from the menu: each new nonce steps once in that direction */
  stepRequest?: { dir: 1 | -1; nonce: number } | null
  /** last pagination pass, for page / section / line targets */
  layout?: () => PageLayout | null
  /** Non-body stories (headers, footers, footnotes, endnotes) to scan alongside body & textboxes */
  extraStories?: readonly ExtraStoryItem[]
  /** Callback when the user clicks a cross-story match in the results list */
  onSelectStoryMatch?: (match: CrossStoryMatch) => void
  /** Motion lifecycle state for smooth damped enter/exit. */
  dataState?: 'open' | 'closing'
}

const PARAGRAPH_STYLE_OPTIONS = [
  { value: '', label: 'Any style' },
  { value: 'Normal', label: 'Normal' },
  { value: 'Heading1', label: 'Heading 1' },
  { value: 'Heading2', label: 'Heading 2' },
  { value: 'Heading3', label: 'Heading 3' },
  { value: 'Heading4', label: 'Heading 4' },
  { value: 'Heading5', label: 'Heading 5' },
  { value: 'Heading6', label: 'Heading 6' },
  { value: 'Title', label: 'Title' },
  { value: 'Subtitle', label: 'Subtitle' },
  { value: 'Quote', label: 'Quote' },
] as const

const HIGHLIGHT_OPTIONS = [
  { value: '', label: 'Any highlight' },
  { value: 'yellow', label: 'Yellow' },
  { value: 'green', label: 'Green' },
  { value: 'cyan', label: 'Cyan' },
  { value: 'magenta', label: 'Magenta' },
  { value: 'blue', label: 'Blue' },
  { value: 'red', label: 'Red' },
  { value: 'lightGray', label: 'Light Gray' },
] as const

const TEXT_COLOR_PRESETS = [
  { value: '', label: 'Any color' },
  { value: '000000', label: 'Black' },
  { value: 'C00000', label: 'Dark Red' },
  { value: 'FF0000', label: 'Red' },
  { value: '0070C0', label: 'Blue' },
  { value: '00B050', label: 'Green' },
  { value: '7030A0', label: 'Purple' },
  { value: 'ED7D31', label: 'Orange' },
] as const

const EMPTY_FORMAT: FormatFilter = {}

function cycleTriState(v: boolean | null | undefined): boolean | null {
  if (v === null || v === undefined) return true
  if (v === true) return false
  return null
}

function summarizeFormat(f: FormatFilter): string[] {
  const tags: string[] = []
  if (f.fontFamily?.trim()) tags.push(`Font: ${f.fontFamily.trim()}`)
  if (f.bold === true) tags.push('Bold')
  else if (f.bold === false) tags.push('Not Bold')
  if (f.italic === true) tags.push('Italic')
  else if (f.italic === false) tags.push('Not Italic')
  if (f.underline === true) tags.push('Underline')
  else if (f.underline === false) tags.push('Not Underline')
  if (f.color?.trim()) tags.push(`Color: #${f.color.replace(/^#/, '')}`)
  if (f.highlight?.trim()) tags.push(`Highlight: ${f.highlight}`)
  if (f.paragraphStyle?.trim()) tags.push(`Style: ${f.paragraphStyle}`)
  return tags
}

function FormatFilterPanel({
  title,
  value,
  onChange,
}: {
  title: string
  value: FormatFilter
  onChange: (next: FormatFilter) => void
}) {
  const patch = (p: Partial<FormatFilter>) => onChange({ ...value, ...p })
  const triClass = (v: boolean | null | undefined) => (v === true ? 'on' : v === false ? 'off' : '')
  const triText = (name: string, v: boolean | null | undefined) =>
    v === false ? `Not ${name}` : name

  return (
    <div className="find-format-panel" role="group" aria-label={title}>
      <div className="find-format-header">
        <span>{title}</span>
        {hasFormatFilter(value) && (
          <button type="button" className="find-format-chip" onClick={() => onChange(EMPTY_FORMAT)}>
            Clear Format
          </button>
        )}
      </div>
      <div className="find-format-toggles">
        <button
          type="button"
          className={`find-format-chip ${triClass(value.bold)}`}
          aria-pressed={value.bold === true}
          onClick={() => patch({ bold: cycleTriState(value.bold) })}
        >
          {triText('Bold', value.bold)}
        </button>
        <button
          type="button"
          className={`find-format-chip ${triClass(value.italic)}`}
          aria-pressed={value.italic === true}
          onClick={() => patch({ italic: cycleTriState(value.italic) })}
        >
          {triText('Italic', value.italic)}
        </button>
        <button
          type="button"
          className={`find-format-chip ${triClass(value.underline)}`}
          aria-pressed={value.underline === true}
          onClick={() => patch({ underline: cycleTriState(value.underline) })}
        >
          {triText('Underline', value.underline)}
        </button>
      </div>
      <div className="find-format-grid">
        <label className="find-format-field">
          <span>Font Family</span>
          <input
            type="text"
            placeholder="e.g. Arial, Calibri"
            value={value.fontFamily ?? ''}
            onChange={(e) => patch({ fontFamily: e.target.value || null })}
          />
        </label>
        <label className="find-format-field">
          <span>Paragraph Style</span>
          <select
            value={value.paragraphStyle ?? ''}
            onChange={(e) => patch({ paragraphStyle: e.target.value || null })}
          >
            {PARAGRAPH_STYLE_OPTIONS.map((o) => (
              <option key={o.value} value={o.value}>
                {o.label}
              </option>
            ))}
          </select>
        </label>
        <label className="find-format-field">
          <span>Text Color</span>
          <select
            value={value.color ?? ''}
            onChange={(e) => patch({ color: e.target.value || null })}
          >
            {TEXT_COLOR_PRESETS.map((c) => (
              <option key={c.value} value={c.value}>
                {c.label}
              </option>
            ))}
          </select>
        </label>
        <label className="find-format-field">
          <span>Highlight</span>
          <select
            value={value.highlight ?? ''}
            onChange={(e) => patch({ highlight: e.target.value || null })}
          >
            {HIGHLIGHT_OPTIONS.map((h) => (
              <option key={h.value} value={h.value}>
                {h.label}
              </option>
            ))}
          </select>
        </label>
      </div>
    </div>
  )
}

const SCAN_DEBOUNCE_MS = 150

const ERROR_KEYS: Record<string, StringKey> = {
  'invalid-pattern': 'appFindErrInvalid',
  'trailing-backslash': 'appFindErrInvalid',
  'nothing-to-repeat': 'appFindErrInvalid',
  'bad-repeat': 'appFindErrInvalid',
  'unbalanced-paren': 'appFindErrParen',
  'unbalanced-bracket': 'appFindErrBracket',
  'empty-set': 'appFindErrBracket',
  'bad-caret-code': 'appFindErrCaret',
  'paragraph-mark-position': 'appFindErrParaMark',
}

const TARGET_KEYS: Record<GoToTarget, StringKey> = {
  page: 'appGoToPage',
  section: 'appGoToSection',
  line: 'appGoToLine',
  bookmark: 'appGoToBookmark',
  comment: 'appGoToComment',
  footnote: 'appGoToFootnote',
  endnote: 'appGoToEndnote',
  field: 'ribbonField',
  table: 'appGoToTable',
  graphic: 'appGoToGraphic',
  equation: 'ribbonCaptionEquation',
  object: 'appGoToObject',
  heading: 'appGoToHeading',
}

/** index of the last item at or before the caret, -1 when none */
// the scan a closed panel left running to keep its hits; a later close or search drops it
let lateKeep: { aborted: boolean } | null = null

export function FindPanel({
  editor,
  onClose,
  focusFindNonce,
  focusReplaceNonce,
  focusGoToNonce,
  stepRequest,
  layout,
  extraStories,
  onSelectStoryMatch,
  dataState = 'open',
}: FindPanelProps) {
  const { t } = useI18n()
  const canEdit = editor.isEditable
  const [tab, setTab] = useState<FindTab>(() =>
    focusGoToNonce ? 'goto' : focusReplaceNonce && canEdit ? 'replace' : 'find',
  )
  const [query, setQuery] = useState('')
  const [replacement, setReplacement] = useState('')
  const [matches, setMatches] = useState<FindMatch[]>([])
  const [storyMatches, setStoryMatches] = useState<CrossStoryMatch[]>([])
  const [index, setIndex] = useState(0)
  const [matchCase, setMatchCase] = useState(false)
  const [wholeWord, setWholeWord] = useState(false)
  const [mode, setMode] = useState<FindMode>('literal')
  const [matchWidth, setMatchWidth] = useState(false)
  const [findFormat, setFindFormat] = useState<FormatFilter>(EMPTY_FORMAT)
  const [replaceFormat, setReplaceFormat] = useState<FormatFilter>(EMPTY_FORMAT)
  const [showFindFormat, setShowFindFormat] = useState(false)
  const [showReplaceFormat, setShowReplaceFormat] = useState(false)
  const [showSpecialMenu, setShowSpecialMenu] = useState<'find' | 'replace' | null>(null)
  const findSpecialPresence = useDocsPresence(showSpecialMenu === 'find')
  const replaceSpecialPresence = useDocsPresence(showSpecialMenu === 'replace')
  const [error, setError] = useState<StringKey | null>(null)
  const [showResults, setShowResults] = useState(false)
  const [scanning, setScanning] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)
  const replaceInputRef = useRef<HTMLInputElement>(null)
  const gotoInputRef = useRef<HTMLInputElement>(null)
  const indexRef = useRef(0)
  const matchesRef = useRef<FindMatch[]>([])
  const scanTokenRef = useRef<{ aborted: boolean } | null>(null)
  // Word's "Current Selection" scope: the range chosen when the scope was set, kept in step with edits
  const scopeRef = useRef<Range | null>(null)
  const [inSelection, setInSelection] = useState(false)
  // Word's "Highlight all items found in": the hits stay marked on the page once the panel is closed
  const [highlightAll, setHighlightAll] = useState(false)
  const [hasSelection, setHasSelection] = useState(() => !editor.state.selection.empty)

  const options = useMemo<FindOptions>(
    () => ({
      matchCase,
      wholeWord,
      mode,
      matchWidth,
      format: hasFormatFilter(findFormat) ? findFormat : null,
    }),
    [matchCase, wholeWord, mode, matchWidth, findFormat],
  )

  const highlight = useCallback(
    (ranges: FindMatch[], activeIndex: number) => {
      const shown =
        ranges.length > HIGHLIGHT_CAP && ranges[activeIndex]
          ? { ranges: [ranges[activeIndex]], activeIndex: 0 }
          : { ranges, activeIndex }
      editor.view.dispatch(editor.state.tr.setMeta(searchPluginKey, shown))
    },
    [editor],
  )

  const scrollTo = useCallback(
    (range: Range) => {
      const { node } = editor.view.domAtPos(range.from)
      const el = node instanceof HTMLElement ? node : node.parentElement
      el?.scrollIntoView({ block: 'center' })
    },
    [editor],
  )

  const commit = useCallback(
    (found: FindMatch[], keepIndex: number) => {
      const scope = scopeRef.current
      const ranges = scope ? found.filter((m) => m.from >= scope.from && m.to <= scope.to) : found
      const active = ranges.length === 0 ? 0 : Math.min(keepIndex, ranges.length - 1)
      setMatches(ranges)
      matchesRef.current = ranges
      setIndex(active)
      indexRef.current = active
      highlight(ranges, active)
      return ranges
    },
    [highlight],
  )

  // rescan only updates matches/highlight; scrolling happens on explicit navigation.
  // Large documents scan in time slices; a newer scan aborts the one in flight.
  const refresh = useCallback(
    (q: string, keepIndex = 0, opts: FindOptions = options): FindMatch[] | null => {
      if (scanTokenRef.current) scanTokenRef.current.aborted = true
      scanTokenRef.current = null
      if (lateKeep) lateKeep.aborted = true
      setScanning(false)
      // hits of a superseded query must never drive Next / Replace
      matchesRef.current = []
      if (!q && !hasFormatFilter(opts.format)) {
        setError(null)
        setStoryMatches([])
        return commit([], 0)
      }
      const compiled = compileFind(q, opts)
      if (!compiled.ok) {
        setError(ERROR_KEYS[compiled.error] ?? 'appFindErrInvalid')
        setStoryMatches([])
        return commit([], 0)
      }
      setError(null)
      const doc = editor.state.doc
      // Cross-story scan covers headers, footers, footnotes, endnotes, and textboxes
      const allStories: ExtraStoryItem[] = [...extractTextboxStories(doc), ...(extraStories ?? [])]
      setStoryMatches(
        !scopeRef.current && allStories.length > 0
          ? searchExtraStories(allStories, compiled.query, opts)
          : [],
      )
      if (doc.nodeSize <= SCAN_THRESHOLD.nodeSize)
        return commit(findInDoc(doc, compiled.query, opts), keepIndex)
      const token = { aborted: false }
      scanTokenRef.current = token
      setScanning(true)
      setMatches([])
      void findInDocAsync(doc, compiled.query, opts, token).then((found) => {
        if (!found || scanTokenRef.current !== token) return
        scanTokenRef.current = null
        setScanning(false)
        commit(found, keepIndex)
      })
      return null
    },
    [editor, options, extraStories, commit],
  )

  const refreshRef = useRef(refresh)
  refreshRef.current = refresh
  const timerRef = useRef<number | null>(null)
  const pendingKeepRef = useRef<'reset' | 'current'>('reset')
  const scheduleRefresh = useCallback((q: string, keep: 'reset' | 'current' = 'reset') => {
    if (timerRef.current !== null) window.clearTimeout(timerRef.current)
    pendingKeepRef.current = keep
    timerRef.current = window.setTimeout(() => {
      timerRef.current = null
      refreshRef.current(q, keep === 'current' ? indexRef.current : 0)
    }, SCAN_DEBOUNCE_MS)
  }, [])
  /** run a pending debounced scan now (Enter right after typing must see fresh matches) */
  const flushPending = useCallback(
    (q: string) => {
      if (timerRef.current === null) return null
      window.clearTimeout(timerRef.current)
      timerRef.current = null
      const keep = pendingKeepRef.current
      const ranges = refresh(q, keep === 'current' ? indexRef.current : 0)
      return ranges ? { ranges, queryChanged: keep === 'reset' } : null
    },
    [refresh],
  )

  // the target field may not be mounted yet when the tab is switching: retry next frame
  const focusTabInput = useCallback(
    (which: FindTab) => {
      const pick = (late: boolean) =>
        which === 'goto'
          ? gotoInputRef.current
          : which === 'replace' && canEdit
            ? (replaceInputRef.current ?? (late ? inputRef.current : null))
            : inputRef.current
      const focus = (el: HTMLElement | null) => {
        el?.focus()
        if (el instanceof HTMLInputElement) el.select()
        return !!el
      }
      if (!focus(pick(false))) requestAnimationFrame(() => focus(pick(true)))
    },
    [canEdit],
  )

  useEffect(() => {
    focusTabInput(tab)
    return () => {
      if (timerRef.current !== null) window.clearTimeout(timerRef.current)
      if (scanTokenRef.current) scanTokenRef.current.aborted = true
    }
    // mount only: later focus moves come from the nonces
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  useEffect(() => {
    if (!focusFindNonce) return
    setTab((cur) => (cur === 'goto' ? 'find' : cur))
    focusTabInput('find')
  }, [focusFindNonce, focusTabInput])

  // declared after the mount effect so opening straight into replace wins the focus
  useEffect(() => {
    if (!focusReplaceNonce) return
    setTab(canEdit ? 'replace' : 'find')
    focusTabInput('replace')
  }, [focusReplaceNonce, canEdit, focusTabInput])

  useEffect(() => {
    if (!focusGoToNonce) return
    setTab('goto')
    focusTabInput('goto')
  }, [focusGoToNonce, focusTabInput])

  // stay in sync while the document changes underneath (typing, AI edits).
  // The listener reads the query through a ref: between a keystroke in the find
  // box and the next render, the effect closure still holds the previous query
  // and would overwrite the pending scan for the new needle with stale text.
  const queryRef = useRef(query)
  queryRef.current = query
  const hasActiveFindFormatRef = useRef(false)
  hasActiveFindFormatRef.current = hasFormatFilter(findFormat)
  useEffect(() => {
    const onUpdate = () => {
      if (queryRef.current || hasActiveFindFormatRef.current)
        scheduleRefresh(queryRef.current, 'current')
    }
    editor.on('update', onUpdate)
    return () => {
      editor.off('update', onUpdate)
    }
  }, [editor, scheduleRefresh])

  useEffect(() => {
    const onTransaction = ({ transaction }: { transaction: Transaction }) => {
      const scope = scopeRef.current
      if (scope && transaction.docChanged)
        scopeRef.current = {
          from: transaction.mapping.map(scope.from, -1),
          to: transaction.mapping.map(scope.to, 1),
        }
    }
    const onSelection = () => setHasSelection(!editor.state.selection.empty)
    editor.on('transaction', onTransaction)
    editor.on('selectionUpdate', onSelection)
    return () => {
      editor.off('transaction', onTransaction)
      editor.off('selectionUpdate', onSelection)
    }
  }, [editor])

  const pickScope = (selection: boolean) => {
    const { from, to, empty } = editor.state.selection
    if (selection && empty) return
    scopeRef.current = selection ? { from, to } : null
    setInSelection(selection)
    refresh(query)
  }

  const close = useCallback(() => {
    // a query typed just before closing has not been scanned yet
    if (highlightAll) flushPending(queryRef.current)
    if (timerRef.current !== null) window.clearTimeout(timerRef.current)
    timerRef.current = null
    const keep = (ranges: FindMatch[]) => {
      const shown = ranges.slice(0, HIGHLIGHT_CAP)
      editor.view.dispatch(
        editor.state.tr.setMeta(searchPluginKey, { ranges: shown, activeIndex: -1, kept: true }),
      )
      // the hits are the selection too, so a formatting command reaches every one of them
      selectRanges(editor.view, shown)
    }
    const running = scanTokenRef.current
    if (running) running.aborted = true
    if (lateKeep) lateKeep.aborted = true
    lateKeep = null
    const compiled = highlightAll && running ? compileFind(queryRef.current, options) : null
    if (compiled?.ok) {
      // a large document is still being scanned: its hits are kept once the scan ends
      highlight([], 0)
      const doc = editor.state.doc
      const scope = scopeRef.current
      const { selection } = editor.state
      const late = (lateKeep = { aborted: false })
      void findInDocAsync(doc, compiled.query, options, late).then((found) => {
        if (!found || editor.isDestroyed || editor.state.doc !== doc) return
        // a click, a caret move or a new search since then has moved on from this one
        if (!editor.state.selection.eq(selection)) return
        if (searchPluginKey.getState(editor.state)?.find().length) return
        keep(scope ? found.filter((m) => m.from >= scope.from && m.to <= scope.to) : found)
      })
    } else if (highlightAll && matchesRef.current.length > 0) keep(matchesRef.current)
    else highlight([], 0)
    onClose()
  }, [editor, flushPending, highlight, highlightAll, onClose, options])

  const setOption = (next: Partial<FindOptions>) => {
    const merged = { ...options, ...next }
    if (next.matchCase !== undefined) setMatchCase(next.matchCase)
    if (next.wholeWord !== undefined) setWholeWord(next.wholeWord)
    if (next.mode !== undefined) setMode(next.mode)
    if (next.matchWidth !== undefined) setMatchWidth(next.matchWidth)
    if (next.format !== undefined) setFindFormat(next.format ?? EMPTY_FORMAT)
    refresh(query, index, merged)
  }

  const insertSpecialToken = (which: 'find' | 'replace', code: string) => {
    const input = which === 'replace' ? replaceInputRef.current : inputRef.current
    const currentVal = which === 'replace' ? replacement : query
    const start = input?.selectionStart ?? currentVal.length
    const end = input?.selectionEnd ?? currentVal.length
    const nextVal = `${currentVal.slice(0, start)}${code}${currentVal.slice(end)}`
    if (which === 'replace') {
      setReplacement(nextVal)
    } else {
      setQuery(nextVal)
      queryRef.current = nextVal
      scheduleRefresh(nextVal)
    }
    setShowSpecialMenu(null)
    requestAnimationFrame(() => {
      input?.focus()
      input?.setSelectionRange(start + code.length, start + code.length)
    })
  }

  const goTo = useCallback(
    (ranges: FindMatch[], next: number) => {
      setIndex(next)
      indexRef.current = next
      highlight(ranges, next)
      scrollTo(ranges[next])
    },
    [highlight, scrollTo],
  )

  const step = useCallback(
    (dir: 1 | -1) => {
      const fresh = flushPending(query)
      if (scanTokenRef.current) return
      const ranges = fresh ? fresh.ranges : matchesRef.current
      if (ranges.length === 0) return
      setBrowseObject('find')
      // A flushed scan for a new query already landed on the first match — Enter should
      // visit it, not skip past it. A keep-current refresh (document changed underneath)
      // must still move in the requested direction from the refreshed position.
      const next = fresh?.queryChanged
        ? indexRef.current
        : (indexRef.current + dir + ranges.length) % ranges.length
      goTo(ranges, next)
    },
    [flushPending, query, goTo],
  )
  const stepRef = useRef(step)
  stepRef.current = step
  const stepNonce = stepRequest?.nonce ?? 0
  const stepDir = stepRequest?.dir ?? 1
  useEffect(() => {
    if (stepNonce) stepRef.current(stepDir)
  }, [stepNonce, stepDir])

  /** insert the replacement (or apply format-only when replacement text is empty with replaceFormat), splitting blocks on ^p */
  const applyReplacement = useCallback(
    (tr: Transaction, m: FindMatch) => {
      const hasRepFmt = hasFormatFilter(replaceFormat)
      if (!replacement && hasRepFmt) {
        applyReplaceFormat(tr, editor.state.schema, m.from, m.to, replaceFormat)
        tr.setMeta(HEADING_BODY_KEEP, true)
        return
      }
      const segs = expandReplacement(replacement, m, mode, { matchCase })
      const joined = segs.join('\u0000')
      tr.insertText(joined, m.from, m.to).setMeta(HEADING_BODY_KEEP, true)
      const endPos = m.from + joined.length
      if (hasRepFmt) {
        applyReplaceFormat(tr, editor.state.schema, m.from, endPos, replaceFormat)
      }
      const splitsAt: number[] = []
      let offset = 0
      for (let k = 0; k < segs.length - 1; k++) {
        offset += segs[k].length
        splitsAt.push(m.from + offset)
        offset += 1
      }
      for (const p of splitsAt.reverse()) {
        tr.delete(p, p + 1)
        tr.split(p)
      }
    },
    [replacement, mode, replaceFormat, editor.state.schema],
  )

  const replaceOne = useCallback(() => {
    if (!editor.isEditable) return
    // a pending debounced rescan means `matches` may describe the previous
    // query or pre-edit positions — replacing those would edit the wrong text
    const fresh = flushPending(query)
    if (scanTokenRef.current) return
    const ranges = fresh ? fresh.ranges : matchesRef.current
    const at = indexRef.current
    const m = ranges[at]
    if (!m) return
    editor.commands.command(({ tr }) => {
      applyReplacement(tr, m)
      return true
    })
    const after = refresh(query, at)
    if (after && after.length > 0) scrollTo(after[Math.min(at, after.length - 1)])
  }, [editor, flushPending, query, applyReplacement, refresh, scrollTo])

  const replaceAll = useCallback(() => {
    if (!editor.isEditable) return
    const fresh = flushPending(query)
    if (scanTokenRef.current) return
    const ranges = fresh ? fresh.ranges : matchesRef.current
    if (ranges.length === 0) return
    editor.commands.command(({ tr }) => {
      for (const m of [...ranges].reverse()) applyReplacement(tr, m)
      return true
    })
    refresh(query)
  }, [editor, flushPending, query, applyReplacement, refresh])

  // ---- Go To ----
  const [target, setTarget] = useState<GoToTarget>('page')
  const [gotoInput, setGotoInput] = useState('')
  const [gotoMiss, setGotoMiss] = useState(false)
  const doc = editor.state.doc
  const gotoItems = useMemo(
    () =>
      tab === 'goto' && !['page', 'section', 'line'].includes(target)
        ? listGoToItems(doc, target)
        : [],
    [tab, target, doc],
  )

  const runGoTo = (dir: 1 | -1, explicit = false) => {
    setBrowseObject(target)
    const pos = goToPosition(
      editor.view,
      layout?.() ?? null,
      target,
      dir,
      explicit ? gotoInput : '',
    )
    setGotoMiss(pos === null)
    if (pos !== null) jumpTo(editor.view, pos)
  }

  const chip = (on: boolean, label: string, tip: StringKey, onClick: () => void) => (
    <button
      type="button"
      className={`find-opt ${on ? 'on' : ''}`}
      data-tip={t(tip)}
      aria-label={t(tip)}
      aria-pressed={on}
      onClick={onClick}
    >
      {label}
    </button>
  )

  const hasActiveSearch = Boolean(query) || hasFormatFilter(findFormat)
  const totalHits = matches.length + storyMatches.length
  const findFormatTags = summarizeFormat(findFormat)
  const replaceFormatTags = summarizeFormat(replaceFormat)

  const count = hasActiveSearch
    ? scanning
      ? '…'
      : totalHits === 0
        ? t('appNoResults')
        : matches.length > 0
          ? `${index + 1}/${matches.length}${storyMatches.length > 0 ? ` (+${storyMatches.length})` : ''}`
          : `${storyMatches.length}`
    : ''

  return (
    <div
      className="find-panel ui-motion-pop"
      data-origin="top-right"
      data-state={dataState}
      role="dialog"
      aria-label={t('appFindPlaceholder')}
    >
      <SpringTrack
        className="find-tabs"
        role="tablist"
        activeKey={tab}
        preset="segmented"
        hoverPreset="tabHover"
        itemSelector=".find-tab"
        skipSelector=".on"
      >
        {(['find', ...(canEdit ? (['replace'] as const) : []), 'goto'] as FindTab[]).map((k) => (
          <button
            key={k}
            type="button"
            role="tab"
            data-spring-key={k}
            aria-selected={tab === k}
            className={`find-tab ${tab === k ? 'on' : ''}`}
            onClick={() => {
              setTab(k)
              // Word/Excel parity: entering Replace keeps the caret in the
              // find field — the search term comes before its replacement
              focusTabInput(k === 'replace' ? 'find' : k)
            }}
          >
            {t(
              k === 'find' ? 'appFindPlaceholder' : k === 'replace' ? 'appReplace' : 'appGoToTitle',
            )}
          </button>
        ))}
        <span className="find-spacer" />
        <button
          type="button"
          className="find-btn find-close"
          data-tip={t('appCloseEsc')}
          aria-label={t('appCloseEsc')}
          onClick={close}
        >
          ✕
        </button>
      </SpringTrack>

      {tab !== 'goto' && (
        <>
          <div className="find-row">
            <input
              ref={inputRef}
              className="find-input"
              placeholder={t('appFindPlaceholder')}
              aria-label={t('appFindPlaceholder')}
              value={query}
              aria-invalid={!!error}
              onChange={(e) => {
                setQuery(e.target.value)
                queryRef.current = e.target.value
                scheduleRefresh(e.target.value)
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') step(e.shiftKey ? -1 : 1)
                if (e.key === 'Escape') close()
              }}
            />
            <span className="find-count" aria-live="polite">
              {count}
            </span>
            <button
              type="button"
              className="find-btn"
              data-tip={t('appPrevMatch')}
              aria-label={t('appPrevMatch')}
              onClick={() => step(-1)}
              disabled={matches.length === 0 || scanning}
            >
              ‹
            </button>
            <button
              type="button"
              className="find-btn"
              data-tip={t('appNextMatch')}
              aria-label={t('appNextMatch')}
              onClick={() => step(1)}
              disabled={matches.length === 0 || scanning}
            >
              ›
            </button>
          </div>
          <div className="find-row find-options">
            {chip(matchCase, 'Aa', 'appMatchCase', () => setOption({ matchCase: !matchCase }))}
            {chip(wholeWord, 'W', 'appWholeWord', () => setOption({ wholeWord: !wholeWord }))}
            {chip(mode === 'wildcard', '*?', 'appUseWildcards', () =>
              setOption({ mode: mode === 'wildcard' ? 'literal' : 'wildcard' }),
            )}
            {chip(mode === 'regex', '.*', 'appUseRegex', () =>
              setOption({ mode: mode === 'regex' ? 'literal' : 'regex' }),
            )}
            {chip(matchWidth, 'Ａa', 'appMatchWidth', () => setOption({ matchWidth: !matchWidth }))}
            <div className="find-format-wrap">
              <button
                type="button"
                className={`find-opt ${showFindFormat || hasFormatFilter(findFormat) ? 'on' : ''}`}
                aria-expanded={showFindFormat}
                onClick={() => setShowFindFormat((v) => !v)}
              >
                <span>Format</span>
                <MotionCaret open={showFindFormat} size={8} />
              </button>
              <button
                type="button"
                className={`find-opt ${showSpecialMenu === 'find' ? 'on' : ''}`}
                aria-expanded={showSpecialMenu === 'find'}
                onClick={() => setShowSpecialMenu((cur) => (cur === 'find' ? null : 'find'))}
              >
                <span>Special</span>
                <MotionCaret open={showSpecialMenu === 'find'} size={8} />
              </button>
              {findSpecialPresence.present && (
                <div
                  className="find-special-menu ui-motion-pop"
                  data-origin="top-right"
                  data-state={findSpecialPresence.dataState}
                  role="menu"
                  aria-label="Special tokens"
                >
                  {SPECIAL_TOKENS.map((tok) => (
                    <button
                      key={tok.code}
                      type="button"
                      role="menuitem"
                      className="find-special-item"
                      onClick={() => insertSpecialToken('find', tok.code)}
                    >
                      <span>{tok.label.replace(/\s*\([^)]+\)$/, '')}</span>
                      <span className="find-special-code">{tok.code}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>
            <span className="find-spacer" />
            {hasActiveSearch && totalHits > 0 && (
              <button
                type="button"
                className={`find-opt find-results-toggle ${showResults ? 'on' : ''}`}
                aria-expanded={showResults}
                onClick={() => setShowResults((v) => !v)}
              >
                {t('appFindResults', { count: totalHits })}
              </button>
            )}
          </div>
          {findFormatTags.length > 0 && (
            <div className="find-format-summary">
              <span>Find format:</span>
              {findFormatTags.map((tag) => (
                <span key={tag} className="find-format-badge">
                  {tag}
                </span>
              ))}
            </div>
          )}
          <SmoothCollapse open={showFindFormat}>
            <FormatFilterPanel
              title="Find Format"
              value={findFormat}
              onChange={(next) => setOption({ format: hasFormatFilter(next) ? next : null })}
            />
          </SmoothCollapse>
          <div className="find-row find-scope">
            <label className="find-hint find-highlight-all">
              <input
                type="checkbox"
                name="find-highlight-all"
                checked={highlightAll}
                onChange={(e) => setHighlightAll(e.target.checked)}
                onKeyDown={(e) => {
                  if (e.key === 'Escape') close()
                }}
              />
              {t('appFindHighlightAll')}
            </label>
            <select
              className="find-select"
              name="find-scope"
              aria-label={t('appFindHighlightAll')}
              value={inSelection ? 'selection' : 'main'}
              onChange={(e) => pickScope(e.target.value === 'selection')}
            >
              <option value="main">{t('ribbonPbApplyWhole')}</option>
              <option value="selection" disabled={!inSelection && !hasSelection}>
                {t('appFindInSelection')}
              </option>
            </select>
          </div>
          {error && (
            <div className="find-error" role="alert">
              {t(error)}
            </div>
          )}
          {tab === 'replace' && canEdit && (
            <>
              <div className="find-row">
                <input
                  ref={replaceInputRef}
                  className="find-input"
                  placeholder={t('appReplacePlaceholder')}
                  aria-label={t('appReplacePlaceholder')}
                  value={replacement}
                  onChange={(e) => setReplacement(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') replaceOne()
                    if (e.key === 'Escape') close()
                  }}
                />
                <div className="find-format-wrap">
                  <button
                    type="button"
                    className={`find-opt ${showReplaceFormat || hasFormatFilter(replaceFormat) ? 'on' : ''}`}
                    aria-expanded={showReplaceFormat}
                    onClick={() => setShowReplaceFormat((v) => !v)}
                  >
                    <span>Format</span>
                    <MotionCaret open={showReplaceFormat} size={8} />
                  </button>
                  <button
                    type="button"
                    className={`find-opt ${showSpecialMenu === 'replace' ? 'on' : ''}`}
                    aria-expanded={showSpecialMenu === 'replace'}
                    onClick={() =>
                      setShowSpecialMenu((cur) => (cur === 'replace' ? null : 'replace'))
                    }
                  >
                    <span>Special</span>
                    <MotionCaret open={showSpecialMenu === 'replace'} size={8} />
                  </button>
                  {replaceSpecialPresence.present && (
                    <div
                      className="find-special-menu ui-motion-pop"
                      data-origin="top-right"
                      data-state={replaceSpecialPresence.dataState}
                      role="menu"
                      aria-label="Special replacement tokens"
                    >
                      {SPECIAL_TOKENS.slice(0, 4).map((tok) => (
                        <button
                          key={tok.code}
                          type="button"
                          role="menuitem"
                          className="find-special-item"
                          onClick={() => insertSpecialToken('replace', tok.code)}
                        >
                          <span>{tok.label.replace(/\s*\([^)]+\)$/, '')}</span>
                          <span className="find-special-code">{tok.code}</span>
                        </button>
                      ))}
                    </div>
                  )}
                </div>
                <button
                  type="button"
                  className="find-action"
                  onClick={replaceOne}
                  disabled={matches.length === 0 || scanning}
                >
                  {t('appReplace')}
                </button>
                <button
                  type="button"
                  className="find-action"
                  onClick={replaceAll}
                  disabled={matches.length === 0 || scanning}
                >
                  {t('appReplaceAll')}
                </button>
              </div>
              {replaceFormatTags.length > 0 && (
                <div className="find-format-summary">
                  <span>Replace format:</span>
                  {replaceFormatTags.map((tag) => (
                    <span key={tag} className="find-format-badge">
                      {tag}
                    </span>
                  ))}
                </div>
              )}
              <SmoothCollapse open={showReplaceFormat}>
                <FormatFilterPanel
                  title="Replace Format"
                  value={replaceFormat}
                  onChange={setReplaceFormat}
                />
              </SmoothCollapse>
            </>
          )}
          <SmoothCollapse open={showResults && totalHits > 0}>
            <div
              className="find-results"
              role="listbox"
              aria-label={t('appFindResults', { count: totalHits })}
            >
              {matches.slice(0, RESULTS_LIST_CAP).map((m, i) => {
                const ctx = matchContext(m)
                return (
                  <button
                    type="button"
                    key={`${m.from}-${i}`}
                    role="option"
                    aria-selected={i === index}
                    className={`find-result ${i === index ? 'on' : ''}`}
                    onClick={() => goTo(matches, i)}
                  >
                    <span className="find-result-ctx">{ctx.before}</span>
                    <mark>{ctx.hit}</mark>
                    <span className="find-result-ctx">{ctx.after}</span>
                  </button>
                )
              })}
              {matches.length > RESULTS_LIST_CAP && (
                <div className="find-results-note">
                  {t('appFindResultsCapped', { shown: RESULTS_LIST_CAP, total: matches.length })}
                </div>
              )}
              {storyMatches.length > 0 && (
                <div className="find-story-section">
                  {storyMatches.slice(0, RESULTS_LIST_CAP).map((sm, i) => {
                    const ctx = matchContext(sm)
                    return (
                      <button
                        type="button"
                        key={`${sm.story}-${sm.storyId}-${sm.paragraphIndex}-${sm.offset}-${i}`}
                        role="option"
                        aria-selected={false}
                        className="find-result"
                        onClick={() => {
                          if (sm.docPos !== undefined) {
                            scrollTo({ from: sm.docPos, to: sm.docPos + 1 })
                          }
                          onSelectStoryMatch?.(sm)
                        }}
                      >
                        <span className="find-story-badge">{sm.label}</span>
                        <span className="find-result-ctx">{ctx.before}</span>
                        <mark>{ctx.hit}</mark>
                        <span className="find-result-ctx">{ctx.after}</span>
                      </button>
                    )
                  })}
                </div>
              )}
            </div>
          </SmoothCollapse>
        </>
      )}

      {tab === 'goto' && (
        <>
          <div className="find-row">
            <select
              className="find-select"
              aria-label={t('appGoToWhat')}
              value={target}
              onChange={(e) => {
                setTarget(e.target.value as GoToTarget)
                setGotoInput('')
                setGotoMiss(false)
                focusTabInput('goto')
              }}
            >
              {GOTO_TARGETS.map((k) => (
                <option key={k} value={k}>
                  {t(TARGET_KEYS[k])}
                </option>
              ))}
            </select>
            {target === 'bookmark' ? (
              <select
                className="find-select find-goto-input"
                aria-label={t('appGoToBookmark')}
                value={gotoInput}
                onChange={(e) => {
                  setGotoInput(e.target.value)
                  setGotoMiss(false)
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') runGoTo(1, true)
                  if (e.key === 'Escape') close()
                }}
              >
                <option value="">{t('appGoToPickBookmark')}</option>
                {gotoItems.map((i) => (
                  <option key={`${i.pos}-${i.label}`} value={i.label}>
                    {i.label}
                  </option>
                ))}
              </select>
            ) : (
              <input
                ref={gotoInputRef}
                className="find-input find-goto-input"
                placeholder={t('appGoToNumberHint')}
                value={gotoInput}
                aria-invalid={gotoMiss}
                onChange={(e) => {
                  setGotoInput(e.target.value)
                  setGotoMiss(false)
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') runGoTo(e.shiftKey ? -1 : 1, true)
                  if (e.key === 'Escape') close()
                }}
              />
            )}
          </div>
          <div className="find-row">
            <span className={`find-hint ${gotoMiss ? 'find-hint-miss' : ''}`}>
              {gotoMiss ? t('appGoToNotFound') : t('appGoToRelativeHint')}
            </span>
            <span className="find-spacer" />
            <button type="button" className="find-action" onClick={() => runGoTo(-1)}>
              {t('appGoToPrevious')}
            </button>
            <button type="button" className="find-action" onClick={() => runGoTo(1)}>
              {t('appGoToNext')}
            </button>
            <button
              type="button"
              className="find-action find-action-primary"
              onClick={() => runGoTo(1, true)}
            >
              {t('appGoToTitle')}
            </button>
          </div>
        </>
      )}
    </div>
  )
}
