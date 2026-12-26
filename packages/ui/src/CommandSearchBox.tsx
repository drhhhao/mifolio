/**
 * Office-style "Tell me what you want to do" (Alt+Q) global command search box.
 *
 * Provides lightweight fuzzy search across an app's command registry with
 * keyboard navigation (ArrowUp / ArrowDown / Home / End / Enter / Escape)
 * and instant execution.
 */
import React, { useCallback, useEffect, useId, useMemo, useRef, useState } from 'react'
import { useAbsolutePopoverClampX } from './popover-clamp'
import { useDismissablePopover, useEscapeLayer } from './popover-dismiss'
import { usePresence } from './use-presence'
import './command-search-box.css'

export interface CommandSearchItem {
  readonly id: string
  readonly label: string
  readonly keywords?: readonly string[]
  readonly shortcut?: string
  readonly category?: string
  readonly icon?: React.ReactNode
  readonly disabled?: boolean
  readonly run: () => void
}

export interface CommandSearchMatch {
  readonly item: CommandSearchItem
  readonly score: number
}

export interface CommandSearchBoxProps {
  readonly commands: readonly CommandSearchItem[]
  readonly placeholder?: string
  readonly emptyMessage?: string
  readonly ariaLabel?: string
  /** Shortcut hint chip shown inside the input when unfocused/empty. Default: 'Alt+Q'. */
  readonly shortcutHint?: string
  /** Enable global Alt+Q focus shortcut. Default: true. */
  readonly shortcutEnabled?: boolean
  /** Maximum results shown in the dropdown. Default: 12. */
  readonly maxResults?: number
  /** Optional recently executed command IDs prioritized when query is empty. */
  readonly recentIds?: readonly string[]
  /** Optional callback fired after executing a command. */
  readonly onExecute?: (item: CommandSearchItem) => void
  readonly className?: string
}

/**
 * Scores a single query token against a target string using prefix, word-start,
 * substring, and ordered fuzzy subsequence matching. Returns 0 when unmatched.
 */
function scoreToken(target: string, token: string): number {
  if (!token) return 1
  if (target === token) return 120
  if (target.startsWith(token)) return 95 - Math.min(20, target.length - token.length)

  const subIdx = target.indexOf(token)
  if (subIdx >= 0) {
    const prev = target[subIdx - 1]
    const atWordBoundary = prev === ' ' || prev === '-' || prev === '/' || prev === '_'
    return (atWordBoundary ? 82 : 64) - Math.min(20, subIdx)
  }

  // Ordered subsequence fuzzy match (e.g. "bld" -> "bold", "tbl" -> "insert table").
  let tIdx = 0
  let consecutive = 0
  let bestConsecutive = 0
  let wordHits = 0
  for (let i = 0; i < target.length && tIdx < token.length; i++) {
    if (target[i] === token[tIdx]) {
      consecutive++
      if (consecutive > bestConsecutive) bestConsecutive = consecutive
      if (i === 0 || target[i - 1] === ' ' || target[i - 1] === '-' || target[i - 1] === '/') {
        wordHits++
      }
      tIdx++
    } else {
      consecutive = 0
    }
  }
  if (tIdx < token.length) return 0
  return 20 + bestConsecutive * 5 + wordHits * 6 - Math.min(15, target.length - token.length)
}

/**
 * Fuzzy-searches `commands` by label, keywords, and category, returning up to
 * `maxResults` matches ordered by relevance.
 */
export function searchCommands(
  commands: readonly CommandSearchItem[],
  query: string,
  maxResults = 12,
  recentIds: readonly string[] = [],
): CommandSearchMatch[] {
  const trimmed = query.trim().toLowerCase()
  if (!trimmed) {
    const recentOrder = new Map(recentIds.map((id, idx) => [id, idx]))
    return [...commands]
      .sort((a, b) => {
        const ra = recentOrder.get(a.id)
        const rb = recentOrder.get(b.id)
        if (ra !== undefined && rb !== undefined) return ra - rb
        if (ra !== undefined) return -1
        if (rb !== undefined) return 1
        return 0
      })
      .slice(0, maxResults)
      .map((item, idx) => ({ item, score: Math.max(1, 100 - idx) }))
  }

  const tokens = trimmed.split(/\s+/).filter(Boolean)
  const matches: CommandSearchMatch[] = []

  for (const item of commands) {
    const labelLower = item.label.toLowerCase()
    const categoryLower = (item.category ?? '').toLowerCase()
    const keywordsLower = (item.keywords ?? []).map((kw) => kw.toLowerCase())

    let totalScore = 0
    let matchedAll = true

    for (const token of tokens) {
      let bestTokenScore = scoreToken(labelLower, token) * 1.4
      for (const kw of keywordsLower) {
        const kwScore = scoreToken(kw, token)
        if (kwScore > bestTokenScore) bestTokenScore = kwScore
      }
      if (categoryLower) {
        const catScore = scoreToken(categoryLower, token) * 0.85
        if (catScore > bestTokenScore) bestTokenScore = catScore
      }
      if (bestTokenScore <= 0) {
        matchedAll = false
        break
      }
      totalScore += bestTokenScore
    }

    if (matchedAll) {
      if (labelLower === trimmed) totalScore += 60
      else if (labelLower.startsWith(trimmed)) totalScore += 30
      if (item.disabled) totalScore *= 0.25
      matches.push({ item, score: Math.round(totalScore) })
    }
  }

  matches.sort((a, b) => b.score - a.score || a.item.label.localeCompare(b.item.label))
  return matches.slice(0, maxResults)
}

function nextEnabled(matches: readonly CommandSearchMatch[], start: number, step: 1 | -1): number {
  const len = matches.length
  if (len === 0) return -1
  for (let i = 0; i < len; i++) {
    const idx = (((start + i * step) % len) + len) % len
    if (!matches[idx]!.item.disabled) return idx
  }
  return -1
}

function isAltQShortcut(e: KeyboardEvent): boolean {
  if (e.repeat || e.isComposing) return false
  if (!e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return false
  return e.code === 'KeyQ' || e.key.toLowerCase() === 'q'
}

function SearchIcon() {
  return (
    <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <circle cx="7" cy="7" r="4.5" stroke="currentColor" strokeWidth="1.4" />
      <path d="M10.5 10.5 14 14" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
    </svg>
  )
}

const EMPTY_RECENT_IDS: readonly string[] = []

export function CommandSearchBox({
  commands,
  placeholder = 'Tell me what you want to do',
  emptyMessage = 'No matching commands',
  ariaLabel = 'Search commands',
  shortcutHint = 'Alt+Q',
  shortcutEnabled = true,
  maxResults = 12,
  recentIds = EMPTY_RECENT_IDS,
  onExecute,
  className,
}: CommandSearchBoxProps): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const [query, setQuery] = useState('')
  const [activeIndex, setActiveIndex] = useState(0)
  const wrapRef = useRef<HTMLDivElement>(null)
  const popRef = useRef<HTMLDivElement>(null)
  const inputRef = useRef<HTMLInputElement>(null)
  const listId = useId()

  const matches = useMemo(
    () => searchCommands(commands, query, maxResults, recentIds),
    [commands, query, maxResults, recentIds],
  )
  const lastMatchesRef = useRef(matches)
  if (open) {
    lastMatchesRef.current = matches
  }
  const displayMatches = open ? matches : lastMatchesRef.current

  useAbsolutePopoverClampX(popRef, open)

  useEffect(() => {
    setActiveIndex(nextEnabled(matches, 0, 1))
  }, [matches])

  const close = useCallback(() => {
    setOpen(false)
  }, [])

  useDismissablePopover(open, close, { inside: () => [wrapRef.current] })
  useEscapeLayer(open, () => {
    setOpen(false)
    inputRef.current?.blur()
  })

  useEffect(() => {
    if (!shortcutEnabled) return
    const onKeyDown = (e: KeyboardEvent) => {
      if (!isAltQShortcut(e)) return
      e.preventDefault()
      e.stopPropagation()
      setOpen(true)
      inputRef.current?.focus()
      inputRef.current?.select()
    }
    window.addEventListener('keydown', onKeyDown, true)
    return () => window.removeEventListener('keydown', onKeyDown, true)
  }, [shortcutEnabled])

  const execute = useCallback(
    (item: CommandSearchItem) => {
      if (item.disabled) return
      setOpen(false)
      setQuery('')
      inputRef.current?.blur()
      item.run()
      onExecute?.(item)
    },
    [onExecute],
  )

  const onInputKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.nativeEvent.isComposing) return

    if (e.key === 'ArrowDown') {
      e.preventDefault()
      if (!open) {
        setOpen(true)
        setActiveIndex(nextEnabled(matches, 0, 1))
      } else {
        setActiveIndex((idx) => nextEnabled(matches, idx + 1, 1))
      }
      return
    }
    if (e.key === 'ArrowUp') {
      e.preventDefault()
      if (!open) {
        setOpen(true)
        setActiveIndex(nextEnabled(matches, matches.length - 1, -1))
      } else {
        setActiveIndex((idx) => nextEnabled(matches, idx - 1, -1))
      }
      return
    }
    if (e.key === 'Home' && open) {
      e.preventDefault()
      setActiveIndex(nextEnabled(matches, 0, 1))
      return
    }
    if (e.key === 'End' && open) {
      e.preventDefault()
      setActiveIndex(nextEnabled(matches, matches.length - 1, -1))
      return
    }
    if (e.key === 'Enter' && open) {
      e.preventDefault()
      const selected = matches[activeIndex]?.item
      if (selected && !selected.disabled) execute(selected)
      return
    }
    if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      setOpen(false)
      inputRef.current?.blur()
    }
  }

  const activeId =
    open && activeIndex >= 0 && matches[activeIndex] ? `${listId}-opt-${activeIndex}` : undefined

  return (
    <div
      ref={wrapRef}
      className={`gs-cmd-search${open ? ' is-open' : ''}${className ? ` ${className}` : ''}`}
    >
      <div className="gs-cmd-search-field">
        <span className="gs-cmd-search-icon">
          <SearchIcon />
        </span>
        <input
          ref={inputRef}
          type="text"
          className="gs-cmd-search-input"
          role="combobox"
          aria-label={ariaLabel}
          aria-autocomplete="list"
          aria-expanded={open}
          aria-controls={open ? listId : undefined}
          aria-activedescendant={activeId}
          placeholder={placeholder}
          value={query}
          spellCheck={false}
          onFocus={() => setOpen(true)}
          onChange={(e) => {
            setQuery(e.target.value)
            if (!open) setOpen(true)
          }}
          onKeyDown={onInputKeyDown}
        />
        {shortcutHint && !open && !query ? (
          <kbd className="gs-cmd-search-kbd" aria-hidden="true">
            {shortcutHint}
          </kbd>
        ) : null}
      </div>

      {presence.present && (
        <div
          ref={popRef}
          id={listId}
          role="listbox"
          aria-label={ariaLabel}
          className="gs-cmd-search-popover"
          data-state={presence.dataState}
          aria-hidden={presence.closing || undefined}
        >
          {displayMatches.length === 0 ? (
            <div className="gs-cmd-search-empty">{emptyMessage}</div>
          ) : (
            displayMatches.map(({ item }, idx) => (
              <button
                key={item.id}
                id={`${listId}-opt-${idx}`}
                type="button"
                role="option"
                tabIndex={-1}
                disabled={item.disabled}
                aria-selected={idx === activeIndex}
                data-command-id={item.id}
                className={`gs-cmd-search-item${idx === activeIndex && !item.disabled ? ' is-active' : ''}`}
                onMouseDown={(e) => e.preventDefault()}
                onMouseEnter={() => {
                  if (!item.disabled) setActiveIndex(idx)
                }}
                onClick={() => execute(item)}
              >
                {item.icon ? <span className="gs-cmd-search-item-icon">{item.icon}</span> : null}
                <span className="gs-cmd-search-item-body">
                  <span className="gs-cmd-search-item-label">{item.label}</span>
                  {item.category ? (
                    <span className="gs-cmd-search-item-category">{item.category}</span>
                  ) : null}
                </span>
                {item.shortcut ? (
                  <span className="gs-cmd-search-item-shortcut">{item.shortcut}</span>
                ) : null}
              </button>
            ))
          )}
        </div>
      )}
    </div>
  )
}
