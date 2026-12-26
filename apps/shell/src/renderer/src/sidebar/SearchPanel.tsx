import { useEffect, useMemo, useRef, useState } from 'react'
import type { ReactElement } from 'react'
import type { FileSearchHit, FileSearchPage, FolderRoot } from '../../../shared/home-api'
import { markText } from '../../../shared/text-marks'
import { FileBadge } from '../file-badge'
import { useI18n } from '../locale'
import { VaultHeader, getRelativePath, isPathUnder } from './RibbonBar'

const IS_MAC = typeof navigator !== 'undefined' && navigator.platform.toLowerCase().includes('mac')

interface SearchPanelProps {
  roots: readonly FolderRoot[]
  activeRootPath: string | null
  focusNonce: number
  onOpenFile: (filePath: string) => void
  onOpenVaultMenu: (x: number, y: number) => void
}

function highlightWithCase(
  text: string,
  query: string,
  matchCase: boolean,
  needles: readonly string[],
): ReactElement[] | string {
  const trimmed = query.trim()
  if (!trimmed) return text
  if (matchCase) {
    const parts: ReactElement[] = []
    let cursor = 0
    let idx = text.indexOf(trimmed, cursor)
    if (idx < 0) return text
    let k = 0
    while (idx >= 0) {
      if (idx > cursor) parts.push(<span key={k++}>{text.slice(cursor, idx)}</span>)
      parts.push(
        <mark key={k++} className="ws-search-mark">
          {text.slice(idx, idx + trimmed.length)}
        </mark>,
      )
      cursor = idx + trimmed.length
      idx = text.indexOf(trimmed, cursor)
    }
    if (cursor < text.length) parts.push(<span key={k}>{text.slice(cursor)}</span>)
    return parts
  }
  const marks = markText(text, needles.length > 0 ? needles : [trimmed])
  if (!marks.some((m) => m.hit)) return text
  return marks.map((m, i) =>
    m.hit ? (
      <mark key={i} className="ws-search-mark">
        {m.text}
      </mark>
    ) : (
      <span key={i}>{m.text}</span>
    ),
  )
}

export function SearchPanel({
  roots,
  activeRootPath,
  focusNonce,
  onOpenFile,
  onOpenVaultMenu,
}: SearchPanelProps) {
  const { t } = useI18n()
  const inputRef = useRef<HTMLInputElement>(null)
  const [query, setQuery] = useState('')
  const [matchCase, setMatchCase] = useState(false)
  const [fileNameOnly, setFileNameOnly] = useState(false)
  const [page, setPage] = useState<FileSearchPage | null>(null)
  const [collapsedFiles, setCollapsedFiles] = useState<ReadonlySet<string>>(() => new Set())
  const seqRef = useRef(0)

  useEffect(() => {
    inputRef.current?.focus()
    inputRef.current?.select()
  }, [focusNonce])

  useEffect(() => {
    const trimmed = query.trim()
    if (!trimmed) {
      setPage(null)
      return
    }
    const seq = ++seqRef.current
    let retryTimer: number | null = null
    const runSearch = () => {
      void window.aiOffice.searchFiles({ q: trimmed, limit: 60 }).then((res) => {
        if (seq !== seqRef.current) return
        setPage(res)
        if (res.index.scanning || res.index.pending > 0) {
          retryTimer = window.setTimeout(runSearch, 600)
        }
      })
    }
    const timer = window.setTimeout(runSearch, 200)
    return () => {
      window.clearTimeout(timer)
      if (retryTimer !== null) window.clearTimeout(retryTimer)
    }
  }, [query])

  const filteredHits = useMemo<FileSearchHit[]>(() => {
    if (!page) return []
    const trimmed = query.trim()
    const lowered = trimmed.toLowerCase()
    return page.hits.filter((hit) => {
      if (activeRootPath && !isPathUnder(activeRootPath, hit.path)) return false
      if (fileNameOnly) {
        return matchCase ? hit.name.includes(trimmed) : hit.name.toLowerCase().includes(lowered)
      }
      if (matchCase) {
        if (hit.name.includes(trimmed)) return true
        const snippetText = hit.snippet?.map((p) => p.text).join('') ?? ''
        return snippetText.includes(trimmed)
      }
      return true
    })
  }, [page, query, activeRootPath, fileNameOnly, matchCase])

  const totalHits = useMemo(() => {
    let sum = 0
    for (const hit of filteredHits) {
      if (!fileNameOnly && hit.snippet) {
        const snippetMatches = hit.snippet.filter((p) => p.hit).length
        sum += Math.max(1, snippetMatches)
      } else {
        sum += 1
      }
    }
    return sum
  }, [filteredHits, fileNameOnly])

  const toggleCard = (filePath: string) => {
    setCollapsedFiles((prev) => {
      const next = new Set(prev)
      if (next.has(filePath)) next.delete(filePath)
      else next.add(filePath)
      return next
    })
  }

  const trimmed = query.trim()
  const indexing = !!page && (page.index.scanning || page.index.pending > 0)

  return (
    <div className="ws-panel-inner">
      <VaultHeader
        roots={roots}
        activeRootPath={activeRootPath}
        onOpenVaultMenu={onOpenVaultMenu}
      />

      <div className="ws-search-box">
        <div className="ws-input-wrap">
          <span className="ws-input-icon" aria-hidden="true">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none">
              <circle cx="11" cy="11" r="6.5" stroke="currentColor" strokeWidth="1.6" />
              <path
                d="m16 16 4.5 4.5"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinecap="round"
              />
            </svg>
          </span>
          <input
            ref={inputRef}
            className="ws-text-input"
            type="text"
            value={query}
            placeholder={t('wsSearchPlaceholder')}
            aria-label={t('wsSearch')}
            spellCheck={false}
            onFocus={() => window.aiOfficeSidebar?.setInputFocusLock(true)}
            onBlur={() => window.aiOfficeSidebar?.setInputFocusLock(false)}
            onChange={(event) => setQuery(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === 'Escape' && query) {
                event.stopPropagation()
                setQuery('')
              }
            }}
          />
          {query && (
            <button
              type="button"
              className="ws-clear-btn"
              title={t('cancel')}
              aria-label={t('cancel')}
              onClick={() => {
                setQuery('')
                inputRef.current?.focus()
              }}
            >
              ×
            </button>
          )}
        </div>
      </div>

      <div className="ws-filter-row">
        <button
          type="button"
          className={`ws-filter-chip${matchCase ? ' is-active' : ''}`}
          title={t('wsSearchMatchCase')}
          aria-pressed={matchCase}
          onClick={() => setMatchCase((v) => !v)}
        >
          Aa
        </button>
        <button
          type="button"
          className={`ws-filter-chip${fileNameOnly ? ' is-active' : ''}`}
          aria-pressed={fileNameOnly}
          onClick={() => setFileNameOnly((v) => !v)}
        >
          {t('wsSearchFileNameOnly')}
        </button>
        {trimmed && page && (
          <span className="ws-search-summary">
            {t('wsSearchSummary', { files: filteredHits.length, hits: totalHits })}
          </span>
        )}
      </div>

      <div className="ws-scroll">
        {!trimmed ? (
          <div className="ws-empty">{t('wsSearchEmptyHint')}</div>
        ) : page && filteredHits.length === 0 ? (
          <div className="ws-empty">{t('wsSearchNoMatch')}</div>
        ) : (
          filteredHits.map((hit) => {
            const isCollapsed = collapsedFiles.has(hit.path)
            const matchCount =
              !fileNameOnly && hit.snippet
                ? Math.max(1, hit.snippet.filter((p) => p.hit).length)
                : 1
            const relPath = getRelativePath(hit.path, roots)
            return (
              <div key={hit.path} className="ws-search-group">
                <div
                  className="ws-search-file-head"
                  title={hit.path}
                  onClick={() => onOpenFile(hit.path)}
                >
                  <span
                    className={`ws-chevron${!isCollapsed ? ' is-open' : ''}`}
                    onClick={(event) => {
                      event.stopPropagation()
                      toggleCard(hit.path)
                    }}
                    aria-hidden="true"
                  >
                    <svg width="11" height="11" viewBox="0 0 12 12" fill="none">
                      <path
                        d="M4.2 2.5 8 6 4.2 9.5"
                        stroke="currentColor"
                        strokeWidth="1.4"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                      />
                    </svg>
                  </span>
                  <span className="ws-file-icon">
                    <FileBadge ext={hit.ext} size={20} />
                  </span>
                  <span className="ws-search-file-name">
                    {highlightWithCase(hit.name, trimmed, matchCase, hit.needles)}
                  </span>
                  <span className="ws-count-pill">{matchCount}</span>
                </div>

                <div
                  className={`ws-tree-accordion${!isCollapsed ? ' is-open' : ''}`}
                  aria-hidden={isCollapsed}
                  inert={isCollapsed}
                >
                  <div className="ws-tree-accordion-inner">
                    {relPath && <div className="ws-search-file-path">{relPath}</div>}
                    {!fileNameOnly && hit.snippet && hit.snippet.length > 0 && (
                      <div className="ws-search-snippet" onClick={() => onOpenFile(hit.path)}>
                        {matchCase
                          ? highlightWithCase(
                              hit.snippet.map((p) => p.text).join(''),
                              trimmed,
                              true,
                              hit.needles,
                            )
                          : hit.snippet.map((part, i) =>
                              part.hit ? (
                                <mark key={i} className="ws-search-mark">
                                  {part.text}
                                </mark>
                              ) : (
                                <span key={i}>{part.text}</span>
                              ),
                            )}
                      </div>
                    )}
                  </div>
                </div>
              </div>
            )
          })
        )}
      </div>

      <div className="ws-footer">
        <span className="ws-footer-left">
          <span className="ws-live-dot" aria-hidden="true" />
          <span>
            {indexing ? t('wsSearchIndexing', { n: page.index.pending }) : t('wsSearchIndexReady')}
          </span>
        </span>
        <span className="ws-footer-right">{IS_MAC ? '⌘⇧F' : 'Ctrl+Shift+F'}</span>
      </div>
    </div>
  )
}
