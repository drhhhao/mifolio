import { useEffect, useMemo, useRef, useState } from 'react'
import type { Observable } from 'rxjs'
import type { Workbook } from '@univerjs/core'
import {
  createInitFindReplaceState,
  FindBy,
  FindDirection,
  FindScope,
  type IFindReplaceService,
  type IFindReplaceState,
  type IReplaceAllResult,
} from '@univerjs/find-replace'
import type { RangeBounds } from '@mifolio/xlsx-gateway/domain/cell-address'

import { useI18n } from './i18n/locale'
import { usePresence } from '@mifolio/ui'
import { SheetsChevron, SheetsCollapse } from './SheetsMotion'
import { SpringTabTrack } from './SpringTabTrack'
import {
  buildFindAllRows,
  buildFormatReplacePatch,
  type CellFormatFilter,
  describeFormatFilter,
  EMPTY_FORMAT_FILTER,
  type FindAllRow,
  FIND_HISTORY_KEY,
  findCellsMatchingFormat,
  getSessionMatches,
  groupFindRowsBySheet,
  hasFormatFilter,
  hasUncommittedQuery,
  hideReplace,
  loadHistory,
  pushHistory,
  REPLACE_HISTORY_KEY,
} from './find-replace-session'
import './FindReplacePanel.css'

/// Excel caps its own list around the tens of thousands; 500 keeps the DOM
/// light while the footer still reports the real total.
const RESULTS_DISPLAY_LIMIT = 500

function useObservableValue<T>(observable: Observable<T>, initial: T): T {
  const [value, setValue] = useState<T>(initial)
  useEffect(() => {
    const subscription = observable.subscribe(setValue)
    return () => subscription.unsubscribe()
  }, [observable])
  return value
}

/**
 * Session state with trustworthy `revealed` flags. The state observable's
 * INITIAL snapshot claims `revealed: true` before any session starts (Univer's
 * `createInitFindReplaceState`), so the panel reads the service getters —
 * which track the real `_revealed` fields — on every emission.
 */
function useFindReplaceState(service: IFindReplaceService): IFindReplaceState {
  const [value, setValue] = useState<IFindReplaceState>(() => ({
    ...createInitFindReplaceState(),
    revealed: service.revealed,
    replaceRevealed: service.replaceRevealed,
  }))
  useEffect(() => {
    const subscription = service.state$.subscribe((state) =>
      setValue({
        ...state,
        revealed: service.revealed,
        replaceRevealed: service.replaceRevealed,
      }),
    )
    return () => subscription.unsubscribe()
  }, [service])
  return value
}

function FormatFilterEditor({
  title,
  value,
  onChange,
}: {
  readonly title: string
  readonly value: CellFormatFilter
  readonly onChange: (next: CellFormatFilter) => void
}): React.JSX.Element {
  const triToStr = (flag: boolean | null | undefined): string =>
    flag === true ? 'on' : flag === false ? 'off' : ''
  const strToTri = (raw: string): boolean | null =>
    raw === 'on' ? true : raw === 'off' ? false : null

  return (
    <div className="fr-format-editor" aria-label={title}>
      <label>
        Bold
        <select
          aria-label={`${title} Bold`}
          value={triToStr(value.bold)}
          onChange={(e) => onChange({ ...value, bold: strToTri(e.target.value) })}
        >
          <option value="">Any</option>
          <option value="on">Bold</option>
          <option value="off">Not Bold</option>
        </select>
      </label>
      <label>
        Italic
        <select
          aria-label={`${title} Italic`}
          value={triToStr(value.italic)}
          onChange={(e) => onChange({ ...value, italic: strToTri(e.target.value) })}
        >
          <option value="">Any</option>
          <option value="on">Italic</option>
          <option value="off">Not Italic</option>
        </select>
      </label>
      <label>
        Font Color
        <div className="fr-format-color-field">
          <input
            type="color"
            aria-label={`${title} Font Color`}
            value={value.fontColor || '#000000'}
            onChange={(e) => onChange({ ...value, fontColor: e.target.value })}
          />
          <button
            type="button"
            className="fr-format-btn"
            onClick={() => onChange({ ...value, fontColor: null })}
          >
            Any
          </button>
        </div>
      </label>
      <label>
        Fill Color
        <div className="fr-format-color-field">
          <input
            type="color"
            aria-label={`${title} Fill Color`}
            value={value.fillColor || '#ffff00'}
            onChange={(e) => onChange({ ...value, fillColor: e.target.value })}
          />
          <button
            type="button"
            className="fr-format-btn"
            onClick={() => onChange({ ...value, fillColor: null })}
          >
            Any
          </button>
        </div>
      </label>
      <label className="fr-format-editor-full">
        Number Format
        <input
          type="text"
          aria-label={`${title} Number Format`}
          placeholder="e.g. #,##0.00 or 0.0%"
          value={value.numberFormat ?? ''}
          onChange={(e) => onChange({ ...value, numberFormat: e.target.value || null })}
        />
      </label>
    </div>
  )
}

/**
 * Excel's Find and Replace dialog (Ctrl+F / Ctrl+H): a modeless, draggable
 * panel with Find/Replace tabs, format-based find & replace (including
 * format-only search when Find text is empty), a Find All results table with
 * Ctrl+A simultaneous multi-range selection, and input history.
 */
export function FindReplacePanel({
  service,
  getWorkbook,
  onJumpTo,
  onSelectAllMatches,
  onApplyFormatReplace,
  onClose,
  registerContainer,
}: {
  readonly service: IFindReplaceService
  readonly getWorkbook: () => Workbook | null
  readonly onJumpTo: (sheetId: string, bounds: RangeBounds) => void
  /** Optional callback for Ctrl+A inside Find All results to select multiple ranges simultaneously. */
  readonly onSelectAllMatches?: (sheetId: string, ranges: readonly RangeBounds[]) => void
  /** Optional callback to apply a Replace-with-Format style patch onto target cells. */
  readonly onApplyFormatReplace?: (
    targets: readonly { sheetId: string; bounds: RangeBounds }[],
    format: CellFormatFilter,
  ) => void
  readonly onClose: () => void
  /**
   * Registers the panel root with Univer's layout service so focusing its
   * inputs does not count as leaving the workbook — otherwise the find
   * controller closes the session on the first keystroke.
   */
  readonly registerContainer: (element: HTMLElement) => () => void
}): React.JSX.Element | null {
  const { t } = useI18n()
  const state = useFindReplaceState(service)
  const currentMatch = useObservableValue(service.currentMatch$, null)
  const replaceables = useObservableValue(service.replaceables$, [])

  const [showResults, setShowResults] = useState(false)
  const [allRowsSelected, setAllRowsSelected] = useState(false)
  const [replaceReport, setReplaceReport] = useState<IReplaceAllResult | null>(null)
  const [findHistory, setFindHistory] = useState<string[]>(() =>
    loadHistory(globalThis.localStorage, FIND_HISTORY_KEY),
  )
  const [replaceHistory, setReplaceHistory] = useState<string[]>(() =>
    loadHistory(globalThis.localStorage, REPLACE_HISTORY_KEY),
  )
  const [position, setPosition] = useState<{ x: number; y: number } | null>(null)
  // Univer's state$ snapshots omit replaceString, so a controlled input bound
  // to it resets on every keystroke; the panel owns the text and mirrors it
  // into the service.
  const [replaceString, setReplaceString] = useState('')
  const replaceStringRef = useRef('')

  const [findFormat, setFindFormat] = useState<CellFormatFilter>(EMPTY_FORMAT_FILTER)
  const [replaceFormat, setReplaceFormat] = useState<CellFormatFilter>(EMPTY_FORMAT_FILTER)
  const [showFindFormatEditor, setShowFindFormatEditor] = useState(false)
  const [showReplaceFormatEditor, setShowReplaceFormatEditor] = useState(false)
  const [formatMatches, setFormatMatches] = useState<{ rows: FindAllRow[]; total: number } | null>(
    null,
  )
  const [formatCursor, setFormatCursor] = useState<number>(-1)

  const findInputRef = useRef<HTMLInputElement>(null)
  const panelRef = useRef<HTMLDivElement>(null)
  const composingRef = useRef(false)
  const liveSearchTimer = useRef<number | null>(null)

  const revealed = state.revealed
  const presence = usePresence(revealed)
  const replaceTab = state.replaceRevealed
  const hasFindFormat = hasFormatFilter(findFormat)
  const hasReplaceFormat = hasFormatFilter(replaceFormat)

  useEffect(() => {
    if (!revealed) return
    const element = panelRef.current
    if (!element) return
    return registerContainer(element)
  }, [revealed, registerContainer])

  // (Re)focus the query input whenever the panel opens or the tab changes.
  useEffect(() => {
    if (revealed) findInputRef.current?.focus()
  }, [revealed, replaceTab])

  // a new session starts from Univer's empty replace string; restore the panel's
  useEffect(() => {
    if (revealed) service.changeReplaceString(replaceStringRef.current)
  }, [revealed, service])

  const cancelLiveSearch = (): void => {
    if (liveSearchTimer.current === null) return
    window.clearTimeout(liveSearchTimer.current)
    liveSearchTimer.current = null
  }

  // A new panel session starts clean; a pending Find-tab search must not
  // fire into a closed session.
  useEffect(() => {
    if (!revealed) {
      if (liveSearchTimer.current !== null) window.clearTimeout(liveSearchTimer.current)
      liveSearchTimer.current = null
      setShowResults(false)
      setAllRowsSelected(false)
      setReplaceReport(null)
      setPosition(null)
      setFormatMatches(null)
      setFormatCursor(-1)
    }
  }, [revealed])

  useEffect(
    () => () => {
      if (liveSearchTimer.current !== null) window.clearTimeout(liveSearchTimer.current)
    },
    [],
  )

  const onQueryChange = (value: string): void => {
    setReplaceReport(null)
    setFormatMatches(null)
    setFormatCursor(-1)
    service.changeInputtingFindString(value)
    cancelLiveSearch()
    if (replaceTab || hasFindFormat) return
    liveSearchTimer.current = window.setTimeout(() => {
      liveSearchTimer.current = null
      if (!composingRef.current) service.changeFindString(value)
    }, 400)
  }

  const showFindTab = (): void => {
    cancelLiveSearch()
    hideReplace(service)
  }

  const showReplaceTab = (): void => {
    cancelLiveSearch()
    const typed = state.inputtingFindString
    service.revealReplace()
    if (typed !== service.getFindString()) service.changeInputtingFindString(typed)
  }

  const rememberQueries = (): void => {
    if (state.inputtingFindString.trim() !== '') {
      setFindHistory(
        pushHistory(globalThis.localStorage, FIND_HISTORY_KEY, state.inputtingFindString),
      )
    }
    if (replaceTab && replaceString !== '') {
      setReplaceHistory(pushHistory(globalThis.localStorage, REPLACE_HISTORY_KEY, replaceString))
    }
  }

  const runFormatSearch = (): { rows: FindAllRow[]; total: number } => {
    const workbook = getWorkbook()
    if (!workbook) return { rows: [], total: 0 }
    const found = findCellsMatchingFormat(workbook, {
      query: state.inputtingFindString,
      format: findFormat,
      scope: state.findScope,
      direction: state.findDirection,
      findBy: state.findBy,
      caseSensitive: state.caseSensitive,
      matchesTheWholeCell: state.matchesTheWholeCell,
      limit: RESULTS_DISPLAY_LIMIT,
    })
    setFormatMatches(found)
    return found
  }

  const applyFormatToTargets = (
    targets: readonly { sheetId: string; bounds: RangeBounds }[],
  ): void => {
    if (!hasReplaceFormat || targets.length === 0) return
    if (onApplyFormatReplace) {
      onApplyFormatReplace(targets, replaceFormat)
      return
    }
    // Direct workbook style fallback when caller does not supply a custom handler.
    const workbook = getWorkbook()
    if (!workbook) return
    const patch = buildFormatReplacePatch(replaceFormat)
    for (const target of targets) {
      const sheet = workbook.getSheetBySheetId(target.sheetId)
      const cell = sheet?.getCellRaw(target.bounds.startRow, target.bounds.startColumn)
      if (!cell) continue
      const existing =
        typeof cell.s === 'string' ? (workbook.getStyles?.()?.get(cell.s) ?? {}) : (cell.s ?? {})
      cell.s = { ...existing, ...patch }
    }
  }

  const findStep = (direction: 'next' | 'previous'): void => {
    if (state.inputtingFindString.trim() === '' && !hasFindFormat) return
    rememberQueries()
    setAllRowsSelected(false)

    if (hasFindFormat) {
      const found = formatMatches ?? runFormatSearch()
      if (found.rows.length === 0) {
        setFormatCursor(-1)
        return
      }
      const delta = direction === 'next' ? 1 : -1
      const nextIndex =
        formatCursor < 0
          ? direction === 'next'
            ? 0
            : found.rows.length - 1
          : (formatCursor + delta + found.rows.length) % found.rows.length
      setFormatCursor(nextIndex)
      const hit = found.rows[nextIndex]!
      onJumpTo(hit.sheetId, hit.bounds)
      return
    }

    if (state.findString === state.inputtingFindString) {
      if (direction === 'next') service.moveToNextMatch()
      else service.moveToPreviousMatch()
    } else {
      service.changeFindString(state.inputtingFindString)
      service.find()
    }
  }

  const onFindAll = (): void => {
    if (state.inputtingFindString.trim() === '' && !hasFindFormat) return
    rememberQueries()
    setAllRowsSelected(false)
    if (hasFindFormat) {
      const found = runFormatSearch()
      setFormatCursor(found.rows.length > 0 ? 0 : -1)
      setShowResults(true)
      return
    }
    if (state.findString !== state.inputtingFindString) {
      service.changeFindString(state.inputtingFindString)
      service.find()
    }
    setShowResults(true)
  }

  const onReplace = (): void => {
    rememberQueries()
    if (hasFindFormat) {
      const found = formatMatches ?? runFormatSearch()
      const idx = formatCursor >= 0 ? formatCursor : 0
      const target = found.rows[idx]
      if (!target) return
      if (hasReplaceFormat) {
        applyFormatToTargets([{ sheetId: target.sheetId, bounds: target.bounds }])
      }
      if (replaceString !== '' || state.inputtingFindString !== '') {
        const sheet = getWorkbook()?.getSheetBySheetId(target.sheetId)
        const cell = sheet?.getCellRaw(target.bounds.startRow, target.bounds.startColumn)
        if (cell) cell.v = replaceString
      }
      const nextIdx = (idx + 1) % found.rows.length
      setFormatCursor(nextIdx)
      onJumpTo(found.rows[nextIdx]!.sheetId, found.rows[nextIdx]!.bounds)
      return
    }
    if (hasUncommittedQuery(state)) return
    const activeRange = (
      currentMatch as unknown as {
        range?: {
          subUnitId?: string
          range?: { startRow: number; startColumn: number; endRow: number; endColumn: number }
        }
      } | null
    )?.range
    void service.replace().then(() => {
      if (hasReplaceFormat && activeRange?.subUnitId && activeRange.range) {
        applyFormatToTargets([
          {
            sheetId: activeRange.subUnitId,
            bounds: activeRange.range,
          },
        ])
      }
    })
  }

  const onReplaceAll = (): void => {
    rememberQueries()
    if (hasFindFormat) {
      const found = runFormatSearch()
      if (hasReplaceFormat) {
        applyFormatToTargets(found.rows.map((r) => ({ sheetId: r.sheetId, bounds: r.bounds })))
      }
      if (replaceString !== '' || state.inputtingFindString !== '') {
        const workbook = getWorkbook()
        for (const row of found.rows) {
          const cell = workbook
            ?.getSheetBySheetId(row.sheetId)
            ?.getCellRaw(row.bounds.startRow, row.bounds.startColumn)
          if (cell) cell.v = replaceString
        }
      }
      setReplaceReport({ success: found.rows.length, failure: 0 })
      return
    }
    if (hasUncommittedQuery(state)) return
    const workbook = getWorkbook()
    const preRows =
      hasReplaceFormat && workbook
        ? buildFindAllRows(getSessionMatches(service), workbook, 10_000).rows
        : []
    void service.replaceAll().then((report) => {
      if (hasReplaceFormat && preRows.length > 0) {
        applyFormatToTargets(preRows.map((r) => ({ sheetId: r.sheetId, bounds: r.bounds })))
      }
      setReplaceReport(report)
    })
  }

  const onHeaderPointerDown = (event: React.PointerEvent<HTMLElement>): void => {
    if (event.button !== 0 || (event.target as HTMLElement).closest('button')) return
    const panel = (event.currentTarget as HTMLElement).parentElement
    if (!panel) return
    const rect = panel.getBoundingClientRect()
    const offsetX = event.clientX - rect.left
    const offsetY = event.clientY - rect.top
    const onMove = (move: PointerEvent): void => {
      setPosition({
        x: Math.min(Math.max(move.clientX - offsetX, 8), window.innerWidth - 120),
        y: Math.min(Math.max(move.clientY - offsetY, 8), window.innerHeight - 60),
      })
    }
    const onUp = (): void => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
    }
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
  }

  const results = useMemo(() => {
    if (!showResults || !revealed) return null
    if (hasFindFormat) return formatMatches
    const workbook = getWorkbook()
    if (!workbook) return null
    return buildFindAllRows(getSessionMatches(service), workbook, RESULTS_DISPLAY_LIMIT)
    // replaceables/matchesCount change whenever the session's matches do,
    // so they stand in for the (non-observable) match list itself.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    showResults,
    revealed,
    hasFindFormat,
    formatMatches,
    getWorkbook,
    service,
    state.matchesCount,
    state.findCompleted,
    replaceables,
  ])

  const handleResultsKeyDown = (event: React.KeyboardEvent<HTMLDivElement>): void => {
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a' && results) {
      event.preventDefault()
      event.stopPropagation()
      setAllRowsSelected(true)
      const grouped = groupFindRowsBySheet(results.rows)
      const activeSheetId =
        getWorkbook()?.getActiveSheet?.()?.getSheetId() ?? results.rows[0]?.sheetId
      if (!activeSheetId) return
      const ranges = grouped.get(activeSheetId) ?? results.rows.map((row) => row.bounds)
      if (ranges.length === 0) return
      if (onSelectAllMatches) {
        onSelectAllMatches(activeSheetId, ranges)
      } else if (ranges[0]) {
        onJumpTo(activeSheetId, ranges[0])
      }
    }
  }

  if (!presence.present) return null

  const findDisabled = state.inputtingFindString.trim() === '' && !hasFindFormat
  const queryPending = !hasFindFormat && hasUncommittedQuery(state)
  const replaceDisabled = hasFindFormat
    ? (formatMatches?.rows.length ?? 0) === 0
    : queryPending || state.matchesCount === 0 || currentMatch?.replaceable !== true
  const replaceAllDisabled = hasFindFormat
    ? !hasReplaceFormat && replaceString === '' && state.inputtingFindString === ''
    : queryPending || replaceables.length === 0

  const matchesLabel = hasFindFormat
    ? formatMatches
      ? formatMatches.total > 0
        ? t('dlgFrMatches', {
            position: formatCursor >= 0 ? String(formatCursor + 1) : '–',
            count: String(formatMatches.total),
          })
        : t('dlgFrNoMatch')
      : ''
    : state.matchesCount > 0
      ? t('dlgFrMatches', {
          position: state.matchesPosition > 0 ? String(state.matchesPosition) : '–',
          count: String(state.matchesCount),
        })
      : state.findCompleted && state.findString !== ''
        ? t('dlgFrNoMatch')
        : ''

  return (
    <div
      ref={panelRef}
      className="find-replace-panel ui-motion-modal"
      data-state={presence.dataState}
      aria-hidden={presence.closing || undefined}
      role="dialog"
      aria-label={t('dlgFrTitle')}
      style={position ? { left: position.x, top: position.y, right: 'auto' } : undefined}
      onKeyDown={(event) => {
        if (event.key === 'Escape') {
          event.stopPropagation()
          onClose()
        }
      }}
    >
      <header onPointerDown={onHeaderPointerDown}>
        {t('dlgFrTitle')}
        <button type="button" className="fr-close" aria-label={t('dlgClose')} onClick={onClose}>
          ×
        </button>
      </header>
      <SpringTabTrack
        className="dialog-tabs"
        role="tablist"
        activeKey={replaceTab ? 'replace' : 'find'}
        axis="x"
        activePreset="segmented"
        hoverPreset="tabHover"
        skipSelector=".active"
      >
        <button
          type="button"
          role="tab"
          data-spring-key="find"
          aria-selected={!replaceTab}
          className={replaceTab ? '' : 'active'}
          onClick={showFindTab}
        >
          {t('dlgFrTabFind')}
        </button>
        <button
          type="button"
          role="tab"
          data-spring-key="replace"
          aria-selected={replaceTab}
          className={replaceTab ? 'active' : ''}
          onClick={showReplaceTab}
        >
          {t('dlgFrTabReplace')}
        </button>
      </SpringTabTrack>
      <div className="fr-grid">
        <label>
          {t('dlgFrFindWhat')}
          <input
            ref={findInputRef}
            list="fr-find-history"
            value={state.inputtingFindString}
            onChange={(event) => onQueryChange(event.target.value)}
            onCompositionStart={() => {
              composingRef.current = true
            }}
            onCompositionEnd={(event) => {
              composingRef.current = false
              onQueryChange((event.target as HTMLInputElement).value)
            }}
            onKeyDown={(event) => {
              if (event.key === 'Enter') findStep(event.shiftKey ? 'previous' : 'next')
            }}
          />
        </label>
        <datalist id="fr-find-history">
          {findHistory.map((entry) => (
            <option key={entry} value={entry} />
          ))}
        </datalist>

        <div className="fr-format-row">
          <span className={`fr-format-summary ${hasFindFormat ? 'active' : ''}`}>
            Find Format: {describeFormatFilter(findFormat)}
          </span>
          <button
            type="button"
            className="fr-format-btn"
            aria-expanded={showFindFormatEditor}
            onClick={() => setShowFindFormatEditor((prev) => !prev)}
          >
            <SheetsChevron open={showFindFormatEditor} />
            Format…
          </button>
          {hasFindFormat && (
            <button
              type="button"
              className="fr-format-btn"
              onClick={() => {
                setFindFormat(EMPTY_FORMAT_FILTER)
                setFormatMatches(null)
                setFormatCursor(-1)
              }}
            >
              Clear
            </button>
          )}
        </div>
        <SheetsCollapse open={showFindFormatEditor}>
          <FormatFilterEditor
            title="Find Format"
            value={findFormat}
            onChange={(next) => {
              setFindFormat(next)
              setFormatMatches(null)
              setFormatCursor(-1)
            }}
          />
        </SheetsCollapse>

        {replaceTab && (
          <>
            <label>
              {t('dlgFrReplaceWith')}
              <input
                list="fr-replace-history"
                value={replaceString}
                onChange={(event) => {
                  setReplaceReport(null)
                  replaceStringRef.current = event.target.value
                  setReplaceString(event.target.value)
                  service.changeReplaceString(event.target.value)
                }}
                onKeyDown={(event) => {
                  if (event.key === 'Enter') findStep(event.shiftKey ? 'previous' : 'next')
                }}
              />
            </label>
            <datalist id="fr-replace-history">
              {replaceHistory.map((entry) => (
                <option key={entry} value={entry} />
              ))}
            </datalist>

            <div className="fr-format-row">
              <span className={`fr-format-summary ${hasReplaceFormat ? 'active' : ''}`}>
                Replace Format: {describeFormatFilter(replaceFormat)}
              </span>
              <button
                type="button"
                className="fr-format-btn"
                aria-expanded={showReplaceFormatEditor}
                onClick={() => setShowReplaceFormatEditor((prev) => !prev)}
              >
                <SheetsChevron open={showReplaceFormatEditor} />
                Format…
              </button>
              {hasReplaceFormat && (
                <button
                  type="button"
                  className="fr-format-btn"
                  onClick={() => setReplaceFormat(EMPTY_FORMAT_FILTER)}
                >
                  Clear
                </button>
              )}
            </div>
            <SheetsCollapse open={showReplaceFormatEditor}>
              <FormatFilterEditor
                title="Replace Format"
                value={replaceFormat}
                onChange={setReplaceFormat}
              />
            </SheetsCollapse>
          </>
        )}

        <div className="fr-options">
          <label>
            {t('dlgFrScope')}
            <select
              value={state.findScope}
              onChange={(event) => {
                setFormatMatches(null)
                service.changeFindScope(event.target.value as FindScope)
              }}
            >
              <option value={FindScope.SUBUNIT}>{t('dlgFrScopeSheet')}</option>
              <option value={FindScope.UNIT}>{t('dlgFrScopeWorkbook')}</option>
            </select>
          </label>
          <label>
            {t('dlgFrOrder')}
            <select
              value={state.findDirection}
              onChange={(event) => {
                setFormatMatches(null)
                service.changeFindDirection(event.target.value as FindDirection)
              }}
            >
              <option value={FindDirection.ROW}>{t('dlgFrOrderRow')}</option>
              <option value={FindDirection.COLUMN}>{t('dlgFrOrderColumn')}</option>
            </select>
          </label>
          <label>
            {t('dlgFrLookIn')}
            <select
              value={state.findBy}
              onChange={(event) => {
                setFormatMatches(null)
                service.changeFindBy(event.target.value as FindBy)
              }}
            >
              <option value={FindBy.VALUE}>{t('dlgFrLookInValue')}</option>
              <option value={FindBy.FORMULA}>{t('dlgFrLookInFormula')}</option>
            </select>
          </label>
        </div>
        <div className="fr-checks">
          <label className="dialog-check">
            <input
              type="checkbox"
              checked={state.caseSensitive}
              onChange={(event) => {
                setFormatMatches(null)
                service.changeCaseSensitive(event.target.checked)
              }}
            />
            {t('dlgFrMatchCase')}
          </label>
          <label className="dialog-check">
            <input
              type="checkbox"
              checked={state.matchesTheWholeCell}
              onChange={(event) => {
                setFormatMatches(null)
                service.changeMatchesTheWholeCell(event.target.checked)
              }}
            />
            {t('dlgFrMatchCell')}
          </label>
        </div>
      </div>
      <div className="fr-status" role="status">
        {replaceReport
          ? t('dlgFrReplacedAll', {
              count: String(replaceReport.success),
            }) +
            (replaceReport.failure > 0
              ? ` (${t('dlgFrReplaceFailed', { count: String(replaceReport.failure) })})`
              : '')
          : matchesLabel}
      </div>
      <div className="dialog-actions fr-actions">
        <button type="button" disabled={findDisabled} onClick={onFindAll}>
          {t('dlgFrFindAll')}
        </button>
        <button type="button" disabled={findDisabled} onClick={() => findStep('previous')}>
          {t('dlgFrFindPrev')}
        </button>
        <button type="button" disabled={findDisabled} onClick={() => findStep('next')}>
          {t('dlgFrFindNext')}
        </button>
        {replaceTab && (
          <>
            <button type="button" disabled={replaceDisabled} onClick={onReplace}>
              {t('dlgFrReplace')}
            </button>
            <button type="button" disabled={replaceAllDisabled} onClick={onReplaceAll}>
              {t('dlgFrReplaceAll')}
            </button>
          </>
        )}
        <button type="button" onClick={onClose}>
          {t('dlgClose')}
        </button>
      </div>
      <SheetsCollapse open={Boolean(showResults && results)}>
        {results && (
          <div
            className="fr-results"
            tabIndex={0}
            aria-label="Find All results (press Ctrl+A to select all matching cells)"
            onKeyDown={handleResultsKeyDown}
          >
            <table>
              <thead>
                <tr>
                  <th>{t('dlgFrResultSheet')}</th>
                  <th>{t('dlgFrResultCell')}</th>
                  <th>{t('dlgFrResultValue')}</th>
                </tr>
              </thead>
              <tbody>
                {results.rows.map((row) => (
                  <tr
                    key={`${row.sheetId}:${row.address}`}
                    className={allRowsSelected ? 'selected' : ''}
                    onClick={() => {
                      setAllRowsSelected(false)
                      onJumpTo(row.sheetId, row.bounds)
                    }}
                  >
                    <td>{row.sheetName}</td>
                    <td>{row.address}</td>
                    <td>{row.content}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <div className="fr-results-count">
              {results.total > results.rows.length
                ? t('dlgFrResultsTruncated', {
                    shown: String(results.rows.length),
                    count: String(results.total),
                  })
                : t('dlgFrResultsCount', { count: String(results.total) })}
            </div>
          </div>
        )}
      </SheetsCollapse>
    </div>
  )
}
