/**
 * Office-style Quick Access Toolbar (QAT) with:
 * - Undo and Redo split buttons featuring a 20-step history dropdown and
 *   cumulative hover highlight ("Undo N actions" / "Redo N actions"),
 * - customizable pinned commands persisted per app in localStorage via `useQatPrefs`.
 */
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { KeyTipBadge } from './KeyTips'
import { useAbsolutePopoverClampX } from './popover-clamp'
import { useDismissablePopover, useEscapeLayer } from './popover-dismiss'
import { usePresence } from './use-presence'
import './qat-bar.css'

export const QAT_HISTORY_MAX_ITEMS = 20

export interface QatCommand {
  readonly id: string
  readonly label: string
  readonly icon: React.ReactNode
  readonly shortcut?: string
  readonly disabled?: boolean
  readonly active?: boolean
  /** Optional KeyTip character shown when KeyTips level 0 is active. */
  readonly keyTip?: string
  readonly onClick: () => void
}

export interface QatBarLabels {
  readonly undo?: string
  readonly redo?: string
  readonly undoHistory?: string
  readonly redoHistory?: string
  readonly undoActions?: (count: number) => string
  readonly redoActions?: (count: number) => string
  readonly customize?: string
  readonly customizeHeader?: string
  readonly resetDefault?: string
  readonly toolbarAriaLabel?: string
}

export interface QatPrefs {
  readonly pinnedIds: readonly string[]
  readonly isPinned: (id: string) => boolean
  readonly togglePinned: (id: string) => void
  readonly setPinnedIds: (ids: readonly string[]) => void
  readonly reset: () => void
}

export interface QatBarProps {
  /** All customizable commands available in this app's QAT. */
  readonly commands: readonly QatCommand[]
  /** Currently pinned command IDs (typically from `useQatPrefs`). */
  readonly pinnedIds: readonly string[]
  /** Called when the user checks or unchecks a command in the Customize menu. */
  readonly onTogglePin?: (id: string) => void
  /** Optional reset callback rendered at the bottom of the Customize menu. */
  readonly onResetPins?: () => void
  /** Most recent undoable action labels (index 0 is the most recent action). */
  readonly undoStack?: readonly string[]
  /** Most recent redoable action labels (index 0 is the most recent redoable action). */
  readonly redoStack?: readonly string[]
  /** Explicit undo availability override (defaults to `undoStack.length > 0`). */
  readonly canUndo?: boolean
  /** Explicit redo availability override (defaults to `redoStack.length > 0`). */
  readonly canRedo?: boolean
  /** Invoked with the number of undo steps to perform (1 for main button, 1..20 from dropdown). */
  readonly onUndo?: (steps: number) => void
  /** Invoked with the number of redo steps to perform (1 for main button, 1..20 from dropdown). */
  readonly onRedo?: (steps: number) => void
  /** Optional KeyTip badge for Undo button (e.g. '2'). */
  readonly undoKeyTip?: string
  /** Optional KeyTip badge for Redo button (e.g. '3'). */
  readonly redoKeyTip?: string
  /** Display KeyTip badges on QAT buttons (e.g. when Alt KeyTips level 0 is active). */
  readonly showKeyTips?: boolean
  /** Active KeyTip prefix for badge highlight/dimming. */
  readonly keyTipPrefix?: string
  /** Optional custom content before pinned commands (e.g. AutoSave toggle). */
  readonly leading?: React.ReactNode
  /** Optional custom content after the customize button. */
  readonly trailing?: React.ReactNode
  readonly labels?: QatBarLabels
  readonly className?: string
}

export function readQatPinnedIds(storageKey: string, defaultIds: readonly string[]): string[] {
  try {
    const raw = localStorage.getItem(storageKey)
    if (!raw) return [...defaultIds]
    const parsed: unknown = JSON.parse(raw)
    if (!Array.isArray(parsed)) return [...defaultIds]
    return parsed.filter((item): item is string => typeof item === 'string')
  } catch {
    return [...defaultIds]
  }
}

export function writeQatPinnedIds(storageKey: string, ids: readonly string[]): void {
  try {
    localStorage.setItem(storageKey, JSON.stringify([...ids]))
  } catch {
    /* private mode or quota exceeded: keep working in memory */
  }
}

/**
 * Persists customizable Quick Access Toolbar pinned command IDs in localStorage.
 */
export function useQatPrefs(storageKey: string, defaultIds: readonly string[]): QatPrefs {
  const defaultIdsRef = useRef(defaultIds)
  defaultIdsRef.current = defaultIds

  const [pinnedIds, setPinnedState] = useState<string[]>(() =>
    readQatPinnedIds(storageKey, defaultIds),
  )

  const setPinnedIds = useCallback(
    (next: readonly string[]) => {
      const unique = Array.from(new Set(next))
      setPinnedState(unique)
      writeQatPinnedIds(storageKey, unique)
    },
    [storageKey],
  )

  const togglePinned = useCallback(
    (id: string) => {
      setPinnedState((prev) => {
        const next = prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
        writeQatPinnedIds(storageKey, next)
        return next
      })
    },
    [storageKey],
  )

  const reset = useCallback(() => {
    const next = [...defaultIdsRef.current]
    setPinnedState(next)
    writeQatPinnedIds(storageKey, next)
  }, [storageKey])

  // Office applies a QAT change to every open window. Following another tab's
  // write also keeps togglePinned from saving this tab's stale list over it.
  useEffect(() => {
    const onStorage = (e: StorageEvent) => {
      if (e.key === storageKey || e.key === null)
        setPinnedState(readQatPinnedIds(storageKey, defaultIdsRef.current))
    }
    window.addEventListener('storage', onStorage)
    return () => window.removeEventListener('storage', onStorage)
  }, [storageKey])

  const isPinned = useCallback((id: string) => pinnedIds.includes(id), [pinnedIds])

  return { pinnedIds, isPinned, togglePinned, setPinnedIds, reset }
}

function UndoIcon() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M5.5 4.5 2.5 7.5l3 3"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M3 7.5h6.25a3.75 3.75 0 1 1 0 7.5H7.5"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
      />
    </svg>
  )
}

function RedoIcon() {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path
        d="M10.5 4.5 13.5 7.5l-3 3"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M13 7.5H6.75a3.75 3.75 0 1 0 0 7.5H8.5"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
      />
    </svg>
  )
}

function CaretDownIcon() {
  return (
    <svg width="9" height="9" viewBox="0 0 12 12" fill="none" aria-hidden="true">
      <path
        d="M3 4.5 6 7.5l3-3"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function CustomizeCaretIcon() {
  return (
    <svg width="10" height="10" viewBox="0 0 12 12" fill="none" aria-hidden="true">
      <path d="M2.5 2.5h7" stroke="currentColor" strokeWidth="1.3" strokeLinecap="round" />
      <path
        className="gs-qat-customize-arrow"
        d="M3 5.5 6 8.5l3-3"
        stroke="currentColor"
        strokeWidth="1.4"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function CheckIcon() {
  return (
    <svg width="12" height="12" viewBox="0 0 12 12" fill="none" aria-hidden="true">
      <path
        d="M2.5 6.2 4.8 8.5 9.5 3.5"
        stroke="currentColor"
        strokeWidth="1.6"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

interface HistorySplitButtonProps {
  readonly kind: 'undo' | 'redo'
  readonly label: string
  readonly historyAriaLabel: string
  readonly formatCount: (count: number) => string
  readonly stack: readonly string[]
  readonly enabled: boolean
  readonly onInvoke: (steps: number) => void
  readonly keyTip?: string | undefined
  readonly showKeyTips?: boolean | undefined
  readonly keyTipPrefix?: string | undefined
}

function HistorySplitButton({
  kind,
  label,
  historyAriaLabel,
  formatCount,
  stack,
  enabled,
  onInvoke,
  keyTip,
  showKeyTips,
  keyTipPrefix = '',
}: HistorySplitButtonProps) {
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const [hoverIndex, setHoverIndex] = useState(0)
  const wrapRef = useRef<HTMLDivElement>(null)
  const popRef = useRef<HTMLDivElement>(null)
  const visibleItems = useMemo(() => stack.slice(0, QAT_HISTORY_MAX_ITEMS), [stack])
  const hasHistory = enabled && visibleItems.length > 0

  useAbsolutePopoverClampX(popRef, open)

  const close = useCallback(() => setOpen(false), [])
  useDismissablePopover(open, close, { inside: () => [wrapRef.current] })
  useEscapeLayer(open, close)

  useEffect(() => {
    if (!hasHistory && open) setOpen(false)
  }, [hasHistory, open])

  const openMenu = () => {
    if (!hasHistory) return
    setHoverIndex(0)
    setOpen((prev) => !prev)
  }

  const commit = (count: number) => {
    setOpen(false)
    onInvoke(count)
  }

  const onCaretKeyDown = (e: React.KeyboardEvent) => {
    if (!open) {
      if (e.key === 'ArrowDown' && hasHistory) {
        e.preventDefault()
        setHoverIndex(0)
        setOpen(true)
      }
      return
    }
    if (e.key === 'ArrowDown') {
      e.preventDefault()
      setHoverIndex((idx) => Math.min(visibleItems.length - 1, idx + 1))
    } else if (e.key === 'ArrowUp') {
      e.preventDefault()
      setHoverIndex((idx) => Math.max(0, idx - 1))
    } else if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault()
      commit(hoverIndex + 1)
    } else if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      close()
    }
  }

  const selectedCount = Math.min(visibleItems.length, hoverIndex + 1)
  const lastHistoryRef = useRef<{ items: readonly string[]; count: number; hoverIndex: number }>({
    items: visibleItems,
    count: selectedCount,
    hoverIndex,
  })
  if (open && visibleItems.length > 0) {
    lastHistoryRef.current = { items: visibleItems, count: selectedCount, hoverIndex }
  }
  const displayItems = open ? visibleItems : lastHistoryRef.current.items
  const displayCount = open ? selectedCount : lastHistoryRef.current.count
  const displayHoverIndex = open ? hoverIndex : lastHistoryRef.current.hoverIndex
  const primaryTip = visibleItems[0] ? `${label}: ${visibleItems[0]}` : label

  return (
    <div
      ref={wrapRef}
      className={`gs-qat-split${!enabled ? ' is-disabled' : ''}`}
      data-qat-split={kind}
    >
      <button
        type="button"
        className="gs-qat-btn"
        disabled={!enabled}
        aria-label={label}
        data-tip={primaryTip}
        data-qat-action={kind}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => onInvoke(1)}
      >
        {kind === 'undo' ? <UndoIcon /> : <RedoIcon />}
        {keyTip ? (
          <KeyTipBadge tip={keyTip} visible={Boolean(showKeyTips)} prefix={keyTipPrefix} />
        ) : null}
      </button>
      <button
        type="button"
        className={`gs-qat-caret${open ? ' is-open' : ''}`}
        disabled={!hasHistory}
        aria-label={historyAriaLabel}
        aria-haspopup="listbox"
        aria-expanded={open}
        data-tip={historyAriaLabel}
        data-qat-history-trigger={kind}
        onMouseDown={(e) => e.preventDefault()}
        onClick={openMenu}
        onKeyDown={onCaretKeyDown}
      >
        <CaretDownIcon />
      </button>
      {presence.present && (
        <div
          ref={popRef}
          className="gs-qat-popover"
          role="listbox"
          aria-label={historyAriaLabel}
          data-qat-history-menu={kind}
          data-state={presence.dataState}
          aria-hidden={presence.closing || undefined}
        >
          <div className="gs-qat-history-list">
            {displayItems.map((stepLabel, idx) => (
              <button
                key={`${idx}-${stepLabel}`}
                type="button"
                role="option"
                aria-selected={idx <= displayHoverIndex}
                className={`gs-qat-history-item${idx <= displayHoverIndex ? ' is-cumulative' : ''}`}
                onMouseDown={(e) => e.preventDefault()}
                onMouseEnter={() => setHoverIndex(idx)}
                onClick={() => commit(idx + 1)}
              >
                {stepLabel}
              </button>
            ))}
          </div>
          <div className="gs-qat-history-footer" data-qat-history-count={displayCount}>
            {formatCount(displayCount)}
          </div>
        </div>
      )}
    </div>
  )
}

const EMPTY_HISTORY_STACK: readonly string[] = []
const defaultUndoActions = (n: number) => (n === 1 ? 'Undo 1 action' : `Undo ${n} actions`)
const defaultRedoActions = (n: number) => (n === 1 ? 'Redo 1 action' : `Redo ${n} actions`)

export function QatBar({
  commands,
  pinnedIds,
  onTogglePin,
  onResetPins,
  undoStack = EMPTY_HISTORY_STACK,
  redoStack = EMPTY_HISTORY_STACK,
  canUndo,
  canRedo,
  onUndo,
  onRedo,
  undoKeyTip,
  redoKeyTip,
  showKeyTips = false,
  keyTipPrefix = '',
  leading,
  trailing,
  labels,
  className,
}: QatBarProps): React.JSX.Element {
  const [customizeOpen, setCustomizeOpen] = useState(false)
  const customizePresence = usePresence(customizeOpen)
  const customizeRef = useRef<HTMLDivElement>(null)
  const customizePopRef = useRef<HTMLDivElement>(null)
  const closeCustomize = useCallback(() => setCustomizeOpen(false), [])

  useAbsolutePopoverClampX(customizePopRef, customizeOpen)

  useDismissablePopover(customizeOpen, closeCustomize, {
    inside: () => [customizeRef.current],
  })
  useEscapeLayer(customizeOpen, closeCustomize)

  const pinnedSet = useMemo(() => new Set(pinnedIds), [pinnedIds])
  const pinnedCommands = useMemo(
    () => commands.filter((cmd) => pinnedSet.has(cmd.id)),
    [commands, pinnedSet],
  )

  const undoEnabled = canUndo ?? undoStack.length > 0
  const redoEnabled = canRedo ?? redoStack.length > 0
  const showUndoRedo = Boolean(onUndo || onRedo)

  const undoLabel = labels?.undo ?? 'Undo'
  const redoLabel = labels?.redo ?? 'Redo'
  const undoHistoryLabel = labels?.undoHistory ?? 'Undo history'
  const redoHistoryLabel = labels?.redoHistory ?? 'Redo history'
  const formatUndoCount = labels?.undoActions ?? defaultUndoActions
  const formatRedoCount = labels?.redoActions ?? defaultRedoActions
  const customizeLabel = labels?.customize ?? 'Customize Quick Access Toolbar'
  const customizeHeader = labels?.customizeHeader ?? 'Customize Quick Access Toolbar'
  const resetLabel = labels?.resetDefault ?? 'Reset to default'
  const toolbarAriaLabel = labels?.toolbarAriaLabel ?? 'Quick Access Toolbar'

  return (
    <div
      role="toolbar"
      aria-label={toolbarAriaLabel}
      className={`gs-qat${className ? ` ${className}` : ''}`}
    >
      {leading}
      {pinnedCommands.map((cmd) => {
        const tip = cmd.shortcut ? `${cmd.label} (${cmd.shortcut})` : cmd.label
        return (
          <button
            key={cmd.id}
            type="button"
            className={`gs-qat-btn${cmd.active ? ' is-active' : ''}`}
            disabled={cmd.disabled}
            aria-label={cmd.label}
            aria-pressed={cmd.active !== undefined ? cmd.active : undefined}
            data-tip={tip}
            data-qat-id={cmd.id}
            onMouseDown={(e) => e.preventDefault()}
            onClick={cmd.onClick}
          >
            {cmd.icon}
            {cmd.keyTip ? (
              <KeyTipBadge tip={cmd.keyTip} visible={showKeyTips} prefix={keyTipPrefix} />
            ) : null}
          </button>
        )
      })}

      {showUndoRedo && pinnedCommands.length > 0 ? (
        <span className="gs-qat-sep" aria-hidden="true" />
      ) : null}

      {onUndo ? (
        <HistorySplitButton
          kind="undo"
          label={undoLabel}
          historyAriaLabel={undoHistoryLabel}
          formatCount={formatUndoCount}
          stack={undoStack}
          enabled={undoEnabled}
          onInvoke={onUndo}
          keyTip={undoKeyTip}
          showKeyTips={showKeyTips}
          keyTipPrefix={keyTipPrefix}
        />
      ) : null}

      {onRedo ? (
        <HistorySplitButton
          kind="redo"
          label={redoLabel}
          historyAriaLabel={redoHistoryLabel}
          formatCount={formatRedoCount}
          stack={redoStack}
          enabled={redoEnabled}
          onInvoke={onRedo}
          keyTip={redoKeyTip}
          showKeyTips={showKeyTips}
          keyTipPrefix={keyTipPrefix}
        />
      ) : null}

      {onTogglePin && commands.length > 0 ? (
        <div ref={customizeRef} className="gs-qat-group">
          <button
            type="button"
            className={`gs-qat-customize-btn${customizeOpen ? ' is-open' : ''}`}
            aria-label={customizeLabel}
            aria-haspopup="menu"
            aria-expanded={customizeOpen}
            data-tip={customizeLabel}
            data-qat-customize-trigger
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => setCustomizeOpen((prev) => !prev)}
          >
            <CustomizeCaretIcon />
          </button>
          {customizePresence.present && (
            <div
              ref={customizePopRef}
              className="gs-qat-popover"
              role="menu"
              aria-label={customizeHeader}
              data-qat-customize-menu
              data-state={customizePresence.dataState}
              aria-hidden={customizePresence.closing || undefined}
            >
              <div className="gs-qat-popover-header">{customizeHeader}</div>
              <div className="gs-qat-menu-list">
                {commands.map((cmd) => {
                  const checked = pinnedSet.has(cmd.id)
                  return (
                    <button
                      key={cmd.id}
                      type="button"
                      role="menuitemcheckbox"
                      aria-checked={checked}
                      className="gs-qat-menu-item"
                      data-qat-toggle={cmd.id}
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() => onTogglePin(cmd.id)}
                    >
                      <span className="gs-qat-check" aria-hidden="true">
                        {checked ? <CheckIcon /> : null}
                      </span>
                      <span className="gs-qat-menu-label">{cmd.label}</span>
                      {cmd.shortcut ? (
                        <span className="gs-qat-menu-shortcut">{cmd.shortcut}</span>
                      ) : null}
                    </button>
                  )
                })}
                {onResetPins ? (
                  <>
                    <div className="gs-qat-menu-sep" role="separator" />
                    <button
                      type="button"
                      role="menuitem"
                      className="gs-qat-menu-item"
                      data-qat-reset
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() => {
                        onResetPins()
                        closeCustomize()
                      }}
                    >
                      <span className="gs-qat-check" aria-hidden="true" />
                      <span className="gs-qat-menu-label">{resetLabel}</span>
                    </button>
                  </>
                ) : null}
              </div>
            </div>
          )}
        </div>
      ) : null}

      {trailing}
    </div>
  )
}
