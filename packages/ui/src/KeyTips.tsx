/**
 * Windows Office Alt KeyTips navigation hook and badge component.
 *
 * Pressing and releasing standalone Alt (without combining it with another key
 * such as Alt+Tab, Alt+F4, or Alt+Q) enters level 0 (QAT + Ribbon tabs).
 * Typing a matching badge sequence either opens that tab's level-1 controls
 * (`targetScope`) or invokes the command immediately and dismisses.
 * Escape steps back one level (1 -> 0 -> dismissed); clicking anywhere dismisses.
 */
import React, { useCallback, useEffect, useRef, useState } from 'react'
import { IS_MAC_PLATFORM } from './command-key'
import { usePresence } from './use-presence'
import './key-tips.css'

export type KeyTipLevel = null | number

export interface KeyTipItem {
  /** Stable identifier for the tab or command. */
  readonly id: string
  /** 1-2 character alphanumeric KeyTip code (case-insensitive, e.g. 'H', 'N', '1', 'FS'). */
  readonly tip: string
  /** Scope where this item lives: 'root' for level 0, tab scope for level 1, submenu scope for level 2+. */
  readonly scope: string
  /** When set, selecting this item navigates deeper into that scope instead of dismissing. */
  readonly targetScope?: string
  /** Optional callback invoked when this item is selected. */
  readonly onSelect?: () => void
  /** Disabled items cannot be selected via KeyTips. */
  readonly disabled?: boolean
}

export interface UseKeyTipsOptions {
  /** Enable Alt / F10 KeyTips. Defaults to true on Windows/Linux and false on macOS. */
  readonly enabled?: boolean
  /** Registered KeyTip items across 'root' (level 0), tab scopes (level 1), and submenu scopes (level 2+). */
  readonly items: readonly KeyTipItem[]
  /** Fallback level-1 scope when entering level 1 without an explicit targetScope. */
  readonly activeScope?: string
  /** Called whenever a KeyTip item is activated (tab switch, submenu open, or command invocation). */
  readonly onSelect?: (item: KeyTipItem) => void
  /** Called when Escape steps back from a scope (e.g. to close an open dropdown menu). */
  readonly onStepBack?: (exitedScope: string) => void
}

export interface UseKeyTipsResult {
  /** True while KeyTips navigation is active (level 0, 1, 2, ...). */
  readonly active: boolean
  /** Current KeyTip level: null (off), 0 (QAT + ribbon tabs), 1 (tab controls), 2+ (submenus). */
  readonly level: KeyTipLevel
  /** Active scope ('root' at level 0, or the current tab/submenu scope). */
  readonly scope: string
  /** Multi-character prefix typed so far in the current scope. */
  readonly prefix: string
  /** Returns true when a badge belonging to `scope` (and optional `tip`) should be displayed. */
  readonly isTipVisible: (scope: string, tip?: string) => boolean
  /** Programmatically enter KeyTips at a given level and optional scope. */
  readonly activate: (level?: number, scope?: string) => void
  /** Dismiss KeyTips immediately. */
  readonly dismiss: () => void
}

const ROOT_SCOPE = 'root'
const ALNUM_KEY = /^[a-zA-Z0-9]$/

export function useKeyTips({
  enabled = !IS_MAC_PLATFORM,
  items,
  activeScope,
  onSelect,
  onStepBack,
}: UseKeyTipsOptions): UseKeyTipsResult {
  const [scopeStack, setScopeStack] = useState<readonly string[]>([])
  const [prefix, setPrefix] = useState('')

  const level: KeyTipLevel = scopeStack.length === 0 ? null : scopeStack.length - 1
  const scope = scopeStack.length === 0 ? ROOT_SCOPE : scopeStack[scopeStack.length - 1]!

  const stateRef = useRef({ scopeStack, level, scope, prefix })
  stateRef.current = { scopeStack, level, scope, prefix }

  const itemsRef = useRef(items)
  itemsRef.current = items

  const activeScopeRef = useRef(activeScope)
  activeScopeRef.current = activeScope

  const onSelectRef = useRef(onSelect)
  onSelectRef.current = onSelect

  const onStepBackRef = useRef(onStepBack)
  onStepBackRef.current = onStepBack

  const altArmedRef = useRef(false)
  const altComboUsedRef = useRef(false)

  const dismiss = useCallback(() => {
    setScopeStack([])
    setPrefix('')
  }, [])

  const activate = useCallback((nextLevel = 0, nextScope?: string) => {
    if (nextLevel <= 0) {
      setScopeStack([ROOT_SCOPE])
    } else {
      const target = nextScope ?? activeScopeRef.current ?? ROOT_SCOPE
      setScopeStack(target === ROOT_SCOPE ? [ROOT_SCOPE] : [ROOT_SCOPE, target])
    }
    setPrefix('')
  }, [])

  useEffect(() => {
    if (!enabled) {
      altArmedRef.current = false
      altComboUsedRef.current = false
      if (stateRef.current.level !== null) dismiss()
      return
    }

    const onKeyDown = (e: KeyboardEvent) => {
      if (e.isComposing) return

      // Standalone Alt press arms keytip activation on keyup.
      if (e.key === 'Alt') {
        if (e.repeat || e.ctrlKey || e.metaKey || e.shiftKey) {
          altComboUsedRef.current = true
          return
        }
        altArmedRef.current = true
        altComboUsedRef.current = false
        return
      }

      // Any other key pressed while Alt is held disqualifies standalone Alt (e.g. Alt+Tab, Alt+F4, Alt+Q).
      if (altArmedRef.current || e.altKey) {
        altComboUsedRef.current = true
        return
      }

      // Standalone F10 toggles level 0 KeyTips on Windows/Linux (same as Office).
      if (e.key === 'F10' && !e.ctrlKey && !e.metaKey && !e.shiftKey && !e.altKey) {
        e.preventDefault()
        e.stopImmediatePropagation()
        if (stateRef.current.level === null) {
          setScopeStack([ROOT_SCOPE])
          setPrefix('')
        } else {
          dismiss()
        }
        return
      }

      const current = stateRef.current
      if (current.level === null) return

      if (e.key === 'Escape') {
        e.preventDefault()
        e.stopImmediatePropagation()
        if (current.scopeStack.length > 1) {
          const exited = current.scopeStack[current.scopeStack.length - 1]!
          setScopeStack((prev) => prev.slice(0, -1))
          setPrefix('')
          onStepBackRef.current?.(exited)
        } else {
          dismiss()
        }
        return
      }

      if (e.key === 'Backspace' && current.prefix.length > 0) {
        e.preventDefault()
        e.stopImmediatePropagation()
        setPrefix((prev) => prev.slice(0, -1))
        return
      }

      if (e.ctrlKey || e.metaKey) return
      if (!ALNUM_KEY.test(e.key)) return

      const candidate = `${current.prefix}${e.key.toUpperCase()}`
      const effectiveScope =
        current.level === 0 ? ROOT_SCOPE : current.scope || activeScopeRef.current || ROOT_SCOPE
      const scopedItems = itemsRef.current.filter(
        (item) => !item.disabled && item.scope === effectiveScope,
      )

      const exact = scopedItems.find((item) => item.tip.toUpperCase() === candidate)
      const longerMatches = scopedItems.filter((item) => {
        const upper = item.tip.toUpperCase()
        return upper.length > candidate.length && upper.startsWith(candidate)
      })

      e.preventDefault()
      e.stopImmediatePropagation()

      if (exact && longerMatches.length === 0) {
        if (exact.targetScope) {
          setScopeStack((prev) => [...prev, exact.targetScope!])
          setPrefix('')
        } else {
          dismiss()
        }
        exact.onSelect?.()
        onSelectRef.current?.(exact)
        return
      }

      if (longerMatches.length > 0) {
        setPrefix(candidate)
      }
    }

    const onKeyUp = (e: KeyboardEvent) => {
      if (e.key !== 'Alt') return
      const wasStandalone = altArmedRef.current && !altComboUsedRef.current
      altArmedRef.current = false
      altComboUsedRef.current = false
      if (!wasStandalone) return

      e.preventDefault()
      if (stateRef.current.level === null) {
        setScopeStack([ROOT_SCOPE])
        setPrefix('')
      } else {
        dismiss()
      }
    }

    const onPointerDown = () => {
      if (altArmedRef.current) altComboUsedRef.current = true
      if (stateRef.current.level !== null) dismiss()
    }

    const onBlur = () => {
      altArmedRef.current = false
      altComboUsedRef.current = false
      if (stateRef.current.level !== null) dismiss()
    }

    window.addEventListener('keydown', onKeyDown, true)
    window.addEventListener('keyup', onKeyUp, true)
    window.addEventListener('pointerdown', onPointerDown, true)
    window.addEventListener('mousedown', onPointerDown, true)
    window.addEventListener('blur', onBlur)
    return () => {
      window.removeEventListener('keydown', onKeyDown, true)
      window.removeEventListener('keyup', onKeyUp, true)
      window.removeEventListener('pointerdown', onPointerDown, true)
      window.removeEventListener('mousedown', onPointerDown, true)
      window.removeEventListener('blur', onBlur)
    }
  }, [enabled, dismiss])

  const isTipVisible = useCallback(
    (itemScope: string, tip?: string): boolean => {
      if (level === null) return false
      const effectiveScope = level === 0 ? ROOT_SCOPE : scope || activeScope || ROOT_SCOPE
      if (itemScope !== effectiveScope) return false
      if (!tip || !prefix) return true
      return tip.toUpperCase().startsWith(prefix.toUpperCase())
    },
    [level, scope, activeScope, prefix],
  )

  return {
    active: level !== null,
    level,
    scope: level === 0 ? ROOT_SCOPE : scope,
    prefix,
    isTipVisible,
    activate,
    dismiss,
  }
}

export interface KeyTipBadgeProps {
  /** Key sequence displayed inside the badge (e.g. 'H', 'N', 'FS'). */
  readonly tip: string
  /** Whether the badge is currently shown. */
  readonly visible: boolean
  /** Optional typed prefix to highlight matched characters or dim non-matching tips. */
  readonly prefix?: string
  /** Anchor position relative to the host button/tab (which should have position: relative). */
  readonly position?: 'bottom' | 'bottom-right' | 'top-right' | 'inline'
  readonly className?: string
}

export function KeyTipBadge({
  tip,
  visible,
  prefix = '',
  position = 'bottom',
  className,
}: KeyTipBadgeProps): React.JSX.Element | null {
  const presence = usePresence(visible, 110)
  if (!presence.present) return null

  const normalizedTip = tip.toUpperCase()
  const normalizedPrefix = prefix.toUpperCase()
  const hasPrefix = normalizedPrefix.length > 0
  const matchesPrefix = !hasPrefix || normalizedTip.startsWith(normalizedPrefix)

  return (
    <span
      aria-hidden="true"
      data-keytip={normalizedTip}
      data-state={presence.dataState}
      className={`gs-keytip-badge gs-keytip-badge--${position}${!matchesPrefix ? ' gs-keytip-badge--dimmed' : ''}${className ? ` ${className}` : ''}`}
    >
      {hasPrefix && matchesPrefix ? (
        <>
          <span className="gs-keytip-matched">
            {normalizedTip.slice(0, normalizedPrefix.length)}
          </span>
          <span>{normalizedTip.slice(normalizedPrefix.length)}</span>
        </>
      ) : (
        normalizedTip
      )}
    </span>
  )
}
