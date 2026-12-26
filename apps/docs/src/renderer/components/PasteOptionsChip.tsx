/**
 * Post-paste floating "Paste options" chip (Word parity): after pasting rich
 * HTML (web pages, Word, mail, or same-app rich copies), a small button
 * appears at the end of the pasted content offering the three paste modes —
 * keep source formatting, merge formatting, keep text only — plus contextual
 * table paste modes when pasting a table into a table cell. Pressing
 * standalone Ctrl opens the popover, and pressing K / M / T immediately
 * switches mode and dismisses hands-free.
 *
 * Mounted at the app root with fixed positioning (coordsAtPos speaks viewport
 * coordinates, the AiAskPopover pattern); repositions while the document
 * scrolls and hides on any other document change.
 */
import React, { useCallback, useEffect, useRef, useState } from 'react'
import type { Editor } from '@tiptap/core'
import type { EditorState, Transaction } from '@tiptap/pm/state'
import { useI18n, type StringKey } from '../i18n/locale'
import {
  applyTablePasteMode,
  beginForeignPaste,
  capturePasteRestore,
  defaultPasteMode,
  forceNextPasteMode,
  isTablePasteContext,
  parseTableFromHtml,
  revertPaste,
  setDefaultPasteMode,
  takePastePayload,
  type PasteMode,
  type PastePayload,
  type PasteRestore,
  type TablePasteMode,
} from '../editor/paste-options'
import { IconPaste, IconPasteMerge, IconPasteSource, IconPasteText } from './icons'
import { MotionCaret, useDocsPresence, useLastValue } from './motion-helpers'

type ChipState = {
  payload: PastePayload
  from: number
  to: number
  mode: PasteMode
  tableMode: TablePasteMode | null
  tableContext: boolean
  restore: PasteRestore
}

type PastedRange = Pick<ChipState, 'from' | 'to' | 'restore'>

const MODE_ITEMS: Array<{
  mode: PasteMode
  key: StringKey
  shortcut: 'K' | 'M' | 'T'
}> = [
  { mode: 'source', key: 'appPasteKeepSource', shortcut: 'K' },
  { mode: 'merge', key: 'appPasteMergeFormat', shortcut: 'M' },
  { mode: 'text', key: 'appPasteTextOnly', shortcut: 'T' },
]

const TABLE_MODE_ITEMS: Array<{ mode: TablePasteMode; label: string }> = [
  { mode: 'overwrite', label: 'Overwrite Cells' },
  { mode: 'nest', label: 'Nest Table' },
  { mode: 'merge', label: 'Merge Table' },
  { mode: 'insertRows', label: 'Insert as New Rows' },
]

const SHORTCUT_TO_MODE: Record<string, PasteMode> = {
  k: 'source',
  m: 'merge',
  t: 'text',
}

function ModeIcon({ mode }: { mode: PasteMode }) {
  if (mode === 'source') return <IconPasteSource size={14} />
  if (mode === 'merge') return <IconPasteMerge size={14} />
  return <IconPasteText size={14} />
}

const GAP = 6
const EDGE = 8
const REVERT_META = 'pasteOptionsRevert'

/** The range a transaction's steps touched, in final-doc coordinates. */
function changedRangeOf(tr: Transaction): { from: number; to: number } | null {
  let from = Infinity
  let to = -Infinity
  const maps = tr.mapping.maps
  maps.forEach((stepMap, index) => {
    stepMap.forEach((_oldFrom, _oldTo, newFrom, newTo) => {
      let start = newFrom
      let end = newTo
      for (let later = index + 1; later < maps.length; later++) {
        start = maps[later]!.map(start, 1)
        end = maps[later]!.map(end, -1)
      }
      from = Math.min(from, start)
      to = Math.max(to, end)
    })
  })
  return from <= to ? { from, to } : null
}

export function PasteOptionsChip({ editor }: { editor: Editor }) {
  const { t } = useI18n()
  const [chip, setChip] = useState<ChipState | null>(null)
  const [open, setOpen] = useState(false)
  const [pos, setPos] = useState<{ left: number; top: number } | null>(null)
  const chipVisible = Boolean(chip && pos)
  const chipPresence = useDocsPresence(chipVisible)
  const menuPresence = useDocsPresence(open && chipVisible)
  const shownChip = useLastValue(chip)
  const shownPos = useLastValue(pos)
  // setDefaultPasteMode writes localStorage — bump to re-read it in render
  const [, setPrefTick] = useState(0)
  const reapplying = useRef(false)
  // the state a document-changing transaction started from (editor.state is
  // already the new one when 'transaction' fires) and the paste a re-apply
  // produced (null when it produced none), read back once pasteHTML returns
  const beforeState = useRef<EditorState | null>(null)
  const reapplied = useRef<PastedRange | null>(null)
  const rootRef = useRef<HTMLDivElement | null>(null)

  // show on a paste transaction (payload stashed by the paste entry points),
  // track re-applies, hide on any other document change
  useEffect(() => {
    const onBeforeTransaction = ({ transaction }: { transaction: Transaction }) => {
      if (transaction.docChanged) beforeState.current = editor.state
    }
    const onTransaction = ({
      transaction: tr,
      appendedTransactions,
    }: {
      transaction: Transaction
      appendedTransactions: Transaction[]
    }) => {
      if (!tr.docChanged) return
      if (tr.getMeta(REVERT_META)) {
        reapplied.current = null
        return
      }
      const payload = reapplying.current ? null : takePastePayload()
      if (!payload && !reapplying.current) {
        setChip(null)
        setOpen(false)
        return
      }
      const range = changedRangeOf(tr)
      const restore =
        range && beforeState.current
          ? capturePasteRestore(beforeState.current, [tr, ...appendedTransactions])
          : null
      const pasted = range && restore ? { from: range.from, to: range.to, restore } : null
      if (reapplying.current) {
        reapplied.current = pasted
        return
      }
      const tableContext = Boolean(
        payload && beforeState.current && isTablePasteContext(beforeState.current, payload.html),
      )
      setChip(
        payload && pasted
          ? { payload, mode: payload.mode, tableMode: null, tableContext, ...pasted }
          : null,
      )
      setOpen(false)
    }
    editor.on('beforeTransaction', onBeforeTransaction)
    editor.on('transaction', onTransaction)
    return () => {
      editor.off('beforeTransaction', onBeforeTransaction)
      editor.off('transaction', onTransaction)
    }
  }, [editor])

  // anchor at the end of the pasted content; follow scrolling
  useEffect(() => {
    if (!chip) {
      setPos(null)
      return
    }
    const place = () => {
      try {
        const max = editor.state.doc.content.size
        const coords = editor.view.coordsAtPos(Math.min(chip.to, max))
        const left = Math.min(coords.right + GAP, window.innerWidth - EDGE - 32)
        const top = Math.min(coords.bottom + GAP, window.innerHeight - EDGE - 32)
        setPos({ left: Math.max(EDGE, left), top: Math.max(EDGE, top) })
      } catch {
        setChip(null)
      }
    }
    place()
    window.addEventListener('scroll', place, true)
    window.addEventListener('resize', place)
    return () => {
      window.removeEventListener('scroll', place, true)
      window.removeEventListener('resize', place)
    }
  }, [editor, chip])

  const applyMode = useCallback(
    (mode: PasteMode, dismissAfter = false) => {
      if (!chip) return
      if (mode === chip.mode && chip.tableMode === null) {
        setOpen(false)
        if (dismissAfter) setChip(null)
        editor.commands.focus()
        return
      }
      const view = editor.view
      const revert = revertPaste(view.state, chip.restore)
      if (!revert) {
        setChip(null)
        setOpen(false)
        return
      }
      reapplying.current = true
      try {
        view.dispatch(revert.setMeta(REVERT_META, true))
        forceNextPasteMode(mode)
        beginForeignPaste(chip.payload.html)
        const data = new DataTransfer()
        data.setData('text/html', chip.payload.html)
        if (chip.payload.text) data.setData('text/plain', chip.payload.text)
        view.pasteHTML(
          chip.payload.html,
          new ClipboardEvent('paste', { clipboardData: data }) as ClipboardEvent,
        )
      } finally {
        reapplying.current = false
      }
      const pasted = reapplied.current
      if (dismissAfter) {
        setChip(null)
      } else {
        setChip((prev) => (prev && pasted ? { ...prev, ...pasted, mode, tableMode: null } : null))
      }
      setOpen(false)
      editor.commands.focus()
    },
    [chip, editor],
  )

  const applyTableMode = useCallback(
    (tableMode: TablePasteMode) => {
      if (!chip) return
      const view = editor.view
      const revert = revertPaste(view.state, chip.restore)
      if (!revert) {
        setChip(null)
        setOpen(false)
        return
      }
      reapplying.current = true
      try {
        view.dispatch(revert.setMeta(REVERT_META, true))
        const parsedTable = parseTableFromHtml(chip.payload.html, view.state.schema)
        const tr = parsedTable ? applyTablePasteMode(view.state, parsedTable, tableMode) : null
        if (tr) view.dispatch(tr)
      } finally {
        reapplying.current = false
      }
      const pasted = reapplied.current
      setChip((prev) => (prev && pasted ? { ...prev, ...pasted, tableMode } : null))
      setOpen(false)
      editor.commands.focus()
    },
    [chip, editor],
  )

  // Word's (Ctrl) trigger + K/M/T quick keys + Escape dismissal + outside click
  useEffect(() => {
    if (!chip) return
    let ctrlAlone = false
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Control') {
        if (!event.altKey && !event.shiftKey && !event.metaKey && !event.repeat) {
          ctrlAlone = true
        }
        return
      }
      ctrlAlone = false
      if (event.key === 'Escape') {
        // mark the Escape consumed — other window listeners (the story view's
        // own Esc) must not act on a key that was dismissing the chip
        event.preventDefault()
        if (open) setOpen(false)
        else {
          setChip(null)
          // focus may sit inside the chip (menu buttons, the checkbox) —
          // dismissing returns it to the document like Word does
          editor.commands.focus()
        }
        return
      }
      if (open && !event.ctrlKey && !event.metaKey && !event.altKey) {
        const mode = SHORTCUT_TO_MODE[event.key.toLowerCase()]
        if (mode) {
          event.preventDefault()
          event.stopPropagation()
          applyMode(mode, true)
        }
      }
    }
    const onKeyUp = (event: KeyboardEvent) => {
      if (event.key === 'Control' && ctrlAlone) {
        ctrlAlone = false
        event.preventDefault()
        setOpen((v) => !v)
      }
    }
    const onPointerDown = (event: MouseEvent) => {
      if (rootRef.current && !rootRef.current.contains(event.target as Node)) setOpen(false)
    }
    // capture phase: both listeners sit on window, and the story view's bubble
    // listener registers earlier (the view is entered before a paste creates
    // the chip) — in the bubble phase it ran first and one Escape dismissed
    // the chip AND left the view
    window.addEventListener('keydown', onKeyDown, true)
    window.addEventListener('keyup', onKeyUp, true)
    window.addEventListener('mousedown', onPointerDown)
    return () => {
      window.removeEventListener('keydown', onKeyDown, true)
      window.removeEventListener('keyup', onKeyUp, true)
      window.removeEventListener('mousedown', onPointerDown)
    }
  }, [editor, chip, open, applyMode])

  if (!chipPresence.present || !shownChip || !shownPos) return null

  const remembered = defaultPasteMode() === shownChip.mode

  return (
    <div
      ref={rootRef}
      className="paste-chip ui-motion-pop"
      data-origin="top-left"
      data-state={chipPresence.dataState}
      style={{ left: shownPos.left, top: shownPos.top }}
      data-testid="paste-options-chip"
    >
      <button
        className="paste-chip-btn"
        data-tip={t('appPasteOptions')}
        aria-label={t('appPasteOptions')}
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
      >
        <IconPaste size={16} />
        <span className="paste-chip-hint">(Ctrl)</span>
        <MotionCaret open={open} size={8} className="paste-chip-caret" />
      </button>
      {menuPresence.present && (
        <div
          className="paste-chip-menu ui-motion-pop"
          data-origin="top-left"
          data-state={menuPresence.dataState}
          role="menu"
        >
          {MODE_ITEMS.map(({ mode, key, shortcut }) => (
            <button
              key={mode}
              role="menuitemradio"
              aria-checked={shownChip.mode === mode && shownChip.tableMode === null}
              data-paste-mode={mode}
              className={`paste-chip-item ${shownChip.mode === mode && shownChip.tableMode === null ? 'active' : ''}`}
              onClick={() => applyMode(mode)}
            >
              <span className="paste-chip-check">
                {shownChip.mode === mode && shownChip.tableMode === null ? '✓' : ''}
              </span>
              <span className="paste-chip-ico">
                <ModeIcon mode={mode} />
              </span>
              <span className="paste-chip-label">{t(key)}</span>
              <span className="paste-chip-shortcut">{shortcut}</span>
            </button>
          ))}
          {shownChip.tableContext && (
            <>
              <div className="paste-chip-sep" />
              {TABLE_MODE_ITEMS.map(({ mode, label }) => (
                <button
                  key={mode}
                  role="menuitemradio"
                  aria-checked={shownChip.tableMode === mode}
                  data-table-paste-mode={mode}
                  className={`paste-chip-item ${shownChip.tableMode === mode ? 'active' : ''}`}
                  onClick={() => applyTableMode(mode)}
                >
                  <span className="paste-chip-check">
                    {shownChip.tableMode === mode ? '✓' : ''}
                  </span>
                  <span className="paste-chip-label">{label}</span>
                </button>
              ))}
            </>
          )}
          <div className="paste-chip-sep" />
          <label className="paste-chip-remember">
            <input
              type="checkbox"
              checked={remembered}
              onChange={(event) => {
                setDefaultPasteMode(event.target.checked ? shownChip.mode : 'source')
                setPrefTick((tick) => tick + 1)
              }}
            />
            {t('appPasteRememberDefault')}
          </label>
        </div>
      )}
    </div>
  )
}
