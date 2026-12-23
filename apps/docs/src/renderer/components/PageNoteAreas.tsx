import type { NoteInfo } from '@mifolio/docx-engine'
import { noteMarkText } from '../note-format'
import { Fragment, useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { useI18n } from '../i18n/locale'
import { docHyphenationSig, onDocHyphenationChange } from '../editor/hyphenation'
import {
  STATIC_HYPH_CLASS,
  enforceStaticLineRules,
  hyphenPieces,
} from '../editor/hyphenation-static'
import { HyphenatedText } from './HyphenatedText'
import { noteIsRtl } from '../editor/note-dom'
import {
  InlineNoteEditor,
  normalizeNoteHexColor,
  sanitizeNoteHref,
  type RichNoteRun,
  type RichNoteSavePayload,
} from './InlineNoteEditor'

export type { RichNoteRun, RichNoteSavePayload } from './InlineNoteEditor'

/** the text ahead of a number the file puts inside the note ("(" of "(1)"), else null */
function textBeforeInlineMark(note: NoteInfo): string | null {
  const runs = note.richParas?.[0]
  const at = runs?.findIndex((run) => run.refMark) ?? -1
  if (!runs || at < 0) return null
  const lead = runs
    .slice(0, at)
    .map((run) => run.text)
    .join('')
  return note.text.startsWith(lead) ? lead : null
}

function hasVisibleRichFormatting(note: NoteInfo): boolean {
  if (!note.richParas || note.richParas.length === 0) return false
  if (note.richParas.length > 1) return true
  return note.richParas.some((para) =>
    para.some((run) => {
      const r = run as RichNoteRun
      return !!(r.bold || r.italic || r.underline || r.color || r.href)
    }),
  )
}

function renderRichNoteParas(
  paras: readonly (readonly RichNoteRun[])[],
  marker: string,
  noRefMark?: boolean,
) {
  return paras.map((para, pi) => (
    <span key={pi} className="page-note-rich-para">
      {para.map((run, ri) => {
        if (run.refMark) {
          return noRefMark ? null : (
            <sup key={ri} className="page-note-inline-mark">
              {marker}
            </sup>
          )
        }
        const hex = normalizeNoteHexColor(run.color)
        const style: React.CSSProperties = {}
        if (run.bold) style.fontWeight = 'bold'
        if (run.italic) style.fontStyle = 'italic'
        if (run.underline) style.textDecoration = 'underline'
        if (hex) style.color = `#${hex}`
        const safeHref = sanitizeNoteHref(run.href)
        if (safeHref) {
          return (
            <a
              key={ri}
              href={safeHref}
              className="page-note-rich-link"
              style={style}
              target="_blank"
              rel="noreferrer"
              onClick={(e) => e.stopPropagation()}
            >
              {run.text}
            </a>
          )
        }
        return (
          <Fragment key={ri}>
            {Object.keys(style).length > 0 ? <span style={style}>{run.text}</span> : run.text}
          </Fragment>
        )
      })}
    </span>
  ))
}

function NoteRow({
  kind,
  marker,
  note,
  editTip,
  deleteTip,
  onEdit,
  onSaveRichNote,
  onDelete,
  readOnly,
  autoEdit,
  onAutoEditConsumed,
}: {
  kind: 'footnote' | 'endnote'
  marker: string
  note: NoteInfo
  editTip: string
  deleteTip: string
  onEdit: (id: string) => void
  onSaveRichNote?: (payload: RichNoteSavePayload) => void
  onDelete: (id: string) => void
  readOnly?: boolean
  autoEdit?: boolean
  onAutoEditConsumed?: () => void
}) {
  const hyphenation = useSyncExternalStore(onDocHyphenationChange, docHyphenationSig)
  const [editing, setEditing] = useState(Boolean(autoEdit && !readOnly))
  useEffect(() => {
    if (autoEdit && !readOnly) {
      setEditing(true)
      onAutoEditConsumed?.()
    }
  }, [autoEdit, readOnly, onAutoEditConsumed])
  const lead = note.noRefMark ? null : textBeforeInlineMark(note)
  const body = lead === null ? note.text : note.text.slice(lead.length)
  const pieces = hyphenPieces([body])
  const rowRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (!editing && hyphenation && rowRef.current) enforceStaticLineRules(rowRef.current)
  }, [editing, hyphenation, note.text])

  const handleCommit = (payload: RichNoteSavePayload) => {
    setEditing(false)
    if (onSaveRichNote) {
      onSaveRichNote(payload)
    } else if (payload.text !== note.text) {
      onEdit(note.id)
    }
  }

  const showRich = hasVisibleRichFormatting(note) && note.richParas

  return (
    <div
      ref={rowRef}
      className={hyphenation ? `page-note ${STATIC_HYPH_CLASS}` : 'page-note'}
      data-note-row={kind}
      data-note-id={note.id}
      dir={noteIsRtl(note) ? 'rtl' : undefined}
    >
      {!note.noRefMark && lead === null && <sup>{marker}</sup>}
      {editing && !readOnly ? (
        <InlineNoteEditor note={note} onCommit={handleCommit} onCancel={() => setEditing(false)} />
      ) : (
        <span
          className={`page-note-text${!readOnly ? ' page-note-text-editable' : ''}`}
          onClick={() => {
            if (!readOnly) setEditing(true)
          }}
        >
          {showRich ? (
            renderRichNoteParas(note.richParas as RichNoteRun[][], marker, note.noRefMark)
          ) : (
            <>
              {lead !== null && (
                <>
                  {lead}
                  <sup className="page-note-inline-mark">{marker}</sup>
                </>
              )}
              {pieces ? <HyphenatedText pieces={pieces[0]} /> : body}
            </>
          )}
        </span>
      )}
      {!editing && (
        <>
          <button
            className="page-note-btn"
            data-tip={editTip}
            aria-label={editTip}
            onClick={() => {
              if (onSaveRichNote && !readOnly) setEditing(true)
              else onEdit(note.id)
            }}
          >
            ✎
          </button>
          <button
            className="page-note-btn"
            data-tip={deleteTip}
            aria-label={deleteTip}
            onClick={() => onDelete(note.id)}
          >
            ×
          </button>
        </>
      )}
    </div>
  )
}

/** End-of-document footnote list; entries already shown in canvas page gaps are skipped (numbering keeps full-list order) */
export function PageFootnotes({
  notes,
  skipIds,
  numberOf,
  fmtOf,
  onEdit,
  onSaveRichNote,
  onDelete,
  readOnly,
  autoEditId,
  onAutoEditConsumed,
}: {
  notes: NoteInfo[]
  skipIds: ReadonlySet<string>
  /** display number of a note (document reference order); default = list position */
  numberOf?: (note: NoteInfo, index: number) => number
  /** w:numFmt of a note's section */
  fmtOf?: (note: NoteInfo) => string | undefined
  onEdit: (id: string) => void
  onSaveRichNote?: (payload: RichNoteSavePayload) => void
  onDelete: (id: string) => void
  readOnly?: boolean
  autoEditId?: string | null
  onAutoEditConsumed?: () => void
}) {
  const { t } = useI18n()
  const shown = notes.filter((n) => !skipIds.has(n.id))
  if (shown.length === 0) return null
  return (
    <div className="page-notes">
      {shown.map((n) => (
        <NoteRow
          key={`f${n.id}`}
          kind="footnote"
          marker={noteMarkText(
            'footnote',
            numberOf?.(n, notes.indexOf(n)) ?? notes.indexOf(n) + 1,
            fmtOf?.(n),
          )}
          note={n}
          editTip={t('appEditFootnote')}
          deleteTip={t('appDeleteFootnote')}
          onEdit={onEdit}
          onSaveRichNote={onSaveRichNote}
          onDelete={onDelete}
          readOnly={readOnly}
          autoEdit={autoEditId === n.id}
          onAutoEditConsumed={onAutoEditConsumed}
        />
      ))}
    </div>
  )
}

/**
 * Endnote area (lowerRoman unless w:endnotePr says otherwise), never mixed into the footnote block. Word shows
 * no heading and places it right after the last body line, so when the measured
 * flow-end anchor is available the area is absolutely positioned there instead
 * of stacking after the (page-tall) editor.
 */
export function PageEndnotes({
  notes,
  top,
  numberOf,
  fmtOf,
  onEdit,
  onSaveRichNote,
  onDelete,
  readOnly,
  autoEditId,
  onAutoEditConsumed,
}: {
  notes: NoteInfo[]
  /** flow-end anchor (layout px from the page-wrap top); null = not measured yet */
  top: number | null
  numberOf?: (note: NoteInfo, index: number) => number
  fmtOf?: (note: NoteInfo) => string | undefined
  onEdit: (id: string) => void
  onSaveRichNote?: (payload: RichNoteSavePayload) => void
  onDelete: (id: string) => void
  readOnly?: boolean
  autoEditId?: string | null
  onAutoEditConsumed?: () => void
}) {
  const { t } = useI18n()
  if (notes.length === 0) return null
  return (
    <div
      className={`page-notes page-endnotes${top != null ? ' page-endnotes-anchored' : ''}`}
      style={top != null ? { top } : undefined}
    >
      {notes.map((n, i) => (
        <NoteRow
          key={`e${n.id}`}
          kind="endnote"
          marker={noteMarkText('endnote', numberOf?.(n, i) ?? i + 1, fmtOf?.(n))}
          note={n}
          editTip={t('appEditEndnote')}
          deleteTip={t('appDeleteEndnote')}
          onEdit={onEdit}
          onSaveRichNote={onSaveRichNote}
          onDelete={onDelete}
          readOnly={readOnly}
          autoEdit={autoEditId === n.id}
          onAutoEditConsumed={onAutoEditConsumed}
        />
      ))}
    </div>
  )
}
