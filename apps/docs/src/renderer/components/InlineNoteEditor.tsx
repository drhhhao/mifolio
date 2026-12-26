import { useCallback, useEffect, useRef, useState } from 'react'
import type { NoteInfo, NoteRun } from '@mifolio/docx-engine'
import { SmoothCollapse } from './motion-helpers'
import './InlineNoteEditor.css'

/** Rich note run extending docx-engine's NoteRun with optional hyperlink URL. */
export interface RichNoteRun extends NoteRun {
  href?: string
}

/** Structured rich-text commit payload emitted by InlineNoteEditor / PageNoteAreas. */
export interface RichNoteSavePayload {
  id: string
  /** Plain text mirror (paragraphs joined with '\n') for legacy callers and search */
  text: string
  /** Multi-paragraph rich runs preserving Bold, Italic, Underline, Color, and Hyperlinks */
  richParas: RichNoteRun[][]
}

/** Normalize CSS color string (#rgb, #rrggbb, rgb(r,g,b)) to 6-char uppercase hex without '#'. */
export function normalizeNoteHexColor(color: string | null | undefined): string | undefined {
  if (!color) return undefined
  const s = color.trim()
  const hex6 = /^#?([0-9a-fA-F]{6})$/.exec(s)
  if (hex6) return hex6[1].toUpperCase()
  const hex3 = /^#?([0-9a-fA-F]{3})$/.exec(s)
  if (hex3) {
    const [r, g, b] = hex3[1]
    return `${r}${r}${g}${g}${b}${b}`.toUpperCase()
  }
  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i.exec(s)
  if (rgb) {
    const h = (n: string) =>
      Math.max(0, Math.min(255, Number(n)))
        .toString(16)
        .padStart(2, '0')
    return `${h(rgb[1])}${h(rgb[2])}${h(rgb[3])}`.toUpperCase()
  }
  return undefined
}

/** Sanitize a hyperlink URL before placing it in an anchor href. */
export function sanitizeNoteHref(raw: string | null | undefined): string | undefined {
  if (!raw) return undefined
  const trimmed = raw.trim()
  if (!trimmed) return undefined
  if (/^(?:https?:|mailto:|tel:|#)/i.test(trimmed)) return trimmed
  if (/^[\w.-]+\.[a-z]{2,}(?:\/|$)/i.test(trimmed)) return `https://${trimmed}`
  return undefined
}

/** Convert a NoteInfo into multi-paragraph RichNoteRun arrays for editing. */
export function noteToRichParas(note: NoteInfo): RichNoteRun[][] {
  if (note.richParas && note.richParas.length > 0) {
    return note.richParas.map((para) =>
      para.filter((run) => !run.refMark).map((run) => ({ ...(run as RichNoteRun) })),
    )
  }
  const lines = (note.text ?? '').split('\n')
  return lines.map((line) => (line ? [{ text: line }] : []))
}

/** Flatten structured richParas back to plain text (paragraphs joined with '\n'). */
export function richParasToPlainText(richParas: readonly (readonly RichNoteRun[])[]): string {
  return richParas
    .map((para) =>
      para
        .filter((run) => !run.refMark)
        .map((run) => run.text)
        .join(''),
    )
    .join('\n')
}

function escapeHtml(s: string): string {
  return s
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
}

/** Serialize richParas into sanitized HTML paragraphs for contentEditable editing. */
export function richParasToHtml(richParas: readonly (readonly RichNoteRun[])[]): string {
  if (richParas.length === 0) return '<p><br></p>'
  return richParas
    .map((para) => {
      const visible = para.filter((r) => !r.refMark && r.text.length > 0)
      if (visible.length === 0) return '<p><br></p>'
      const inner = visible
        .map((run) => {
          let html = escapeHtml(run.text)
          const hex = normalizeNoteHexColor(run.color)
          if (hex) html = `<span style="color:#${hex}">${html}</span>`
          if (run.underline) html = `<u>${html}</u>`
          if (run.italic) html = `<em>${html}</em>`
          if (run.bold) html = `<strong>${html}</strong>`
          const safeHref = sanitizeNoteHref(run.href)
          if (safeHref) html = `<a href="${escapeHtml(safeHref)}">${html}</a>`
          return html
        })
        .join('')
      return `<p>${inner}</p>`
    })
    .join('')
}

interface ActiveRunStyle {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  color?: string
  href?: string
}

function sameRunStyle(a: RichNoteRun, b: RichNoteRun): boolean {
  return (
    !!a.bold === !!b.bold &&
    !!a.italic === !!b.italic &&
    !!a.underline === !!b.underline &&
    (a.color ?? undefined) === (b.color ?? undefined) &&
    (a.href ?? undefined) === (b.href ?? undefined)
  )
}

function pushRun(para: RichNoteRun[], text: string, style: ActiveRunStyle): void {
  if (!text) return
  const next: RichNoteRun = {
    text,
    ...(style.bold ? { bold: true } : {}),
    ...(style.italic ? { italic: true } : {}),
    ...(style.underline ? { underline: true } : {}),
    ...(style.color ? { color: style.color } : {}),
    ...(style.href ? { href: style.href } : {}),
  }
  const prev = para[para.length - 1]
  if (prev && sameRunStyle(prev, next)) {
    prev.text += next.text
  } else {
    para.push(next)
  }
}

const BLOCK_TAGS = new Set(['P', 'DIV', 'LI', 'BLOCKQUOTE'])

/** Parse an edited contentEditable DOM tree back into normalized multi-paragraph RichNoteRun[][]. */
export function domToRichParas(root: HTMLElement): RichNoteRun[][] {
  const paras: RichNoteRun[][] = [[]]
  let current = paras[0]
  let sawContentInPara = false

  const startNewPara = () => {
    current = []
    paras.push(current)
    sawContentInPara = false
  }

  const walk = (node: Node, style: ActiveRunStyle) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const value = (node.nodeValue ?? '').replaceAll('\u00A0', ' ')
      if (value.length > 0) {
        pushRun(current, value, style)
        sawContentInPara = true
      }
      return
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return
    const el = node as HTMLElement
    const tag = el.tagName.toUpperCase()

    if (tag === 'BR') {
      // A lone <br> inside an otherwise empty block is just a placeholder
      const parent = el.parentElement
      const onlyPlaceholder =
        parent && BLOCK_TAGS.has(parent.tagName.toUpperCase()) && parent.childNodes.length === 1
      if (!onlyPlaceholder) {
        startNewPara()
      }
      return
    }

    const nextStyle: ActiveRunStyle = { ...style }
    if (tag === 'B' || tag === 'STRONG') nextStyle.bold = true
    if (tag === 'I' || tag === 'EM') nextStyle.italic = true
    if (tag === 'U') nextStyle.underline = true
    if (tag === 'A') {
      const href = sanitizeNoteHref(el.getAttribute('href'))
      if (href) nextStyle.href = href
    }
    if (tag === 'FONT') {
      const c = normalizeNoteHexColor(el.getAttribute('color'))
      if (c) nextStyle.color = c
    }
    const inlineStyle = el.style
    if (inlineStyle) {
      const fw = inlineStyle.fontWeight
      if (fw === 'bold' || fw === 'bolder' || Number(fw) >= 600) nextStyle.bold = true
      if (inlineStyle.fontStyle === 'italic' || inlineStyle.fontStyle === 'oblique') {
        nextStyle.italic = true
      }
      if (inlineStyle.textDecoration?.includes('underline')) nextStyle.underline = true
      const c = normalizeNoteHexColor(inlineStyle.color)
      if (c) nextStyle.color = c
    }

    const isBlock = BLOCK_TAGS.has(tag) && el !== root
    if (isBlock && (sawContentInPara || current.length > 0 || paras.length > 1)) {
      if (paras.length === 1 && !sawContentInPara && current.length === 0) {
        // First block directly under root reuses paras[0]
      } else {
        startNewPara()
      }
    }

    for (const child of Array.from(el.childNodes)) {
      walk(child, nextStyle)
    }

    if (isBlock) {
      sawContentInPara = true
    }
  }

  for (const child of Array.from(root.childNodes)) {
    walk(child, {})
  }

  return paras.length > 0 ? paras : [[]]
}

export interface InlineNoteEditorProps {
  note: NoteInfo
  onCommit: (payload: RichNoteSavePayload) => void
  onCancel?: () => void
}

export function InlineNoteEditor({ note, onCommit, onCancel }: InlineNoteEditorProps) {
  const wrapRef = useRef<HTMLDivElement>(null)
  const surfaceRef = useRef<HTMLDivElement>(null)
  const committedRef = useRef(false)
  const [linkOpen, setLinkOpen] = useState(false)
  const [linkUrl, setLinkUrl] = useState('')
  const savedRangeRef = useRef<Range | null>(null)
  const [colorHex, setColorHex] = useState('#C00000')

  useEffect(() => {
    const el = surfaceRef.current
    if (!el) return
    el.innerHTML = richParasToHtml(noteToRichParas(note))
    el.focus()
    // Move caret to the end of the note on entry
    const sel = window.getSelection()
    if (sel) {
      const range = document.createRange()
      range.selectNodeContents(el)
      range.collapse(false)
      sel.removeAllRanges()
      sel.addRange(range)
    }
    // Mount only for this editing session
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [note.id])

  const commit = useCallback(() => {
    if (committedRef.current) return
    committedRef.current = true
    const el = surfaceRef.current
    const richParas = el ? domToRichParas(el) : noteToRichParas(note)
    const text = richParasToPlainText(richParas)
    onCommit({ id: note.id, text, richParas })
  }, [note, onCommit])

  const execFmt = (cmd: string, value?: string) => {
    surfaceRef.current?.focus()
    if (typeof document.execCommand === 'function') {
      document.execCommand(cmd, false, value)
    }
  }

  const openLinkInput = () => {
    const sel = window.getSelection()
    if (sel && sel.rangeCount > 0) {
      savedRangeRef.current = sel.getRangeAt(0).cloneRange()
    }
    setLinkUrl('https://')
    setLinkOpen(true)
  }

  const applyLink = () => {
    const safe = sanitizeNoteHref(linkUrl)
    setLinkOpen(false)
    const el = surfaceRef.current
    if (!el || !safe) return
    el.focus()
    const sel = window.getSelection()
    if (sel && savedRangeRef.current) {
      sel.removeAllRanges()
      sel.addRange(savedRangeRef.current)
    }
    if (typeof document.execCommand === 'function') {
      document.execCommand('createLink', false, safe)
    }
  }

  const handleBlur = (e: React.FocusEvent<HTMLDivElement>) => {
    const next = e.relatedTarget as Node | null
    if (next && wrapRef.current?.contains(next)) return
    commit()
  }

  const handleKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
    if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      commit()
      return
    }
    if ((e.ctrlKey || e.metaKey) && !e.altKey) {
      const k = e.key.toLowerCase()
      if (k === 'b') {
        e.preventDefault()
        execFmt('bold')
      } else if (k === 'i') {
        e.preventDefault()
        execFmt('italic')
      } else if (k === 'u') {
        e.preventDefault()
        execFmt('underline')
      } else if (k === 'k') {
        e.preventDefault()
        openLinkInput()
      }
    }
  }

  return (
    <div ref={wrapRef} className="inline-note-editor-wrap" onBlur={handleBlur}>
      <div
        className="inline-note-toolbar ui-motion-pop"
        data-origin="top-left"
        role="toolbar"
        aria-label="Note formatting"
        onMouseDown={(e) => e.preventDefault()}
      >
        <button
          type="button"
          className="inline-note-tool-btn"
          title="Bold"
          aria-label="Bold"
          onClick={() => execFmt('bold')}
        >
          <strong>B</strong>
        </button>
        <button
          type="button"
          className="inline-note-tool-btn"
          title="Italic"
          aria-label="Italic"
          onClick={() => execFmt('italic')}
        >
          <em>I</em>
        </button>
        <button
          type="button"
          className="inline-note-tool-btn"
          title="Underline"
          aria-label="Underline"
          onClick={() => execFmt('underline')}
        >
          <u>U</u>
        </button>
        <input
          type="color"
          className="inline-note-color-input"
          title="Font color"
          aria-label="Font color"
          value={colorHex}
          onChange={(e) => {
            setColorHex(e.target.value)
            execFmt('foreColor', e.target.value)
          }}
        />
        <button
          type="button"
          className="inline-note-tool-btn"
          title="Insert hyperlink"
          aria-label="Insert hyperlink"
          onClick={openLinkInput}
        >
          🔗
        </button>
        <button
          type="button"
          className="inline-note-tool-btn"
          title="Done (Esc)"
          aria-label="Done"
          onClick={commit}
        >
          ✓
        </button>
        {onCancel && (
          <button
            type="button"
            className="inline-note-tool-btn"
            title="Cancel"
            aria-label="Cancel"
            onClick={() => {
              committedRef.current = true
              onCancel()
            }}
          >
            ✕
          </button>
        )}
      </div>
      <SmoothCollapse open={linkOpen}>
        <div className="inline-note-link-row">
          <input
            type="url"
            className="inline-note-link-input"
            placeholder="https://example.com"
            aria-label="Hyperlink URL"
            value={linkUrl}
            autoFocus
            onChange={(e) => setLinkUrl(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault()
                applyLink()
              } else if (e.key === 'Escape') {
                e.preventDefault()
                setLinkOpen(false)
                surfaceRef.current?.focus()
              }
            }}
          />
          <button type="button" className="inline-note-tool-btn" onClick={applyLink}>
            OK
          </button>
        </div>
      </SmoothCollapse>
      <div
        ref={surfaceRef}
        className="inline-note-surface"
        contentEditable
        suppressContentEditableWarning
        role="textbox"
        aria-multiline="true"
        aria-label="Note text"
        onKeyDown={handleKeyDown}
      />
    </div>
  )
}
