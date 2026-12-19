/**
 * Rich speaker notes editor: supports lightweight rich formatting (Bold Ctrl/Cmd+B,
 * Italic Ctrl/Cmd+I, Underline Ctrl/Cmd+U, Bullets) with a compact inline toolbar,
 * while keeping equations as atomic MathML units and serializing/deserializing cleanly
 * to backwards-compatible plain-text notes IPC strings.
 */
import React, { useCallback, useEffect, useRef, useState } from 'react'
import { notesSegments, type NotesMath } from '../../shared/notes-math'
import '../w2a-enhancements.css'

const BULLET_PREFIX_RE = /^[\u2022•]\s+/
const EMPTY_MATHS: readonly NotesMath[] = []

/** Convert serialized rich notes text into plain text without inline formatting markers. */
export function stripRichNotesFormatting(text: string): string {
  return text
    .replace(/\*\*([\s\S]+?)\*\*/g, '$1')
    .replace(/__([\s\S]+?)__/g, '$1')
    .replace(/\*([^*]+?)\*/g, '$1')
}

/** Append inline-formatted DOM nodes for a single string segment (supporting **bold**, *italic*, __underline__). */
export function appendFormattedText(parent: Node, segment: string): void {
  const tokenRe = /(\*\*[^*]+\*\*|__[^_]+__|\*[^*\n]+\*)/g
  let lastIndex = 0
  let match: RegExpExecArray | null
  while ((match = tokenRe.exec(segment)) !== null) {
    if (match.index > lastIndex) {
      parent.appendChild(document.createTextNode(segment.slice(lastIndex, match.index)))
    }
    const token = match[0]!
    if (token.startsWith('**') && token.endsWith('**')) {
      const strong = document.createElement('strong')
      appendFormattedText(strong, token.slice(2, -2))
      parent.appendChild(strong)
    } else if (token.startsWith('__') && token.endsWith('__')) {
      const u = document.createElement('u')
      appendFormattedText(u, token.slice(2, -2))
      parent.appendChild(u)
    } else if (token.startsWith('*') && token.endsWith('*')) {
      const em = document.createElement('em')
      appendFormattedText(em, token.slice(1, -1))
      parent.appendChild(em)
    }
    lastIndex = match.index + token.length
  }
  if (lastIndex < segment.length) {
    parent.appendChild(document.createTextNode(segment.slice(lastIndex)))
  }
}

/** Populate the notes contentEditable box from serialized text + MathML equations. */
export function fillRichNotes(box: HTMLElement, text: string, maths: readonly NotesMath[]): void {
  box.replaceChildren()
  if (!text && maths.length === 0) return

  const lines = notesSegments(text, maths)
  lines.forEach((lineSegs) => {
    const lineDiv = document.createElement('div')
    lineDiv.className = 'notes-line'

    let firstSeg = true
    for (const seg of lineSegs) {
      if (typeof seg === 'string') {
        let content = seg
        if (firstSeg && BULLET_PREFIX_RE.test(content)) {
          lineDiv.dataset.bullet = '1'
          lineDiv.classList.add('notes-bullet')
          content = content.replace(BULLET_PREFIX_RE, '')
        }
        firstSeg = false
        if (content) appendFormattedText(lineDiv, content)
        continue
      }
      firstSeg = false
      const eq = document.createElement('span')
      eq.className = 'notes-eq'
      eq.contentEditable = 'false'
      eq.dataset.reading = seg.reading
      eq.innerHTML = seg.mathml
      lineDiv.appendChild(eq)
    }
    if (!lineDiv.childNodes.length) {
      lineDiv.appendChild(document.createElement('br'))
    }
    box.appendChild(lineDiv)
  })
}

/** Serialize an inline subtree inside one notes line back into lightweight markers. */
function serializeInline(node: Node): string {
  if (node.nodeType === Node.TEXT_NODE) return node.nodeValue ?? ''
  if (node.nodeType !== Node.ELEMENT_NODE) return ''
  const el = node as HTMLElement
  if (el.dataset.reading != null) return el.dataset.reading
  if (el.tagName === 'BR') return ''

  let inner = ''
  for (const child of Array.from(el.childNodes)) {
    inner += serializeInline(child)
  }
  if (!inner) return ''

  const tag = el.tagName
  const style = el.style
  const isBold =
    tag === 'STRONG' ||
    tag === 'B' ||
    style.fontWeight === 'bold' ||
    Number(style.fontWeight) >= 600
  const isItalic = tag === 'EM' || tag === 'I' || style.fontStyle === 'italic'
  const isUnderline =
    tag === 'U' ||
    style.textDecoration.includes('underline') ||
    style.textDecorationLine.includes('underline')

  let out = inner
  if (isUnderline) out = `__${out}__`
  if (isItalic) out = `*${out}*`
  if (isBold) out = `**${out}**`
  return out
}

/** Serialize the entire notes editor DOM back into a plain-text-compatible string. */
export function serializeRichNotes(root: HTMLElement): string {
  const lines: string[] = []
  let inlineBuf = ''

  const flushInline = () => {
    if (inlineBuf.length > 0) {
      lines.push(inlineBuf)
      inlineBuf = ''
    }
  }

  const walkBlock = (el: HTMLElement) => {
    const tag = el.tagName
    if (tag === 'UL' || tag === 'OL') {
      flushInline()
      for (const child of Array.from(el.children)) {
        if (child instanceof HTMLElement) walkBlock(child)
      }
      return
    }
    const isBlock = tag === 'DIV' || tag === 'P' || tag === 'LI'
    if (!isBlock) {
      inlineBuf += serializeInline(el)
      return
    }
    flushInline()
    let lineText = ''
    for (const child of Array.from(el.childNodes)) {
      if (child instanceof HTMLElement && (child.tagName === 'DIV' || child.tagName === 'P')) {
        if (lineText) {
          lines.push(lineText)
          lineText = ''
        }
        walkBlock(child)
      } else {
        lineText += serializeInline(child)
      }
    }
    const isBullet = el.dataset.bullet === '1' || tag === 'LI'
    lines.push(isBullet ? `• ${lineText}` : lineText)
  }

  for (const child of Array.from(root.childNodes)) {
    if (child.nodeType === Node.TEXT_NODE) {
      inlineBuf += child.nodeValue ?? ''
    } else if (child instanceof HTMLElement) {
      if (child.tagName === 'BR') {
        lines.push(inlineBuf)
        inlineBuf = ''
      } else {
        walkBlock(child)
      }
    }
  }
  flushInline()

  return lines.join('\n')
}

/** Toggle a tag wrapper (strong / em / u) on the current selection, with DOM fallback when execCommand is unavailable. */
function toggleInlineFormat(box: HTMLElement, cmd: 'bold' | 'italic' | 'underline'): boolean {
  const sel = window.getSelection()
  if (!sel?.rangeCount) return false
  const range = sel.getRangeAt(0)
  if (!box.contains(range.commonAncestorContainer)) return false

  // Try native execCommand first for real browser undo/selection support
  if (typeof document.execCommand === 'function') {
    try {
      const ok = document.execCommand(cmd, false)
      if (ok) return true
    } catch {
      // Fall through to manual DOM toggle (e.g. jsdom)
    }
  }

  if (range.collapsed) return false
  const tagMap = { bold: 'STRONG', italic: 'EM', underline: 'U' } as const
  const tagName = tagMap[cmd]
  const ancestor =
    range.commonAncestorContainer instanceof HTMLElement
      ? range.commonAncestorContainer
      : range.commonAncestorContainer.parentElement
  const existing = ancestor?.closest(tagName.toLowerCase())
  if (existing instanceof HTMLElement && box.contains(existing)) {
    const parent = existing.parentNode
    if (parent) {
      while (existing.firstChild) parent.insertBefore(existing.firstChild, existing)
      parent.removeChild(existing)
      return true
    }
  }

  const wrapper = document.createElement(tagName.toLowerCase())
  const contents = range.extractContents()
  wrapper.appendChild(contents)
  range.insertNode(wrapper)
  const nextRange = document.createRange()
  nextRange.selectNodeContents(wrapper)
  sel.removeAllRanges()
  sel.addRange(nextRange)
  return true
}

/** Ensure direct text/inline nodes are wrapped into .notes-line blocks while preserving selection. */
function ensureLineBlocks(box: HTMLElement): HTMLElement[] {
  const isBlockTag = (node: Node): node is HTMLElement =>
    node instanceof HTMLElement && (node.tagName === 'DIV' || node.tagName === 'P')

  const existing = Array.from(box.children).filter(isBlockTag)
  if (existing.length > 0 && existing.length === box.childNodes.length) return existing

  const sel = window.getSelection()
  const rawRange =
    sel?.rangeCount && box.contains(sel.getRangeAt(0).commonAncestorContainer)
      ? sel.getRangeAt(0)
      : null
  const saved = rawRange
    ? {
        startContainer: rawRange.startContainer,
        startOffset: rawRange.startOffset,
        endContainer: rawRange.endContainer,
        endOffset: rawRange.endOffset,
      }
    : null

  const lines: HTMLElement[] = []
  let activeLine: HTMLElement | null = null

  const flushInlineLine = () => {
    if (!activeLine) return
    if (!activeLine.childNodes.length) activeLine.appendChild(document.createElement('br'))
    lines.push(activeLine)
    activeLine = null
  }

  for (const child of Array.from(box.childNodes)) {
    if (isBlockTag(child)) {
      flushInlineLine()
      child.classList.add('notes-line')
      lines.push(child)
      continue
    }
    if (child instanceof HTMLElement && child.tagName === 'BR') {
      if (!activeLine) {
        activeLine = document.createElement('div')
        activeLine.className = 'notes-line'
        box.insertBefore(activeLine, child)
      }
      child.remove()
      flushInlineLine()
      continue
    }
    if (!activeLine) {
      activeLine = document.createElement('div')
      activeLine.className = 'notes-line'
      box.insertBefore(activeLine, child)
    }
    activeLine.appendChild(child)
  }
  flushInlineLine()

  if (!lines.length) {
    const div = document.createElement('div')
    div.className = 'notes-line'
    div.appendChild(document.createElement('br'))
    box.appendChild(div)
    lines.push(div)
  }

  if (sel && saved) {
    try {
      const next = document.createRange()
      if (saved.startContainer === box) {
        if (saved.endContainer === box && saved.endOffset > saved.startOffset) {
          const first = lines[Math.min(saved.startOffset, lines.length - 1)]!
          const last = lines[Math.min(saved.endOffset - 1, lines.length - 1)]!
          next.setStart(first, 0)
          next.setEnd(last, last.childNodes.length)
        } else {
          const atEnd = saved.startOffset >= lines.length
          const line = lines[Math.max(0, Math.min(saved.startOffset, lines.length - 1))]!
          next.setStart(line, atEnd ? line.childNodes.length : 0)
          next.collapse(true)
        }
      } else if (box.contains(saved.startContainer) && box.contains(saved.endContainer)) {
        next.setStart(saved.startContainer, saved.startOffset)
        next.setEnd(saved.endContainer, saved.endOffset)
      } else {
        const line = lines[0]!
        next.setStart(line, line.childNodes.length)
        next.collapse(true)
      }
      sel.removeAllRanges()
      sel.addRange(next)
    } catch {
      // Ignore selection restoration errors in detached or synthetic ranges
    }
  }

  return lines
}

/** Toggle bullet marker on all line blocks covered by the current selection (or active line). */
export function toggleNotesBullets(box: HTMLElement): boolean {
  const lines = ensureLineBlocks(box)
  if (!lines.length) return false
  const sel = window.getSelection()
  const range = sel?.rangeCount ? sel.getRangeAt(0) : null
  let targets: HTMLElement[]
  if (range && box.contains(range.commonAncestorContainer)) {
    targets = lines.filter(
      (line) =>
        line.contains(range.startContainer) ||
        line.contains(range.endContainer) ||
        range.intersectsNode(line),
    )
    if (!targets.length) {
      const fallbackIdx =
        range.startContainer === box
          ? Math.max(0, Math.min(range.startOffset, lines.length - 1))
          : 0
      targets = [lines[fallbackIdx]!]
    }
  } else {
    targets = lines.slice(0, 1)
  }
  if (!targets.length) return false
  const allBulleted = targets.every((line) => line.dataset.bullet === '1')
  for (const line of targets) {
    if (allBulleted) {
      delete line.dataset.bullet
      line.classList.remove('notes-bullet')
    } else {
      line.dataset.bullet = '1'
      line.classList.add('notes-bullet')
    }
  }
  return true
}

interface ActiveFormats {
  bold: boolean
  italic: boolean
  underline: boolean
  bullet: boolean
}

function readActiveFormats(box: HTMLElement): ActiveFormats {
  const sel = window.getSelection()
  const range = sel?.rangeCount ? sel.getRangeAt(0) : null
  if (!range || !box.contains(range.startContainer)) {
    return { bold: false, italic: false, underline: false, bullet: false }
  }
  let el: HTMLElement | null =
    range.startContainer instanceof HTMLElement
      ? range.startContainer
      : range.startContainer.parentElement
  let bold = false
  let italic = false
  let underline = false
  let bullet = false
  while (el && el !== box) {
    const tag = el.tagName
    if (tag === 'STRONG' || tag === 'B' || el.style.fontWeight === 'bold') bold = true
    if (tag === 'EM' || tag === 'I' || el.style.fontStyle === 'italic') italic = true
    if (tag === 'U' || el.style.textDecoration.includes('underline')) underline = true
    if (el.dataset.bullet === '1' || tag === 'LI') bullet = true
    el = el.parentElement
  }
  return { bold, italic, underline, bullet }
}

export function NotesText({
  text,
  maths = EMPTY_MATHS,
  className,
  style,
  placeholder,
  label,
  readOnly,
  hideToolbar,
  onChange,
  onBlur,
}: {
  text: string
  maths?: readonly NotesMath[]
  className?: string
  style?: React.CSSProperties
  placeholder?: string
  label?: string
  readOnly?: boolean
  /** Hide the mini rich-formatting toolbar (e.g. for compact read-only previews) */
  hideToolbar?: boolean
  onChange?: (text: string) => void
  onBlur?: () => void
}) {
  const ref = useRef<HTMLDivElement>(null)
  const [formats, setFormats] = useState<ActiveFormats>({
    bold: false,
    italic: false,
    underline: false,
    bullet: false,
  })

  const refreshFormats = useCallback(() => {
    if (ref.current) setFormats(readActiveFormats(ref.current))
  }, [])

  // Only re-populate DOM when external text or equations diverge from what the box currently holds
  useEffect(() => {
    const box = ref.current
    if (!box) return
    const drawn = box.querySelectorAll('.notes-eq').length
    const due = notesSegments(text, maths)
      .flat()
      .filter((s) => typeof s !== 'string').length
    if (serializeRichNotes(box) !== text || drawn !== due) {
      fillRichNotes(box, text, maths)
    }
  }, [text, maths])

  const emitChange = useCallback(() => {
    const box = ref.current
    if (!box) return
    refreshFormats()
    onChange?.(serializeRichNotes(box))
  }, [onChange, refreshFormats])

  const applyFormat = (cmd: 'bold' | 'italic' | 'underline' | 'bullet') => {
    const box = ref.current
    if (!box || readOnly) return
    box.focus()
    const changed = cmd === 'bullet' ? toggleNotesBullets(box) : toggleInlineFormat(box, cmd)
    if (changed) emitChange()
    else refreshFormats()
  }

  const handleKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
    if (readOnly) return
    const mod = e.ctrlKey || e.metaKey
    if (!mod || e.altKey) return
    const key = e.key.toLowerCase()
    if (!e.shiftKey && key === 'b') {
      e.preventDefault()
      applyFormat('bold')
    } else if (!e.shiftKey && key === 'i') {
      e.preventDefault()
      applyFormat('italic')
    } else if (!e.shiftKey && key === 'u') {
      e.preventDefault()
      applyFormat('underline')
    } else if (e.shiftKey && key === '8') {
      e.preventDefault()
      applyFormat('bullet')
    }
  }

  const showBar = !readOnly && !hideToolbar

  const editor = (
    <div
      ref={ref}
      className={`notes-rich${showBar ? ' notes-rich-editor' : ''}${!showBar && className ? ` ${className}` : ''}`}
      style={!showBar ? style : undefined}
      role="textbox"
      aria-multiline="true"
      aria-label={label}
      data-placeholder={placeholder}
      contentEditable={readOnly ? false : true}
      suppressContentEditableWarning
      spellCheck={true}
      onInput={emitChange}
      onKeyDown={handleKeyDown}
      onKeyUp={refreshFormats}
      onMouseUp={refreshFormats}
      onBlur={onBlur}
    />
  )

  if (!showBar) return editor

  return (
    <div className={`notes-rich-wrap${className ? ` ${className}` : ''}`} style={style}>
      <div className="notes-rich-bar" role="toolbar" aria-label="Notes formatting">
        <button
          type="button"
          className={`notes-rich-btn${formats.bold ? ' active' : ''}`}
          aria-label="Bold"
          aria-pressed={formats.bold}
          title="Bold (Ctrl+B)"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => applyFormat('bold')}
        >
          B
        </button>
        <button
          type="button"
          className={`notes-rich-btn${formats.italic ? ' active' : ''}`}
          aria-label="Italic"
          aria-pressed={formats.italic}
          title="Italic (Ctrl+I)"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => applyFormat('italic')}
        >
          <em>I</em>
        </button>
        <button
          type="button"
          className={`notes-rich-btn${formats.underline ? ' active' : ''}`}
          aria-label="Underline"
          aria-pressed={formats.underline}
          title="Underline (Ctrl+U)"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => applyFormat('underline')}
        >
          <u>U</u>
        </button>
        <button
          type="button"
          className={`notes-rich-btn${formats.bullet ? ' active' : ''}`}
          aria-label="Bullets"
          aria-pressed={formats.bullet}
          title="Bullets (Ctrl+Shift+8)"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => applyFormat('bullet')}
        >
          •
        </button>
      </div>
      {editor}
    </div>
  )
}
