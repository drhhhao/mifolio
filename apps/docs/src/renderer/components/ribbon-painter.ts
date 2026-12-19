import type { Editor } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import type { Mark, Node as PMNode, ResolvedPos } from '@tiptap/pm/model'
import { AllSelection } from '@tiptap/pm/state'
import type { DocDefaults, StyleInfo } from '@genoffice/docx-engine'
import { wordUnitAt } from '../editor/word-range'

/** Format-painter (Home > Format Painter) state machine, extracted from Ribbon.tsx. */
export interface PainterFormat {
  marks: Array<{ type: string; attrs: Record<string, unknown> }>
  /** source paragraph's node type + formatting attrs (null when character-only or not in a paintable block) */
  block: { type: string; attrs: Record<string, unknown> } | null
  /** true when paragraph formatting travels with the brush (collapsed caret, full paragraph, or multi-paragraph selection); false for a partial in-paragraph selection */
  includeParagraph?: boolean
}

export interface PainterPickupOptions {
  styles?: Map<string, StyleInfo> | null
  docDefaults?: DocDefaults | null
}

export interface PainterState extends PainterFormat {
  /** double-click on the button: stays armed until Esc or another click */
  locked: boolean
}

/** Character-formatting marks the painter transfers; semantic marks (links,
 *  comments, revisions, fields) are neither picked up nor stripped from the target. */
export const PAINTER_MARK_TYPES = ['bold', 'italic', 'underline', 'strike', 'docTextStyle']

/** Paragraph-formatting attrs the painter transfers. Identity/anchor attrs
 *  (docxIndex, bookmarks, comment ranges, revisions, sdtShell…) stay with the target. */
export const PAINTER_PARA_KEYS = [
  'styleId',
  'align',
  'lineSpacing',
  'lineRule',
  'lineRawTwips',
  'snapToGrid',
  'suppressAutoHyphens',
  'mirrorIndents',
  'adjustRightInd',
  'indentLeft',
  'indentRight',
  'indentFirstLine',
  'spaceBefore',
  'spaceAfter',
  'pageBreakBefore',
  'bidi',
  'autoSpace',
  'shadingFill',
  'emptyRunSize',
  'borders',
  'borderLines',
  'tabStops',
]

/** Per-block-type attrs that define the block's identity as formatting (heading level, list numbering) */
export const PAINTER_BLOCK_EXTRA: Record<string, string[]> = {
  docParagraph: [],
  docHeading: ['level'],
  docListItem: ['kind', 'numId', 'ilvl'],
}

/** the word under a painter click: Word brushes the word and its trailing spaces */
export function painterWordRangeAt($pos: ResolvedPos): { from: number; to: number } | null {
  const para = $pos.parent
  if (!para.isTextblock) return null
  const text = para.textBetween(0, para.content.size, '\0', '\0')
  const base = $pos.start()
  const span = wordUnitAt(text, $pos.parentOffset)
  // no word under the pointer: nothing to mark, the paragraph format still applies
  if (!span) return { from: base + $pos.parentOffset, to: base + $pos.parentOffset }
  return { from: base + span.start, to: base + span.end }
}

/** Capture character (and, when Word's paragraph-mark rule applies, paragraph)
 *  formatting from the editor's current selection. */
export function pickUpPainterFormat(editor: Editor, options?: PainterPickupOptions): PainterFormat {
  const { state } = editor
  const { $from, $to, $head, from, to, empty } = state.selection
  // Word picks up the first character's formatting of a range selection; a
  // collapsed caret reads the marks at the caret.
  const picked: Mark[] = []
  if (empty) {
    picked.push(...$head.marks())
  } else {
    let found = false
    state.doc.nodesBetween(from, to, (node) => {
      if (found) return false
      if (node.isText) {
        found = true
        picked.push(...node.marks)
        return false
      }
      return true
    })
  }
  // Paragraph formatting follows Word's paragraph-mark rule: a collapsed caret,
  // a full-paragraph selection, an AllSelection, or a multi-paragraph selection
  // carries paragraph formatting (`includeParagraph: true`). A partial selection
  // within a single paragraph copies character formatting only (`includeParagraph: false`).
  const isAll = state.selection instanceof AllSelection
  const coversWholeParagraph =
    !empty &&
    $from.parent.isTextblock &&
    $from.sameParent($to) &&
    $from.parentOffset === 0 &&
    $to.parentOffset === $to.parent.content.size
  const includeParagraph = empty || isAll || !$from.sameParent($to) || coversWholeParagraph

  const marks = picked
    .filter((m) => PAINTER_MARK_TYPES.includes(m.type.name) && m.type.name !== 'docTextStyle')
    .map((m) => ({ type: m.type.name, attrs: { ...m.attrs } as Record<string, unknown> }))
  const tsMark = picked.find((m) => m.type.name === 'docTextStyle')
  const ts: Record<string, unknown> = { ...(tsMark?.attrs ?? {}) }
  // raw rPr pass-through belongs to the source run; stamping it on foreign
  // runs would smuggle unmodeled properties across the document
  delete ts.rawRPr

  let para: PMNode | null = $from.parent.isTextblock ? $from.parent : null
  if (!para) {
    state.doc.nodesBetween(from, to, (node) => {
      if (para) return false
      if (node.isTextblock) {
        para = node
        return false
      }
      return true
    })
  }

  if (!includeParagraph) {
    // Character-only brush: resolve effective character formatting (direct
    // marks -> character style -> paragraph style -> docDefaults) so the brush
    // reproduces what the source looks like without overwriting target block attrs.
    const styles = options?.styles
    const docDefaults = options?.docDefaults
    const styleDisplayOf = (id: unknown) =>
      typeof id === 'string' && id ? styles?.get(id)?.display : undefined
    const charStyle = styleDisplayOf(tsMark?.attrs.styleId)
    const paraStyle = styleDisplayOf(para?.attrs.styleId)
    for (const t of ['bold', 'italic', 'underline', 'strike'] as const) {
      const styleFlag =
        charStyle?.[t] ??
        paraStyle?.[t] ??
        (t === 'bold' ? docDefaults?.bold : t === 'italic' ? docDefaults?.italic : undefined)
      if (styleFlag && !picked.some((m) => m.type.name === t)) marks.push({ type: t, attrs: {} })
    }
    ts.sizeHalfPoints ??=
      charStyle?.sizeHalfPoints ?? paraStyle?.sizeHalfPoints ?? docDefaults?.sizeHalfPoints ?? null
    ts.color ??= charStyle?.color ?? paraStyle?.color ?? docDefaults?.color ?? null
    ts.fontAscii ??= charStyle?.fontAscii ?? paraStyle?.fontAscii ?? docDefaults?.asciiFont ?? null
    if (ts.font == null) {
      // an empty-EA-theme-slot backfill face is not a document font choice — don't stamp it
      if (charStyle?.font && !charStyle.eaSlotEmpty) ts.font = charStyle.font
      else if (paraStyle?.font && !paraStyle.eaSlotEmpty) ts.font = paraStyle.font
      else if (docDefaults?.eastAsiaFont && !docDefaults.eaSlotEmpty)
        ts.font = docDefaults.eastAsiaFont
    }
    ts.csFont ??= charStyle?.csFont ?? paraStyle?.csFont ?? null
    ts.charSpacingTwips ??= charStyle?.charSpacingTwips ?? paraStyle?.charSpacingTwips ?? null
  }
  if (Object.values(ts).some((v) => v != null)) marks.push({ type: 'docTextStyle', attrs: ts })

  let block: PainterFormat['block'] = null
  const extra = para ? PAINTER_BLOCK_EXTRA[para.type.name] : undefined
  if (includeParagraph && para && extra) {
    const attrs: Record<string, unknown> = {}
    for (const k of [...PAINTER_PARA_KEYS, ...extra]) attrs[k] = para.attrs[k]
    block = { type: para.type.name, attrs }
  }
  return { marks, block, includeParagraph }
}

export function applyPainterFormat(
  editor: Editor,
  fmt: PainterFormat,
  from: number,
  to: number,
  caretAfter: number | null,
): void {
  // Word: every brush stroke is its own undo step, even quick strokes on
  // neighbouring paragraphs that history would otherwise merge into one
  let c = editor
    .chain()
    .focus()
    .command(({ tr }) => {
      closeHistory(tr)
      return true
    })
    .setTextSelection({ from, to })
  if (to > from) {
    // strip only formatting marks, then re-add the picked-up ones: semantic
    // marks on the target (links, comments, revisions) survive the brush
    for (const t of PAINTER_MARK_TYPES) c = c.unsetMark(t)
    for (const m of fmt.marks) c = c.setMark(m.type, m.attrs)
  }
  c = c.command(({ tr }) => {
    const block = fmt.includeParagraph === false ? null : fmt.block
    if (!block) return true
    const type = editor.schema.nodes[block.type]
    if (!type) return true
    const sel = tr.selection
    const jobs: Array<{ pos: number; attrs: Record<string, unknown> }> = []
    tr.doc.nodesBetween(sel.from, sel.to, (node, pos) => {
      if (!(node.type.name in PAINTER_BLOCK_EXTRA)) return true
      // keep the target's identity attrs, overwrite every formatting attr
      // (explicit nulls in block.attrs reset what the source didn't set)
      jobs.push({ pos, attrs: { ...node.attrs, ...block.attrs } })
      return false
    })
    for (const job of jobs) tr.setNodeMarkup(job.pos, type, job.attrs)
    return true
  })
  if (caretAfter != null) c = c.setTextSelection(caretAfter)
  c.run()
}
