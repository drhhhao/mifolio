import { forwardRef, useEffect, useImperativeHandle, useRef } from 'react'
import { Annotation, Compartment, EditorState, StateEffect, StateField } from '@codemirror/state'
import {
  Decoration,
  EditorView,
  WidgetType,
  keymap,
  lineNumbers,
  highlightActiveLine,
  drawSelection,
  dropCursor,
  rectangularSelection,
  crosshairCursor,
  highlightSpecialChars,
  highlightActiveLineGutter,
  type DecorationSet,
} from '@codemirror/view'
import {
  defaultKeymap,
  history,
  historyKeymap,
  indentWithTab,
  redo,
  redoDepth,
  undo,
  undoDepth,
} from '@codemirror/commands'
import {
  HighlightStyle,
  bracketMatching,
  indentOnInput,
  syntaxHighlighting,
} from '@codemirror/language'
import { closeBrackets, closeBracketsKeymap } from '@codemirror/autocomplete'
import { json } from '@codemirror/lang-json'
import { tags } from '@lezer/highlight'
import { diffBlockSnapshots, type FindTarget } from '@mifolio/ui'
import type { TextMode } from '../../shared/text-mode'
import { buildFindTarget, findHighlight } from './plain-find'

/** Marks the load dispatch so replacing the buffer is not read back as a user edit */
const Loaded = Annotation.define<boolean>()

interface CmExternalReviewData {
  ranges: Array<[number, number]>
  deletions: Array<{ pos: number; text: string }>
}

const setExternalReviewEffect = StateEffect.define<CmExternalReviewData | null>()

class DeletedTextWidget extends WidgetType {
  constructor(readonly text: string) {
    super()
  }
  eq(other: DeletedTextWidget) {
    return other.text === this.text
  }
  toDOM() {
    const span = document.createElement('span')
    span.className = 'ext-ai-del'
    span.setAttribute('aria-hidden', 'true')
    span.textContent = this.text
    return span
  }
  ignoreEvent() {
    return true
  }
}

const extChangeMark = Decoration.mark({ class: 'ext-ai-change' })

const externalReviewField = StateField.define<DecorationSet>({
  create: () => Decoration.none,
  update(set, tr) {
    let next = set.map(tr.changes)
    for (const effect of tr.effects) {
      if (effect.is(setExternalReviewEffect)) {
        if (!effect.value) return Decoration.none
        const items = [
          ...effect.value.ranges
            .filter(([a, b]) => b > a)
            .map(([a, b]) => extChangeMark.range(a, b)),
          ...effect.value.deletions.map((d) =>
            Decoration.widget({
              widget: new DeletedTextWidget(d.text),
              side: -1,
            }).range(d.pos),
          ),
        ]
        next = Decoration.set(items, true)
      }
    }
    return next
  },
  provide: (f) => EditorView.decorations.from(f),
})

function computeCmExternalReview(
  beforeText: string,
  afterText: string,
): CmExternalReviewData | null {
  const beforeLines = beforeText.split('\n')
  const afterLines = afterText.split('\n')
  const diff = diffBlockSnapshots(
    beforeLines.map((text) => ({ text })),
    afterLines.map((text) => ({ text })),
  )
  if (!diff.hasChanges) return null
  const lineStarts: number[] = []
  let offset = 0
  for (const line of afterLines) {
    lineStarts.push(offset)
    offset += line.length + 1
  }
  const ranges: Array<[number, number]> = []
  const deletions: Array<{ pos: number; text: string }> = []
  for (const change of diff.blockChanges) {
    const start = lineStarts[change.afterIndex] ?? 0
    for (const r of change.addedRanges) {
      ranges.push([start + r.from, start + r.to])
    }
    for (const d of change.deletions) {
      deletions.push({ pos: start + d.offset, text: d.text })
    }
  }
  for (const removed of diff.removedBlocks) {
    const pos =
      removed.beforeAfterIndex < lineStarts.length
        ? lineStarts[removed.beforeAfterIndex]!
        : afterText.length
    for (const text of removed.texts) {
      deletions.push({ pos, text })
    }
  }
  return ranges.length > 0 || deletions.length > 0 ? { ranges, deletions } : null
}

export interface PlainTextEditorHandle {
  /** replace the buffer without marking the document dirty (the initial file load) */
  setDoc(text: string): void
  setExternalReview(baselineText: string): boolean
  clearExternalReview(): void
  focus(): void
  undo(): boolean
  redo(): boolean
  canUndo(): boolean
  canRedo(): boolean
  findTarget(): FindTarget | null
}

interface Props {
  initialText: string
  mode: Extract<TextMode, 'plain' | 'json'>
  onChange: (text: string) => void
  className?: string
  spellcheck: boolean
}

/** Colors come from the app's v3 tokens so the source view follows light/dark themes */
const highlight = HighlightStyle.define([
  { tag: tags.propertyName, color: 'var(--md-cm-key)' },
  { tag: tags.string, color: 'var(--md-cm-str)' },
  { tag: tags.number, color: 'var(--md-cm-num)' },
  { tag: tags.bool, color: 'var(--md-cm-bool)' },
  { tag: tags.null, color: 'var(--md-cm-punct)' },
  { tag: tags.bracket, color: 'var(--md-cm-punct)' },
  { tag: tags.punctuation, color: 'var(--md-cm-punct)' },
  { tag: tags.comment, color: 'var(--md-cm-comment)' },
  { tag: tags.invalid, color: 'var(--color-error)' },
])

const theme = EditorView.theme({
  '&': { height: '100%', backgroundColor: 'var(--md-cm-bg)', color: 'var(--text-primary)' },
  '.cm-scroller': {
    fontFamily: 'var(--font-mono)',
    fontSize: '13px',
    lineHeight: '1.6',
  },
  '.cm-content': { caretColor: 'var(--text-primary)' },
  '.cm-cursor, .cm-dropCursor': { borderLeftColor: 'var(--text-primary)' },
  '&.cm-focused > .cm-scroller > .cm-selectionLayer .cm-selectionBackground, .cm-selectionBackground':
    { backgroundColor: 'var(--accent-soft)' },
  '.cm-activeLine': { backgroundColor: 'var(--hover)' },
  '.cm-gutters': {
    backgroundColor: 'var(--md-cm-gutter)',
    color: 'var(--text-tertiary)',
    borderRight: '1px solid var(--border-subtle)',
    fontVariantNumeric: 'tabular-nums',
  },
  '.cm-activeLineGutter': { backgroundColor: 'var(--hover)', color: 'var(--text-secondary)' },
})

function extensionsFor(mode: Props['mode']) {
  return [
    lineNumbers(),
    highlightActiveLineGutter(),
    highlightSpecialChars(),
    history(),
    drawSelection(),
    dropCursor(),
    indentOnInput(),
    syntaxHighlighting(highlight),
    bracketMatching(),
    closeBrackets(),
    rectangularSelection(),
    crosshairCursor(),
    highlightActiveLine(),
    keymap.of([...closeBracketsKeymap, ...defaultKeymap, ...historyKeymap, indentWithTab]),
    // JSON gets its own grammar; plain text gets none, so there is nothing to
    // mistake ordinary prose for code
    ...(mode === 'json' ? [json()] : []),
    findHighlight,
    theme,
    EditorView.lineWrapping,
  ]
}

export const PlainTextEditor = forwardRef<PlainTextEditorHandle, Props>(function PlainTextEditor(
  { initialText, mode, onChange, className, spellcheck },
  ref,
) {
  const hostRef = useRef<HTMLDivElement>(null)
  const viewRef = useRef<EditorView | null>(null)
  const spellRef = useRef<Compartment | null>(null)
  const findTargetRef = useRef<FindTarget | null>(null)
  const onChangeRef = useRef(onChange)
  onChangeRef.current = onChange

  useEffect(() => {
    const host = hostRef.current
    if (!host) return
    const listeners = new Set<() => void>()
    // spellcheck is a live preference, so it lives in a compartment rather
    // than in the extension set that identifies this editor
    const spellCompartment = new Compartment()
    const view = new EditorView({
      parent: host,
      state: EditorState.create({
        doc: initialText,
        extensions: [
          ...extensionsFor(mode),
          externalReviewField,
          spellCompartment.of(EditorView.contentAttributes.of({ spellcheck: String(spellcheck) })),
          EditorView.updateListener.of((update) => {
            // the load dispatch must not read back as a user edit
            if (update.transactions.some((tr) => tr.annotation(Loaded))) return
            if (!update.docChanged) return
            onChangeRef.current(view.state.doc.toString())
            for (const listener of listeners) listener()
          }),
        ],
      }),
    })
    viewRef.current = view
    spellRef.current = spellCompartment
    findTargetRef.current = buildFindTarget(view, (listener) => {
      listeners.add(listener)
      return () => listeners.delete(listener)
    })
    return () => {
      view.destroy()
      viewRef.current = null
      spellRef.current = null
      findTargetRef.current = null
    }
    // the buffer is seeded once; later external replacements go through setDoc
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mode])

  useEffect(() => {
    const view = viewRef.current
    const compartment = spellRef.current
    if (!view || !compartment) return
    view.dispatch({
      effects: compartment.reconfigure(
        EditorView.contentAttributes.of({ spellcheck: String(spellcheck) }),
      ),
    })
  }, [spellcheck])

  useImperativeHandle(ref, () => ({
    setDoc(text) {
      const view = viewRef.current
      if (!view || view.state.doc.toString() === text) return
      const scrollTop = view.scrollDOM.scrollTop
      const sel = view.state.selection.main
      const nextAnchor = Math.min(sel.anchor, text.length)
      const nextHead = Math.min(sel.head, text.length)
      view.dispatch({
        changes: { from: 0, to: view.state.doc.length, insert: text },
        selection: { anchor: nextAnchor, head: nextHead },
        annotations: Loaded.of(true),
      })
      requestAnimationFrame(() => {
        if (viewRef.current) viewRef.current.scrollDOM.scrollTop = scrollTop
      })
    },
    setExternalReview(baselineText) {
      const view = viewRef.current
      if (!view) return false
      const payload = computeCmExternalReview(baselineText, view.state.doc.toString())
      view.dispatch({
        effects: setExternalReviewEffect.of(payload),
        annotations: Loaded.of(true),
      })
      return payload !== null
    },
    clearExternalReview() {
      const view = viewRef.current
      if (!view) return
      view.dispatch({
        effects: setExternalReviewEffect.of(null),
        annotations: Loaded.of(true),
      })
    },
    focus: () => viewRef.current?.focus(),
    undo: () => (viewRef.current ? undo(viewRef.current) : false),
    redo: () => (viewRef.current ? redo(viewRef.current) : false),
    canUndo: () => (viewRef.current ? undoDepth(viewRef.current.state) > 0 : false),
    canRedo: () => (viewRef.current ? redoDepth(viewRef.current.state) > 0 : false),
    findTarget: () => findTargetRef.current,
  }))

  return <div ref={hostRef} className={className} />
})
