import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type CSSProperties,
  type KeyboardEvent as ReactKeyboardEvent,
  type PointerEvent as ReactPointerEvent,
} from 'react'
import type { Editor } from '@tiptap/core'
import { EditorState, TextSelection, type Transaction } from '@tiptap/pm/state'
import { EditorView } from '@tiptap/pm/view'
import './EditableSplitPane.css'

/** Metadata key tagging transactions synced between the primary and split views. */
export const SPLIT_SYNC_META = 'editableSplitSync'

export interface EditableSplitPaneProps {
  /** Primary Tiptap editor instance whose ProseMirror document is mirrored and edited live. */
  primaryEditor: Editor | null
  /** Close handler for the split pane. */
  onClose: () => void
  /** Header title shown in the split pane bar (default: "Split View"). */
  label?: string
  /** Tooltip / aria-label for the close button (default: "Remove Split"). */
  closeLabel?: string
  /** Optional zoom wrapper class matching the primary document canvas. */
  docZoomClass?: string
  /** Optional inline zoom style matching the primary document canvas. */
  docZoomStyle?: CSSProperties
  /** Initial height of the bottom split pane in pixels (default: 260). */
  initialHeightPx?: number
  /** Minimum height in pixels when dragging the horizontal divider (default: 120). */
  minHeightPx?: number
  /** Maximum height in pixels when dragging the horizontal divider (default: 720). */
  maxHeightPx?: number
  /** Whether the bottom pane accepts edits (respects protected / read-only mode; default: true). */
  editable?: boolean
  /** Optional callback fired whenever the pane height changes via drag or keyboard. */
  onHeightChange?: (heightPx: number) => void
  /** Optional callback receiving the live secondary ProseMirror EditorView on mount/unmount. */
  onSplitViewReady?: (view: EditorView | null) => void
  /** Optional HTML fallback mode when no ProseMirror editor is passed. */
  fallbackHtml?: string
  /** Optional HTML change callback when operating in HTML fallback mode. */
  onFallbackHtmlChange?: (html: string) => void
  /** Notifies parent wrapper while dragging the divider so drawer height transitions pause. */
  onDraggingChange?: (dragging: boolean) => void
}

/** Clamp split height between configured minimum and maximum bounds. */
export function clampSplitHeight(
  heightPx: number,
  minHeightPx: number,
  maxHeightPx: number,
): number {
  const safeMax = Math.max(minHeightPx, maxHeightPx)
  return Math.max(minHeightPx, Math.min(safeMax, Math.round(heightPx)))
}

/**
 * Apply a source transaction's steps onto a target ProseMirror EditorView,
 * preserving the target view's selection and scroll position wherever possible.
 */
function syncStepsToView(targetView: EditorView, sourceTr: Transaction): void {
  const targetTr = targetView.state.tr
  targetTr.setMeta(SPLIT_SYNC_META, true)
  let replayed = true
  for (const step of sourceTr.steps) {
    const result = targetTr.maybeStep(step)
    if (result.failed) {
      replayed = false
      break
    }
  }
  if (!replayed) {
    // Fallback when plugin-generated steps diverge: replace body content wholesale
    const fallbackTr = targetView.state.tr
    fallbackTr.setMeta(SPLIT_SYNC_META, true)
    fallbackTr.replaceWith(0, fallbackTr.doc.content.size, sourceTr.doc.content)
    const clampedPos = Math.min(targetView.state.selection.from, fallbackTr.doc.content.size)
    try {
      fallbackTr.setSelection(TextSelection.near(fallbackTr.doc.resolve(clampedPos)))
    } catch {
      /* keep default selection */
    }
    targetView.dispatch(fallbackTr)
    return
  }
  if (targetTr.docChanged) {
    targetView.dispatch(targetTr)
  }
}

/**
 * Live dual-editable Split View pane for Docs.
 *
 * Mounts an independent ProseMirror EditorView sharing the primary editor's
 * schema with bidirectional step propagation, an independent scroll viewport,
 * and a draggable horizontal divider bar.
 */
export function EditableSplitPane({
  primaryEditor,
  onClose,
  label = 'Split View',
  closeLabel = 'Remove Split',
  docZoomClass = '',
  docZoomStyle,
  initialHeightPx = 260,
  minHeightPx = 120,
  maxHeightPx = 720,
  editable = true,
  onHeightChange,
  onSplitViewReady,
  fallbackHtml,
  onFallbackHtmlChange,
  onDraggingChange,
}: EditableSplitPaneProps) {
  const [heightPx, setHeightPx] = useState(() =>
    clampSplitHeight(initialHeightPx, minHeightPx, maxHeightPx),
  )
  const [dragging, setDragging] = useState(false)
  useEffect(() => {
    onDraggingChange?.(dragging)
  }, [dragging, onDraggingChange])
  const hostRef = useRef<HTMLDivElement>(null)
  const scrollRef = useRef<HTMLDivElement>(null)
  const splitViewRef = useRef<EditorView | null>(null)
  const isSyncingRef = useRef(false)
  const editableRef = useRef(editable)
  editableRef.current = editable

  // Drag state stored in refs so pointermove handlers stay smooth without re-binding
  const dragStartYRef = useRef(0)
  const dragStartHeightRef = useRef(heightPx)
  const activePointerIdRef = useRef<number | null>(null)

  const commitHeight = useCallback(
    (nextPx: number) => {
      const parentHeight =
        hostRef.current?.closest('.editable-split-pane')?.parentElement?.clientHeight
      const dynamicMax =
        parentHeight && parentHeight > minHeightPx
          ? Math.min(maxHeightPx, Math.floor(parentHeight * 0.8))
          : maxHeightPx
      const clamped = clampSplitHeight(nextPx, minHeightPx, dynamicMax)
      setHeightPx(clamped)
      onHeightChange?.(clamped)
    },
    [minHeightPx, maxHeightPx, onHeightChange],
  )

  // Mount secondary live ProseMirror EditorView when a primary Editor is present
  useEffect(() => {
    const mount = hostRef.current
    if (!mount || !primaryEditor || primaryEditor.isDestroyed) return

    const initialState = EditorState.create({
      doc: primaryEditor.state.doc,
      schema: primaryEditor.state.schema,
    })

    const view = new EditorView(mount, {
      state: initialState,
      editable: () => editableRef.current && primaryEditor.isEditable,
      attributes: {
        class: 'doc-page ProseMirror split-doc',
        'aria-label': label,
      },
      dispatchTransaction: (tr: Transaction) => {
        const nextState = view.state.apply(tr)
        view.updateState(nextState)

        if (!tr.docChanged || tr.getMeta(SPLIT_SYNC_META) || isSyncingRef.current) return
        if (primaryEditor.isDestroyed) return

        isSyncingRef.current = true
        try {
          syncStepsToView(primaryEditor.view, tr)
        } finally {
          isSyncingRef.current = false
        }
      },
    })

    splitViewRef.current = view
    onSplitViewReady?.(view)

    const onPrimaryTransaction = ({ transaction }: { transaction: Transaction }) => {
      if (!transaction.docChanged || transaction.getMeta(SPLIT_SYNC_META) || isSyncingRef.current) {
        return
      }
      if (view.isDestroyed) return
      isSyncingRef.current = true
      try {
        syncStepsToView(view, transaction)
      } finally {
        isSyncingRef.current = false
      }
    }

    primaryEditor.on('transaction', onPrimaryTransaction)

    return () => {
      primaryEditor.off('transaction', onPrimaryTransaction)
      onSplitViewReady?.(null)
      splitViewRef.current = null
      view.destroy()
    }
  }, [primaryEditor, label, onSplitViewReady])

  // Refresh secondary view editable prop when `editable` changes
  useEffect(() => {
    const view = splitViewRef.current
    if (!view || view.isDestroyed) return
    view.setProps({
      editable: () => editableRef.current && (primaryEditor?.isEditable ?? false),
    })
  }, [editable, primaryEditor])

  const onDividerPointerDown = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return
    e.preventDefault()
    activePointerIdRef.current = e.pointerId
    dragStartYRef.current = e.clientY
    dragStartHeightRef.current = heightPx
    setDragging(true)
    e.currentTarget.setPointerCapture?.(e.pointerId)
  }

  const onDividerPointerMove = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (activePointerIdRef.current !== e.pointerId) return
    // Dragging the horizontal bar upward increases the bottom pane height
    const deltaY = dragStartYRef.current - e.clientY
    commitHeight(dragStartHeightRef.current + deltaY)
  }

  const endDividerDrag = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (activePointerIdRef.current !== e.pointerId) return
    activePointerIdRef.current = null
    setDragging(false)
    if (e.currentTarget.hasPointerCapture?.(e.pointerId)) {
      e.currentTarget.releasePointerCapture(e.pointerId)
    }
  }

  const onDividerKeyDown = (e: ReactKeyboardEvent<HTMLDivElement>) => {
    const step = e.shiftKey ? 40 : 16
    if (e.key === 'ArrowUp') {
      e.preventDefault()
      commitHeight(heightPx + step)
    } else if (e.key === 'ArrowDown') {
      e.preventDefault()
      commitHeight(heightPx - step)
    }
  }

  const zoomClassClean = docZoomClass.replace(' multipage', '').trim()

  return (
    <section
      className="editable-split-pane split-pane"
      style={{ height: `${heightPx}px` }}
      aria-label={label}
    >
      <div
        className={`editable-split-divider${dragging ? ' dragging' : ''}`}
        role="separator"
        aria-orientation="horizontal"
        aria-label="Resize split view"
        aria-valuemin={minHeightPx}
        aria-valuemax={maxHeightPx}
        aria-valuenow={heightPx}
        tabIndex={0}
        onPointerDown={onDividerPointerDown}
        onPointerMove={onDividerPointerMove}
        onPointerUp={endDividerDrag}
        onPointerCancel={endDividerDrag}
        onKeyDown={onDividerKeyDown}
      >
        <span className="editable-split-grip" aria-hidden="true" />
      </div>

      <div className="editable-split-bar split-pane-bar">
        <div className="editable-split-bar-left">
          <span>{label}</span>
          <span className="editable-split-badge">{editable ? 'Editable' : 'Read-only'}</span>
        </div>
        <button
          type="button"
          className="editable-split-close split-pane-close"
          data-tip={closeLabel}
          aria-label={closeLabel}
          onClick={onClose}
        >
          ×
        </button>
      </div>

      <div className="editable-split-scroll split-pane-scroll" ref={scrollRef}>
        <div className={zoomClassClean || undefined} style={docZoomStyle}>
          <div className="page-wrap">
            {primaryEditor ? (
              <div className="editable-split-host" ref={hostRef} />
            ) : (
              <div
                className="doc-page ProseMirror split-doc editable-split-host"
                contentEditable={editable}
                suppressContentEditableWarning
                dangerouslySetInnerHTML={{ __html: fallbackHtml ?? '' }}
                onInput={(e) => onFallbackHtmlChange?.(e.currentTarget.innerHTML)}
              />
            )}
          </div>
        </div>
      </div>
    </section>
  )
}
