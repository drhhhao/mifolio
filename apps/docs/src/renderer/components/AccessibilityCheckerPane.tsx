import { useRef, useState, type KeyboardEvent as ReactKeyboardEvent } from 'react'
import type { A11yIssue } from '../editor/a11y-checker'
import { MotionChevron, SmoothCollapse } from './motion-helpers'
import './AccessibilityCheckerPane.css'

export interface AccessibilityCheckerPaneProps {
  /** Issues produced by checkDocumentAccessibility(editor.state.doc). */
  issues: A11yIssue[]
  /** Currently focused issue id (highlighted in the list). */
  activeIssueId?: string | null
  /** Whether quick-fix buttons are enabled (false in read-only/protected docs). */
  canEdit?: boolean
  /** 1-click jump to the issue's ProseMirror node position. */
  onSelectPos: (pos: number, issue: A11yIssue) => void
  /** Apply a quick-fix action (customValue is passed for inline alt-text / link-text edits). */
  onQuickFix?: (issue: A11yIssue, customValue?: string) => void
  /** Trigger an immediate re-scan of the document. */
  onRefresh?: () => void
  /** Close the Accessibility Checker pane. */
  onClose: () => void
}

function needsInlineTextPrompt(issue: A11yIssue): boolean {
  return issue.quickFix?.kind === 'set-alt-text' || issue.quickFix?.kind === 'edit-link-text'
}

/**
 * Word-style Accessibility Checker side pane showing grouped Errors and
 * Warnings with 1-click jump-to-node and quick-fix actions.
 */
export function AccessibilityCheckerPane({
  issues,
  activeIssueId = null,
  canEdit = true,
  onSelectPos,
  onQuickFix,
  onRefresh,
  onClose,
}: AccessibilityCheckerPaneProps) {
  const [errorsOpen, setErrorsOpen] = useState(true)
  const [warningsOpen, setWarningsOpen] = useState(true)
  const [editingId, setEditingId] = useState<string | null>(null)
  const [draftValue, setDraftValue] = useState('')
  const [refreshSpin, setRefreshSpin] = useState(false)
  const spinTimerRef = useRef<number | null>(null)

  const handleRefresh = () => {
    if (!onRefresh) return
    setRefreshSpin(false)
    if (spinTimerRef.current !== null) window.clearTimeout(spinTimerRef.current)
    requestAnimationFrame(() => {
      setRefreshSpin(true)
      spinTimerRef.current = window.setTimeout(() => setRefreshSpin(false), 380)
    })
    onRefresh()
  }

  const errors = issues.filter((i) => i.severity === 'error')
  const warnings = issues.filter((i) => i.severity === 'warning')

  const startInlineEdit = (issue: A11yIssue) => {
    setEditingId(issue.id)
    setDraftValue(issue.quickFix?.suggestedValue ?? '')
  }

  const submitInlineEdit = (issue: A11yIssue) => {
    const trimmed = draftValue.trim()
    if (!trimmed) return
    onQuickFix?.(issue, trimmed)
    setEditingId(null)
    setDraftValue('')
  }

  const renderIssueCard = (issue: A11yIssue) => {
    const isActive = activeIssueId === issue.id
    const isEditing = editingId === issue.id

    const onKeyDown = (ev: ReactKeyboardEvent<HTMLDivElement>) => {
      if (ev.target !== ev.currentTarget) return
      if (ev.key === 'Enter' || ev.key === ' ') {
        ev.preventDefault()
        onSelectPos(issue.pos, issue)
      }
    }

    return (
      <div
        key={issue.id}
        className={`a11y-card severity-${issue.severity}${isActive ? ' active' : ''}`}
        data-a11y-rule={issue.ruleId}
        data-a11y-id={issue.id}
        role="button"
        tabIndex={0}
        onClick={() => onSelectPos(issue.pos, issue)}
        onKeyDown={onKeyDown}
      >
        <div className="a11y-card-head">
          <span className="a11y-card-title">{issue.title}</span>
          <span className="a11y-card-cat">{issue.category}</span>
        </div>
        <div className="a11y-card-detail">{issue.detail}</div>
        {issue.excerpt && <div className="a11y-card-excerpt">{issue.excerpt}</div>}

        {issue.quickFix && onQuickFix && !isEditing && (
          <div className="a11y-card-actions">
            <button
              type="button"
              className="a11y-fix-btn"
              disabled={!canEdit}
              onClick={(ev) => {
                ev.stopPropagation()
                if (needsInlineTextPrompt(issue)) {
                  startInlineEdit(issue)
                } else {
                  onQuickFix(issue)
                }
              }}
            >
              {issue.quickFix.label}
            </button>
          </div>
        )}

        {isEditing && (
          <form
            className="a11y-inline-form"
            onClick={(ev) => ev.stopPropagation()}
            onSubmit={(ev) => {
              ev.preventDefault()
              submitInlineEdit(issue)
            }}
          >
            <input
              type="text"
              className="a11y-inline-input"
              aria-label={issue.quickFix?.label ?? 'Value'}
              placeholder={
                issue.quickFix?.kind === 'set-alt-text'
                  ? 'Describe this object...'
                  : 'Descriptive link text...'
              }
              value={draftValue}
              autoFocus
              onChange={(ev) => setDraftValue(ev.target.value)}
            />
            <button type="submit" className="a11y-fix-btn" disabled={!draftValue.trim()}>
              Apply
            </button>
            <button
              type="button"
              className="a11y-fix-btn"
              onClick={() => {
                setEditingId(null)
                setDraftValue('')
              }}
            >
              Cancel
            </button>
          </form>
        )}
      </div>
    )
  }

  return (
    <aside className="a11y-pane" aria-label="Accessibility Checker">
      <div className="a11y-pane-head">
        <span className="a11y-pane-title">Accessibility</span>
        <div className="a11y-pane-actions">
          {onRefresh && (
            <button
              type="button"
              className={`a11y-icon-btn a11y-refresh-btn${refreshSpin ? ' is-spinning' : ''}`}
              title="Re-check document"
              aria-label="Re-check document"
              onClick={handleRefresh}
            >
              <span className="a11y-refresh-glyph" aria-hidden="true">
                ↻
              </span>
            </button>
          )}
          <button
            type="button"
            className="a11y-icon-btn"
            title="Close"
            aria-label="Close"
            onClick={onClose}
          >
            ✕
          </button>
        </div>
      </div>

      <div className="a11y-summary">
        {issues.length === 0 ? (
          <span className="a11y-pill a11y-pill-ok">✓ No issues</span>
        ) : (
          <>
            <span className="a11y-pill a11y-pill-error" data-a11y-errors={errors.length}>
              Errors: {errors.length}
            </span>
            <span className="a11y-pill a11y-pill-warning" data-a11y-warnings={warnings.length}>
              Warnings: {warnings.length}
            </span>
          </>
        )}
      </div>

      <div className="a11y-body">
        {issues.length === 0 && (
          <div className="a11y-empty">
            <div className="a11y-empty-title">No accessibility issues found</div>
            <div className="a11y-empty-sub">
              Images, headings, contrast, tables, and links meet offline WCAG checks.
            </div>
          </div>
        )}

        {errors.length > 0 && (
          <section className="a11y-group" aria-label="Errors">
            <button
              type="button"
              className="a11y-group-toggle"
              aria-expanded={errorsOpen}
              onClick={() => setErrorsOpen((v) => !v)}
            >
              <span className="a11y-group-label">
                <MotionChevron open={errorsOpen} size={11} />
                <span>Errors</span>
              </span>
              <span className="a11y-group-count">{errors.length}</span>
            </button>
            <SmoothCollapse open={errorsOpen} innerClassName="a11y-group-list">
              {errors.map(renderIssueCard)}
            </SmoothCollapse>
          </section>
        )}

        {warnings.length > 0 && (
          <section className="a11y-group" aria-label="Warnings">
            <button
              type="button"
              className="a11y-group-toggle"
              aria-expanded={warningsOpen}
              onClick={() => setWarningsOpen((v) => !v)}
            >
              <span className="a11y-group-label">
                <MotionChevron open={warningsOpen} size={11} />
                <span>Warnings</span>
              </span>
              <span className="a11y-group-count">{warnings.length}</span>
            </button>
            <SmoothCollapse open={warningsOpen} innerClassName="a11y-group-list">
              {warnings.map(renderIssueCard)}
            </SmoothCollapse>
          </section>
        )}
      </div>
    </aside>
  )
}
