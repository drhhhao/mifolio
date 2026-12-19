import { useEffect, useRef, useState } from 'react'

import {
  createEvaluateSession,
  type EvaluateFormulaResolver,
  type EvaluateSession,
  type EvaluateSessionSnapshot,
} from './evaluate-formula'
import { useModalDialog } from './modal-dialog'
import './EvaluateFormulaDialog.css'

export interface EvaluateFormulaDialogProps {
  readonly formula: string
  readonly cellRef: string
  readonly resolver: EvaluateFormulaResolver
  readonly onClose: () => void
}

/// Excel-style Evaluate Formula debugger dialog: displays the current formula
/// with the next sub-expression underlined, plus Evaluate, Step In, Step Out,
/// Restart, and Close actions.
export function EvaluateFormulaDialog({
  formula,
  cellRef,
  resolver,
  onClose,
}: EvaluateFormulaDialogProps): React.JSX.Element {
  const sessionRef = useRef<EvaluateSession | null>(null)
  const [state, setState] = useState<EvaluateSessionSnapshot>(() => {
    const session = createEvaluateSession(formula, cellRef, resolver)
    sessionRef.current = session
    return session.snapshot()
  })

  useEffect(() => {
    const session = createEvaluateSession(formula, cellRef, resolver)
    sessionRef.current = session
    setState(session.snapshot())
  }, [formula, cellRef, resolver])

  const modal = useModalDialog(onClose)
  const { activeFrame, stackDepth, breadcrumbs } = state
  const { expression, underlineStart, underlineEnd, canStepIn, stepInRef, done } = activeFrame

  const before = expression.slice(0, underlineStart)
  const target = expression.slice(underlineStart, underlineEnd)
  const after = expression.slice(underlineEnd)

  const handleEvaluate = (): void => {
    const session = sessionRef.current
    if (!session) return
    setState(done ? session.restart() : session.evaluate())
  }

  const handleStepIn = (): void => {
    const session = sessionRef.current
    if (!session) return
    setState(session.stepIn())
  }

  const handleStepOut = (): void => {
    const session = sessionRef.current
    if (!session) return
    setState(session.stepOut())
  }

  const handleRestart = (): void => {
    const session = sessionRef.current
    if (!session) return
    setState(session.restart())
  }

  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog evaluate-formula-dialog"
        role="dialog"
        {...modal}
        aria-label="Evaluate Formula"
        data-testid="evaluate-formula-dialog"
        onClick={(event) => event.stopPropagation()}
        onKeyDown={(event) => {
          if (event.key === 'Enter' && !event.shiftKey) {
            event.preventDefault()
            handleEvaluate()
          }
        }}
      >
        <header>Evaluate Formula</header>
        <section className="dialog-body">
          <div className="evaluate-formula-ref-row">
            <span className="evaluate-formula-label">Reference:</span>
            <div className="evaluate-formula-breadcrumbs" data-testid="evaluate-formula-ref">
              {breadcrumbs.map((crumb, index) => (
                <span
                  key={`${crumb}-${index}`}
                  className={`evaluate-formula-crumb${index === breadcrumbs.length - 1 ? ' active' : ''}`}
                >
                  {crumb}
                </span>
              ))}
            </div>
          </div>
          <div className="evaluate-formula-ref-row">
            <span className="evaluate-formula-label">Evaluation:</span>
            <div className="evaluate-formula-box" data-testid="evaluate-formula-expression">
              {done ? (
                <span>{expression}</span>
              ) : (
                <>
                  <span>{before}</span>
                  <u
                    className="evaluate-formula-underline"
                    data-testid="evaluate-formula-underline"
                  >
                    {target}
                  </u>
                  <span>{after}</span>
                </>
              )}
            </div>
            <div className="evaluate-formula-hint">
              {done
                ? 'Evaluation complete. Click Restart to step through again.'
                : canStepIn && stepInRef
                  ? `Click Evaluate to resolve, or Step In to inspect ${stepInRef}.`
                  : 'Click Evaluate to show the next result for the underlined expression.'}
            </div>
          </div>
        </section>
        <footer className="dialog-actions evaluate-formula-actions">
          <div className="evaluate-formula-actions-left">
            <button
              type="button"
              className="primary-action"
              onClick={handleEvaluate}
              data-testid="evaluate-formula-btn-evaluate"
            >
              {done ? 'Restart' : 'Evaluate'}
            </button>
            <button
              type="button"
              className="secondary"
              disabled={!canStepIn || done}
              onClick={handleStepIn}
              data-testid="evaluate-formula-btn-step-in"
            >
              Step In
            </button>
            <button
              type="button"
              className="secondary"
              disabled={stackDepth === 0}
              onClick={handleStepOut}
              data-testid="evaluate-formula-btn-step-out"
            >
              Step Out
            </button>
            {!done && (
              <button
                type="button"
                className="secondary"
                onClick={handleRestart}
                data-testid="evaluate-formula-btn-restart"
              >
                Restart
              </button>
            )}
          </div>
          <div className="evaluate-formula-actions-right">
            <button
              type="button"
              className="secondary"
              onClick={onClose}
              data-testid="evaluate-formula-btn-close"
            >
              Close
            </button>
          </div>
        </footer>
      </div>
    </div>
  )
}
