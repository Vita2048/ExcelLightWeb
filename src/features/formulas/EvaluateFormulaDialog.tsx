import { useEffect, useMemo, useState, type ReactNode } from 'react';
import {
  canStepIn,
  canStepOut,
  createEvaluationSession,
  evaluateNextStep,
  renderEvaluationSegments,
  restartEvaluation,
  stepInEvaluation,
  stepOutEvaluation,
  type EvaluationSession,
} from '../../calculation/formula-auditing';
import type { CellReference, WorkbookDocument } from '../../core/workbook';
import { ModalDialog } from '../dialogs';

export interface EvaluateFormulaDialogProps {
  readonly document: WorkbookDocument;
  readonly target: CellReference;
  readonly separator: ',' | ';';
  readonly locale: string;
  readonly onClose: () => void;
}

/** Step-by-step formula evaluation dialog matching Excel's Evaluate Formula layout. */
export function EvaluateFormulaDialog({
  document,
  target,
  separator,
  locale,
  onClose,
}: EvaluateFormulaDialogProps) {
  const [session, setSession] = useState<EvaluationSession>(() =>
    createEvaluationSession(document, target, separator),
  );

  useEffect(() => {
    setSession(createEvaluationSession(document, target, separator));
  }, [document, target.sheetId, target.row, target.column, separator]);

  const frame = session.frames.at(-1)!;
  const segments = useMemo(
    () => renderEvaluationSegments(document, session),
    [document, session],
  );
  const stepInEnabled = useMemo(
    () => canStepIn(document, session),
    [document, session],
  );
  const stepOutEnabled = canStepOut(session);

  function handlePrimary() {
    if (frame.done) {
      setSession(current => restartEvaluation(document, current));
    } else {
      setSession(current => evaluateNextStep(document, current, { locale }));
    }
  }

  return (
    <ModalDialog
      title="Evaluate Formula"
      className="eval-formula-dialog"
      bodyClassName="eval-formula-body"
      onSubmit={event => {
        event.preventDefault();
        handlePrimary();
      }}
      onCancel={onClose}
      footer={
        <div className="dialog-actions eval-formula-actions">
          <button type="submit" data-variant="primary">
            {frame.done ? 'Restart' : 'Evaluate'}
          </button>
          <button
            type="button"
            disabled={!stepInEnabled}
            onClick={() => setSession(current => stepInEvaluation(document, current))}
          >
            Step In
          </button>
          <button
            type="button"
            disabled={!stepOutEnabled}
            onClick={() => setSession(current => stepOutEvaluation(document, current, { locale }))}
          >
            Step Out
          </button>
          <button type="button" onClick={onClose}>Close</button>
        </div>
      }
    >
      <div className="eval-formula-grid">
        <div className="eval-formula-ref-col">
          <span className="eval-formula-label">Reference:</span>
          <div className="eval-formula-ref-row">
            <strong className="eval-formula-ref">{frame.referenceLabel}</strong>
            <span className="eval-formula-eq" aria-hidden="true">=</span>
          </div>
        </div>
        <div className="eval-formula-box-col">
          <span className="eval-formula-label">Evaluation:</span>
          <div className="eval-formula-box" role="region" aria-label="Evaluation expression" tabIndex={0}>
            {(() => {
              const nodes: ReactNode[] = [];
              for (let i = 0; i < segments.length;) {
                if (segments[i]!.underline) {
                  const run: typeof segments[number][] = [];
                  const start = i;
                  while (i < segments.length && segments[i]!.underline) {
                    run.push(segments[i]!);
                    i++;
                  }
                  nodes.push(
                    <u key={`u-${start}`}>
                      {run.map((seg, j) => (seg.italic ? <em key={j}>{seg.text}</em> : <span key={j}>{seg.text}</span>))}
                    </u>,
                  );
                } else {
                  const seg = segments[i]!;
                  nodes.push(seg.italic ? <em key={`i-${i}`}>{seg.text}</em> : <span key={`s-${i}`}>{seg.text}</span>);
                  i++;
                }
              }
              return nodes;
            })()}
          </div>
        </div>
      </div>
      <p className="eval-formula-hint">
        To show the result of the underlined expression, click Evaluate. The most recent result appears italicized.
      </p>
    </ModalDialog>
  );
}
