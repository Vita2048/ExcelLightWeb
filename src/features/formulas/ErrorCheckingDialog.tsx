import { useEffect, useMemo, useState } from 'react';
import { findFormulaErrors } from '../../calculation/formula-auditing';
import type { CellReference, DocumentId, WorkbookDocument } from '../../core/workbook';
import { ModalDialog } from '../dialogs';

export interface ErrorCheckingDialogProps {
  readonly document: WorkbookDocument;
  readonly activeSheetId: DocumentId;
  readonly ignoredErrors?: ReadonlyMap<string, string>;
  readonly onNavigate: (target: CellReference) => void;
  readonly onTraceError: (target: CellReference) => void;
  readonly onEvaluateFormula: (target: CellReference) => void;
  readonly onIgnoreError: (target: CellReference, formulaSource: string) => void;
  readonly onEditInFormulaBar: (target: CellReference) => void;
  readonly onOpenOptions: () => void;
  readonly onClose: () => void;
}

/** Modal dialog for stepping through and diagnosing formula errors on the active worksheet. */
export function ErrorCheckingDialog({
  document,
  activeSheetId,
  ignoredErrors,
  onNavigate,
  onTraceError,
  onEvaluateFormula,
  onIgnoreError,
  onEditInFormulaBar,
  onOpenOptions,
  onClose,
}: ErrorCheckingDialogProps) {
  const errors = useMemo(() => {
    const all = findFormulaErrors(document, activeSheetId);
    if (!ignoredErrors?.size) return all;
    return all.filter(entry => {
      const key = `${entry.target.sheetId}:${entry.target.row}:${entry.target.column}`;
      return ignoredErrors.get(key) !== entry.formula;
    });
  }, [document, activeSheetId, ignoredErrors]);

  const [index, setIndex] = useState(0);
  const clampedIndex = errors.length > 0 ? Math.min(index, errors.length - 1) : 0;
  const current = errors[clampedIndex];

  useEffect(() => {
    if (current) {
      onNavigate(current.target);
    }
  }, [current?.target.sheetId, current?.target.row, current?.target.column]);

  function step(delta: number) {
    if (errors.length <= 1) return;
    setIndex(curr => (curr + delta + errors.length) % errors.length);
  }

  return (
    <ModalDialog
      title="Error Checking"
      className="error-checking-dialog"
      bodyClassName="error-checking-body"
      onSubmit={event => {
        event.preventDefault();
        if (current) {
          onEvaluateFormula(current.target);
        } else {
          onClose();
        }
      }}
      onCancel={onClose}
      footer={
        <div className="dialog-actions error-checking-actions">
          <div className="dialog-actions-left">
            <button type="button" onClick={onOpenOptions}>Options...</button>
          </div>
          {current ? (
            <>
              <button type="button" disabled={errors.length <= 1} onClick={() => step(-1)}>Previous</button>
              <button type="button" disabled={errors.length <= 1} onClick={() => step(1)}>Next</button>
              <button type="button" onClick={onClose}>Close</button>
            </>
          ) : (
            <button type="button" data-variant="primary" onClick={onClose}>Close</button>
          )}
        </div>
      }
    >
      {current ? (
        <div className="error-checking-layout">
          <div className="error-checking-main">
            <fieldset className="error-checking-group">
              <legend>Error in cell {current.sheetName}!{current.address}</legend>
              <div className="error-checking-formula-box" aria-label="Formula">
                <code>{current.formula}</code>
              </div>
            </fieldset>
            <fieldset className="error-checking-group">
              <legend>{current.title}</legend>
              <p className="error-checking-explanation">{current.explanation}</p>
              <div className="error-checking-meta">
                <strong className="error-checking-code">{current.errorCode}</strong>
                <span className="error-checking-count">{clampedIndex + 1} of {errors.length}</span>
              </div>
            </fieldset>
          </div>
          <div className="error-checking-side">
            <button type="submit" data-variant="primary">Show Calculation Steps</button>
            <button
              type="button"
              onClick={() => onIgnoreError(current.target, current.formula)}
            >
              Ignore Error
            </button>
            <button type="button" onClick={() => onEditInFormulaBar(current.target)}>
              Edit in Formula Bar
            </button>
            <button type="button" onClick={() => onTraceError(current.target)}>
              Trace Error
            </button>
          </div>
        </div>
      ) : (
        <p className="error-checking-complete">The error check is complete for the entire sheet.</p>
      )}
    </ModalDialog>
  );
}
