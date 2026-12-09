import { useLayoutEffect, useRef } from 'react';
import type { DataValidationErrorStyle } from '../../core/data-validation';
import { ModalDialog } from '../dialogs';
import { ValidationAlertIcon } from './ValidationIcons';

export function ValidationErrorDialog({
  errorStyle,
  title,
  message,
  onRetry,
  onAccept,
  onCancel,
}: {
  readonly errorStyle: DataValidationErrorStyle;
  readonly title: string;
  readonly message: string;
  readonly onRetry: () => void;
  readonly onAccept: () => void;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const primaryRef = useRef<HTMLButtonElement>(null);

  useLayoutEffect(() => {
    primaryRef.current?.focus();
  }, []);

  const closeThen = (fn: () => void) => () => {
    dialogRef.current?.close();
    fn();
  };

  return (
    <ModalDialog
      title={title}
      role="alertdialog"
      size="sm"
      className="validation-alert-dialog"
      dialogRef={dialogRef}
      onCancel={closeThen(onCancel)}
      footer={
        <div className="dialog-actions">
          {errorStyle === 'stop' && (
            <>
              <button ref={primaryRef} type="button" className="file-primary" onClick={closeThen(onRetry)}>Retry</button>
              <button type="button" onClick={closeThen(onCancel)}>Cancel</button>
            </>
          )}
          {errorStyle === 'warning' && (
            <>
              <button type="button" onClick={closeThen(onAccept)}>Yes</button>
              <button ref={primaryRef} type="button" className="file-primary" onClick={closeThen(onRetry)}>No</button>
              <button type="button" onClick={closeThen(onCancel)}>Cancel</button>
            </>
          )}
          {errorStyle === 'information' && (
            <>
              <button ref={primaryRef} type="button" className="file-primary" onClick={closeThen(onAccept)}>OK</button>
              <button type="button" onClick={closeThen(onCancel)}>Cancel</button>
            </>
          )}
        </div>
      }
    >
      <div className="validation-alert-body">
        <ValidationAlertIcon style={errorStyle} size={36} />
        <div className="validation-alert-text">
          <p>{message}</p>
          {errorStyle === 'warning' && <p className="validation-alert-continue">Continue?</p>}
        </div>
      </div>
    </ModalDialog>
  );
}
