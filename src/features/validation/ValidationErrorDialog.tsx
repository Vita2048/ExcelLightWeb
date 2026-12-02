import { useLayoutEffect, useRef } from 'react';
import type { DataValidationErrorStyle } from '../../core/data-validation';
import { DialogTitleBar } from '../dialogs/DialogTitleBar';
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
    const dialog = dialogRef.current;
    if (!dialog) return;
    if (!dialog.open) dialog.showModal();
    primaryRef.current?.focus();
  }, []);

  const closeThen = (fn: () => void) => () => {
    dialogRef.current?.close();
    fn();
  };

  return (
    <dialog
      ref={dialogRef}
      role="alertdialog"
      className="paste-dialog validation-alert-dialog"
      aria-label={title}
      onCancel={event => {
        event.preventDefault();
        closeThen(onCancel)();
      }}
    >
      <DialogTitleBar>
        <h2>{title}</h2>
        <button
          type="button"
          className="format-dialog-close"
          aria-label={`Close ${title}`}
          onClick={closeThen(onCancel)}
        >
          ×
        </button>
      </DialogTitleBar>

      <div className="validation-alert-body">
        <ValidationAlertIcon style={errorStyle} size={36} />
        <div className="validation-alert-text">
          <p>{message}</p>
          {errorStyle === 'warning' && <p className="validation-alert-continue">Continue?</p>}
        </div>
      </div>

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
    </dialog>
  );
}
