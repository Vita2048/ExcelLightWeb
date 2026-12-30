import { useLayoutEffect, useRef, type FormEventHandler, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import { DialogTitleBar } from './DialogTitleBar';

export type ModalDialogSize = 'sm' | 'md' | 'lg';

export interface ModalDialogProps {
  readonly title: string;
  readonly ariaLabel?: string;
  readonly titleId?: string;
  readonly role?: 'dialog' | 'alertdialog';
  readonly ariaDescribedBy?: string;
  readonly size?: ModalDialogSize;
  readonly className?: string;
  readonly bodyClassName?: string;
  readonly rawBody?: boolean;
  readonly subHeader?: ReactNode;
  readonly dialogRef?: { current: HTMLDialogElement | null };
  readonly suspended?: boolean;
  readonly deferShowModal?: boolean;
  readonly showClose?: boolean;
  readonly footer?: ReactNode;
  readonly stopCancelPropagation?: boolean;
  readonly stopSubmitPropagation?: boolean;
  readonly onSubmit?: FormEventHandler<HTMLFormElement>;
  readonly onCancel: () => void;
  readonly children: ReactNode;
}

function avoidCloseButtonInitialFocus(dialog: HTMLDialogElement) {
  const closeButton = dialog.querySelector<HTMLElement>('.format-dialog-close');
  if (!closeButton || document.activeElement !== closeButton) return;
  const preferred = dialog.querySelector<HTMLElement>(
    '[role="tab"][aria-selected="true"], .el-dialog-body input:not([disabled]):not([type="hidden"]), .el-dialog-body select:not([disabled]), .el-dialog-body textarea:not([disabled]), .el-dialog-body [role="listbox"]',
  );
  if (preferred) {
    preferred.focus({ preventScroll: true });
    return;
  }
  dialog.focus({ preventScroll: true });
}

/** Shared modal dialog shell enforcing consistent title bar, scrollable body, and full-bleed footer. */
export function ModalDialog({
  title,
  ariaLabel,
  titleId,
  role,
  ariaDescribedBy,
  size = 'md',
  className,
  bodyClassName,
  rawBody = false,
  subHeader,
  dialogRef,
  suspended = false,
  deferShowModal = false,
  showClose = true,
  footer,
  stopCancelPropagation = false,
  stopSubmitPropagation = false,
  onSubmit,
  onCancel,
  children,
}: ModalDialogProps) {
  const internalRef = useRef<HTMLDialogElement>(null);

  useLayoutEffect(() => {
    const dialog = internalRef.current;
    if (!dialog) return;
    if (suspended) {
      if (dialog.open) dialog.close();
      return;
    }
    if (!dialog.open) {
      if (deferShowModal) {
        let active = true;
        queueMicrotask(() => {
          if (active && internalRef.current && !internalRef.current.open) {
            internalRef.current.showModal();
            avoidCloseButtonInitialFocus(internalRef.current);
          }
        });
        return () => { active = false; };
      }
      dialog.showModal();
      avoidCloseButtonInitialFocus(dialog);
    }
  }, [suspended, deferShowModal]);

  const classes = [
    'el-dialog',
    `el-dialog-${size}`,
    className,
  ].filter(Boolean).join(' ');

  const body = rawBody
    ? children
    : (
      <div className={bodyClassName ? `el-dialog-body ${bodyClassName}` : 'el-dialog-body'}>
        {children}
      </div>
    );

  const content = (
    <>
      <DialogTitleBar>
        <h2 id={titleId}>{title}</h2>
        {showClose && (
          <button
            type="button"
            className="format-dialog-close"
            aria-label={`Close ${title}`}
            onClick={onCancel}
          >
            ×
          </button>
        )}
      </DialogTitleBar>
      {subHeader}
      {body}
      {footer}
    </>
  );

  const dialogElement = (
    <dialog
      ref={node => {
        internalRef.current = node;
        if (dialogRef) dialogRef.current = node;
      }}
      tabIndex={-1}
      className={classes}
      role={role}
      aria-label={titleId ? undefined : (ariaLabel ?? title)}
      aria-labelledby={titleId}
      aria-describedby={ariaDescribedBy}
      onCancel={event => {
        if (event.target !== event.currentTarget) return;
        event.preventDefault();
        if (stopCancelPropagation) event.stopPropagation();
        if (!suspended) onCancel();
      }}
    >
      {onSubmit ? (
        <form
          noValidate
          onSubmit={event => {
            if (stopSubmitPropagation) event.stopPropagation();
            onSubmit(event);
          }}
        >
          {content}
        </form>
      ) : content}
    </dialog>
  );

  return typeof document !== 'undefined' ? createPortal(dialogElement, document.body) : dialogElement;
}
