import { useLayoutEffect, useRef, type FormEventHandler, type ReactNode } from 'react';
import { DialogTitleBar } from './DialogTitleBar';

export type ModalDialogSize = 'sm' | 'md' | 'lg';

export interface ModalDialogProps {
  readonly title: string;
  readonly ariaLabel?: string;
  readonly titleId?: string;
  readonly size?: ModalDialogSize;
  readonly className?: string;
  readonly suspended?: boolean;
  readonly showClose?: boolean;
  readonly footer?: ReactNode;
  readonly onSubmit?: FormEventHandler<HTMLFormElement>;
  readonly onCancel: () => void;
  readonly children: ReactNode;
}

/** Shared modal dialog shell enforcing consistent title bar, scrollable body, and full-bleed footer. */
export function ModalDialog({
  title,
  ariaLabel,
  titleId,
  size = 'md',
  className,
  suspended = false,
  showClose = true,
  footer,
  onSubmit,
  onCancel,
  children,
}: ModalDialogProps) {
  const ref = useRef<HTMLDialogElement>(null);

  useLayoutEffect(() => {
    const dialog = ref.current;
    if (dialog && !dialog.open) dialog.showModal();
  }, []);

  const classes = [
    'paste-dialog',
    'el-dialog',
    `el-dialog-${size}`,
    className,
  ].filter(Boolean).join(' ');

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
      <div className="el-dialog-body">{children}</div>
      {footer}
    </>
  );

  return (
    <dialog
      ref={ref}
      className={classes}
      aria-label={titleId ? undefined : (ariaLabel ?? title)}
      aria-labelledby={titleId}
      onCancel={event => {
        if (event.target !== event.currentTarget) return;
        event.preventDefault();
        if (!suspended) onCancel();
      }}
    >
      {onSubmit ? <form noValidate onSubmit={onSubmit}>{content}</form> : content}
    </dialog>
  );
}
