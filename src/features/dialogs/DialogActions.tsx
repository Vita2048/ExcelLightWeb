import type { ReactNode } from 'react';

export function DialogActions({
  confirmLabel = 'OK',
  disabled = false,
  primary = true,
  leftSlot,
  className,
  onCancel,
}: {
  readonly confirmLabel?: string;
  readonly disabled?: boolean;
  readonly primary?: boolean;
  readonly leftSlot?: ReactNode;
  readonly className?: string;
  readonly onCancel: () => void;
}) {
  return (
    <div className={className ? `dialog-actions ${className}` : 'dialog-actions'}>
      {leftSlot && <div className="dialog-actions-left">{leftSlot}</div>}
      <button
        type="submit"
        disabled={disabled}
        data-variant={primary ? 'primary' : undefined}
      >
        {confirmLabel}
      </button>
      <button type="button" onClick={onCancel}>Cancel</button>
    </div>
  );
}
