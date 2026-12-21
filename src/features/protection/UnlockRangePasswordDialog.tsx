import { useLayoutEffect, useRef, useState, type FormEvent } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

export function UnlockRangePasswordDialog({
  rangeTitle,
  onUnlock,
  onCancel,
}: {
  readonly rangeTitle: string;
  readonly onUnlock: (password: string) => string | undefined;
  readonly onCancel: () => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    inputRef.current?.focus({ preventScroll: true });
  }, []);

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setError('');
    const message = onUnlock(password);
    if (message) {
      setError(message);
      inputRef.current?.focus({ preventScroll: true });
      inputRef.current?.select();
    }
  }

  return (
    <ModalDialog
      title="Unlock Range"
      size="sm"
      className="protect-sheet-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <div className="protect-dialog-fields">
        <label htmlFor="unlock-range-password">
          Enter the password to edit range &ldquo;{rangeTitle}&rdquo;:
        </label>
        <input
          ref={inputRef}
          id="unlock-range-password"
          type="password"
          autoFocus
          value={password}
          onChange={event => { setPassword(event.currentTarget.value); setError(''); }}
        />
      </div>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
