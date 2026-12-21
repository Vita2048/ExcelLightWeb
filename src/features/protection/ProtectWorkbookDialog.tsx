import { useLayoutEffect, useRef, useState, type FormEvent } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

export function ProtectWorkbookDialog({
  mode,
  onProtect,
  onUnprotect,
  onCancel,
}: {
  readonly mode: 'protect' | 'unprotect';
  readonly onProtect?: (password: string) => string | undefined;
  readonly onUnprotect?: (password: string) => string | undefined;
  readonly onCancel: () => void;
}) {
  const passwordInputRef = useRef<HTMLInputElement>(null);
  const [step, setStep] = useState<'main' | 'confirm'>('main');
  const [password, setPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [lockStructure, setLockStructure] = useState(true);
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    passwordInputRef.current?.focus({ preventScroll: true });
  }, [mode, step]);

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setError('');
    if (mode === 'unprotect') {
      const message = onUnprotect?.(password);
      if (message) setError(message);
      return;
    }
    if (!lockStructure) {
      onCancel();
      return;
    }
    if (step === 'main') {
      if (password.length > 0) {
        setConfirmPassword('');
        setStep('confirm');
        return;
      }
      const message = onProtect?.('');
      if (message) setError(message);
      return;
    }
    if (confirmPassword !== password) {
      setError('The password you reentered does not match. Verify that the CAPS LOCK key is off and be sure to use the correct capitalization.');
      passwordInputRef.current?.focus({ preventScroll: true });
      passwordInputRef.current?.select();
      return;
    }
    const message = onProtect?.(password);
    if (message) {
      setError(message);
      setStep('main');
    }
  }

  const title = mode === 'unprotect'
    ? 'Unprotect Workbook'
    : step === 'confirm' ? 'Confirm Password' : 'Protect Structure and Windows';

  return (
    <ModalDialog
      title={title}
      size="sm"
      className="protect-workbook-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      {mode === 'unprotect' ? (
        <div className="protect-dialog-fields">
          <label htmlFor="unprotect-workbook-password">Password:</label>
          <input
            ref={passwordInputRef}
            id="unprotect-workbook-password"
            type="password"
            autoFocus
            value={password}
            onChange={event => { setPassword(event.currentTarget.value); setError(''); }}
          />
        </div>
      ) : step === 'confirm' ? (
        <div className="protect-dialog-fields">
          <label htmlFor="confirm-workbook-password">Reenter password to proceed:</label>
          <input
            ref={passwordInputRef}
            id="confirm-workbook-password"
            type="password"
            autoFocus
            value={confirmPassword}
            onChange={event => { setConfirmPassword(event.currentTarget.value); setError(''); }}
          />
        </div>
      ) : (
        <div className="protect-dialog-fields">
          <label htmlFor="protect-workbook-password">Password (optional):</label>
          <input
            ref={passwordInputRef}
            id="protect-workbook-password"
            type="password"
            autoFocus
            value={password}
            onChange={event => { setPassword(event.currentTarget.value); setError(''); }}
          />
          <div className="el-dialog-section-title">Protect workbook for</div>
          <div className="protect-workbook-options">
            <label>
              <input
                type="checkbox"
                checked={lockStructure}
                onChange={event => setLockStructure(event.currentTarget.checked)}
              />
              <span>Structure</span>
            </label>
            <label className="protect-option-disabled">
              <input type="checkbox" checked={false} disabled />
              <span>Windows</span>
            </label>
          </div>
        </div>
      )}
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
