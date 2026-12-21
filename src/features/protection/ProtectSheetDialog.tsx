import { useLayoutEffect, useRef, useState, type FormEvent } from 'react';
import {
  defaultSheetProtectionOptions,
  sheetPermissionKeys,
  type SheetPermissionKey,
  type SheetProtectionPermissions,
} from '../../core/protection';
import { DialogActions, ModalDialog } from '../dialogs';

const permissionLabels: Readonly<Record<SheetPermissionKey, string>> = {
  selectLockedCells: 'Select locked cells',
  selectUnlockedCells: 'Select unlocked cells',
  formatCells: 'Format cells',
  formatColumns: 'Format columns',
  formatRows: 'Format rows',
  insertColumns: 'Insert columns',
  insertRows: 'Insert rows',
  insertHyperlinks: 'Insert hyperlinks',
  deleteColumns: 'Delete columns',
  deleteRows: 'Delete rows',
  sort: 'Sort',
  autoFilter: 'Use AutoFilter',
  pivotTables: 'Use PivotTable and PivotChart',
  objects: 'Edit objects',
  scenarios: 'Edit scenarios',
};

export function ProtectSheetDialog({
  mode,
  onProtect,
  onUnprotect,
  onCancel,
}: {
  readonly mode: 'protect' | 'unprotect';
  readonly onProtect?: (options: SheetProtectionPermissions, password: string) => string | undefined;
  readonly onUnprotect?: (password: string) => string | undefined;
  readonly onCancel: () => void;
}) {
  const passwordInputRef = useRef<HTMLInputElement>(null);
  const [step, setStep] = useState<'main' | 'confirm'>('main');
  const [password, setPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [protectContents, setProtectContents] = useState(true);
  const [permissions, setPermissions] = useState<SheetProtectionPermissions>(() => defaultSheetProtectionOptions());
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
    if (!protectContents) {
      onCancel();
      return;
    }
    if (step === 'main') {
      if (password.length > 0) {
        setConfirmPassword('');
        setStep('confirm');
        return;
      }
      const message = onProtect?.(permissions, '');
      if (message) setError(message);
      return;
    }
    if (confirmPassword !== password) {
      setError('The password you reentered does not match. Verify that the CAPS LOCK key is off and be sure to use the correct capitalization.');
      passwordInputRef.current?.focus({ preventScroll: true });
      passwordInputRef.current?.select();
      return;
    }
    const message = onProtect?.(permissions, password);
    if (message) {
      setError(message);
      setStep('main');
    }
  }

  function togglePermission(key: SheetPermissionKey, checked: boolean) {
    setPermissions(current => ({ ...current, [key]: checked }));
  }

  const title = mode === 'unprotect'
    ? 'Unprotect Sheet'
    : step === 'confirm' ? 'Confirm Password' : 'Protect Sheet';

  return (
    <ModalDialog
      title={title}
      size="sm"
      className="protect-sheet-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      {mode === 'unprotect' ? (
        <div className="protect-dialog-fields">
          <label htmlFor="unprotect-sheet-password">Password:</label>
          <input
            ref={passwordInputRef}
            id="unprotect-sheet-password"
            type="password"
            autoFocus
            value={password}
            onChange={event => { setPassword(event.currentTarget.value); setError(''); }}
          />
        </div>
      ) : step === 'confirm' ? (
        <div className="protect-dialog-fields">
          <label htmlFor="confirm-sheet-password">Reenter password to proceed:</label>
          <input
            ref={passwordInputRef}
            id="confirm-sheet-password"
            type="password"
            autoFocus
            value={confirmPassword}
            onChange={event => { setConfirmPassword(event.currentTarget.value); setError(''); }}
          />
        </div>
      ) : (
        <div className="protect-dialog-fields">
          <label htmlFor="protect-sheet-password">Password to unprotect sheet:</label>
          <input
            ref={passwordInputRef}
            id="protect-sheet-password"
            type="password"
            autoFocus
            value={password}
            onChange={event => { setPassword(event.currentTarget.value); setError(''); }}
          />
          <label className="protect-contents-toggle">
            <input
              type="checkbox"
              checked={protectContents}
              onChange={event => setProtectContents(event.currentTarget.checked)}
            />
            <span>Protect worksheet and contents of locked cells</span>
          </label>
          <div className="protect-permission-heading">Allow all users of this worksheet to:</div>
          <div className="protect-permission-list" role="group" aria-label="Allow all users of this worksheet to">
            {sheetPermissionKeys.filter(key => key !== 'scenarios').map(key => (
              <label key={key} className="protect-permission-item">
                <input
                  type="checkbox"
                  checked={permissions[key]}
                  disabled={!protectContents}
                  onChange={event => togglePermission(key, event.currentTarget.checked)}
                />
                <span>{permissionLabels[key]}</span>
              </label>
            ))}
          </div>
        </div>
      )}
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
