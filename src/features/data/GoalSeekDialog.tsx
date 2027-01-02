import { useState, type FormEvent } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

export interface GoalSeekDialogProps {
  readonly setCellText: string;
  readonly toValueText: string;
  readonly changingCellText: string;
  readonly onSetCellChange: (text: string) => void;
  readonly onToValueChange: (text: string) => void;
  readonly onChangingCellChange: (text: string) => void;
  readonly onPickSetCell: () => void;
  readonly onPickChangingCell: () => void;
  readonly rangePicking: boolean;
  readonly error?: string;
  readonly onSubmit: (setCell: string, toValue: string, changingCell: string) => void;
  readonly onCancel: () => void;
}

export function GoalSeekDialog({
  setCellText,
  toValueText,
  changingCellText,
  onSetCellChange,
  onToValueChange,
  onChangingCellChange,
  onPickSetCell,
  onPickChangingCell,
  rangePicking,
  error: externalError,
  onSubmit,
  onCancel,
}: GoalSeekDialogProps) {
  const [localError, setLocalError] = useState('');
  const error = localError || externalError || '';

  const handleSubmit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    const setCell = setCellText.trim();
    const toValue = toValueText.trim();
    const changingCell = changingCellText.trim();
    if (!setCell || !changingCell) {
      setLocalError('Reference is not valid.');
      return;
    }
    if (!toValue || !Number.isFinite(Number(toValue))) {
      setLocalError('You must enter a number.');
      return;
    }
    setLocalError('');
    onSubmit(setCell, toValue, changingCell);
  };

  return (
    <ModalDialog
      title="Goal Seek"
      size="sm"
      className="goal-seek-dialog"
      suspended={rangePicking}
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          onCancel={onCancel}
        />
      }
    >
      <div className="goal-seek-fields">
        <label className="goal-seek-label" htmlFor="goal-seek-set-cell">Set cell:</label>
        <div className="goal-seek-input-row">
          <input
            id="goal-seek-set-cell"
            type="text"
            autoComplete="off"
            value={setCellText}
            onChange={event => {
              setLocalError('');
              onSetCellChange(event.currentTarget.value);
            }}
          />
          <button
            type="button"
            className="range-pick-trigger"
            title="Select Set cell"
            aria-label="Select Set cell"
            onClick={onPickSetCell}
          >
            ...
          </button>
        </div>

        <label className="goal-seek-label" htmlFor="goal-seek-to-value">To value:</label>
        <div className="goal-seek-input-row">
          <input
            id="goal-seek-to-value"
            type="text"
            inputMode="decimal"
            autoComplete="off"
            value={toValueText}
            onChange={event => {
              setLocalError('');
              onToValueChange(event.currentTarget.value);
            }}
          />
        </div>

        <label className="goal-seek-label" htmlFor="goal-seek-changing-cell">By changing cell:</label>
        <div className="goal-seek-input-row">
          <input
            id="goal-seek-changing-cell"
            type="text"
            autoComplete="off"
            value={changingCellText}
            onChange={event => {
              setLocalError('');
              onChangingCellChange(event.currentTarget.value);
            }}
          />
          <button
            type="button"
            className="range-pick-trigger"
            title="Select By changing cell"
            aria-label="Select By changing cell"
            onClick={onPickChangingCell}
          >
            ...
          </button>
        </div>
      </div>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
