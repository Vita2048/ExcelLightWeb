import { useState, type FormEvent } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

export interface DataTableDialogProps {
  readonly rowInputText: string;
  readonly columnInputText: string;
  readonly onRowInputChange: (text: string) => void;
  readonly onColumnInputChange: (text: string) => void;
  readonly onPickRowInput: () => void;
  readonly onPickColumnInput: () => void;
  readonly rangePicking: boolean;
  readonly error?: string;
  readonly onSubmit: (rowInput: string, columnInput: string) => void;
  readonly onCancel: () => void;
}

export function DataTableDialog({
  rowInputText,
  columnInputText,
  onRowInputChange,
  onColumnInputChange,
  onPickRowInput,
  onPickColumnInput,
  rangePicking,
  error: externalError,
  onSubmit,
  onCancel,
}: DataTableDialogProps) {
  const [localError, setLocalError] = useState('');
  const error = localError || externalError || '';

  const handleSubmit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    const rowInput = rowInputText.trim();
    const columnInput = columnInputText.trim();
    if (!rowInput && !columnInput) {
      setLocalError('Input cell reference is not valid.');
      return;
    }
    setLocalError('');
    onSubmit(rowInput, columnInput);
  };

  return (
    <ModalDialog
      title="Data Table"
      size="sm"
      className="data-table-dialog"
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
      <div className="data-table-fields">
        <label className="data-table-label" htmlFor="data-table-row-input">Row input cell:</label>
        <div className="data-table-input-row">
          <input
            id="data-table-row-input"
            type="text"
            autoComplete="off"
            value={rowInputText}
            onChange={event => {
              setLocalError('');
              onRowInputChange(event.currentTarget.value);
            }}
          />
          <button
            type="button"
            className="range-pick-trigger"
            title="Select Row input cell"
            aria-label="Select Row input cell"
            onClick={onPickRowInput}
          >
            ...
          </button>
        </div>

        <label className="data-table-label" htmlFor="data-table-col-input">Column input cell:</label>
        <div className="data-table-input-row">
          <input
            id="data-table-col-input"
            type="text"
            autoComplete="off"
            value={columnInputText}
            onChange={event => {
              setLocalError('');
              onColumnInputChange(event.currentTarget.value);
            }}
          />
          <button
            type="button"
            className="range-pick-trigger"
            title="Select Column input cell"
            aria-label="Select Column input cell"
            onClick={onPickColumnInput}
          >
            ...
          </button>
        </div>
      </div>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
