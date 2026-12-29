import { useId, useState } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

export interface GoToTargetItem {
  readonly label: string;
  readonly reference: string;
}

export function GoToDialog({
  items,
  initialReference = '',
  onGoTo,
  onOpenSpecial,
  onCancel,
}: {
  readonly items: readonly GoToTargetItem[];
  readonly initialReference?: string;
  readonly onGoTo: (reference: string) => string | undefined;
  readonly onOpenSpecial: () => void;
  readonly onCancel: () => void;
}) {
  const listId = useId();
  const refId = useId();
  const [reference, setReference] = useState(initialReference);
  const [selectedLabel, setSelectedLabel] = useState<string>('');
  const [error, setError] = useState('');

  const submitReference = (raw: string) => {
    const trimmed = raw.trim();
    if (!trimmed) {
      setError('Enter a valid reference or name.');
      return;
    }
    const err = onGoTo(trimmed);
    if (err) {
      setError(err);
    }
  };

  return (
    <ModalDialog
      title="Go To"
      ariaLabel="Go To"
      className="go-to-dialog"
      onSubmit={event => {
        event.preventDefault();
        submitReference(reference);
      }}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          leftSlot={
            <button type="button" onClick={onOpenSpecial}>
              Special...
            </button>
          }
          onCancel={onCancel}
        />
      }
    >
      <div className="go-to-body">
        <label htmlFor={listId}>Go to:</label>
        <select
          id={listId}
          className="go-to-listbox"
          size={8}
          value={selectedLabel}
          onChange={e => {
            const val = e.currentTarget.value;
            setSelectedLabel(val);
            setError('');
            setReference(val);
          }}
          onDoubleClick={() => {
            if (selectedLabel) submitReference(selectedLabel);
          }}
        >
          {items.map(item => (
            <option key={item.label} value={item.label}>
              {item.label}
            </option>
          ))}
        </select>

        <label htmlFor={refId}>Reference:</label>
        <input
          id={refId}
          type="text"
          value={reference}
          autoComplete="off"
          onChange={e => {
            setError('');
            setReference(e.currentTarget.value);
          }}
        />
      </div>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
