import { useId, useLayoutEffect, useRef, useState } from 'react';
import { DialogActions } from '../dialogs/DialogActions';
import { DialogTitleBar } from '../dialogs/DialogTitleBar';

export function CreateSparklinesDialog({
  dataText,
  locationText,
  suspended = false,
  onChangeData,
  onChangeLocation,
  onPickData,
  onPickLocation,
  onSubmit,
  onCancel,
}: {
  readonly dataText: string;
  readonly locationText: string;
  readonly suspended?: boolean;
  readonly onChangeData: (value: string) => void;
  readonly onChangeLocation: (value: string) => void;
  readonly onPickData: () => void;
  readonly onPickLocation: () => void;
  readonly onSubmit: () => string | undefined;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const dataInputRef = useRef<HTMLInputElement>(null);
  const locationInputRef = useRef<HTMLInputElement>(null);
  const dataId = useId();
  const locationId = useId();
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;
    if (suspended) {
      if (dialog.open) dialog.close();
      return;
    }
    if (!dialog.open) dialog.showModal();
    if (!dataText.trim()) {
      dataInputRef.current?.focus();
    } else {
      locationInputRef.current?.focus();
    }
  }, [suspended]);

  return (
    <dialog
      ref={dialogRef}
      className="paste-dialog create-sparklines-dialog"
      aria-label="Create Sparklines"
      onCancel={event => {
        event.preventDefault();
        if (!suspended) onCancel();
      }}
    >
      <form
        onSubmit={event => {
          event.preventDefault();
          const err = onSubmit();
          if (err) setError(err);
        }}
      >
        <DialogTitleBar>
          <h2>Create Sparklines</h2>
          <button
            type="button"
            className="format-dialog-close"
            aria-label="Close Create Sparklines"
            onClick={onCancel}
          >
            ×
          </button>
        </DialogTitleBar>

        <fieldset className="pivot-dialog-group">
          <legend>Choose the data that you want</legend>
          <div className="pivot-dialog-range-row">
            <label htmlFor={dataId}>Data Range:</label>
            <input
              ref={dataInputRef}
              id={dataId}
              type="text"
              value={dataText}
              onChange={event => {
                setError('');
                onChangeData(event.currentTarget.value);
              }}
            />
            <button
              type="button"
              className="refers-control-btn"
              aria-label="Pick Data Range"
              title="Select data range from worksheet"
              onClick={onPickData}
            >
              ...
            </button>
          </div>
        </fieldset>

        <fieldset className="pivot-dialog-group">
          <legend>Choose where you want the sparklines to be placed</legend>
          <div className="pivot-dialog-range-row">
            <label htmlFor={locationId}>Location Range:</label>
            <input
              ref={locationInputRef}
              id={locationId}
              type="text"
              value={locationText}
              onChange={event => {
                setError('');
                onChangeLocation(event.currentTarget.value);
              }}
            />
            <button
              type="button"
              className="refers-control-btn"
              aria-label="Pick Location Range"
              title="Select location range from worksheet"
              onClick={onPickLocation}
            >
              ...
            </button>
          </div>
        </fieldset>

        {error && <p className="dialog-error" role="alert">{error}</p>}
        <DialogActions confirmLabel="OK" onCancel={onCancel} />
      </form>
    </dialog>
  );
}
