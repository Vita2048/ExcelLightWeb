import { useId, useLayoutEffect, useRef, useState } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

export type PivotPlacement = 'new' | 'existing';

export function CreatePivotTableDialog({
  sourceText,
  placement,
  locationText,
  suspended = false,
  onChangeSource,
  onChangePlacement,
  onChangeLocation,
  onPickSource,
  onPickLocation,
  onSubmit,
  onCancel,
}: {
  readonly sourceText: string;
  readonly placement: PivotPlacement;
  readonly locationText: string;
  readonly suspended?: boolean;
  readonly onChangeSource: (value: string) => void;
  readonly onChangePlacement: (value: PivotPlacement) => void;
  readonly onChangeLocation: (value: string) => void;
  readonly onPickSource: () => void;
  readonly onPickLocation: () => void;
  readonly onSubmit: () => string | undefined;
  readonly onCancel: () => void;
}) {
  const sourceInputRef = useRef<HTMLInputElement>(null);
  const sourceId = useId();
  const locationId = useId();
  const newSheetId = useId();
  const existingSheetId = useId();
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    if (!suspended) sourceInputRef.current?.focus();
  }, [suspended]);

  return (
    <ModalDialog
      title="PivotTable from table or range"
      className="create-pivot-dialog"
      suspended={suspended}
      onSubmit={event => {
        event.preventDefault();
        const err = onSubmit();
        if (err) setError(err);
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >

        <fieldset className="pivot-dialog-group">
          <legend>Select a table or range</legend>
          <div className="pivot-dialog-range-row">
            <label htmlFor={sourceId}>Table/Range:</label>
            <input
              ref={sourceInputRef}
              id={sourceId}
              type="text"
              value={sourceText}
              onChange={event => {
                setError('');
                onChangeSource(event.currentTarget.value);
              }}
            />
            <button
              type="button"
              className="refers-control-btn"
              aria-label="Pick Table/Range"
              title="Select range from worksheet"
              onClick={onPickSource}
            >
              ...
            </button>
          </div>
        </fieldset>

        <fieldset className="pivot-dialog-group">
          <legend>Choose where you want the PivotTable to be placed</legend>
          <div className="pivot-dialog-radio">
            <input
              id={newSheetId}
              type="radio"
              name="pivot-placement"
              checked={placement === 'new'}
              onChange={() => {
                setError('');
                onChangePlacement('new');
              }}
            />
            <label htmlFor={newSheetId}>New Worksheet</label>
          </div>
          <div className="pivot-dialog-radio">
            <input
              id={existingSheetId}
              type="radio"
              name="pivot-placement"
              checked={placement === 'existing'}
              onChange={() => {
                setError('');
                onChangePlacement('existing');
              }}
            />
            <label htmlFor={existingSheetId}>Existing Worksheet</label>
          </div>
          <div className="pivot-dialog-range-row pivot-dialog-location-row">
            <label htmlFor={locationId}>Location:</label>
            <input
              id={locationId}
              type="text"
              disabled={placement !== 'existing'}
              value={locationText}
              onChange={event => {
                setError('');
                onChangeLocation(event.currentTarget.value);
              }}
            />
            <button
              type="button"
              className="refers-control-btn"
              aria-label="Pick Location"
              title="Select destination cell from worksheet"
              disabled={placement !== 'existing'}
              onClick={onPickLocation}
            >
              ...
            </button>
          </div>
        </fieldset>

        {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
