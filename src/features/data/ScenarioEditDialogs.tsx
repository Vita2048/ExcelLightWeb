import { useState, type FormEvent } from 'react';
import { columnLetters } from '../../core/formula-references';
import type { ScenarioCellValue } from '../../core/what-if';
import { DialogActions, ModalDialog } from '../dialogs';

export interface ScenarioEditDialogProps {
  readonly mode: 'add' | 'edit';
  readonly name: string;
  readonly changingCellsText: string;
  readonly comment: string;
  readonly locked: boolean;
  readonly hidden: boolean;
  readonly rangePicking: boolean;
  readonly error?: string | undefined;
  readonly onNameChange: (text: string) => void;
  readonly onChangingCellsChange: (text: string) => void;
  readonly onCommentChange: (text: string) => void;
  readonly onLockedChange: (checked: boolean) => void;
  readonly onHiddenChange: (checked: boolean) => void;
  readonly onPickChangingCells: () => void;
  readonly onNext: () => void;
  readonly onCancel: () => void;
}

export function ScenarioEditDialog({
  mode,
  name,
  changingCellsText,
  comment,
  locked,
  hidden,
  rangePicking,
  error,
  onNameChange,
  onChangingCellsChange,
  onCommentChange,
  onLockedChange,
  onHiddenChange,
  onPickChangingCells,
  onNext,
  onCancel,
}: ScenarioEditDialogProps) {
  const handleSubmit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    onNext();
  };

  return (
    <ModalDialog
      title={mode === 'add' ? 'Add Scenario' : 'Edit Scenario'}
      size="sm"
      className="scenario-edit-dialog"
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
      <div className="scenario-edit-fields">
        <label className="scenario-label" htmlFor="scenario-edit-name">Scenario name:</label>
        <input
          id="scenario-edit-name"
          type="text"
          autoComplete="off"
          value={name}
          onChange={event => onNameChange(event.currentTarget.value)}
        />

        <label className="scenario-label" htmlFor="scenario-edit-changing">Changing cells:</label>
        <div className="scenario-input-row">
          <input
            id="scenario-edit-changing"
            type="text"
            autoComplete="off"
            value={changingCellsText}
            onChange={event => onChangingCellsChange(event.currentTarget.value)}
          />
          <button
            type="button"
            className="range-pick-trigger"
            title="Select Changing cells"
            aria-label="Select Changing cells"
            onClick={onPickChangingCells}
          >
            ...
          </button>
        </div>

        <label className="scenario-label scenario-label-top" htmlFor="scenario-edit-comment">Comment:</label>
        <textarea
          id="scenario-edit-comment"
          rows={3}
          value={comment}
          onChange={event => onCommentChange(event.currentTarget.value)}
        />
      </div>

      <fieldset className="scenario-protection-group">
        <legend>Protection</legend>
        <label>
          <input
            type="checkbox"
            checked={locked}
            onChange={event => onLockedChange(event.currentTarget.checked)}
          />
          Prevent changes
        </label>
        <label>
          <input
            type="checkbox"
            checked={hidden}
            onChange={event => onHiddenChange(event.currentTarget.checked)}
          />
          Hide
        </label>
      </fieldset>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}

export interface ScenarioValuesDialogProps {
  readonly values: readonly ScenarioCellValue[];
  readonly error?: string | undefined;
  readonly onSave: (values: readonly ScenarioCellValue[], addAnother: boolean) => void;
  readonly onCancel: () => void;
}

export function ScenarioValuesDialog({
  values: initialValues,
  error,
  onSave,
  onCancel,
}: ScenarioValuesDialogProps) {
  const [draft, setDraft] = useState<string[]>(() => initialValues.map(v => v.value));

  const buildValues = (): readonly ScenarioCellValue[] =>
    initialValues.map((entry, i) => ({
      ...entry,
      value: draft[i] ?? '',
    }));

  return (
    <ModalDialog
      title="Scenario Values"
      size="sm"
      className="scenario-values-dialog"
      onSubmit={event => {
        event.preventDefault();
        onSave(buildValues(), false);
      }}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          onCancel={onCancel}
          leftSlot={
            <button type="button" onClick={() => onSave(buildValues(), true)}>
              Add
            </button>
          }
        />
      }
    >
      <p className="scenario-values-hint">Enter values for each of the changing cells.</p>
      <div className="scenario-values-list">
        {initialValues.map((entry, index) => {
          const addr = `$${columnLetters(entry.column)}$${entry.row}`;
          const inputId = `scenario-val-${index}`;
          return (
            <div key={addr} className="scenario-value-row">
              <label className="scenario-label" htmlFor={inputId}>
                {index + 1}: {addr}
              </label>
              <input
                id={inputId}
                type="text"
                autoComplete="off"
                value={draft[index] ?? ''}
                onChange={event => {
                  const next = event.currentTarget.value;
                  setDraft(prev => prev.map((v, i) => (i === index ? next : v)));
                }}
              />
            </div>
          );
        })}
      </div>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
