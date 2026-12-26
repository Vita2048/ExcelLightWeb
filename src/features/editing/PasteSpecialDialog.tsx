import { useEffect, useId, useRef, useState } from 'react';
import type { PasteMode, PasteOperation, PasteSpecialOptions } from '../../application/editing-commands';
import { DialogActions, ModalDialog } from '../dialogs';

interface PasteOptionEntry {
  readonly value: PasteMode;
  readonly label: string;
}

const pasteLeftColumn: readonly PasteOptionEntry[] = [
  { value: 'all', label: 'All' },
  { value: 'formulas', label: 'Formulas' },
  { value: 'values', label: 'Values' },
  { value: 'formats', label: 'Formats' },
  { value: 'comments', label: 'Comments' },
  { value: 'validation', label: 'Validation' },
];

const pasteRightColumn: readonly PasteOptionEntry[] = [
  { value: 'allExceptBorders', label: 'All except borders' },
  { value: 'columnWidths', label: 'Column widths' },
  { value: 'formulasAndNumberFormats', label: 'Formulas and number formats' },
  { value: 'valuesAndNumberFormats', label: 'Values and number formats' },
];

const operations: readonly { readonly value: PasteOperation; readonly label: string }[] = [
  { value: 'none', label: 'None' },
  { value: 'add', label: 'Add' },
  { value: 'subtract', label: 'Subtract' },
  { value: 'multiply', label: 'Multiply' },
  { value: 'divide', label: 'Divide' },
];

export interface PasteSpecialDialogProps {
  readonly hasRichClipboard?: boolean;
  readonly isExternalClipboard?: boolean;
  readonly error?: string;
  readonly onSubmit: (options: PasteSpecialOptions) => void;
  readonly onCancel: () => void;
}

export function PasteSpecialDialog({ hasRichClipboard = true, isExternalClipboard = false, error, onSubmit, onCancel }: PasteSpecialDialogProps) {
  const titleId = useId();
  const [mode, setMode] = useState<PasteMode>('all');
  const [textFormat, setTextFormat] = useState<'unicode' | 'text'>('unicode');
  const [operation, setOperation] = useState<PasteOperation>('none');
  const [skipBlanks, setSkipBlanks] = useState(false);
  const [transpose, setTranspose] = useState(false);
  const initialRadioRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    initialRadioRef.current?.focus();
  }, []);

  const isRichOnlyMode = (value: PasteMode) =>
    value === 'formats' || value === 'comments' || value === 'validation' || value === 'columnWidths';
  const isInternalOnlyMode = (value: PasteMode) => value === 'comments' || value === 'validation';
  const isModeDisabled = (value: PasteMode) =>
    (!hasRichClipboard && isRichOnlyMode(value)) || (isExternalClipboard && isInternalOnlyMode(value));
  const operationDisabled = isRichOnlyMode(mode);
  const transposeDisabled = mode === 'columnWidths';
  const pasteLinkDisabled = !hasRichClipboard || isExternalClipboard || (operation !== 'none' && !operationDisabled) || mode === 'columnWidths';

  function handleSubmit(event: React.FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!hasRichClipboard) {
      onSubmit({
        mode: 'all',
        operation: 'none',
        skipBlanks: false,
        transpose: false,
      });
      return;
    }
    onSubmit({
      mode,
      operation: operationDisabled ? 'none' : operation,
      skipBlanks,
      transpose: transposeDisabled ? false : transpose,
    });
  }

  if (!hasRichClipboard) {
    return (
      <ModalDialog
        title="Paste Special"
        titleId={titleId}
        size="sm"
        className="paste-special-dialog"
        onSubmit={handleSubmit}
        onCancel={onCancel}
        footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
      >
        <div className="paste-special-content">
          <fieldset className="paste-special-group">
            <legend>As</legend>
            <div className="paste-special-radio-col">
              <label className="paste-special-radio">
                <input
                  ref={initialRadioRef}
                  type="radio"
                  name="paste-special-text-format"
                  value="unicode"
                  checked={textFormat === 'unicode'}
                  onChange={() => setTextFormat('unicode')}
                />
                <span>Unicode Text</span>
              </label>
              <label className="paste-special-radio">
                <input
                  type="radio"
                  name="paste-special-text-format"
                  value="text"
                  checked={textFormat === 'text'}
                  onChange={() => setTextFormat('text')}
                />
                <span>Text</span>
              </label>
            </div>
          </fieldset>

          {error && <p role="status" className="paste-special-error">{error}</p>}
        </div>
      </ModalDialog>
    );
  }

  return (
    <ModalDialog
      title="Paste Special"
      titleId={titleId}
      size="md"
      className="paste-special-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          leftSlot={
            <button
              type="button"
              disabled={pasteLinkDisabled}
              onClick={() => onSubmit({
                mode: 'link',
                skipBlanks,
                transpose: transposeDisabled ? false : transpose,
              })}
            >
              Paste Link
            </button>
          }
          onCancel={onCancel}
        />
      }
    >
      <div className="paste-special-content">
        <fieldset className="paste-special-group">
          <legend>Paste</legend>
          <div className="paste-special-columns">
            <div className="paste-special-radio-col">
              {pasteLeftColumn.map((item, idx) => {
                const disabled = isModeDisabled(item.value);
                return (
                  <label key={item.value} className="paste-special-radio" title={isExternalClipboard && isInternalOnlyMode(item.value) ? 'Not available from external clipboard data' : undefined}>
                    <input
                      ref={idx === 0 ? initialRadioRef : undefined}
                      type="radio"
                      name="paste-special-mode"
                      value={item.value}
                      checked={mode === item.value}
                      disabled={disabled}
                      onChange={() => setMode(item.value)}
                    />
                    <span>{item.label}</span>
                  </label>
                );
              })}
            </div>
            <div className="paste-special-radio-col">
              {pasteRightColumn.map(item => {
                const disabled = isModeDisabled(item.value);
                return (
                  <label key={item.value} className="paste-special-radio">
                    <input
                      type="radio"
                      name="paste-special-mode"
                      value={item.value}
                      checked={mode === item.value}
                      disabled={disabled}
                      onChange={() => setMode(item.value)}
                    />
                    <span>{item.label}</span>
                  </label>
                );
              })}
            </div>
          </div>
        </fieldset>

        <fieldset className="paste-special-group" disabled={operationDisabled}>
          <legend>Operation</legend>
          <div className="paste-special-ops">
            {operations.map(item => (
              <label key={item.value} className="paste-special-radio">
                <input
                  type="radio"
                  name="paste-special-operation"
                  value={item.value}
                  checked={operation === item.value}
                  disabled={operationDisabled}
                  onChange={() => setOperation(item.value)}
                />
                <span>{item.label}</span>
              </label>
            ))}
          </div>
        </fieldset>

        <div className="paste-special-flags">
          <label className="paste-special-check">
            <input
              type="checkbox"
              checked={skipBlanks}
              onChange={event => setSkipBlanks(event.currentTarget.checked)}
            />
            <span>Skip blanks</span>
          </label>
          <label className="paste-special-check">
            <input
              type="checkbox"
              checked={transposeDisabled ? false : transpose}
              disabled={transposeDisabled}
              onChange={event => setTranspose(event.currentTarget.checked)}
            />
            <span>Transpose</span>
          </label>
        </div>

        {error && <p role="status" className="paste-special-error">{error}</p>}
      </div>
    </ModalDialog>
  );
}
