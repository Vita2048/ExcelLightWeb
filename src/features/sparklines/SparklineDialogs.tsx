import { useId, useLayoutEffect, useRef, useState } from 'react';
import type { SparklineEmptyCellMode, SparklineType } from '../../core/sparkline';
import { DialogActions, ModalDialog } from '../dialogs';

export function EditSparklineDataDialog({
  mode,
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
  readonly mode: 'group' | 'single';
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
  const dataInputRef = useRef<HTMLInputElement>(null);
  const dataId = useId();
  const locationId = useId();
  const [error, setError] = useState('');
  const title = mode === 'group' ? 'Edit Sparklines' : "Edit Single Sparkline's Data";

  useLayoutEffect(() => {
    if (!suspended) dataInputRef.current?.focus();
  }, [suspended]);

  return (
    <ModalDialog
      title={title}
      className="create-sparklines-dialog"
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

        {mode === 'group' && (
          <fieldset className="pivot-dialog-group">
            <legend>Choose where you want the sparklines to be placed</legend>
            <div className="pivot-dialog-range-row">
              <label htmlFor={locationId}>Location Range:</label>
              <input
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
        )}

        {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}

export function HiddenEmptyCellsDialog({
  sparklineType,
  initialEmptyMode,
  initialDisplayHidden,
  onSubmit,
  onCancel,
}: {
  readonly sparklineType: SparklineType;
  readonly initialEmptyMode: SparklineEmptyCellMode;
  readonly initialDisplayHidden: boolean;
  readonly onSubmit: (emptyMode: SparklineEmptyCellMode, displayHidden: boolean) => void;
  readonly onCancel: () => void;
}) {
  const gapRef = useRef<HTMLInputElement>(null);
  const gapId = useId();
  const zeroId = useId();
  const spanId = useId();
  const hiddenId = useId();
  const [emptyMode, setEmptyMode] = useState<SparklineEmptyCellMode>(initialEmptyMode);
  const [displayHidden, setDisplayHidden] = useState(initialDisplayHidden);
  const canSpan = sparklineType === 'line';

  useLayoutEffect(() => {
    gapRef.current?.focus();
  }, []);

  return (
    <ModalDialog
      title="Hidden and Empty Cell Settings"
      className="create-sparklines-dialog"
      onSubmit={event => {
        event.preventDefault();
        onSubmit(emptyMode, displayHidden);
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >

        <fieldset className="pivot-dialog-group">
          <legend>Show empty cells as:</legend>
          <div className="pivot-dialog-radio">
            <input
              id={gapId}
              ref={gapRef}
              type="radio"
              name="sparkline-empty-mode"
              checked={emptyMode === 'gap'}
              onChange={() => setEmptyMode('gap')}
            />
            <label htmlFor={gapId}>Gaps</label>
          </div>
          <div className="pivot-dialog-radio">
            <input
              id={zeroId}
              type="radio"
              name="sparkline-empty-mode"
              checked={emptyMode === 'zero'}
              onChange={() => setEmptyMode('zero')}
            />
            <label htmlFor={zeroId}>Zero</label>
          </div>
          <div className="pivot-dialog-radio">
            <input
              id={spanId}
              type="radio"
              name="sparkline-empty-mode"
              disabled={!canSpan}
              checked={emptyMode === 'span'}
              onChange={() => setEmptyMode('span')}
            />
            <label htmlFor={spanId}>Connect data points with line</label>
          </div>
        </fieldset>

        <div className="pivot-dialog-radio sparkline-hidden-option">
          <input
            id={hiddenId}
            type="checkbox"
            checked={displayHidden}
            onChange={event => setDisplayHidden(event.currentTarget.checked)}
          />
          <label htmlFor={hiddenId}>Show data in hidden rows and columns</label>
        </div>
    </ModalDialog>
  );
}

export function SparklineDateAxisDialog({
  dateText,
  suspended = false,
  onChangeDate,
  onPickDate,
  onSubmit,
  onCancel,
}: {
  readonly dateText: string;
  readonly suspended?: boolean;
  readonly onChangeDate: (value: string) => void;
  readonly onPickDate: () => void;
  readonly onSubmit: () => string | undefined;
  readonly onCancel: () => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const inputId = useId();
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    if (!suspended) inputRef.current?.focus();
  }, [suspended]);

  return (
    <ModalDialog
      title="Sparkline Date Range"
      className="create-sparklines-dialog"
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
          <legend>Choose the range that contains the date values</legend>
          <div className="pivot-dialog-range-row">
            <label htmlFor={inputId}>Date Range:</label>
            <input
              ref={inputRef}
              id={inputId}
              type="text"
              value={dateText}
              onChange={event => {
                setError('');
                onChangeDate(event.currentTarget.value);
              }}
            />
            <button
              type="button"
              className="refers-control-btn"
              aria-label="Pick Date Range"
              title="Select date range from worksheet"
              onClick={onPickDate}
            >
              ...
            </button>
          </div>
        </fieldset>

        {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}

export function SparklineCustomAxisDialog({
  bound,
  initialValue,
  onSubmit,
  onCancel,
}: {
  readonly bound: 'min' | 'max';
  readonly initialValue: number | undefined;
  readonly onSubmit: (value: number) => void;
  readonly onCancel: () => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const inputId = useId();
  const [text, setText] = useState(initialValue !== undefined ? String(initialValue) : '0');
  const [error, setError] = useState('');
  const label = bound === 'min' ? 'Enter the minimum value for the vertical axis:' : 'Enter the maximum value for the vertical axis:';

  useLayoutEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  return (
    <ModalDialog
      title="Sparkline Vertical Axis Setting"
      className="create-sparklines-dialog"
      onSubmit={event => {
        event.preventDefault();
        const num = Number(text.trim());
        if (!text.trim() || !Number.isFinite(num)) {
          setError('Enter a valid finite number.');
          return;
        }
        onSubmit(num);
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >

        <div className="sparkline-axis-field">
          <label htmlFor={inputId}>{label}</label>
          <input
            ref={inputRef}
            id={inputId}
            type="text"
            value={text}
            onChange={event => {
              setError('');
              setText(event.currentTarget.value);
            }}
          />
        </div>

        {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
