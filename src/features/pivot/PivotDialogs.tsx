import { useId, useLayoutEffect, useRef, useState } from 'react';
import type { PivotCellSortContext } from '../../calculation/pivot-engine';
import type { PivotTableDocument } from '../../core/pivot';
import { DialogActions, ModalDialog } from '../dialogs';
import type { PivotPlacement } from './CreatePivotTableDialog';

export function PivotOptionsDialog({
  pivot,
  onSave,
  onCancel,
}: {
  readonly pivot: PivotTableDocument;
  readonly onSave: (patch: Partial<Omit<PivotTableDocument, 'id' | 'extent'>>) => void;
  readonly onCancel: () => void;
}) {
  const emptyInputId = useId();
  const [emptyCellText, setEmptyCellText] = useState(pivot.emptyCellText ?? '');
  const [autoFitColumns, setAutoFitColumns] = useState(pivot.autoFitColumns !== false);
  const [showButtons, setShowButtons] = useState(pivot.showButtons !== false);
  const [showFieldHeaders, setShowFieldHeaders] = useState(pivot.showFieldHeaders !== false);
  const [grandTotalRows, setGrandTotalRows] = useState(pivot.grandTotals.rows);
  const [grandTotalCols, setGrandTotalCols] = useState(pivot.grandTotals.columns);
  const [repeatLabels, setRepeatLabels] = useState(Boolean(pivot.repeatLabels));

  return (
    <ModalDialog
      title={`PivotTable Options — ${pivot.name}`}
      ariaLabel="PivotTable Options"
      className="pivot-options-dialog"
      onSubmit={event => {
        event.preventDefault();
        onSave({
          emptyCellText,
          autoFitColumns,
          showButtons,
          showFieldHeaders,
          grandTotals: { rows: grandTotalRows, columns: grandTotalCols },
          repeatLabels,
        });
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >

        <fieldset className="pivot-dialog-group">
          <legend>Layout &amp; Format</legend>
          <div className="pivot-options-row">
            <label htmlFor={emptyInputId}>For empty cells show:</label>
            <input
              id={emptyInputId}
              type="text"
              value={emptyCellText}
              placeholder="Leave blank"
              onChange={event => setEmptyCellText(event.currentTarget.value)}
            />
          </div>
          <label className="pivot-options-check">
            <input type="checkbox" checked={autoFitColumns} onChange={event => setAutoFitColumns(event.currentTarget.checked)} />
            <span>Autofit column widths on update</span>
          </label>
          <label className="pivot-options-check">
            <input type="checkbox" checked={showButtons} onChange={event => setShowButtons(event.currentTarget.checked)} />
            <span>Show expand/collapse buttons</span>
          </label>
          <label className="pivot-options-check">
            <input type="checkbox" checked={showFieldHeaders} onChange={event => setShowFieldHeaders(event.currentTarget.checked)} />
            <span>Display field captions and filter drop downs</span>
          </label>
          <label className="pivot-options-check">
            <input type="checkbox" checked={repeatLabels} onChange={event => setRepeatLabels(event.currentTarget.checked)} />
            <span>Repeat all item labels</span>
          </label>
        </fieldset>

        <fieldset className="pivot-dialog-group">
          <legend>Totals &amp; Filters</legend>
          <label className="pivot-options-check">
            <input type="checkbox" checked={grandTotalRows} onChange={event => setGrandTotalRows(event.currentTarget.checked)} />
            <span>Show grand totals for rows</span>
          </label>
          <label className="pivot-options-check">
            <input type="checkbox" checked={grandTotalCols} onChange={event => setGrandTotalCols(event.currentTarget.checked)} />
            <span>Show grand totals for columns</span>
          </label>
        </fieldset>
    </ModalDialog>
  );
}

export function ChangePivotSourceDialog({
  sourceText,
  suspended = false,
  onChangeSource,
  onPickSource,
  onSubmit,
  onCancel,
}: {
  readonly sourceText: string;
  readonly suspended?: boolean;
  readonly onChangeSource: (value: string) => void;
  readonly onPickSource: () => void;
  readonly onSubmit: () => string | undefined;
  readonly onCancel: () => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const sourceId = useId();
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    if (!suspended) inputRef.current?.focus();
  }, [suspended]);

  return (
    <ModalDialog
      title="Change PivotTable Data Source"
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
              ref={inputRef}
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

        {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}

export function MovePivotTableDialog({
  placement,
  locationText,
  suspended = false,
  onChangePlacement,
  onChangeLocation,
  onPickLocation,
  onSubmit,
  onCancel,
}: {
  readonly placement: PivotPlacement;
  readonly locationText: string;
  readonly suspended?: boolean;
  readonly onChangePlacement: (value: PivotPlacement) => void;
  readonly onChangeLocation: (value: string) => void;
  readonly onPickLocation: () => void;
  readonly onSubmit: () => string | undefined;
  readonly onCancel: () => void;
}) {
  const locationId = useId();
  const newSheetId = useId();
  const existingSheetId = useId();
  const [error, setError] = useState('');

  return (
    <ModalDialog
      title="Move PivotTable"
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
          <legend>Choose where you want the PivotTable to be placed</legend>
          <div className="pivot-dialog-radio">
            <input
              id={newSheetId}
              type="radio"
              name="move-pivot-placement"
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
              name="move-pivot-placement"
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

export function SortByValueDialog({
  context,
  onApply,
  onCancel,
}: {
  readonly context: PivotCellSortContext;
  readonly onApply: (result: { readonly direction: 'asc' | 'desc'; readonly axis: 'rows' | 'columns' }) => void;
  readonly onCancel: () => void;
}) {
  const ascId = useId();
  const descId = useId();
  const topToBottomId = useId();
  const leftToRightId = useId();
  const [direction, setDirection] = useState<'asc' | 'desc'>('asc');
  const [axis, setAxis] = useState<'rows' | 'columns'>(context.canSortTopToBottom ? 'rows' : 'columns');

  const dirWord = direction === 'asc' ? 'ascending' : 'descending';
  const summaryHeader = axis === 'rows'
    ? `Sort ${context.rowFieldName ?? 'Row Labels'} by ${context.valueLabel} in ${dirWord} order using values in this column:`
    : `Sort ${context.colFieldName ?? 'Column Labels'} by ${context.valueLabel} in ${dirWord} order using values in this row:`;
  const summaryTarget = axis === 'rows' ? context.colScopeLabel : context.rowScopeLabel;

  return (
    <ModalDialog
      title="Sort By Value"
      ariaLabel="Sort By Value"
      className="pivot-sort-by-value-dialog"
      onSubmit={event => {
        event.preventDefault();
        onApply({ direction, axis });
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
        <fieldset className="pivot-dialog-group">
          <legend>Sort options</legend>
          <label className="pivot-options-check" htmlFor={ascId}>
            <input
              id={ascId}
              type="radio"
              name="pivot-sort-order"
              checked={direction === 'asc'}
              onChange={() => setDirection('asc')}
            />
            <span>Smallest to Largest</span>
          </label>
          <label className="pivot-options-check" htmlFor={descId}>
            <input
              id={descId}
              type="radio"
              name="pivot-sort-order"
              checked={direction === 'desc'}
              onChange={() => setDirection('desc')}
            />
            <span>Largest to Smallest</span>
          </label>
        </fieldset>

        <fieldset className="pivot-dialog-group">
          <legend>Sort direction</legend>
          <label className="pivot-options-check" htmlFor={topToBottomId}>
            <input
              id={topToBottomId}
              type="radio"
              name="pivot-sort-direction"
              disabled={!context.canSortTopToBottom}
              checked={axis === 'rows'}
              onChange={() => setAxis('rows')}
            />
            <span>Top to Bottom</span>
          </label>
          <label className="pivot-options-check" htmlFor={leftToRightId}>
            <input
              id={leftToRightId}
              type="radio"
              name="pivot-sort-direction"
              disabled={!context.canSortLeftToRight}
              checked={axis === 'columns'}
              onChange={() => setAxis('columns')}
            />
            <span>Left to Right</span>
          </label>
        </fieldset>
      </div>

      <fieldset className="pivot-dialog-group">
        <legend>Summary</legend>
        <p style={{ margin: 0, whiteSpace: 'pre-line', lineHeight: 1.45 }}>
          {`${summaryHeader}\n${summaryTarget}`}
        </p>
      </fieldset>
    </ModalDialog>
  );
}
