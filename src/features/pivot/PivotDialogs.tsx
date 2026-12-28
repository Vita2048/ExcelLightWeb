import { useId, useLayoutEffect, useRef, useState } from 'react';
import type { PivotCellSortContext } from '../../calculation/pivot-engine';
import type { PivotTableDocument } from '../../core/pivot';
import { DialogActions, DialogTabs, ModalDialog } from '../dialogs';
import type { PivotPlacement } from './CreatePivotTableDialog';

type PivotOptionsTab = 'layout' | 'totals' | 'display' | 'printing' | 'data' | 'altText';

const pivotOptionsTabs: readonly { readonly id: PivotOptionsTab; readonly label: string }[] = [
  { id: 'layout', label: 'Layout & Format' },
  { id: 'totals', label: 'Totals & Filters' },
  { id: 'display', label: 'Display' },
  { id: 'printing', label: 'Printing' },
  { id: 'data', label: 'Data' },
  { id: 'altText', label: 'Alt Text' },
];

export function PivotOptionsDialog({
  pivot,
  existingNames = [],
  onSave,
  onCancel,
}: {
  readonly pivot: PivotTableDocument;
  readonly existingNames?: readonly string[];
  readonly onSave: (patch: Partial<Omit<PivotTableDocument, 'id' | 'extent'>>) => void;
  readonly onCancel: () => void;
}) {
  const nameInputId = useId();
  const indentInputId = useId();
  const filterLayoutId = useId();
  const filterWrapId = useId();
  const errorInputId = useId();
  const emptyInputId = useId();
  const fieldSortSourceId = useId();
  const fieldSortAlphaId = useId();
  const altTitleId = useId();
  const altDescId = useId();

  const [tab, setTab] = useState<PivotOptionsTab>('layout');
  const [name, setName] = useState(pivot.name);
  const [nameError, setNameError] = useState('');

  // Layout & Format
  const [mergeLabels, setMergeLabels] = useState(pivot.mergeLabels === true);
  const [compactIndent, setCompactIndent] = useState(String(pivot.compactIndent ?? 1));
  const [filterLayout, setFilterLayout] = useState<'downThenOver' | 'overThenDown'>(pivot.filterLayout ?? 'downThenOver');
  const [filterFieldsPerColumn, setFilterFieldsPerColumn] = useState(String(pivot.filterFieldsPerColumn ?? 0));
  const [showErrorCells, setShowErrorCells] = useState(pivot.showErrorCells === true);
  const [errorCellText, setErrorCellText] = useState(pivot.errorCellText ?? '');
  const [showEmptyCells, setShowEmptyCells] = useState(pivot.showEmptyCells !== false);
  const [emptyCellText, setEmptyCellText] = useState(pivot.emptyCellText ?? '');
  const [autoFitColumns, setAutoFitColumns] = useState(pivot.autoFitColumns !== false);
  const [preserveFormatting, setPreserveFormatting] = useState(pivot.preserveFormatting !== false);

  // Totals & Filters
  const [grandTotalRows, setGrandTotalRows] = useState(pivot.grandTotals.rows);
  const [grandTotalCols, setGrandTotalCols] = useState(pivot.grandTotals.columns);
  const [useCustomLists, setUseCustomLists] = useState(pivot.useCustomLists !== false);

  // Display
  const [showButtons, setShowButtons] = useState(pivot.showButtons !== false);
  const [showTooltips, setShowTooltips] = useState(pivot.showTooltips !== false);
  const [showFieldHeaders, setShowFieldHeaders] = useState(pivot.showFieldHeaders !== false);
  const [showValuesRow, setShowValuesRow] = useState(pivot.hideValuesRow !== true);
  const [showEmptyLabels, setShowEmptyLabels] = useState(pivot.showEmptyLabels !== false);
  const [fieldListSort, setFieldListSort] = useState<'source' | 'alpha'>(pivot.fieldListSort ?? 'source');

  // Printing
  const [printExpandCollapseButtons, setPrintExpandCollapseButtons] = useState(pivot.printExpandCollapseButtons === true);
  const [repeatRowLabelsOnPrint, setRepeatRowLabelsOnPrint] = useState(pivot.repeatRowLabelsOnPrint === true);
  const [setPrintTitles, setSetPrintTitles] = useState(pivot.setPrintTitles === true);

  // Data
  const [enableShowDetails, setEnableShowDetails] = useState(pivot.enableShowDetails !== false);
  const [refreshOnOpen, setRefreshOnOpen] = useState(pivot.refreshOnOpen === true);

  // Alt Text
  const [altTextTitle, setAltTextTitle] = useState(pivot.altTextTitle ?? '');
  const [altTextDescription, setAltTextDescription] = useState(pivot.altTextDescription ?? '');

  return (
    <ModalDialog
      title={`PivotTable Options — ${pivot.name}`}
      ariaLabel="PivotTable Options"
      className="pivot-options-dialog"
      rawBody
      onSubmit={event => {
        event.preventDefault();
        const trimmedName = name.trim();
        if (!trimmedName) {
          setNameError('PivotTable name cannot be empty.');
          return;
        }
        if (existingNames.some(n => n.toUpperCase() === trimmedName.toUpperCase())) {
          setNameError('A PivotTable with this name already exists.');
          return;
        }
        const parsedIndent = Number.parseInt(compactIndent, 10);
        const clampedIndent = Number.isFinite(parsedIndent) ? Math.max(0, Math.min(127, parsedIndent)) : 1;
        const parsedWrap = Number.parseInt(filterFieldsPerColumn, 10);
        const clampedWrap = Number.isFinite(parsedWrap) ? Math.max(0, parsedWrap) : 0;
        onSave({
          name: trimmedName,
          mergeLabels,
          compactIndent: clampedIndent,
          filterLayout,
          filterFieldsPerColumn: clampedWrap,
          showErrorCells,
          errorCellText,
          showEmptyCells,
          emptyCellText,
          autoFitColumns,
          preserveFormatting,
          grandTotals: { rows: grandTotalRows, columns: grandTotalCols },
          useCustomLists,
          showButtons,
          showTooltips,
          showFieldHeaders,
          hideValuesRow: !showValuesRow,
          showEmptyLabels,
          fieldListSort,
          printExpandCollapseButtons,
          repeatRowLabelsOnPrint,
          setPrintTitles,
          enableShowDetails,
          refreshOnOpen,
          altTextTitle,
          altTextDescription,
        });
      }}
      onCancel={onCancel}
      subHeader={
        <>
          <div className="pivot-options-header">
            <div className="pivot-options-row">
              <label htmlFor={nameInputId}>PivotTable Name:</label>
              <input
                id={nameInputId}
                type="text"
                value={name}
                onChange={event => {
                  setNameError('');
                  setName(event.currentTarget.value);
                }}
              />
            </div>
          </div>
          {nameError && <p className="el-dialog-error" role="alert">{nameError}</p>}
          <DialogTabs<PivotOptionsTab>
            ariaLabel="PivotTable options sections"
            tabs={pivotOptionsTabs}
            activeTab={tab}
            onSelect={setTab}
          />
        </>
      }
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <div className="el-dialog-tabpane pivot-options-tabpanel">
        <div role="tabpanel" className={`pivot-options-panel${tab === 'layout' ? '' : ' is-inactive'}`} aria-hidden={tab !== 'layout'}>
          <fieldset className="pivot-dialog-group">
              <legend>Layout</legend>
              <label className="pivot-options-check">
                <input type="checkbox" checked={mergeLabels} onChange={e => setMergeLabels(e.currentTarget.checked)} />
                <span>Merge and center cells with labels</span>
              </label>
              <div className="pivot-options-inline-row">
                <label htmlFor={indentInputId}>When in compact form indent row labels</label>
                <input
                  id={indentInputId}
                  type="number"
                  min={0}
                  max={127}
                  value={compactIndent}
                  onChange={e => setCompactIndent(e.currentTarget.value)}
                />
                <span>character(s)</span>
              </div>
              <div className="pivot-options-row">
                <label htmlFor={filterLayoutId}>Display fields in report filter area:</label>
                <select
                  id={filterLayoutId}
                  value={filterLayout}
                  onChange={e => setFilterLayout(e.currentTarget.value as 'downThenOver' | 'overThenDown')}
                >
                  <option value="downThenOver">Down, Then Over</option>
                  <option value="overThenDown">Over, Then Down</option>
                </select>
              </div>
              <div className="pivot-options-inline-row">
                <label htmlFor={filterWrapId}>Report filter fields per column:</label>
                <input
                  id={filterWrapId}
                  type="number"
                  min={0}
                  value={filterFieldsPerColumn}
                  onChange={e => setFilterFieldsPerColumn(e.currentTarget.value)}
                />
              </div>
            </fieldset>

            <fieldset className="pivot-dialog-group">
              <legend>Format</legend>
              <div className="pivot-options-check-input">
                <label className="pivot-options-check">
                  <input type="checkbox" checked={showErrorCells} onChange={e => setShowErrorCells(e.currentTarget.checked)} />
                  <span>For error values show:</span>
                </label>
                <input
                  id={errorInputId}
                  type="text"
                  aria-label="For error values show:"
                  disabled={!showErrorCells}
                  value={errorCellText}
                  onChange={e => setErrorCellText(e.currentTarget.value)}
                />
              </div>
              <div className="pivot-options-check-input">
                <label className="pivot-options-check">
                  <input type="checkbox" checked={showEmptyCells} onChange={e => setShowEmptyCells(e.currentTarget.checked)} />
                  <span>For empty cells show:</span>
                </label>
                <input
                  id={emptyInputId}
                  type="text"
                  aria-label="For empty cells show:"
                  disabled={!showEmptyCells}
                  value={emptyCellText}
                  placeholder="Leave blank"
                  onChange={e => setEmptyCellText(e.currentTarget.value)}
                />
              </div>
              <label className="pivot-options-check">
                <input type="checkbox" checked={autoFitColumns} onChange={e => setAutoFitColumns(e.currentTarget.checked)} />
                <span>Autofit column widths on update</span>
              </label>
              <label className="pivot-options-check">
                <input type="checkbox" checked={preserveFormatting} onChange={e => setPreserveFormatting(e.currentTarget.checked)} />
                <span>Preserve cell formatting on update</span>
              </label>
            </fieldset>
        </div>

        <div role="tabpanel" className={`pivot-options-panel${tab === 'totals' ? '' : ' is-inactive'}`} aria-hidden={tab !== 'totals'}>
          <fieldset className="pivot-dialog-group">
              <legend>Grand Totals</legend>
              <label className="pivot-options-check">
                <input type="checkbox" checked={grandTotalRows} onChange={e => setGrandTotalRows(e.currentTarget.checked)} />
                <span>Show grand totals for rows</span>
              </label>
              <label className="pivot-options-check">
                <input type="checkbox" checked={grandTotalCols} onChange={e => setGrandTotalCols(e.currentTarget.checked)} />
                <span>Show grand totals for columns</span>
              </label>
            </fieldset>

            <fieldset className="pivot-dialog-group">
              <legend>Sorting</legend>
              <label className="pivot-options-check">
                <input type="checkbox" checked={useCustomLists} onChange={e => setUseCustomLists(e.currentTarget.checked)} />
                <span>Use Custom Lists when sorting</span>
              </label>
            </fieldset>
        </div>

        <div role="tabpanel" className={`pivot-options-panel${tab === 'display' ? '' : ' is-inactive'}`} aria-hidden={tab !== 'display'}>
          <fieldset className="pivot-dialog-group">
              <legend>Display</legend>
              <label className="pivot-options-check">
                <input type="checkbox" checked={showButtons} onChange={e => setShowButtons(e.currentTarget.checked)} />
                <span>Show expand/collapse buttons</span>
              </label>
              <label className="pivot-options-check">
                <input type="checkbox" checked={showTooltips} onChange={e => setShowTooltips(e.currentTarget.checked)} />
                <span>Show contextual tooltips</span>
              </label>
              <label className="pivot-options-check">
                <input type="checkbox" checked={showFieldHeaders} onChange={e => setShowFieldHeaders(e.currentTarget.checked)} />
                <span>Display field captions and filter drop downs</span>
              </label>
              <label className="pivot-options-check">
                <input type="checkbox" checked={showValuesRow} onChange={e => setShowValuesRow(e.currentTarget.checked)} />
                <span>Show the Values row</span>
              </label>
              <label className="pivot-options-check">
                <input type="checkbox" checked={showEmptyLabels} onChange={e => setShowEmptyLabels(e.currentTarget.checked)} />
                <span>Display item labels when no fields are in the values area</span>
              </label>
            </fieldset>

            <fieldset className="pivot-dialog-group">
              <legend>Field List</legend>
              <label className="pivot-options-check" htmlFor={fieldSortAlphaId}>
                <input
                  id={fieldSortAlphaId}
                  type="radio"
                  name="pivot-field-list-sort"
                  checked={fieldListSort === 'alpha'}
                  onChange={() => setFieldListSort('alpha')}
                />
                <span>Sort A to Z</span>
              </label>
              <label className="pivot-options-check" htmlFor={fieldSortSourceId}>
                <input
                  id={fieldSortSourceId}
                  type="radio"
                  name="pivot-field-list-sort"
                  checked={fieldListSort === 'source'}
                  onChange={() => setFieldListSort('source')}
                />
                <span>Sort in data source order</span>
              </label>
            </fieldset>
        </div>

        <div role="tabpanel" className={`pivot-options-panel${tab === 'printing' ? '' : ' is-inactive'}`} aria-hidden={tab !== 'printing'}>
          <fieldset className="pivot-dialog-group">
            <legend>Printing</legend>
            <label className="pivot-options-check">
              <input
                type="checkbox"
                checked={printExpandCollapseButtons}
                onChange={e => setPrintExpandCollapseButtons(e.currentTarget.checked)}
              />
              <span>Print expand/collapse buttons when displayed on PivotTable</span>
            </label>
            <label className="pivot-options-check">
              <input
                type="checkbox"
                checked={repeatRowLabelsOnPrint}
                onChange={e => setRepeatRowLabelsOnPrint(e.currentTarget.checked)}
              />
              <span>Repeat row labels on each printed page</span>
            </label>
            <label className="pivot-options-check">
              <input
                type="checkbox"
                checked={setPrintTitles}
                onChange={e => setSetPrintTitles(e.currentTarget.checked)}
              />
              <span>Set print titles</span>
            </label>
          </fieldset>
        </div>

        <div role="tabpanel" className={`pivot-options-panel${tab === 'data' ? '' : ' is-inactive'}`} aria-hidden={tab !== 'data'}>
          <fieldset className="pivot-dialog-group">
            <legend>PivotTable Data</legend>
            <label className="pivot-options-check">
              <input
                type="checkbox"
                checked={enableShowDetails}
                onChange={e => setEnableShowDetails(e.currentTarget.checked)}
              />
              <span>Enable show details</span>
            </label>
            <label className="pivot-options-check">
              <input
                type="checkbox"
                checked={refreshOnOpen}
                onChange={e => setRefreshOnOpen(e.currentTarget.checked)}
              />
              <span>Refresh data when opening the file</span>
            </label>
          </fieldset>
        </div>

        <div role="tabpanel" className={`pivot-options-panel${tab === 'altText' ? '' : ' is-inactive'}`} aria-hidden={tab !== 'altText'}>
          <fieldset className="pivot-dialog-group">
            <legend>Alternative Text</legend>
            <div className="pivot-options-alt-field">
              <label htmlFor={altTitleId}>Title:</label>
              <input
                id={altTitleId}
                type="text"
                value={altTextTitle}
                onChange={e => setAltTextTitle(e.currentTarget.value)}
              />
            </div>
            <div className="pivot-options-alt-field">
              <label htmlFor={altDescId}>Description:</label>
              <textarea
                id={altDescId}
                rows={5}
                value={altTextDescription}
                onChange={e => setAltTextDescription(e.currentTarget.value)}
              />
            </div>
          </fieldset>
        </div>
      </div>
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
