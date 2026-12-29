import { useEffect, useId, useLayoutEffect, useMemo, useRef, useState } from 'react';
import type { PivotCellSortContext } from '../../calculation/pivot-engine';
import {
  defaultPivotValueLabel,
  type PivotAxisField,
  type PivotCalculatedField,
  type PivotFieldGroup,
  type PivotGroupBy,
  type PivotLabelFilter,
  type PivotLabelFilterOp,
  type PivotTableDocument,
  type PivotValueFilter,
  type PivotValueFilterOp,
} from '../../core/pivot';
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

const labelFilterOpChoices: readonly { readonly id: PivotLabelFilterOp; readonly label: string }[] = [
  { id: 'equals', label: 'Equals' },
  { id: 'notEquals', label: 'Does Not Equal' },
  { id: 'beginsWith', label: 'Begins With' },
  { id: 'notBeginsWith', label: 'Does Not Begin With' },
  { id: 'endsWith', label: 'Ends With' },
  { id: 'notEndsWith', label: 'Does Not End With' },
  { id: 'contains', label: 'Contains' },
  { id: 'notContains', label: 'Does Not Contain' },
  { id: 'greaterThan', label: 'Greater Than' },
  { id: 'greaterThanOrEqual', label: 'Greater Than Or Equal To' },
  { id: 'lessThan', label: 'Less Than' },
  { id: 'lessThanOrEqual', label: 'Less Than Or Equal To' },
  { id: 'between', label: 'Between' },
  { id: 'notBetween', label: 'Not Between' },
];

const valueFilterOpChoices: readonly { readonly id: PivotValueFilterOp; readonly label: string }[] = [
  { id: 'equals', label: 'Equals' },
  { id: 'notEquals', label: 'Does Not Equal' },
  { id: 'greaterThan', label: 'Greater Than' },
  { id: 'greaterThanOrEqual', label: 'Greater Than Or Equal To' },
  { id: 'lessThan', label: 'Less Than' },
  { id: 'lessThanOrEqual', label: 'Less Than Or Equal To' },
  { id: 'between', label: 'Between' },
  { id: 'notBetween', label: 'Not Between' },
];

export function PivotAxisFilterDialog({
  pivot,
  axisField,
  mode,
  onApply,
  onClear,
  onCancel,
}: {
  readonly pivot: PivotTableDocument;
  readonly axisField: PivotAxisField;
  readonly mode: 'topN' | 'value' | 'label';
  readonly onApply: (patch: { readonly labelFilter?: PivotLabelFilter | undefined; readonly valueFilter?: PivotValueFilter | undefined }) => void;
  readonly onClear: () => void;
  readonly onCancel: () => void;
}) {
  const opId = useId();
  const val1Id = useId();
  const val2Id = useId();
  const dirId = useId();
  const countId = useId();
  const modeId = useId();
  const byFieldId = useId();

  const existingLabel = axisField.labelFilter;
  const existingValue = axisField.valueFilter;
  const existingTopN = existingValue?.kind === 'topN' ? existingValue : undefined;
  const existingCmp = existingValue?.kind === 'comparison' ? existingValue : undefined;

  const [labelOp, setLabelOp] = useState<PivotLabelFilterOp>(existingLabel?.op ?? 'contains');
  const [labelVal1, setLabelVal1] = useState(existingLabel?.value ?? '');
  const [labelVal2, setLabelVal2] = useState(existingLabel?.value2 ?? '');

  const [valueOp, setValueOp] = useState<PivotValueFilterOp>(existingCmp?.op ?? 'greaterThan');
  const [valueFieldId, setValueFieldId] = useState(
    existingValue?.valueFieldId ?? pivot.values[0]?.id ?? '',
  );
  const [val1, setVal1] = useState(String(existingCmp?.value ?? 0));
  const [val2, setVal2] = useState(String(existingCmp?.value2 ?? 0));

  const [topDir, setTopDir] = useState<'top' | 'bottom'>(existingTopN?.direction ?? 'top');
  const [topCount, setTopCount] = useState(String(existingTopN?.count ?? 10));
  const [topMode, setTopMode] = useState<'items' | 'percent' | 'sum'>(existingTopN?.mode ?? 'items');
  const [error, setError] = useState('');

  const hasExisting = mode === 'label' ? Boolean(existingLabel) : Boolean(existingValue);
  const title = mode === 'topN'
    ? `Top 10 Filter (${axisField.fieldName})`
    : mode === 'value'
      ? `Value Filter (${axisField.fieldName})`
      : `Label Filter (${axisField.fieldName})`;

  const needsSecondValue = mode === 'label'
    ? (labelOp === 'between' || labelOp === 'notBetween')
    : (valueOp === 'between' || valueOp === 'notBetween');

  return (
    <ModalDialog
      title={title}
      ariaLabel={title}
      className="pivot-options-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (mode === 'label') {
          onApply({
            labelFilter: {
              op: labelOp,
              value: labelVal1,
              ...(needsSecondValue && { value2: labelVal2 }),
            },
          });
          return;
        }
        if (!valueFieldId) {
          setError('Add a value field before applying a value filter.');
          return;
        }
        if (mode === 'topN') {
          const parsedCount = Number(topCount);
          if (!Number.isFinite(parsedCount) || parsedCount <= 0) {
            setError('Enter a positive number.');
            return;
          }
          onApply({
            valueFilter: {
              kind: 'topN',
              direction: topDir,
              count: parsedCount,
              mode: topMode,
              valueFieldId,
            },
          });
          return;
        }
        const n1 = Number(val1);
        const n2 = Number(val2);
        if (!Number.isFinite(n1) || (needsSecondValue && !Number.isFinite(n2))) {
          setError('Enter valid numeric filter value(s).');
          return;
        }
        onApply({
          valueFilter: {
            kind: 'comparison',
            op: valueOp,
            valueFieldId,
            value: n1,
            ...(needsSecondValue && { value2: n2 }),
          },
        });
      }}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          leftSlot={hasExisting ? (
            <button type="button" onClick={onClear}>Clear Filter</button>
          ) : undefined}
          onCancel={onCancel}
        />
      }
    >
      {mode === 'label' && (
        <fieldset className="pivot-dialog-group">
          <legend>Show items for which the label</legend>
          <div className="pivot-options-row">
            <label htmlFor={opId}>Condition:</label>
            <select id={opId} value={labelOp} onChange={e => setLabelOp(e.currentTarget.value as PivotLabelFilterOp)}>
              {labelFilterOpChoices.map(c => <option key={c.id} value={c.id}>{c.label}</option>)}
            </select>
          </div>
          <div className="pivot-options-row">
            <label htmlFor={val1Id}>Value:</label>
            <input id={val1Id} type="text" value={labelVal1} onChange={e => setLabelVal1(e.currentTarget.value)} />
          </div>
          {needsSecondValue && (
            <div className="pivot-options-row">
              <label htmlFor={val2Id}>And:</label>
              <input id={val2Id} type="text" value={labelVal2} onChange={e => setLabelVal2(e.currentTarget.value)} />
            </div>
          )}
        </fieldset>
      )}

      {mode === 'value' && (
        <fieldset className="pivot-dialog-group">
          <legend>Show items for which</legend>
          <div className="pivot-options-row">
            <label htmlFor={byFieldId}>Value field:</label>
            <select id={byFieldId} value={valueFieldId} onChange={e => setValueFieldId(e.currentTarget.value)}>
              {pivot.values.map(v => (
                <option key={v.id} value={v.id}>
                  {v.customName ?? defaultPivotValueLabel(v.fieldName, v.aggregation)}
                </option>
              ))}
            </select>
          </div>
          <div className="pivot-options-row">
            <label htmlFor={opId}>Condition:</label>
            <select id={opId} value={valueOp} onChange={e => setValueOp(e.currentTarget.value as PivotValueFilterOp)}>
              {valueFilterOpChoices.map(c => <option key={c.id} value={c.id}>{c.label}</option>)}
            </select>
          </div>
          <div className="pivot-options-row">
            <label htmlFor={val1Id}>Value:</label>
            <input id={val1Id} type="number" step="any" value={val1} onChange={e => { setError(''); setVal1(e.currentTarget.value); }} />
          </div>
          {needsSecondValue && (
            <div className="pivot-options-row">
              <label htmlFor={val2Id}>And:</label>
              <input id={val2Id} type="number" step="any" value={val2} onChange={e => { setError(''); setVal2(e.currentTarget.value); }} />
            </div>
          )}
        </fieldset>
      )}

      {mode === 'topN' && (
        <fieldset className="pivot-dialog-group">
          <legend>Show</legend>
          <div className="pivot-options-inline-row">
            <select id={dirId} aria-label="Direction" value={topDir} onChange={e => setTopDir(e.currentTarget.value as 'top' | 'bottom')}>
              <option value="top">Top</option>
              <option value="bottom">Bottom</option>
            </select>
            <input id={countId} aria-label="Count" type="number" min={1} step="any" value={topCount} onChange={e => { setError(''); setTopCount(e.currentTarget.value); }} />
            <select id={modeId} aria-label="Mode" value={topMode} onChange={e => setTopMode(e.currentTarget.value as 'items' | 'percent' | 'sum')}>
              <option value="items">Items</option>
              <option value="percent">Percent</option>
              <option value="sum">Sum</option>
            </select>
          </div>
          <div className="pivot-options-row">
            <label htmlFor={byFieldId}>by:</label>
            <select id={byFieldId} value={valueFieldId} onChange={e => setValueFieldId(e.currentTarget.value)}>
              {pivot.values.map(v => (
                <option key={v.id} value={v.id}>
                  {v.customName ?? defaultPivotValueLabel(v.fieldName, v.aggregation)}
                </option>
              ))}
            </select>
          </div>
        </fieldset>
      )}

      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}


function quoteCalcFieldName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/u.test(name) ? name : `'${name.replace(/'/gu, '\'\'')}'`;
}

function nextDefaultCalcFieldName(
  existing: readonly PivotCalculatedField[],
  sourceFields: readonly string[],
): string {
  const used = new Set([
    ...existing.map(cf => cf.name.toLowerCase()),
    ...sourceFields.map(f => f.toLowerCase()),
  ]);
  for (let i = 1; ; i++) {
    const candidate = `Field${i}`;
    if (!used.has(candidate.toLowerCase())) return candidate;
  }
}

export function CalculatedFieldDialog({
  pivot,
  sourceFields,
  onSave,
  onDelete,
  onCancel,
}: {
  readonly pivot: PivotTableDocument;
  readonly sourceFields: readonly string[];
  readonly onSave: (field: PivotCalculatedField, previousName?: string, keepOpen?: boolean) => void;
  readonly onDelete: (name: string, keepOpen?: boolean) => void;
  readonly onCancel: () => void;
}) {
  const nameId = useId();
  const formulaId = useId();
  const fieldsListId = useId();
  const formulaRef = useRef<HTMLInputElement>(null);
  const comboRef = useRef<HTMLDivElement>(null);
  const existing = pivot.calculatedFields ?? [];

  const allFields = useMemo(() => {
    const seen = new Set(sourceFields.map(f => f.toLowerCase()));
    const extras = existing.map(cf => cf.name).filter(n => !seen.has(n.toLowerCase()));
    return extras.length > 0 ? [...sourceFields, ...extras] : sourceFields;
  }, [sourceFields, existing]);

  const [name, setName] = useState(() => nextDefaultCalcFieldName(existing, sourceFields));
  const [formula, setFormula] = useState('= 0');
  const [dropdownOpen, setDropdownOpen] = useState(false);
  const [hasCommitted, setHasCommitted] = useState(false);
  const [pickedField, setPickedField] = useState(allFields[0] ?? '');
  const [error, setError] = useState('');

  const matchedExisting = existing.find(cf => cf.name.toLowerCase() === name.trim().toLowerCase());

  useEffect(() => {
    if (!dropdownOpen) return;
    const onPointerDown = (e: MouseEvent) => {
      if (comboRef.current && !comboRef.current.contains(e.target as Node)) {
        setDropdownOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        setDropdownOpen(false);
      }
    };
    document.addEventListener('mousedown', onPointerDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('mousedown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [dropdownOpen]);

  const selectExisting = (target: PivotCalculatedField) => {
    setError('');
    setName(target.name);
    setFormula(target.formula.startsWith('=') ? target.formula : `=${target.formula}`);
    setDropdownOpen(false);
  };

  const insertField = (fieldName: string) => {
    if (!fieldName) return;
    const token = quoteCalcFieldName(fieldName);
    const input = formulaRef.current;
    const trimmed = formula.trim();
    if (!trimmed || trimmed === '=' || trimmed === '= 0' || trimmed === '=0') {
      const next = `=${token}`;
      setFormula(next);
      setError('');
      requestAnimationFrame(() => {
        if (!formulaRef.current) return;
        formulaRef.current.focus();
        formulaRef.current.setSelectionRange(next.length, next.length);
      });
      return;
    }
    const start = input?.selectionStart ?? formula.length;
    const end = input?.selectionEnd ?? formula.length;
    const next = `${formula.slice(0, start)}${token}${formula.slice(end)}`;
    const caret = start + token.length;
    setFormula(next);
    setError('');
    requestAnimationFrame(() => {
      if (!formulaRef.current) return;
      formulaRef.current.focus();
      formulaRef.current.setSelectionRange(caret, caret);
    });
  };

  const validateAndCommit = (keepOpen: boolean) => {
    const trimmedName = name.trim();
    const trimmedFormula = formula.trim().replace(/^=/u, '').trim();
    if (!trimmedName) {
      setError('Enter a name for the calculated field.');
      return;
    }
    if (!trimmedFormula) {
      setError('Enter a formula for the calculated field.');
      return;
    }
    const dupSource = sourceFields.some(f => f.toLowerCase() === trimmedName.toLowerCase());
    if (dupSource) {
      setError('Calculated field name cannot match an existing source field.');
      return;
    }
    onSave(
      { name: trimmedName, formula: trimmedFormula },
      matchedExisting?.name,
      keepOpen,
    );
    if (keepOpen) {
      setHasCommitted(true);
      setError('');
      if (!matchedExisting) {
        const nextList = [...existing, { name: trimmedName, formula: trimmedFormula }];
        setName(nextDefaultCalcFieldName(nextList, sourceFields));
        setFormula('= 0');
      }
    }
  };

  const handleDelete = () => {
    if (!matchedExisting) return;
    const remaining = existing.filter(cf => cf.name !== matchedExisting.name);
    onDelete(matchedExisting.name, true);
    setHasCommitted(true);
    setError('');
    setName(nextDefaultCalcFieldName(remaining, sourceFields));
    setFormula('= 0');
    setDropdownOpen(false);
  };

  const isUntouchedDefault = !matchedExisting &&
    /^field\d+$/iu.test(name.trim()) &&
    (formula.trim() === '= 0' || formula.trim() === '=0' || formula.trim() === '0');

  return (
    <ModalDialog
      title="Insert Calculated Field"
      ariaLabel="Insert Calculated Field"
      className="calc-field-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (hasCommitted && isUntouchedDefault) {
          onCancel();
          return;
        }
        validateAndCommit(false);
      }}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          cancelLabel={hasCommitted ? 'Close' : 'Cancel'}
          onCancel={onCancel}
        />
      }
    >
      <div className="calc-field-top">
        <label htmlFor={nameId}>Name:</label>
        <div className="calc-field-combo" ref={comboRef}>
          <input
            id={nameId}
            type="text"
            value={name}
            autoComplete="off"
            onChange={e => {
              setError('');
              setName(e.currentTarget.value);
            }}
          />
          <button
            type="button"
            className="calc-field-combo-toggle"
            aria-label="Select existing calculated field"
            aria-haspopup="listbox"
            aria-expanded={dropdownOpen}
            onClick={() => setDropdownOpen(open => !open)}
          >
            ▾
          </button>
          {dropdownOpen && (
            <div className="calc-field-dropdown" role="listbox" aria-label="Calculated fields">
              {existing.length === 0 ? (
                <div className="calc-field-dropdown-empty">No calculated fields</div>
              ) : (
                existing.map(cf => (
                  <button
                    key={cf.name}
                    type="button"
                    role="option"
                    aria-selected={matchedExisting?.name === cf.name}
                    onClick={() => selectExisting(cf)}
                  >
                    {cf.name}
                  </button>
                ))
              )}
            </div>
          )}
        </div>
        <button
          type="button"
          className="calc-field-side-btn"
          onClick={() => validateAndCommit(true)}
        >
          {matchedExisting ? 'Modify' : 'Add'}
        </button>

        <label htmlFor={formulaId}>Formula:</label>
        <input
          ref={formulaRef}
          id={formulaId}
          type="text"
          value={formula}
          onChange={e => {
            setError('');
            setFormula(e.currentTarget.value);
          }}
        />
        <button
          type="button"
          className="calc-field-side-btn"
          disabled={!matchedExisting}
          onClick={handleDelete}
        >
          Delete
        </button>
      </div>

      <hr className="calc-field-divider" />

      <div className="calc-field-fields-section">
        <label htmlFor={fieldsListId}>Fields:</label>
        <div className="calc-field-fields-col">
          <select
            id={fieldsListId}
            className="calc-field-listbox"
            aria-label="Fields"
            size={8}
            value={pickedField}
            onChange={e => setPickedField(e.currentTarget.value)}
            onDoubleClick={() => insertField(pickedField)}
          >
            {allFields.map(f => <option key={f} value={f}>{f}</option>)}
          </select>
          <div className="calc-field-insert-row">
            <button
              type="button"
              disabled={!pickedField}
              onClick={() => insertField(pickedField)}
            >
              Insert Field
            </button>
          </div>
        </div>
      </div>

      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}

const dateGroupUnits: readonly { readonly id: PivotGroupBy; readonly label: string; readonly virtualName?: string }[] = [
  { id: 'seconds', label: 'Seconds' },
  { id: 'minutes', label: 'Minutes' },
  { id: 'hours', label: 'Hours' },
  { id: 'days', label: 'Days' },
  { id: 'months', label: 'Months' },
  { id: 'quarters', label: 'Quarters', virtualName: 'Quarters' },
  { id: 'years', label: 'Years', virtualName: 'Years' },
];

export function PivotGroupDialog({
  fieldName,
  isDate,
  minValue,
  maxValue,
  existingGroups,
  onApply,
  onCancel,
}: {
  readonly fieldName: string;
  readonly isDate: boolean;
  readonly minValue: number | undefined;
  readonly maxValue: number | undefined;
  readonly existingGroups: readonly PivotFieldGroup[];
  readonly onApply: (groups: readonly PivotFieldGroup[]) => void;
  readonly onCancel: () => void;
}) {
  const startId = useId();
  const endId = useId();
  const byId = useId();

  const [startText, setStartText] = useState(
    minValue !== undefined
      ? (isDate ? new Date(Math.round((minValue - 25_569) * 86_400_000)).toISOString().slice(0, 10) : String(minValue))
      : '',
  );
  const [endText, setEndText] = useState(
    maxValue !== undefined
      ? (isDate ? new Date(Math.round((maxValue - 25_569) * 86_400_000)).toISOString().slice(0, 10) : String(maxValue))
      : '',
  );
  const [stepText, setStepText] = useState(
    String(existingGroups[0]?.step ?? (minValue !== undefined && maxValue !== undefined && maxValue > minValue
      ? Math.max(1, Math.round((maxValue - minValue) / 5))
      : 10)),
  );
  const [selectedUnits, setSelectedUnits] = useState<Set<PivotGroupBy>>(() => {
    if (existingGroups.length > 0 && isDate) {
      return new Set(existingGroups.map(g => g.groupBy));
    }
    return new Set<PivotGroupBy>(['months']);
  });
  const [error, setError] = useState('');

  const parseDate = (text: string): number | undefined => {
    const trimmed = text.trim();
    if (!trimmed) return undefined;
    const m = /^(\d{4})-(\d{2})-(\d{2})$/u.exec(trimmed);
    if (!m) return undefined;
    return Math.round(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) / 86_400_000 + 25_569);
  };

  const toggleUnit = (u: PivotGroupBy) => {
    setSelectedUnits(cur => {
      const next = new Set(cur);
      if (next.has(u)) next.delete(u);
      else next.add(u);
      return next;
    });
    setError('');
  };

  return (
    <ModalDialog
      title={`Grouping (${fieldName})`}
      ariaLabel={`Grouping (${fieldName})`}
      className="pivot-options-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (isDate) {
          if (selectedUnits.size === 0) {
            setError('Select at least one grouping unit.');
            return;
          }
          const start = parseDate(startText);
          const end = parseDate(endText);
          const ordered = dateGroupUnits.filter(u => selectedUnits.has(u.id));
          const groups: PivotFieldGroup[] = ordered.map((u, idx) => {
            const isInnermost = idx === 0;
            const gName = isInnermost ? fieldName : (u.virtualName ?? u.label);
            return {
              name: gName,
              baseField: fieldName,
              groupBy: u.id,
              ...(start !== undefined && { start }),
              ...(end !== undefined && { end }),
            };
          });
          onApply(groups);
          return;
        }
        const step = Number(stepText);
        if (!Number.isFinite(step) || step <= 0) {
          setError('Enter a positive grouping interval.');
          return;
        }
        const start = startText.trim() !== '' ? Number(startText) : undefined;
        const end = endText.trim() !== '' ? Number(endText) : undefined;
        onApply([{
          name: fieldName,
          baseField: fieldName,
          groupBy: 'range',
          ...(start !== undefined && Number.isFinite(start) && { start }),
          ...(end !== undefined && Number.isFinite(end) && { end }),
          step,
        }]);
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <fieldset className="pivot-dialog-group">
        <legend>Auto</legend>
        <div className="pivot-options-row">
          <label htmlFor={startId}>Starting at:</label>
          <input
            id={startId}
            type={isDate ? 'date' : 'number'}
            step={isDate ? undefined : 'any'}
            value={startText}
            onChange={e => setStartText(e.currentTarget.value)}
          />
        </div>
        <div className="pivot-options-row">
          <label htmlFor={endId}>Ending at:</label>
          <input
            id={endId}
            type={isDate ? 'date' : 'number'}
            step={isDate ? undefined : 'any'}
            value={endText}
            onChange={e => setEndText(e.currentTarget.value)}
          />
        </div>
      </fieldset>

      {isDate ? (
        <fieldset className="pivot-dialog-group">
          <legend>By</legend>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '4px 12px' }}>
            {dateGroupUnits.map(u => (
              <label key={u.id} className="pivot-options-check">
                <input
                  type="checkbox"
                  checked={selectedUnits.has(u.id)}
                  onChange={() => toggleUnit(u.id)}
                />
                <span>{u.label}</span>
              </label>
            ))}
          </div>
        </fieldset>
      ) : (
        <fieldset className="pivot-dialog-group">
          <legend>Interval</legend>
          <div className="pivot-options-row">
            <label htmlFor={byId}>By:</label>
            <input
              id={byId}
              type="number"
              step="any"
              value={stepText}
              onChange={e => { setError(''); setStepText(e.currentTarget.value); }}
            />
          </div>
        </fieldset>
      )}

      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
