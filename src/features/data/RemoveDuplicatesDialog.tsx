import { useMemo, useState, type FormEvent } from 'react';
import type { SheetDocument } from '../../core/workbook';
import { headerLabel } from '../../application/data-commands';
import { columnLetters } from '../../core/formula-references';
import { lastColumn, lastRow } from '../../core/workbook-names';
import { DialogActions, ModalDialog } from '../dialogs';
import type { SortExtent } from './SortDialog';

function SelectAllIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true" className="remove-duplicates-btn-icon">
      <rect x="1.5" y="2" width="4" height="4" rx="0.6" fill="none" stroke="var(--accent)" strokeWidth="1.2" />
      <path d="M2.4 4 L3.3 4.9 L4.9 3" fill="none" stroke="var(--formula-reference, #93dc83)" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
      <path d="M7.5 4 H14.5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
      <rect x="1.5" y="7" width="4" height="4" rx="0.6" fill="none" stroke="var(--accent)" strokeWidth="1.2" />
      <path d="M2.4 9 L3.3 9.9 L4.9 8" fill="none" stroke="var(--formula-reference, #93dc83)" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
      <path d="M7.5 9 H14.5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
      <rect x="1.5" y="12" width="4" height="4" rx="0.6" fill="none" stroke="var(--accent)" strokeWidth="1.2" />
      <path d="M2.4 14 L3.3 14.9 L4.9 13" fill="none" stroke="var(--formula-reference, #93dc83)" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
      <path d="M7.5 14 H14.5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
    </svg>
  );
}

function UnselectAllIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true" className="remove-duplicates-btn-icon">
      <rect x="1.5" y="2" width="4" height="4" rx="0.6" fill="none" stroke="var(--muted)" strokeWidth="1.2" />
      <path d="M7.5 4 H14.5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
      <rect x="1.5" y="7" width="4" height="4" rx="0.6" fill="none" stroke="var(--muted)" strokeWidth="1.2" />
      <path d="M7.5 9 H14.5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
      <rect x="1.5" y="12" width="4" height="4" rx="0.6" fill="none" stroke="var(--muted)" strokeWidth="1.2" />
      <path d="M7.5 14 H14.5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
    </svg>
  );
}

function ResultInfoIcon() {
  return (
    <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true" className="remove-duplicates-result-icon">
      <circle cx="12" cy="12" r="10" fill="none" stroke="var(--accent)" strokeWidth="1.6" />
      <path d="M12 10.5 V17" fill="none" stroke="var(--accent)" strokeWidth="1.8" strokeLinecap="round" />
      <circle cx="12" cy="7.2" r="1.1" fill="var(--accent)" />
    </svg>
  );
}

export function RemoveDuplicatesDialog({
  sheet,
  range,
  initialHasHeaders,
  onSubmit,
  onCancel,
}: {
  sheet: SheetDocument;
  range: SortExtent;
  initialHasHeaders: boolean;
  onSubmit: (columns: readonly number[], hasHeaders: boolean) => void;
  onCancel: () => void;
}) {
  const allColumns = useMemo(() => {
    const list: number[] = [];
    for (let col = range.column; col <= lastColumn(range); col++) list.push(col);
    return list;
  }, [range]);

  const [hasHeaders, setHasHeaders] = useState(initialHasHeaders);
  const [selectedSet, setSelectedSet] = useState<ReadonlySet<number>>(() => new Set(allColumns));

  const columnEntries = useMemo(() => {
    const raw = allColumns.map(col => ({
      column: col,
      label: hasHeaders ? headerLabel(sheet, range.row, col) : 'Column ' + columnLetters(col),
    }));
    const counts = new Map<string, number>();
    for (const entry of raw) {
      const key = entry.label.toLowerCase();
      counts.set(key, (counts.get(key) ?? 0) + 1);
    }
    return raw.map(entry => ({
      column: entry.column,
      label: (counts.get(entry.label.toLowerCase()) ?? 0) > 1
        ? `${entry.label} (${columnLetters(entry.column)})`
        : entry.label,
    }));
  }, [allColumns, hasHeaders, range.row, sheet]);

  const selectedColumns = useMemo(
    () => allColumns.filter(col => selectedSet.has(col)),
    [allColumns, selectedSet],
  );

  const toggleColumn = (column: number, checked: boolean) => {
    setSelectedSet(prev => {
      const next = new Set(prev);
      if (checked) next.add(column);
      else next.delete(column);
      return next;
    });
  };

  const handleSubmit = (event: FormEvent) => {
    event.preventDefault();
    if (selectedColumns.length === 0) return;
    onSubmit(selectedColumns, hasHeaders);
  };

  return (
    <ModalDialog
      title="Remove Duplicates"
      className="remove-duplicates-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions disabled={selectedColumns.length === 0} onCancel={onCancel} />}
    >
        <p className="remove-duplicates-desc">
          To delete duplicate values, select one or more columns that contain duplicates.
        </p>

        <div className="remove-duplicates-toolbar">
          <button
            type="button"
            className="remove-duplicates-tool-btn"
            onClick={() => setSelectedSet(new Set(allColumns))}
          >
            <SelectAllIcon />
            Select All
          </button>
          <button
            type="button"
            className="remove-duplicates-tool-btn"
            onClick={() => setSelectedSet(new Set())}
          >
            <UnselectAllIcon />
            Unselect All
          </button>
          <label className="remove-duplicates-header-check">
            <input
              type="checkbox"
              aria-label="My data has headers"
              checked={hasHeaders}
              onChange={event => setHasHeaders(event.currentTarget.checked)}
            />
            My data has headers
          </label>
        </div>

        <div className="remove-duplicates-columns">
          <div className="remove-duplicates-columns-header">Columns</div>
          <div className="remove-duplicates-columns-list" role="group" aria-label="Columns">
            {columnEntries.map(({ column, label }) => (
              <label key={column} className="remove-duplicates-column-row">
                <input
                  type="checkbox"
                  checked={selectedSet.has(column)}
                  onChange={event => toggleColumn(column, event.currentTarget.checked)}
                />
                <span>{label}</span>
              </label>
            ))}
          </div>
        </div>
    </ModalDialog>
  );
}

export function RemoveDuplicatesWarningDialog({
  selection,
  region,
  onChoose,
  onCancel,
}: {
  selection: SortExtent;
  region: SortExtent;
  onChoose: (expand: boolean) => void;
  onCancel: () => void;
}) {
  const [expand, setExpand] = useState(true);
  const selectionBox = columnLetters(selection.column) + selection.row + ':' +
    columnLetters(lastColumn(selection)) + lastRow(selection);
  const regionBox = columnLetters(region.column) + region.row + ':' +
    columnLetters(lastColumn(region)) + lastRow(region);
  return (
    <ModalDialog
      title="Remove Duplicates Warning"
      className="sort-warning-dialog"
      onSubmit={event => {
        event.preventDefault();
        onChoose(expand);
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="Remove Duplicates..." onCancel={onCancel} />}
    >
        <p>There is data next to {selectionBox}. Choose which data to check for duplicates.</p>
        <label className="sort-check">
          <input
            type="radio"
            name="remove-duplicates-range"
            aria-label="Expand the selection"
            checked={expand}
            onChange={() => setExpand(true)}
          />
          Expand the selection
        </label>
        <label className="sort-check">
          <input
            type="radio"
            name="remove-duplicates-range"
            aria-label="Continue with the current selection"
            checked={!expand}
            onChange={() => setExpand(false)}
          />
          Continue with the current selection
        </label>
        <p className="sort-preview">
          {expand
            ? 'Check range: ' + regionBox
            : 'Check range: ' + selectionBox + '. Adjacent columns will stay in place.'}
        </p>
    </ModalDialog>
  );
}

export function RemoveDuplicatesResultDialog({
  removedCount,
  uniqueCount,
  onClose,
}: {
  removedCount: number;
  uniqueCount: number;
  onClose: () => void;
}) {
  const message = removedCount === 0
    ? 'No duplicate values found.'
    : `${removedCount} duplicate ${removedCount === 1 ? 'value' : 'values'} found and removed; ${uniqueCount} unique ${uniqueCount === 1 ? 'value' : 'values'} remain.`;

  return (
    <ModalDialog
      title="Remove Duplicates"
      className="remove-duplicates-result-dialog"
      onSubmit={event => {
        event.preventDefault();
        onClose();
      }}
      onCancel={onClose}
      footer={
        <div className="dialog-actions">
          <button type="submit" autoFocus>OK</button>
        </div>
      }
    >
        <div className="remove-duplicates-result-body">
          <ResultInfoIcon />
          <p>{message}</p>
        </div>
    </ModalDialog>
  );
}
