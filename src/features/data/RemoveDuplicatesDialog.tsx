import { useLayoutEffect, useMemo, useRef, useState, type FormEvent, type RefObject } from 'react';
import type { SheetDocument } from '../../core/workbook';
import { headerLabel } from '../../application/data-commands';
import { columnLetters } from '../../core/formula-references';
import { lastColumn, lastRow } from '../../core/workbook-names';
import { DialogActions } from '../dialogs/DialogActions';
import { DialogTitleBar } from '../dialogs/DialogTitleBar';
import type { SortExtent } from './SortDialog';

function useModal(): RefObject<HTMLDialogElement | null> {
  const dialog = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => {
    if (!dialog.current!.open) dialog.current!.showModal();
  }, []);
  return dialog;
}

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
  const dialog = useModal();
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
    <dialog
      ref={dialog}
      className="paste-dialog remove-duplicates-dialog"
      aria-label="Remove Duplicates"
      onCancel={event => {
        event.preventDefault();
        onCancel();
      }}
    >
      <form onSubmit={handleSubmit}>
        <DialogTitleBar>
          <h2>Remove Duplicates</h2>
          <button
            type="button"
            className="format-dialog-close"
            aria-label="Close Remove Duplicates"
            onClick={onCancel}
          >
            ×
          </button>
        </DialogTitleBar>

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

        <DialogActions disabled={selectedColumns.length === 0} onCancel={onCancel} />
      </form>
    </dialog>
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
  const dialog = useModal();
  const [expand, setExpand] = useState(true);
  const selectionBox = columnLetters(selection.column) + selection.row + ':' +
    columnLetters(lastColumn(selection)) + lastRow(selection);
  const regionBox = columnLetters(region.column) + region.row + ':' +
    columnLetters(lastColumn(region)) + lastRow(region);
  return (
    <dialog
      ref={dialog}
      className="paste-dialog sort-warning-dialog"
      aria-label="Remove Duplicates Warning"
      onCancel={event => {
        event.preventDefault();
        onCancel();
      }}
    >
      <form
        onSubmit={event => {
          event.preventDefault();
          onChoose(expand);
        }}
      >
        <DialogTitleBar>
          <h2>Remove Duplicates Warning</h2>
          <button
            type="button"
            className="format-dialog-close"
            aria-label="Close Remove Duplicates Warning"
            onClick={onCancel}
          >
            ×
          </button>
        </DialogTitleBar>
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
        <DialogActions confirmLabel="Remove Duplicates..." onCancel={onCancel} />
      </form>
    </dialog>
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
  const dialog = useModal();
  const message = removedCount === 0
    ? 'No duplicate values found.'
    : `${removedCount} duplicate ${removedCount === 1 ? 'value' : 'values'} found and removed; ${uniqueCount} unique ${uniqueCount === 1 ? 'value' : 'values'} remain.`;

  return (
    <dialog
      ref={dialog}
      className="paste-dialog remove-duplicates-result-dialog"
      aria-label="Remove Duplicates"
      onCancel={event => {
        event.preventDefault();
        onClose();
      }}
    >
      <form
        onSubmit={event => {
          event.preventDefault();
          onClose();
        }}
      >
        <DialogTitleBar>
          <h2>Remove Duplicates</h2>
          <button
            type="button"
            className="format-dialog-close"
            aria-label="Close Remove Duplicates"
            onClick={onClose}
          >
            ×
          </button>
        </DialogTitleBar>
        <div className="remove-duplicates-result-body">
          <ResultInfoIcon />
          <p>{message}</p>
        </div>
        <div className="dialog-actions">
          <button type="submit" autoFocus>OK</button>
        </div>
      </form>
    </dialog>
  );
}
