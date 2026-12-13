import { useMemo, useState, type FormEvent } from 'react';
import { headerLabel } from '../../application/data-commands';
import {
  detectDefaultSubtotalGroupByColumn, subtotalFunctions, type SubtotalRequest,
} from '../../application/outline-commands';
import { columnLetters } from '../../core/formula-references';
import type { CellExtent, SheetDocument } from '../../core/workbook';
import { lastColumn } from '../../core/workbook-names';
import { DialogActions, ModalDialog } from '../dialogs';

export function GroupAxisDialog({
  mode,
  onConfirm,
  onCancel,
}: {
  readonly mode: 'group' | 'ungroup';
  readonly onConfirm: (axis: 'row' | 'column') => void;
  readonly onCancel: () => void;
}) {
  const [axis, setAxis] = useState<'row' | 'column'>('row');
  const title = mode === 'group' ? 'Group' : 'Ungroup';

  const handleSubmit = (event: FormEvent) => {
    event.preventDefault();
    onConfirm(axis);
  };

  return (
    <ModalDialog
      title={title}
      size="sm"
      className="outline-axis-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} />}
    >
      <fieldset className="outline-dialog-fieldset">
        <legend>{title}</legend>
        <label className="outline-radio-row">
          <input
            type="radio"
            name="outline-axis"
            value="row"
            checked={axis === 'row'}
            onChange={() => setAxis('row')}
          />
          <span>Rows</span>
        </label>
        <label className="outline-radio-row">
          <input
            type="radio"
            name="outline-axis"
            value="column"
            checked={axis === 'column'}
            onChange={() => setAxis('column')}
          />
          <span>Columns</span>
        </label>
      </fieldset>
    </ModalDialog>
  );
}

export function OutlineSettingsDialog({
  summaryBelow: initialBelow,
  summaryRight: initialRight,
  onConfirm,
  onCancel,
}: {
  readonly summaryBelow: boolean;
  readonly summaryRight: boolean;
  readonly onConfirm: (settings: { summaryBelow: boolean; summaryRight: boolean }) => void;
  readonly onCancel: () => void;
}) {
  const [summaryBelow, setSummaryBelow] = useState(initialBelow);
  const [summaryRight, setSummaryRight] = useState(initialRight);

  const handleSubmit = (event: FormEvent) => {
    event.preventDefault();
    onConfirm({ summaryBelow, summaryRight });
  };

  return (
    <ModalDialog
      title="Settings"
      size="sm"
      className="outline-settings-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} />}
    >
      <fieldset className="outline-dialog-fieldset">
        <legend>Direction</legend>
        <label className="outline-check-row">
          <input
            type="checkbox"
            checked={summaryBelow}
            onChange={e => setSummaryBelow(e.currentTarget.checked)}
          />
          <span>Summary rows below detail</span>
        </label>
        <label className="outline-check-row">
          <input
            type="checkbox"
            checked={summaryRight}
            onChange={e => setSummaryRight(e.currentTarget.checked)}
          />
          <span>Summary columns to right of detail</span>
        </label>
      </fieldset>
    </ModalDialog>
  );
}

export function SubtotalDialog({
  sheet,
  range,
  initialSummaryBelow,
  onApply,
  onRemoveAll,
  onCancel,
}: {
  readonly sheet: SheetDocument;
  readonly range: CellExtent;
  readonly initialSummaryBelow: boolean;
  readonly onApply: (request: SubtotalRequest) => void;
  readonly onRemoveAll: () => void;
  readonly onCancel: () => void;
}) {
  const columns = useMemo(() => {
    const raw: { column: number; label: string }[] = [];
    for (let col = range.column; col <= lastColumn(range); col++) {
      raw.push({ column: col, label: headerLabel(sheet, range.row, col) });
    }
    const counts = new Map<string, number>();
    for (const item of raw) {
      const key = item.label.toLowerCase();
      counts.set(key, (counts.get(key) ?? 0) + 1);
    }
    return raw.map(item => ({
      column: item.column,
      label: (counts.get(item.label.toLowerCase()) ?? 0) > 1
        ? `${item.label} (${columnLetters(item.column)})`
        : item.label,
    }));
  }, [range, sheet]);

  const [groupByColumn, setGroupByColumn] = useState<number>(() =>
    detectDefaultSubtotalGroupByColumn(sheet, range),
  );
  const [functionCode, setFunctionCode] = useState<number>(9);
  const [selectedCols, setSelectedCols] = useState<ReadonlySet<number>>(() => {
    const lastCol = columns.at(-1)?.column;
    return lastCol !== undefined ? new Set([lastCol]) : new Set();
  });
  const [replaceCurrent, setReplaceCurrent] = useState(true);
  const [summaryBelow, setSummaryBelow] = useState(initialSummaryBelow);

  const subtotalColumns = useMemo(
    () => columns.filter(c => selectedCols.has(c.column)).map(c => c.column),
    [columns, selectedCols],
  );

  const toggleColumn = (col: number, checked: boolean) => {
    setSelectedCols(prev => {
      const next = new Set(prev);
      if (checked) next.add(col);
      else next.delete(col);
      return next;
    });
  };

  const handleSubmit = (event: FormEvent) => {
    event.preventDefault();
    if (subtotalColumns.length === 0) return;
    onApply({
      range,
      groupByColumn,
      functionCode,
      subtotalColumns,
      replaceCurrent,
      summaryBelow,
    });
  };

  return (
    <ModalDialog
      title="Subtotal"
      size="sm"
      className="subtotal-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={
        <DialogActions
          disabled={subtotalColumns.length === 0}
          onCancel={onCancel}
          leftSlot={
            <button type="button" onClick={onRemoveAll}>
              Remove All
            </button>
          }
        />
      }
    >
      <div className="subtotal-field">
        <label htmlFor="subtotal-group-by">At each change in:</label>
        <select
          id="subtotal-group-by"
          value={groupByColumn}
          onChange={e => setGroupByColumn(Number(e.currentTarget.value))}
        >
          {columns.map(c => (
            <option key={c.column} value={c.column}>{c.label}</option>
          ))}
        </select>
      </div>

      <div className="subtotal-field">
        <label htmlFor="subtotal-use-fn">Use function:</label>
        <select
          id="subtotal-use-fn"
          value={functionCode}
          onChange={e => setFunctionCode(Number(e.currentTarget.value))}
        >
          {subtotalFunctions.map(fn => (
            <option key={fn.code} value={fn.code}>{fn.label}</option>
          ))}
        </select>
      </div>

      <div className="subtotal-field">
        <span className="subtotal-list-label" id="subtotal-add-to-label">Add subtotal to:</span>
        <div className="subtotal-columns-list" role="group" aria-labelledby="subtotal-add-to-label">
          {columns.map(c => (
            <label key={c.column} className="outline-check-row">
              <input
                type="checkbox"
                checked={selectedCols.has(c.column)}
                onChange={e => toggleColumn(c.column, e.currentTarget.checked)}
              />
              <span>{c.label}</span>
            </label>
          ))}
        </div>
      </div>

      <div className="subtotal-options">
        <label className="outline-check-row">
          <input
            type="checkbox"
            checked={replaceCurrent}
            onChange={e => setReplaceCurrent(e.currentTarget.checked)}
          />
          <span>Replace current subtotals</span>
        </label>
        <label className="outline-check-row">
          <input
            type="checkbox"
            checked={summaryBelow}
            onChange={e => setSummaryBelow(e.currentTarget.checked)}
          />
          <span>Summary below data</span>
        </label>
      </div>
    </ModalDialog>
  );
}
