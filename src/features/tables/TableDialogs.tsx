import { useEffect, useLayoutEffect, useMemo, useRef, useState, type FormEvent, type KeyboardEvent, type MouseEvent } from 'react';
import { evaluateFormulaNameDisplay, indexNativeInputs } from '../../calculation/native-calculator';
import { findCell, resolvedCellStyle, type CellDocument, type CellExtent, type WorkbookDocument, type WorkbookName } from '../../core/workbook';
import { nameRefersTo, tableInputExtent } from '../../core/workbook-names';
import { refersTo } from '../../application/table-commands';
import { DialogActions, ModalDialog } from '../dialogs';
import { formatCellValue } from '../../core/formats/cell-format';

export interface DefinitionDraft {
  readonly id?: string;
  readonly name: string;
  readonly comment: string;
  readonly extentText: string;
  readonly scopeSheetId?: string;
  readonly isTable: boolean;
  readonly isEdit: boolean;
  readonly hasHeaders?: boolean;
  readonly lockExtent?: boolean;
}

function formatRangeArrayPreview(
  sheet: WorkbookDocument['sheets'][number],
  extent: CellExtent,
): string {
  if (extent.rows <= 0 || extent.columns <= 0) return '{...}';
  const maxChars = 48;
  const maxCells = 64;
  let scanned = 0;
  let out = '{';
  let truncated = false;
  for (let r = 0; r < extent.rows && !truncated; r++) {
    if (r > 0) out += ';';
    for (let c = 0; c < extent.columns; c++) {
      if (scanned >= maxCells || out.length >= maxChars) {
        truncated = true;
        break;
      }
      if (c > 0) out += ',';
      const row = extent.row + r;
      const column = extent.column + c;
      const cell = findCell(sheet, { row, column });
      const text = cell && cell.content.kind !== 'blank'
        ? formatCellValue(cell, resolvedCellStyle(sheet, { row, column }, cell)?.numberFormat).text
        : '';
      out += `"${text}"`;
      scanned++;
    }
  }
  return truncated ? `${out}...` : `${out}}`;
}

export function NameDefinitionDialog({
  definition,
  sheets = [],
  suspended = false,
  onPickRange,
  onPreviewRefersTo,
  onSubmit,
  onCancel,
}: {
  readonly definition: DefinitionDraft;
  readonly sheets?: readonly { readonly id: string; readonly name: string }[];
  readonly suspended?: boolean;
  readonly onPickRange: (name: string, comment: string, extentText: string, scopeSheetId?: string) => void;
  readonly onPreviewRefersTo?: (refersTo: string | undefined) => void;
  readonly onSubmit: (name: string, comment: string, extentText: string, headers: boolean, scopeSheetId?: string) => string | undefined;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [error, setError] = useState('');
  const [extent, setExtent] = useState(definition.extentText);
  const [headers, setHeaders] = useState(definition.hasHeaders ?? false);

  useEffect(() => {
    setExtent(definition.extentText);
  }, [definition.extentText]);

  useEffect(() => {
    if (definition.hasHeaders !== undefined) setHeaders(definition.hasHeaders);
  }, [definition.hasHeaders]);

  useEffect(() => {
    onPreviewRefersTo?.(suspended ? undefined : extent);
  }, [extent, suspended, onPreviewRefersTo]);

  useEffect(() => () => {
    onPreviewRefersTo?.(undefined);
  }, [onPreviewRefersTo]);

  const { isTable, isEdit } = definition;
  const lockExtent = definition.lockExtent === true;
  const title = isTable ? (isEdit ? 'Edit Table' : 'Create Table') : (isEdit ? 'Edit Name' : 'New Name');

  useLayoutEffect(() => {
    if (!suspended) {
      dialogRef.current?.querySelector<HTMLInputElement>('[name="name"]')?.focus();
    }
  }, [title, suspended]);

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const data = new FormData(event.currentTarget);
    const name = String(data.get('name') ?? '').trim();
    const comment = String(data.get('comment') ?? '');
    const currentExtent = String(data.get('extent') ?? extent).trim();
    const rawScope = String(data.get('scope') ?? '');
    const scopeSheetId = !isTable && !isEdit ? (rawScope || undefined) : definition.scopeSheetId;
    const err = onSubmit(name, comment, currentExtent, headers, scopeSheetId);
    if (err) setError(err);
  }

  return (
    <ModalDialog
      title={title}
      className="name-definition-dialog"
      bodyClassName="name-dialog-fields"
      dialogRef={dialogRef}
      suspended={suspended}
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
          <label className="name-dialog-row">
            <span className="name-dialog-label">Name:</span>
            <input
              type="text"
              name="name"
              aria-label="Name"
              defaultValue={definition.name}
              maxLength={255}
              required
            />
          </label>

          {!isTable && !isEdit ? (
            <label className="name-dialog-row">
              <span className="name-dialog-label">Scope:</span>
              <select name="scope" aria-label="Scope" defaultValue={definition.scopeSheetId ?? ''}>
                <option value="">Workbook</option>
                {sheets.map(s => (
                  <option key={s.id} value={s.id}>{s.name}</option>
                ))}
              </select>
            </label>
          ) : (
            <div className="name-dialog-row">
              <span className="name-dialog-label">Scope:</span>
              <span className="name-dialog-scope">
                {definition.scopeSheetId
                  ? (sheets.find(s => s.id === definition.scopeSheetId)?.name ?? 'Workbook')
                  : 'Workbook'}
              </span>
            </div>
          )}

          <label className="name-dialog-row">
            <span className="name-dialog-label">Comment:</span>
            <textarea
              name="comment"
              aria-label="Comment"
              defaultValue={definition.comment}
              maxLength={32767}
              rows={3}
            />
          </label>

          <label className="name-dialog-row">
            <span className="name-dialog-label">{isTable ? 'Range:' : 'Refers to:'}</span>
            <div className="range-input-row">
              <input
                type="text"
                name="extent"
                aria-label={isTable ? 'Range' : 'Refers to'}
                value={extent}
                disabled={lockExtent}
                onChange={e => setExtent(e.target.value)}
                required
              />
              <button
                type="button"
                className="range-pick-btn"
                aria-label="Select range from worksheet"
                title="Select range from worksheet"
                disabled={lockExtent}
                onClick={event => {
                  const data = new FormData(event.currentTarget.form!);
                  const rawScope = String(data.get('scope') ?? '');
                  const scopeSheetId = !isTable && !isEdit ? (rawScope || undefined) : definition.scopeSheetId;
                  onPickRange(String(data.get('name') ?? ''), String(data.get('comment') ?? ''), extent, scopeSheetId);
                }}
              >
                ...
              </button>
            </div>
          </label>

          {isTable && !isEdit && (
            <label className="structure-checkbox table-headers-check">
              <input
                type="checkbox"
                name="headers"
                aria-label="My table has headers"
                checked={headers}
                onChange={e => setHeaders(e.target.checked)}
              />
              <span>My table has headers</span>
            </label>
          )}

          {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}

export function NameManagerDialog({
  document,
  suspended = false,
  onNew,
  onEdit,
  onDelete,
  onApplyExtent,
  onPickRange,
  onPreviewRefersTo,
  pickedExtent,
  onConsumePick,
  onClose,
}: {
  readonly document: WorkbookDocument;
  readonly suspended?: boolean;
  readonly onNew: () => void;
  readonly onEdit: (name: WorkbookName) => void;
  readonly onDelete: (ids: readonly string[]) => void;
  readonly onApplyExtent: (id: string, extentText: string) => string | undefined;
  readonly onPickRange: (extentText: string) => void;
  readonly onPreviewRefersTo?: (refersTo: string | undefined) => void;
  readonly pickedExtent?: string | undefined;
  readonly onConsumePick: () => void;
  readonly onClose: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const filterWrapRef = useRef<HTMLDivElement>(null);
  const filterBtnRef = useRef<HTMLButtonElement>(null);
  const [selectedIds, setSelectedIds] = useState<ReadonlySet<string>>(() =>
    new Set(document.names[0] ? [document.names[0].id] : []),
  );
  const [anchorId, setAnchorId] = useState<string | undefined>(() => document.names[0]?.id);
  const [focusId, setFocusId] = useState<string | undefined>(() => document.names[0]?.id);
  const [filterOpen, setFilterOpen] = useState(false);
  const [scopeFilter, setScopeFilter] = useState<'worksheet' | 'workbook' | null>(null);
  const [errorFilter, setErrorFilter] = useState<'errors' | 'noErrors' | null>(null);
  const [kindFilter, setKindFilter] = useState<'defined' | 'table' | null>(null);
  const [refersDraft, setRefersDraft] = useState('');
  const [refersFocused, setRefersFocused] = useState(false);
  const [error, setError] = useState('');

  const formulaNameValues = useMemo(() => {
    const result = new Map<string, { readonly text: string; readonly isError: boolean }>();
    const formulaNames = document.names.filter(n => n.formula !== undefined);
    if (formulaNames.length === 0) return result;
    const sharedInputs = indexNativeInputs(document);
    for (const name of formulaNames) {
      result.set(name.id, evaluateFormulaNameDisplay(document, name, sharedInputs));
    }
    return result;
  }, [document]);

  function nameHasError(name: WorkbookName): boolean {
    if (name.formula !== undefined) {
      return formulaNameValues.get(name.id)?.isError ?? true;
    }
    if (name.area.invalid) return true;
    const sheet = document.sheets.find(s => s.id === name.area.sheetId);
    if (!sheet) return true;
    if (!name.isTable && name.area.rows === 1 && name.area.columns === 1) {
      const cell = sheet.cells.find(c => c.row === name.area.row && c.column === name.area.column);
      if (cell?.cache?.kind === 'error') return true;
    }
    return false;
  }

  const filteredNames = document.names.filter(n => {
    if (scopeFilter === 'worksheet' && !n.scopeSheetId) return false;
    if (scopeFilter === 'workbook' && n.scopeSheetId !== undefined) return false;
    if (errorFilter === 'errors' && !nameHasError(n)) return false;
    if (errorFilter === 'noErrors' && nameHasError(n)) return false;
    if (kindFilter === 'defined' && n.isTable) return false;
    if (kindFilter === 'table' && !n.isTable) return false;
    return true;
  }).sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));

  const visibleSelected = filteredNames.filter(n => selectedIds.has(n.id));
  const selectedName = visibleSelected.length === 1 ? visibleSelected[0] : undefined;
  const canDeleteSelected = visibleSelected.length > 0 && visibleSelected.every(n => !n.isTable);
  const hasActiveFilter = scopeFilter !== null || errorFilter !== null || kindFilter !== null;
  const skipReset = useRef(false);

  useEffect(() => {
    if (!filterOpen) return;
    function onPointerDown(event: globalThis.PointerEvent) {
      if (!filterWrapRef.current?.contains(event.target as Node)) setFilterOpen(false);
    }
    function onKeyDown(event: globalThis.KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        setFilterOpen(false);
        filterBtnRef.current?.focus();
      }
    }
    window.addEventListener('pointerdown', onPointerDown, true);
    window.addEventListener('keydown', onKeyDown, true);
    return () => {
      window.removeEventListener('pointerdown', onPointerDown, true);
      window.removeEventListener('keydown', onKeyDown, true);
    };
  }, [filterOpen]);

  useEffect(() => {
    if (!pickedExtent || !selectedName) return;
    skipReset.current = true;
    setRefersDraft(pickedExtent);
    setError('');
    onConsumePick();
  }, [pickedExtent, onConsumePick, selectedName]);

  useEffect(() => {
    if (skipReset.current) {
      skipReset.current = false;
      return;
    }
    setRefersDraft(selectedName ? nameRefersTo(document, selectedName) : '');
    setError('');
  }, [document, selectedName]);

  const extentLocked = !selectedName || selectedName.isTable === true;

  useEffect(() => {
    if (suspended || !refersFocused || extentLocked) {
      onPreviewRefersTo?.(undefined);
      return;
    }
    onPreviewRefersTo?.(refersDraft);
  }, [suspended, refersFocused, extentLocked, refersDraft, onPreviewRefersTo]);

  useEffect(() => () => {
    onPreviewRefersTo?.(undefined);
  }, [onPreviewRefersTo]);

  function cellDisplayValue(name: WorkbookName): string {
    if (name.formula !== undefined) {
      return formulaNameValues.get(name.id)?.text ?? '#REF!';
    }
    if (name.area.invalid) return '#REF!';
    const sheet = document.sheets.find(s => s.id === name.area.sheetId);
    if (!sheet) return '#REF!';
    if (name.isTable) {
      const input = tableInputExtent(name);
      const dataExtent: CellExtent = {
        row: input.row + Number(input.headerRow),
        column: input.column,
        rows: input.rows - Number(input.headerRow),
        columns: input.columns,
      };
      return formatRangeArrayPreview(sheet, dataExtent);
    }
    if (name.area.rows === 1 && name.area.columns === 1) {
      const cell = findCell(sheet, name.area);
      return formatCellValue(cell, resolvedCellStyle(sheet, name.area, cell)?.numberFormat).text;
    }
    return formatRangeArrayPreview(sheet, name.area);
  }

  function handleApply() {
    if (!selectedName || selectedName.isTable) return;
    const err = onApplyExtent(selectedName.id, refersDraft);
    if (err) setError(err);
    else setError('');
  }

  function handleRevert() {
    if (selectedName) {
      setRefersDraft(nameRefersTo(document, selectedName));
      setError('');
    }
  }

  function handleRowClick(event: MouseEvent<HTMLTableRowElement>, item: WorkbookName) {
    const ctrl = event.ctrlKey || event.metaKey;
    const shift = event.shiftKey;
    if (shift && anchorId) {
      const anchorIdx = filteredNames.findIndex(n => n.id === anchorId);
      const clickedIdx = filteredNames.findIndex(n => n.id === item.id);
      if (anchorIdx >= 0 && clickedIdx >= 0) {
        const lo = Math.min(anchorIdx, clickedIdx);
        const hi = Math.max(anchorIdx, clickedIdx);
        const next = new Set(ctrl ? selectedIds : []);
        for (let i = lo; i <= hi; i++) next.add(filteredNames[i]!.id);
        setSelectedIds(next);
        setFocusId(item.id);
        return;
      }
    }
    if (ctrl) {
      setSelectedIds(current => {
        const next = new Set(current);
        if (next.has(item.id)) next.delete(item.id);
        else next.add(item.id);
        return next;
      });
      setAnchorId(item.id);
      setFocusId(item.id);
      return;
    }
    setSelectedIds(new Set([item.id]));
    setAnchorId(item.id);
    setFocusId(item.id);
  }

  function handleTableKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a') {
      event.preventDefault();
      setSelectedIds(new Set(filteredNames.map(n => n.id)));
      return;
    }
    if (event.key === 'Delete' && canDeleteSelected) {
      event.preventDefault();
      onDelete(visibleSelected.map(n => n.id));
      return;
    }
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
    event.preventDefault();
    if (filteredNames.length === 0) return;
    const currentId = focusId ?? visibleSelected[0]?.id;
    const index = currentId ? filteredNames.findIndex(item => item.id === currentId) : -1;
    const targetIdx = index < 0 ? 0 : Math.max(0, Math.min(filteredNames.length - 1, index + (event.key === 'ArrowDown' ? 1 : -1)));
    const next = filteredNames[targetIdx]!;
    if (event.shiftKey && anchorId) {
      const anchorIdx = filteredNames.findIndex(n => n.id === anchorId);
      if (anchorIdx >= 0) {
        const lo = Math.min(anchorIdx, targetIdx);
        const hi = Math.max(anchorIdx, targetIdx);
        const range = new Set<string>();
        for (let i = lo; i <= hi; i++) range.add(filteredNames[i]!.id);
        setSelectedIds(range);
        setFocusId(next.id);
        return;
      }
    }
    setSelectedIds(new Set([next.id]));
    setAnchorId(next.id);
    setFocusId(next.id);
  }

  return (
    <ModalDialog
      title="Name Manager"
      size="lg"
      className="name-manager-dialog"
      bodyClassName="name-manager-body"
      dialogRef={dialogRef}
      suspended={suspended}
      onCancel={() => {
        if (filterOpen) {
          setFilterOpen(false);
          filterBtnRef.current?.focus();
          return;
        }
        onClose();
      }}
      footer={
        <div className="dialog-actions">
          <button type="button" onClick={onClose}>Close</button>
        </div>
      }
    >
        <div className="name-manager-toolbar">
          <div className="name-manager-actions">
            <button type="button" className="name-manager-btn" onClick={onNew}>New...</button>
            <button
              type="button"
              className="name-manager-btn"
              disabled={!selectedName}
              onClick={() => { if (selectedName) onEdit(selectedName); }}
            >
              Edit...
            </button>
            <button
              type="button"
              className="name-manager-btn"
              disabled={!canDeleteSelected}
              onClick={() => { if (canDeleteSelected) onDelete(visibleSelected.map(n => n.id)); }}
            >
              Delete
            </button>
          </div>
          <div className="name-manager-filter" ref={filterWrapRef}>
            <button
              ref={filterBtnRef}
              type="button"
              className="name-manager-filter-btn"
              aria-haspopup="menu"
              aria-expanded={filterOpen}
              data-active={hasActiveFilter ? 'true' : undefined}
              onClick={() => setFilterOpen(open => !open)}
            >
              Filter <span className="ribbon-chevron" aria-hidden="true" />
            </button>
            {filterOpen && (
              <div className="name-manager-filter-menu" role="menu" aria-label="Filter names">
                <button
                  type="button"
                  role="menuitem"
                  className="name-manager-filter-item"
                  disabled={!hasActiveFilter}
                  onClick={() => {
                    setScopeFilter(null);
                    setErrorFilter(null);
                    setKindFilter(null);
                    setFilterOpen(false);
                  }}
                >
                  <span className="name-manager-filter-check" aria-hidden="true" />
                  Clear Filter
                </button>
                <hr className="name-manager-filter-divider" />
                <button
                  type="button"
                  role="menuitemcheckbox"
                  aria-checked={scopeFilter === 'worksheet'}
                  className="name-manager-filter-item"
                  onClick={() => {
                    setScopeFilter(c => (c === 'worksheet' ? null : 'worksheet'));
                    setFilterOpen(false);
                  }}
                >
                  <span className="name-manager-filter-check" aria-hidden="true">{scopeFilter === 'worksheet' ? '✓' : ''}</span>
                  Names Scoped to Worksheet
                </button>
                <button
                  type="button"
                  role="menuitemcheckbox"
                  aria-checked={scopeFilter === 'workbook'}
                  className="name-manager-filter-item"
                  onClick={() => {
                    setScopeFilter(c => (c === 'workbook' ? null : 'workbook'));
                    setFilterOpen(false);
                  }}
                >
                  <span className="name-manager-filter-check" aria-hidden="true">{scopeFilter === 'workbook' ? '✓' : ''}</span>
                  Names Scoped to Workbook
                </button>
                <hr className="name-manager-filter-divider" />
                <button
                  type="button"
                  role="menuitemcheckbox"
                  aria-checked={errorFilter === 'errors'}
                  className="name-manager-filter-item"
                  onClick={() => {
                    setErrorFilter(c => (c === 'errors' ? null : 'errors'));
                    setFilterOpen(false);
                  }}
                >
                  <span className="name-manager-filter-check" aria-hidden="true">{errorFilter === 'errors' ? '✓' : ''}</span>
                  Names with Errors
                </button>
                <button
                  type="button"
                  role="menuitemcheckbox"
                  aria-checked={errorFilter === 'noErrors'}
                  className="name-manager-filter-item"
                  onClick={() => {
                    setErrorFilter(c => (c === 'noErrors' ? null : 'noErrors'));
                    setFilterOpen(false);
                  }}
                >
                  <span className="name-manager-filter-check" aria-hidden="true">{errorFilter === 'noErrors' ? '✓' : ''}</span>
                  Names without Errors
                </button>
                <hr className="name-manager-filter-divider" />
                <button
                  type="button"
                  role="menuitemcheckbox"
                  aria-checked={kindFilter === 'defined'}
                  className="name-manager-filter-item"
                  onClick={() => {
                    setKindFilter(c => (c === 'defined' ? null : 'defined'));
                    setFilterOpen(false);
                  }}
                >
                  <span className="name-manager-filter-check" aria-hidden="true">{kindFilter === 'defined' ? '✓' : ''}</span>
                  Defined Names
                </button>
                <button
                  type="button"
                  role="menuitemcheckbox"
                  aria-checked={kindFilter === 'table'}
                  className="name-manager-filter-item"
                  onClick={() => {
                    setKindFilter(c => (c === 'table' ? null : 'table'));
                    setFilterOpen(false);
                  }}
                >
                  <span className="name-manager-filter-check" aria-hidden="true">{kindFilter === 'table' ? '✓' : ''}</span>
                  Table Names
                </button>
              </div>
            )}
          </div>
        </div>

        <div className="name-manager-table-wrapper" tabIndex={0} aria-label="Workbook names and tables"
          onKeyDown={handleTableKeyDown}>
          <table className="name-manager-grid" aria-multiselectable="true">
            <thead>
              <tr>
                <th style={{ width: '22%' }}>Name</th>
                <th style={{ width: '22%' }}>Value</th>
                <th style={{ width: '28%' }}>Refers To</th>
                <th style={{ width: '12%' }}>Scope</th>
                <th style={{ width: '16%' }}>Comment</th>
              </tr>
            </thead>
            <tbody>
              {filteredNames.map(item => {
                const isSelected = selectedIds.has(item.id);
                const refText = nameRefersTo(document, item);
                return (
                  <tr
                    key={item.id}
                    className={isSelected ? 'selected' : ''}
                    aria-selected={isSelected}
                    aria-label={`${item.name}, ${item.isTable ? 'table' : 'named range'}, ${refText}`}
                    onClick={e => handleRowClick(e, item)}
                    onDoubleClick={() => onEdit(item)}
                  >
                    <td>{(item.isTable ? '▦ ' : '') + item.name}</td>
                    <td>{cellDisplayValue(item)}</td>
                    <td title={refText}>{refText}</td>
                    <td>{item.scopeSheetId ? (document.sheets.find(s => s.id === item.scopeSheetId)?.name ?? 'Workbook') : 'Workbook'}</td>
                    <td>{item.comment ?? ''}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        <div className="name-manager-refers-section">
          <span>Refers to:</span>
          <div className="name-manager-refers-row">
            <button
              type="button"
              className="refers-control-btn"
              aria-label="Cancel refers to edit"
              title="Cancel refers to edit"
              disabled={extentLocked}
              onClick={handleRevert}
            >
              ✕
            </button>
            <button
              type="button"
              className="refers-control-btn"
              aria-label="Apply refers to"
              title="Apply refers to"
              disabled={extentLocked}
              onClick={handleApply}
            >
              ✓
            </button>
            <input
              type="text"
              className="name-manager-refers-input"
              aria-label="Refers to"
              disabled={extentLocked}
              value={refersDraft}
              onFocus={() => setRefersFocused(true)}
              onBlur={() => setRefersFocused(false)}
              onChange={e => setRefersDraft(e.target.value)}
            />
            <button
              type="button"
              className="range-pick-btn"
              aria-label="Select range from worksheet"
              title="Select range from worksheet"
              disabled={extentLocked}
              onClick={() => { if (!extentLocked) onPickRange(refersDraft); }}
            >
              ...
            </button>
          </div>
          {error && <p className="dialog-error" role="alert">{error}</p>}
        </div>
    </ModalDialog>
  );
}

export function RangePickerWidget({
  initialRange,
  onChange,
  onConfirm,
  onCancel,
}: {
  readonly initialRange: string;
  readonly onChange?: (range: string) => void;
  readonly onConfirm: (range: string) => void;
  readonly onCancel: () => void;
}) {
  const [rangeText, setRangeText] = useState(initialRange);

  useEffect(() => {
    setRangeText(initialRange);
  }, [initialRange]);

  return (
    <div className="range-picker-floating-panel">
      <div className="range-picker-heading">Select a worksheet range</div>
      <div className="range-picker-input-row">
        <input
          type="text"
          className="range-picker-input"
          aria-label="Selected worksheet range"
          value={rangeText}
          onChange={e => {
            setRangeText(e.target.value);
            onChange?.(e.target.value);
          }}
        />
        <button type="button" className="range-picker-action-btn" onClick={() => onConfirm(rangeText)}>OK</button>
        <button type="button" className="range-picker-action-btn" onClick={onCancel}>Cancel</button>
      </div>
    </div>
  );
}
