import { useId, useState } from 'react';
import type { SlicerDocument } from '../../core/slicer';
import type { SlicerPatch } from '../../application/slicer-commands';
import type { DocumentId, WorkbookDocument } from '../../core/workbook';
import { DialogActions, ModalDialog } from '../dialogs';

export function InsertSlicersDialog({
  fields,
  onInsert,
  onCancel,
}: {
  readonly fields: readonly string[];
  readonly onInsert: (selectedFields: readonly string[]) => void;
  readonly onCancel: () => void;
}) {
  const [checked, setChecked] = useState<Set<string>>(() => new Set());

  const toggle = (name: string) => {
    setChecked(cur => {
      const next = new Set(cur);
      if (next.has(name)) next.delete(name);
      else next.add(name);
      return next;
    });
  };

  return (
    <ModalDialog
      title="Insert Slicers"
      ariaLabel="Insert Slicers"
      className="insert-slicers-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (checked.size === 0) return;
        onInsert(fields.filter(f => checked.has(f)));
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" disabled={checked.size === 0} onCancel={onCancel} />}
    >
      <div className="insert-slicers-list" role="group" aria-label="Slicer fields">
        {fields.map(field => (
          <label key={field} className="pivot-options-check insert-slicers-row">
            <input
              type="checkbox"
              checked={checked.has(field)}
              onChange={() => toggle(field)}
            />
            <span>{field}</span>
          </label>
        ))}
      </div>
    </ModalDialog>
  );
}

export function ReportConnectionsDialog({
  slicer,
  document,
  onSave,
  onCancel,
}: {
  readonly slicer: SlicerDocument;
  readonly document: WorkbookDocument;
  readonly onSave: (pivotIds: readonly DocumentId[]) => void;
  readonly onCancel: () => void;
}) {
  const pivots = document.pivots ?? [];
  const [checked, setChecked] = useState<Set<DocumentId>>(() => new Set(slicer.pivotIds));

  const toggle = (id: DocumentId) => {
    setChecked(cur => {
      const next = new Set(cur);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  return (
    <ModalDialog
      title={`Report Connections (${slicer.caption})`}
      ariaLabel="Report Connections"
      className="report-connections-dialog"
      onSubmit={event => {
        event.preventDefault();
        onSave([...checked]);
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <p className="report-connections-subtitle">Select PivotTable and PivotChart reports to connect to this filter</p>
      <div className="report-connections-table-wrap" role="group" aria-label="Connected PivotTables">
        <table className="report-connections-table">
          <thead>
            <tr>
              <th aria-label="Connected" style={{ width: '44px' }} />
              <th>Name</th>
              <th>Sheet</th>
            </tr>
          </thead>
          <tbody>
            {pivots.length === 0 ? (
              <tr>
                <td colSpan={3} style={{ padding: '12px', color: 'var(--muted)' }}>
                  No PivotTables in this workbook.
                </td>
              </tr>
            ) : pivots.map(p => {
              const sheetName = document.sheets.find(s => s.id === p.target.sheetId)?.name ?? '';
              const isChecked = checked.has(p.id);
              return (
                <tr key={p.id} onClick={() => toggle(p.id)}>
                  <td>
                    <input
                      type="checkbox"
                      aria-label={`Connect ${p.name}`}
                      checked={isChecked}
                      onClick={e => e.stopPropagation()}
                      onChange={() => toggle(p.id)}
                    />
                  </td>
                  <td>
                    <span className="report-connections-name">
                      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                        <rect x="2" y="2" width="12" height="12" rx="1" stroke="currentColor" strokeWidth="1.1" />
                        <path d="M2 5.5h12M6 5.5V14" stroke="currentColor" strokeWidth="1" />
                        <path d="M9 11h2.5V8.5" stroke="#5aa9e6" strokeWidth="1.3" strokeLinecap="round" strokeLinejoin="round" />
                      </svg>
                      <span>{p.name}</span>
                    </span>
                  </td>
                  <td>{sheetName}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </ModalDialog>
  );
}

export function SlicerSettingsDialog({
  slicer,
  onSave,
  onCancel,
}: {
  readonly slicer: SlicerDocument;
  readonly onSave: (patch: SlicerPatch) => void;
  readonly onCancel: () => void;
}) {
  const nameId = useId();
  const captionId = useId();
  const [name, setName] = useState(slicer.name);
  const [showHeader, setShowHeader] = useState(slicer.showHeader !== false);
  const [caption, setCaption] = useState(slicer.caption);
  const [sortOrder, setSortOrder] = useState<'asc' | 'desc'>(slicer.sortOrder ?? 'asc');
  const [useCustomLists, setUseCustomLists] = useState(slicer.useCustomLists !== false);

  return (
    <ModalDialog
      title="Slicer Settings"
      ariaLabel="Slicer Settings"
      className="slicer-settings-dialog"
      onSubmit={event => {
        event.preventDefault();
        onSave({
          name: name.trim() || slicer.name,
          showHeader,
          caption,
          sortOrder,
          useCustomLists,
        });
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <div className="slicer-settings-body">
        <div className="slicer-settings-row">
          <span className="slicer-settings-label">Source Name:</span>
          <span>{slicer.fieldName}</span>
        </div>
        <label className="slicer-settings-field" htmlFor={nameId}>
          <span>Name:</span>
          <input id={nameId} type="text" value={name} onChange={e => setName(e.currentTarget.value)} />
        </label>
        <fieldset className="slicer-settings-group">
          <legend>Header</legend>
          <label className="pivot-options-check">
            <input type="checkbox" checked={showHeader} onChange={e => setShowHeader(e.currentTarget.checked)} />
            <span>Display header</span>
          </label>
          <label className="slicer-settings-field" htmlFor={captionId}>
            <span>Caption:</span>
            <input
              id={captionId}
              type="text"
              disabled={!showHeader}
              value={caption}
              onChange={e => setCaption(e.currentTarget.value)}
            />
          </label>
        </fieldset>
        <fieldset className="slicer-settings-group">
          <legend>Item Sorting and Filtering</legend>
          <label className="pivot-options-check">
            <input type="radio" name="slicer-sort" checked={sortOrder === 'asc'} onChange={() => setSortOrder('asc')} />
            <span>Ascending (A to Z)</span>
          </label>
          <label className="pivot-options-check">
            <input type="radio" name="slicer-sort" checked={sortOrder === 'desc'} onChange={() => setSortOrder('desc')} />
            <span>Descending (Z to A)</span>
          </label>
          <label className="pivot-options-check">
            <input
              type="checkbox"
              checked={useCustomLists}
              onChange={e => setUseCustomLists(e.currentTarget.checked)}
            />
            <span>Use Custom Lists when sorting</span>
          </label>
        </fieldset>
      </div>
    </ModalDialog>
  );
}
