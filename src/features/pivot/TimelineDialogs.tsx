import { useState } from 'react';
import type { SlicerDocument } from '../../core/slicer';
import type { TimelineDocument } from '../../core/timeline';
import type { DocumentId, WorkbookDocument } from '../../core/workbook';
import { DialogActions, ModalDialog } from '../dialogs';

export function InsertTimelinesDialog({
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
      title="Insert Timelines"
      ariaLabel="Insert Timelines"
      className="insert-slicers-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (checked.size === 0) return;
        onInsert(fields.filter(f => checked.has(f)));
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" disabled={checked.size === 0} onCancel={onCancel} />}
    >
      {fields.length === 0 ? (
        <p className="insert-timelines-empty">
          We can&apos;t create a timeline for this report because it doesn&apos;t have a field formatted as a date.
        </p>
      ) : (
        <div className="insert-slicers-list" role="group" aria-label="Timeline date fields">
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
      )}
    </ModalDialog>
  );
}

export function TimelineReportConnectionsDialog({
  timeline,
  document,
  onSave,
  onCancel,
}: {
  readonly timeline: TimelineDocument;
  readonly document: WorkbookDocument;
  readonly onSave: (pivotIds: readonly DocumentId[]) => void;
  readonly onCancel: () => void;
}) {
  const pivots = document.pivots ?? [];
  const [checked, setChecked] = useState<Set<DocumentId>>(() => new Set(timeline.pivotIds));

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
      title={`Report Connections (${timeline.caption})`}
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

export function FilterConnectionsDialog({
  pivotId,
  pivotName,
  slicers,
  timelines,
  document,
  onSave,
  onCancel,
}: {
  readonly pivotId: DocumentId;
  readonly pivotName: string;
  readonly slicers: readonly SlicerDocument[];
  readonly timelines: readonly TimelineDocument[];
  readonly document: WorkbookDocument;
  readonly onSave: (slicerIds: readonly DocumentId[], timelineIds: readonly DocumentId[]) => void;
  readonly onCancel: () => void;
}) {
  const [checkedSlicers, setCheckedSlicers] = useState<Set<DocumentId>>(
    () => new Set(slicers.filter(s => s.pivotIds.includes(pivotId)).map(s => s.id)),
  );
  const [checkedTimelines, setCheckedTimelines] = useState<Set<DocumentId>>(
    () => new Set(timelines.filter(t => t.pivotIds.includes(pivotId)).map(t => t.id)),
  );

  const toggleSlicer = (id: DocumentId) => {
    setCheckedSlicers(cur => {
      const next = new Set(cur);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };
  const toggleTimeline = (id: DocumentId) => {
    setCheckedTimelines(cur => {
      const next = new Set(cur);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const sheetNameFor = (sheetId: DocumentId) => document.sheets.find(s => s.id === sheetId)?.name ?? '';

  return (
    <ModalDialog
      title={`Filter Connections (${pivotName})`}
      ariaLabel="Filter Connections"
      className="report-connections-dialog"
      onSubmit={event => {
        event.preventDefault();
        onSave([...checkedSlicers], [...checkedTimelines]);
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <p className="report-connections-subtitle">Select Slicers and Timelines to connect to this PivotTable report</p>
      <div className="report-connections-table-wrap" role="group" aria-label="Connected Slicers and Timelines">
        <table className="report-connections-table">
          <thead>
            <tr>
              <th aria-label="Connected" style={{ width: '44px' }} />
              <th>Name</th>
              <th>Type</th>
              <th>Sheet</th>
            </tr>
          </thead>
          <tbody>
            {slicers.length === 0 && timelines.length === 0 ? (
              <tr>
                <td colSpan={4} style={{ padding: '12px', color: 'var(--muted)' }}>
                  No Slicers or Timelines in this workbook.
                </td>
              </tr>
            ) : (
              <>
                {slicers.map(s => (
                  <tr key={`s:${s.id}`} onClick={() => toggleSlicer(s.id)}>
                    <td>
                      <input
                        type="checkbox"
                        aria-label={`Connect slicer ${s.caption}`}
                        checked={checkedSlicers.has(s.id)}
                        onClick={e => e.stopPropagation()}
                        onChange={() => toggleSlicer(s.id)}
                      />
                    </td>
                    <td>{s.caption}</td>
                    <td>Slicer</td>
                    <td>{sheetNameFor(s.sheetId)}</td>
                  </tr>
                ))}
                {timelines.map(t => (
                  <tr key={`t:${t.id}`} onClick={() => toggleTimeline(t.id)}>
                    <td>
                      <input
                        type="checkbox"
                        aria-label={`Connect timeline ${t.caption}`}
                        checked={checkedTimelines.has(t.id)}
                        onClick={e => e.stopPropagation()}
                        onChange={() => toggleTimeline(t.id)}
                      />
                    </td>
                    <td>{t.caption}</td>
                    <td>Timeline</td>
                    <td>{sheetNameFor(t.sheetId)}</td>
                  </tr>
                ))}
              </>
            )}
          </tbody>
        </table>
      </div>
    </ModalDialog>
  );
}
