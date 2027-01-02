import { useRef, useState, type FormEvent } from 'react';
import type { SheetScenario } from '../../core/what-if';
import { DialogActions, ModalDialog } from '../dialogs';

export interface MergeSourceSheet {
  readonly id: string;
  readonly name: string;
  readonly scenarios: readonly SheetScenario[];
}

export interface MergeSourceBook {
  readonly id: string;
  readonly label: string;
  readonly sheets: readonly MergeSourceSheet[];
}

export interface MergeScenariosDialogProps {
  readonly books: readonly MergeSourceBook[];
  readonly error?: string | undefined;
  readonly onBrowseFile: (file: File) => void;
  readonly onMerge: (scenarios: readonly SheetScenario[]) => void;
  readonly onCancel: () => void;
}

export function MergeScenariosDialog({
  books,
  error,
  onBrowseFile,
  onMerge,
  onCancel,
}: MergeScenariosDialogProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [bookId, setBookId] = useState<string>(books[0]?.id ?? '');
  const activeBook = books.find(b => b.id === bookId) ?? books[0];
  const [sheetId, setSheetId] = useState<string>(activeBook?.sheets[0]?.id ?? '');
  const activeSheet = activeBook?.sheets.find(s => s.id === sheetId) ?? activeBook?.sheets[0];
  const count = activeSheet?.scenarios.length ?? 0;

  const handleBookChange = (nextBookId: string) => {
    setBookId(nextBookId);
    const nextBook = books.find(b => b.id === nextBookId);
    setSheetId(nextBook?.sheets[0]?.id ?? '');
  };

  return (
    <ModalDialog
      title="Merge Scenarios"
      size="sm"
      className="merge-scenarios-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (activeSheet && count > 0) onMerge(activeSheet.scenarios);
      }}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          disabled={count === 0}
          onCancel={onCancel}
        />
      }
    >
      <div className="merge-scenarios-fields">
        <label className="scenario-label" htmlFor="merge-book-select">Book:</label>
        <div className="scenario-input-row">
          <select
            id="merge-book-select"
            value={activeBook?.id ?? ''}
            onChange={event => handleBookChange(event.currentTarget.value)}
          >
            {books.map(book => (
              <option key={book.id} value={book.id}>{book.label}</option>
            ))}
          </select>
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
          >
            Browse...
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.exlt"
            hidden
            onChange={event => {
              const file = event.currentTarget.files?.[0];
              event.currentTarget.value = '';
              if (file) onBrowseFile(file);
            }}
          />
        </div>

        <label className="scenario-label" htmlFor="merge-sheet-select">Sheet:</label>
        <select
          id="merge-sheet-select"
          value={activeSheet?.id ?? ''}
          onChange={event => setSheetId(event.currentTarget.value)}
        >
          {(activeBook?.sheets ?? []).map(sheet => (
            <option key={sheet.id} value={sheet.id}>{sheet.name}</option>
          ))}
        </select>
      </div>
      <p className="merge-scenarios-count">
        {count === 1
          ? 'There is 1 scenario on source sheet.'
          : `There are ${count} scenarios on source sheet.`}
      </p>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}

export interface ScenarioSummaryDialogProps {
  readonly resultCellsText: string;
  readonly rangePicking: boolean;
  readonly error?: string | undefined;
  readonly onResultCellsChange: (text: string) => void;
  readonly onPickResultCells: () => void;
  readonly onSubmit: (reportType: 'summary' | 'pivot', resultCellsText: string) => void;
  readonly onCancel: () => void;
}

export function ScenarioSummaryDialog({
  resultCellsText,
  rangePicking,
  error,
  onResultCellsChange,
  onPickResultCells,
  onSubmit,
  onCancel,
}: ScenarioSummaryDialogProps) {
  const [reportType, setReportType] = useState<'summary' | 'pivot'>('summary');

  const handleSubmit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    onSubmit(reportType, resultCellsText);
  };

  return (
    <ModalDialog
      title="Scenario Summary"
      size="sm"
      className="scenario-summary-dialog"
      suspended={rangePicking}
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          onCancel={onCancel}
        />
      }
    >
      <fieldset className="scenario-summary-type">
        <legend>Report type</legend>
        <label>
          <input
            type="radio"
            name="scenario-report-type"
            value="summary"
            checked={reportType === 'summary'}
            onChange={() => setReportType('summary')}
          />
          Scenario summary
        </label>
        <label>
          <input
            type="radio"
            name="scenario-report-type"
            value="pivot"
            checked={reportType === 'pivot'}
            onChange={() => setReportType('pivot')}
          />
          Scenario PivotTable report
        </label>
      </fieldset>

      <div className="scenario-summary-results">
        <label className="scenario-label" htmlFor="scenario-summary-result-cells">Result cells:</label>
        <div className="scenario-input-row">
          <input
            id="scenario-summary-result-cells"
            type="text"
            autoComplete="off"
            value={resultCellsText}
            onChange={event => onResultCellsChange(event.currentTarget.value)}
          />
          <button
            type="button"
            className="range-pick-trigger"
            title="Select Result cells"
            aria-label="Select Result cells"
            onClick={onPickResultCells}
          >
            ...
          </button>
        </div>
      </div>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
