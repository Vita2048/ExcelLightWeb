import { useMemo, useState } from 'react';
import type { SheetDocument } from '../../core/workbook';
import {
  serializeSheetToCsv,
  type CsvDelimiterPreset,
  type CsvEncoding,
  type CsvExportOptions,
} from '../../persistence/csv';
import { DialogActions, ModalDialog } from '../dialogs';

export function CsvExportDialog({
  sheet,
  sheetCount,
  workbookName,
  onExport,
  onCancel,
}: {
  readonly sheet: SheetDocument;
  readonly sheetCount: number;
  readonly workbookName: string;
  readonly onExport: (options: CsvExportOptions) => void;
  readonly onCancel: () => void;
}) {
  const [options, setOptions] = useState<CsvExportOptions>({
    delimiterPreset: 'comma',
    customDelimiter: '',
    encoding: 'utf-8-bom',
    lineEnding: 'crlf',
    valueMode: 'formatted',
    neutralizeFormulas: false,
  });

  const previewResult = useMemo(() => {
    try {
      const result = serializeSheetToCsv(sheet, options);
      const lines = result.text === '' ? [] : result.text.split(/\r?\n/u).slice(0, 10);
      return {
        previewText: lines.join('\n'),
        rowCount: result.rowCount,
        columnCount: result.columnCount,
        extension: result.extension,
        error: '',
      };
    } catch (error) {
      return {
        previewText: '',
        rowCount: 0,
        columnCount: 0,
        extension: options.delimiterPreset === 'tab' ? ('.tsv' as const) : ('.csv' as const),
        error: error instanceof Error ? error.message : String(error),
      };
    }
  }, [sheet, options]);

  return (
    <ModalDialog
      title={`Export CSV / TSV — ${workbookName}`}
      titleId="csv-export-title"
      className="file-modal csv-export-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (previewResult.error) return;
        onExport(options);
      }}
      onCancel={onCancel}
      footer={
        <DialogActions
          onCancel={onCancel}
          confirmLabel="Export"
          disabled={Boolean(previewResult.error)}
        />
      }
    >
      <p className="csv-safety-note">
        Active sheet: <strong>{sheet.name}</strong> ({previewResult.rowCount} rows × {previewResult.columnCount} columns)
        → <strong>{previewResult.extension}</strong>
        {sheetCount > 1 && ' · Only the active sheet will be exported; other sheets, formulas, and styles are not saved.'}
      </p>

      <div className="csv-options-grid">
        <label className="csv-field">
          <span>Delimiter</span>
          <select
            aria-label="Delimiter"
            value={options.delimiterPreset}
            onChange={event =>
              setOptions(current => ({ ...current, delimiterPreset: event.target.value as CsvDelimiterPreset }))
            }
          >
            <option value="comma">Comma (.csv)</option>
            <option value="tab">Tab (.tsv)</option>
            <option value="semicolon">Semicolon (.csv)</option>
            <option value="custom">Custom (.csv)</option>
          </select>
        </label>

        {options.delimiterPreset === 'custom' && (
          <label className="csv-field">
            <span>Custom delimiter</span>
            <input
              type="text"
              aria-label="Custom delimiter"
              maxLength={1}
              value={options.customDelimiter}
              onChange={event => setOptions(current => ({ ...current, customDelimiter: event.target.value }))}
              placeholder="e.g. |"
            />
          </label>
        )}

        <label className="csv-field">
          <span>Encoding</span>
          <select
            aria-label="Encoding"
            value={options.encoding}
            onChange={event => setOptions(current => ({ ...current, encoding: event.target.value as CsvEncoding }))}
          >
            <option value="utf-8-bom">UTF-8 with BOM</option>
            <option value="utf-8">UTF-8</option>
            <option value="utf-16le">UTF-16 LE</option>
            <option value="windows-1252">Windows-1252</option>
          </select>
        </label>

        <label className="csv-field">
          <span>Line ending</span>
          <select
            aria-label="Line ending"
            value={options.lineEnding}
            onChange={event =>
              setOptions(current => ({ ...current, lineEnding: event.target.value as 'crlf' | 'lf' }))
            }
          >
            <option value="crlf">CRLF (Windows / Excel)</option>
            <option value="lf">LF (Unix / macOS)</option>
          </select>
        </label>

        <label className="csv-field">
          <span>Cell values</span>
          <select
            aria-label="Cell values"
            value={options.valueMode}
            onChange={event =>
              setOptions(current => ({ ...current, valueMode: event.target.value as 'formatted' | 'raw' }))
            }
          >
            <option value="formatted">Formatted display values</option>
            <option value="raw">Raw values</option>
          </select>
        </label>
      </div>

      <label className="csv-checkbox">
        <input
          type="checkbox"
          checked={options.neutralizeFormulas}
          onChange={event => setOptions(current => ({ ...current, neutralizeFormulas: event.target.checked }))}
        />
        <span>Neutralize formula-like text (prefix =, +, -, @ with &apos;)</span>
      </label>

      {previewResult.error && <p className="el-dialog-error" role="alert">{previewResult.error}</p>}

      {!previewResult.error && (
        <pre className="csv-export-preview" aria-label="CSV export preview">
          {previewResult.previewText || '(Empty sheet)'}
        </pre>
      )}
    </ModalDialog>
  );
}
