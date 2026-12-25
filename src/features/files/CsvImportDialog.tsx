import { useMemo, useState } from 'react';
import { columnLetters } from '../../core/formula-references';
import {
  defaultCsvImportOptions,
  previewCsvBytes,
  type CsvDateOrder,
  type CsvDelimiterPreset,
  type CsvEncoding,
  type CsvImportOptions,
} from '../../persistence/csv';
import { DialogActions, ModalDialog } from '../dialogs';

export function CsvImportDialog({
  fileName,
  bytes,
  onImport,
  onCancel,
}: {
  readonly fileName: string;
  readonly bytes: Uint8Array;
  readonly onImport: (options: CsvImportOptions) => void;
  readonly onCancel: () => void;
}) {
  const [options, setOptions] = useState<CsvImportOptions>(() => defaultCsvImportOptions(bytes, fileName));

  const previewResult = useMemo(() => {
    try {
      return { preview: previewCsvBytes(bytes, options, 50), error: '' };
    } catch (error) {
      return { preview: undefined, error: error instanceof Error ? error.message : String(error) };
    }
  }, [bytes, options]);

  const preview = previewResult.preview;
  const error = previewResult.error;

  return (
    <ModalDialog
      title={`Import CSV / TSV — ${fileName}`}
      titleId="csv-import-title"
      className="file-modal csv-import-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (error) return;
        onImport(options);
      }}
      onCancel={onCancel}
      footer={
        <DialogActions
          onCancel={onCancel}
          confirmLabel="Import"
          disabled={Boolean(error)}
        />
      }
    >
      <div className="csv-options-grid">
        <label className="csv-field">
          <span>Encoding</span>
          <select
            aria-label="Encoding"
            value={options.encoding}
            onChange={event => setOptions(current => ({ ...current, encoding: event.target.value as CsvEncoding }))}
          >
            <option value="utf-8">UTF-8</option>
            <option value="utf-8-bom">UTF-8 with BOM</option>
            <option value="utf-16le">UTF-16 LE</option>
            <option value="windows-1252">Windows-1252</option>
          </select>
        </label>

        <label className="csv-field">
          <span>Delimiter</span>
          <select
            aria-label="Delimiter"
            value={options.delimiterPreset}
            onChange={event =>
              setOptions(current => ({ ...current, delimiterPreset: event.target.value as CsvDelimiterPreset }))
            }
          >
            <option value="comma">Comma (,)</option>
            <option value="tab">Tab (↹)</option>
            <option value="semicolon">Semicolon (;)</option>
            <option value="custom">Custom</option>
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
          <span>Decimal separator</span>
          <select
            aria-label="Decimal separator"
            value={options.decimalSeparator}
            onChange={event =>
              setOptions(current => ({ ...current, decimalSeparator: event.target.value as '.' | ',' }))
            }
          >
            <option value=".">Period (.)</option>
            <option value=",">Comma (,)</option>
          </select>
        </label>

        <label className="csv-field">
          <span>Thousands separator</span>
          <select
            aria-label="Thousands separator"
            value={options.thousandsSeparator}
            onChange={event =>
              setOptions(current => ({
                ...current,
                thousandsSeparator: event.target.value as ',' | '.' | ' ' | '',
              }))
            }
          >
            <option value=",">Comma (,)</option>
            <option value=".">Period (.)</option>
            <option value=" ">Space</option>
            <option value="">None</option>
          </select>
        </label>

        <label className="csv-field">
          <span>Date order</span>
          <select
            aria-label="Date order"
            value={options.dateOrder}
            onChange={event => setOptions(current => ({ ...current, dateOrder: event.target.value as CsvDateOrder }))}
          >
            <option value="auto">Auto</option>
            <option value="MDY">MDY (Month/Day/Year)</option>
            <option value="DMY">DMY (Day/Month/Year)</option>
            <option value="YMD">YMD (Year-Month-Day)</option>
          </select>
        </label>
      </div>

      <label className="csv-checkbox">
        <input
          type="checkbox"
          checked={options.parseTypes}
          onChange={event => setOptions(current => ({ ...current, parseTypes: event.target.checked }))}
        />
        <span>Detect numbers, booleans, and dates</span>
      </label>

      <p className="csv-safety-note">Cells starting with &apos;=&apos; are imported as literal text for safety.</p>

      {error && <p className="el-dialog-error" role="alert">{error}</p>}

      {preview && (
        <div className="csv-preview-wrap" role="region" aria-label="CSV import preview" tabIndex={0}>
          <table className="csv-preview-table">
            <thead>
              <tr>
                <th className="csv-preview-corner" aria-label="Row" />
                {Array.from({ length: preview.columnCount }, (_, index) => (
                  <th key={index}>{columnLetters(index + 1)}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {preview.rows.length === 0 ? (
                <tr>
                  <td colSpan={preview.columnCount + 1} className="csv-preview-empty">No rows found.</td>
                </tr>
              ) : (
                preview.rows.map((row, rowIndex) => (
                  <tr key={rowIndex}>
                    <th>{rowIndex + 1}</th>
                    {Array.from({ length: preview.columnCount }, (_, colIndex) => (
                      <td key={colIndex}>{row[colIndex] ?? ''}</td>
                    ))}
                  </tr>
                ))
              )}
            </tbody>
          </table>
          {preview.hasMoreRows && (
            <p className="csv-preview-more">Showing first {preview.totalPreviewRows} rows.</p>
          )}
        </div>
      )}
    </ModalDialog>
  );
}
