import { displayCellValue, formatCellValue } from '../../core/formats/cell-format';
import { parseTemporalEntry } from '../../core/formats/temporal';
import { dateFormatForOrder, parseCustomNumber, parseExplicitDate } from '../../core/text-to-columns';
import {
  documentLimits,
  type CellContent,
  type CellDocument,
  type CellStyle,
  type IdFactory,
  type SheetDocument,
  type WorkbookDocument,
} from '../../core/workbook';
import { validateWorkbook } from '../../core/workbook-validation';

export const csvLimits = Object.freeze({
  maxBytes: 32 * 1024 * 1024,
  maxRows: documentLimits.rows,
  maxColumns: documentLimits.columns,
  maxCells: documentLimits.cells,
  maxCellTextLength: documentLimits.textLength,
});

export class CsvCodecError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'CsvCodecError';
  }
}

export type CsvEncoding = 'utf-8' | 'utf-8-bom' | 'utf-16le' | 'windows-1252';
export type CsvDelimiterPreset = 'comma' | 'tab' | 'semicolon' | 'custom';
export type CsvDateOrder = 'auto' | 'MDY' | 'DMY' | 'YMD';

export interface CsvImportOptions {
  readonly encoding: CsvEncoding;
  readonly delimiterPreset: CsvDelimiterPreset;
  readonly customDelimiter: string;
  readonly decimalSeparator: '.' | ',';
  readonly thousandsSeparator: ',' | '.' | ' ' | '';
  readonly dateOrder: CsvDateOrder;
  readonly parseTypes: boolean;
}

export interface CsvExportOptions {
  readonly delimiterPreset: CsvDelimiterPreset;
  readonly customDelimiter: string;
  readonly encoding: CsvEncoding;
  readonly lineEnding: 'crlf' | 'lf';
  readonly valueMode: 'formatted' | 'raw';
  readonly neutralizeFormulas: boolean;
}

export interface CsvPreviewResult {
  readonly rows: readonly (readonly string[])[];
  readonly totalPreviewRows: number;
  readonly columnCount: number;
  readonly hasMoreRows: boolean;
}

export interface CsvImportResult {
  readonly document: WorkbookDocument;
  readonly rowCount: number;
  readonly columnCount: number;
  readonly populatedCellCount: number;
}

export interface CsvExportResult {
  readonly bytes: Uint8Array;
  readonly text: string;
  readonly rowCount: number;
  readonly columnCount: number;
  readonly extension: '.csv' | '.tsv';
  readonly mimeType: string;
}

const cp1252Extra = new Map<number, number>([
  [0x20ac, 0x80], // €
  [0x201a, 0x82], // ‚
  [0x0192, 0x83], // ƒ
  [0x201e, 0x84], // „
  [0x2026, 0x85], // …
  [0x2020, 0x86], // †
  [0x2021, 0x87], // ‡
  [0x02c6, 0x88], // ˆ
  [0x2030, 0x89], // ‰
  [0x0160, 0x8a], // Š
  [0x2039, 0x8b], // ‹
  [0x0152, 0x8c], // Œ
  [0x017d, 0x8e], // Ž
  [0x2018, 0x91], // ‘
  [0x2019, 0x92], // ’
  [0x201c, 0x93], // “
  [0x201d, 0x94], // ”
  [0x2022, 0x95], // •
  [0x2013, 0x96], // –
  [0x2014, 0x97], // —
  [0x02dc, 0x98], // ˜
  [0x2122, 0x99], // ™
  [0x0161, 0x9a], // š
  [0x203a, 0x9b], // ›
  [0x0153, 0x9c], // œ
  [0x017e, 0x9e], // ž
  [0x0178, 0x9f], // Ÿ
]);

export function detectCsvEncoding(bytes: Uint8Array): CsvEncoding {
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return 'utf-8-bom';
  }
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return 'utf-16le';
  }
  try {
    new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    return 'utf-8';
  } catch {
    return 'windows-1252';
  }
}

export function decodeCsvBytes(bytes: Uint8Array, encoding: CsvEncoding): string {
  if (encoding === 'utf-8-bom') {
    const start = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
    return new TextDecoder('utf-8').decode(bytes.subarray(start));
  }
  if (encoding === 'utf-16le') {
    const start = bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe ? 2 : 0;
    return new TextDecoder('utf-16le').decode(bytes.subarray(start));
  }
  if (encoding === 'windows-1252') {
    return new TextDecoder('windows-1252').decode(bytes);
  }
  const start = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
  return new TextDecoder('utf-8').decode(bytes.subarray(start));
}

export function encodeCsvText(text: string, encoding: CsvEncoding): Uint8Array {
  if (encoding === 'utf-8') {
    return new TextEncoder().encode(text);
  }
  if (encoding === 'utf-8-bom') {
    const payload = new TextEncoder().encode(text);
    const out = new Uint8Array(3 + payload.length);
    out[0] = 0xef;
    out[1] = 0xbb;
    out[2] = 0xbf;
    out.set(payload, 3);
    return out;
  }
  if (encoding === 'utf-16le') {
    const out = new Uint8Array(2 + text.length * 2);
    out[0] = 0xff;
    out[1] = 0xfe;
    for (let i = 0; i < text.length; i++) {
      const code = text.charCodeAt(i);
      out[2 + i * 2] = code & 0xff;
      out[3 + i * 2] = (code >> 8) & 0xff;
    }
    return out;
  }
  // Windows-1252
  const out = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code <= 0x7f || (code >= 0xa0 && code <= 0xff)) {
      out[i] = code;
    } else {
      out[i] = cp1252Extra.get(code) ?? 0x3f;
    }
  }
  return out;
}

export function resolveCsvDelimiter(preset: CsvDelimiterPreset, customDelimiter: string): string {
  if (preset === 'comma') return ',';
  if (preset === 'tab') return '\t';
  if (preset === 'semicolon') return ';';
  if (customDelimiter.length !== 1) {
    throw new CsvCodecError('Enter a single character for the custom delimiter.');
  }
  if (customDelimiter === '\r' || customDelimiter === '\n' || customDelimiter === '"') {
    throw new CsvCodecError('Custom delimiter cannot be a quote or line break character.');
  }
  return customDelimiter;
}

export function parseCsvRecords(
  text: string,
  delimiter: string,
  maxRecords?: number,
): { readonly rows: string[][]; readonly hasMoreRows: boolean } {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;
  let i = 0;
  const len = text.length;

  const pushField = () => {
    row.push(field);
    field = '';
    if (row.length > csvLimits.maxColumns) {
      throw new CsvCodecError(`CSV exceeds the maximum column limit of ${csvLimits.maxColumns.toLocaleString()}.`);
    }
  };

  const pushRow = (): boolean => {
    rows.push(row);
    row = [];
    if (rows.length > csvLimits.maxRows) {
      throw new CsvCodecError(`CSV exceeds the maximum row limit of ${csvLimits.maxRows.toLocaleString()}.`);
    }
    return maxRecords !== undefined && rows.length >= maxRecords;
  };

  if (len === 0) {
    return { rows: [], hasMoreRows: false };
  }

  while (i < len) {
    const ch = text[i]!;
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < len && text[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i++;
        continue;
      }
      field += ch;
      i++;
      continue;
    }

    if (ch === '"' && field.length === 0) {
      inQuotes = true;
      i++;
      continue;
    }

    if (ch === delimiter) {
      pushField();
      i++;
      continue;
    }

    if (ch === '\r' || ch === '\n') {
      pushField();
      i += ch === '\r' && i + 1 < len && text[i + 1] === '\n' ? 2 : 1;
      if (pushRow()) {
        return { rows, hasMoreRows: i < len };
      }
      continue;
    }

    field += ch;
    i++;
  }

  // Final row (ignore a single trailing newline at EOF, which leaves row empty and field empty)
  if (inQuotes || field.length > 0 || row.length > 0) {
    pushField();
    pushRow();
  }

  return { rows, hasMoreRows: false };
}

export function detectCsvDelimiter(text: string, fileName?: string): CsvDelimiterPreset {
  const lowerName = fileName?.toLowerCase() ?? '';
  const candidates: readonly [CsvDelimiterPreset, string][] = [
    ['comma', ','],
    ['tab', '\t'],
    ['semicolon', ';'],
  ];

  let bestPreset: CsvDelimiterPreset = lowerName.endsWith('.tsv') || lowerName.endsWith('.tab') ? 'tab' : 'comma';
  let bestScore = -1;

  for (const [preset, delim] of candidates) {
    let parsed: readonly (readonly string[])[];
    try {
      parsed = parseCsvRecords(text, delim, 20).rows;
    } catch {
      continue;
    }
    if (parsed.length === 0) continue;
    const widths = parsed.map(r => r.length);
    const maxWidth = Math.max(...widths);
    if (maxWidth <= 1) continue;
    const firstWidth = widths[0]!;
    const consistentCount = widths.filter(w => w === firstWidth).length;
    const consistency = consistentCount / widths.length;
    const totalDelims = widths.reduce((sum, w) => sum + (w - 1), 0);
    const extensionBonus =
      (preset === 'tab' && (lowerName.endsWith('.tsv') || lowerName.endsWith('.tab'))) ? 1.5 : 0;
    const score = consistency * 10 + Math.min(totalDelims, 50) * 0.2 + extensionBonus;
    if (score > bestScore) {
      bestScore = score;
      bestPreset = preset;
    }
  }

  return bestPreset;
}

export function defaultCsvImportOptions(bytes: Uint8Array, fileName?: string): CsvImportOptions {
  const encoding = detectCsvEncoding(bytes);
  const sampleText = decodeCsvBytes(bytes.subarray(0, Math.min(bytes.length, 64 * 1024)), encoding);
  const delimiterPreset = detectCsvDelimiter(sampleText, fileName);
  const decimalSeparator: '.' | ',' = delimiterPreset === 'semicolon' ? ',' : '.';
  const thousandsSeparator: ',' | '.' | ' ' | '' = decimalSeparator === ',' ? ' ' : ',';
  return {
    encoding,
    delimiterPreset,
    customDelimiter: '',
    decimalSeparator,
    thousandsSeparator,
    dateOrder: 'auto',
    parseTypes: true,
  };
}

export function previewCsvBytes(
  bytes: Uint8Array,
  options: CsvImportOptions,
  maxRows = 50,
): CsvPreviewResult {
  const delimiter = resolveCsvDelimiter(options.delimiterPreset, options.customDelimiter);
  const text = decodeCsvBytes(bytes, options.encoding);
  const { rows, hasMoreRows } = parseCsvRecords(text, delimiter, maxRows);
  const columnCount = rows.reduce((max, r) => Math.max(max, r.length), 1);
  return {
    rows,
    totalPreviewRows: rows.length,
    columnCount,
    hasMoreRows,
  };
}

function sheetNameFromFileName(fileName: string): string {
  const stripped = fileName
    .replace(/\.(?:csv|tsv|tab|txt)$/iu, '')
    .replace(/[[\]:*?/\\]/gu, ' ')
    .replace(/\s+/gu, ' ')
    .trim();
  const clamped = stripped.slice(0, documentLimits.sheetNameLength).trim();
  return clamped || 'Sheet1';
}

function convertCsvField(
  raw: string,
  options: CsvImportOptions,
): { readonly content: CellContent; readonly style?: CellStyle } {
  if (raw.length === 0) return { content: { kind: 'blank' } };
  if (raw.length > csvLimits.maxCellTextLength) {
    throw new CsvCodecError(
      `CSV cell exceeds the maximum text length of ${csvLimits.maxCellTextLength.toLocaleString()} characters.`,
    );
  }

  // Formula-text safeguard: never interpret imported CSV text as formulas or Python blocks.
  if (raw.trimStart().startsWith('=')) {
    return { content: { kind: 'text', value: raw } };
  }

  if (!options.parseTypes) {
    return { content: { kind: 'text', value: raw }, style: { numberFormat: '@' } };
  }

  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    return { content: { kind: 'text', value: raw } };
  }

  const num = parseCustomNumber(trimmed, {
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    trailingMinus: true,
  });
  if (num !== undefined) {
    return { content: { kind: 'number', value: num } };
  }

  if (/^(?:true|false)$/iu.test(trimmed)) {
    return { content: { kind: 'boolean', value: trimmed.toLowerCase() === 'true' } };
  }

  if (/\d/u.test(trimmed)) {
    if (options.dateOrder !== 'auto') {
      const serial = parseExplicitDate(trimmed, options.dateOrder);
      if (serial !== undefined) {
        return {
          content: { kind: 'number', value: serial },
          style: { numberFormat: dateFormatForOrder(options.dateOrder) },
        };
      }
    } else if (/[-/.:\s]/u.test(trimmed)) {
      const serial = parseTemporalEntry(trimmed, 'yyyy-mm-dd');
      if (serial !== undefined) {
        const isTimeOnly = /^\d{1,2}:\d{2}/u.test(trimmed) && serial >= 0 && serial < 1;
        return {
          content: { kind: 'number', value: serial },
          style: { numberFormat: isTimeOnly ? 'h:mm' : 'yyyy-mm-dd' },
        };
      }
    }
  }

  return { content: { kind: 'text', value: raw } };
}

export function buildWorkbookFromCsv(
  bytes: Uint8Array,
  fileName: string,
  options: CsvImportOptions,
  makeId: IdFactory,
): CsvImportResult {
  if (bytes.byteLength > csvLimits.maxBytes) {
    throw new CsvCodecError(`CSV file exceeds the maximum allowed size of ${csvLimits.maxBytes / (1024 * 1024)} MiB.`);
  }
  const delimiter = resolveCsvDelimiter(options.delimiterPreset, options.customDelimiter);
  const text = decodeCsvBytes(bytes, options.encoding);
  const { rows } = parseCsvRecords(text, delimiter);

  const cells: CellDocument[] = [];
  let maxColumn = 1;

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r]!;
    if (row.length > maxColumn) maxColumn = row.length;
    for (let c = 0; c < row.length; c++) {
      const raw = row[c]!;
      if (raw.length === 0) continue;
      if (cells.length >= csvLimits.maxCells) {
        throw new CsvCodecError(`CSV exceeds the maximum cell limit of ${csvLimits.maxCells.toLocaleString()}.`);
      }
      const { content, style } = convertCsvField(raw, options);
      cells.push({
        id: makeId(),
        row: r + 1,
        column: c + 1,
        content,
        ...(style && { style }),
      });
    }
  }

  const sheet: SheetDocument = {
    id: makeId(),
    name: sheetNameFromFileName(fileName),
    cells,
    rows: [],
    columns: [],
    merges: [],
    frozenPanes: { rows: 0, columns: 0 },
  };

  const document: WorkbookDocument = {
    id: makeId(),
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [sheet],
    names: [],
  };

  validateWorkbook(document);

  return {
    document,
    rowCount: rows.length,
    columnCount: rows.length > 0 ? maxColumn : 0,
    populatedCellCount: cells.length,
  };
}

function escapeCsvField(value: string, delimiter: string): string {
  if (
    value.includes(delimiter) ||
    value.includes('"') ||
    value.includes('\r') ||
    value.includes('\n')
  ) {
    return `"${value.replace(/"/gu, '""')}"`;
  }
  return value;
}

function serializeCellText(
  cell: CellDocument,
  rowFormat: string | undefined,
  colFormat: string | undefined,
  options: CsvExportOptions,
): string {
  const effectiveCode = cell.style?.numberFormat ?? rowFormat ?? colFormat;
  let text = '';
  if (options.valueMode === 'formatted') {
    text = formatCellValue(cell, effectiveCode).text;
  } else {
    const value = displayCellValue(cell);
    if (!value || value.kind === 'blank' || value.kind === 'formula' || value.kind === 'python') {
      text = '';
    } else if (value.kind === 'number') {
      text = String(value.value);
    } else if (value.kind === 'boolean') {
      text = value.value ? 'TRUE' : 'FALSE';
    } else {
      text = value.value;
    }
  }

  if (options.neutralizeFormulas && text.length > 0) {
    const first = text[0]!;
    if (
      (cell.content.kind === 'text' && (first === '=' || first === '+' || first === '-' || first === '@')) ||
      first === '=' ||
      first === '@'
    ) {
      text = "'" + text;
    }
  }
  return text;
}

export function serializeSheetToCsv(sheet: SheetDocument, options: CsvExportOptions): CsvExportResult {
  const delimiter = resolveCsvDelimiter(options.delimiterPreset, options.customDelimiter);
  const extension: '.csv' | '.tsv' = options.delimiterPreset === 'tab' ? '.tsv' : '.csv';
  const mimeType =
    extension === '.tsv'
      ? 'text/tab-separated-values;charset=utf-8'
      : 'text/csv;charset=utf-8';

  const rowFormats = new Map<number, string>();
  for (const rowAxis of sheet.rows) {
    if (rowAxis.style?.numberFormat) rowFormats.set(rowAxis.index, rowAxis.style.numberFormat);
  }
  const colFormats = new Map<number, string>();
  for (const colAxis of sheet.columns) {
    if (colAxis.style?.numberFormat) colFormats.set(colAxis.index, colAxis.style.numberFormat);
  }

  const grid = new Map<string, CellDocument>();
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of sheet.cells) {
    const displayed = displayCellValue(cell);
    if (!displayed || displayed.kind === 'blank' || displayed.kind === 'formula' || displayed.kind === 'python') {
      continue;
    }
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.column > maxCol) maxCol = cell.column;
    grid.set(`${cell.row}:${cell.column}`, cell);
  }

  if (maxRow === 0 || maxCol === 0) {
    return {
      bytes: encodeCsvText('', options.encoding),
      text: '',
      rowCount: 0,
      columnCount: 0,
      extension,
      mimeType,
    };
  }

  const eol = options.lineEnding === 'crlf' ? '\r\n' : '\n';
  const lines: string[] = [];
  for (let r = 1; r <= maxRow; r++) {
    const rowFormat = rowFormats.get(r);
    const fields: string[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const cell = grid.get(`${r}:${c}`);
      if (!cell) {
        fields.push('');
        continue;
      }
      const value = serializeCellText(cell, rowFormat, colFormats.get(c), options);
      fields.push(escapeCsvField(value, delimiter));
    }
    lines.push(fields.join(delimiter));
  }

  const text = lines.join(eol);
  return {
    bytes: encodeCsvText(text, options.encoding),
    text,
    rowCount: maxRow,
    columnCount: maxCol,
    extension,
    mimeType,
  };
}
