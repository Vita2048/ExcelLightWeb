import { describe, expect, it } from 'vitest';
import type { SheetDocument } from '../../src/core/workbook';
import {
  CsvCodecError,
  buildWorkbookFromCsv,
  csvLimits,
  decodeCsvBytes,
  defaultCsvImportOptions,
  detectCsvDelimiter,
  detectCsvEncoding,
  encodeCsvText,
  parseCsvRecords,
  previewCsvBytes,
  resolveCsvDelimiter,
  serializeSheetToCsv,
} from '../../src/persistence/csv';

function makeIdFactory() {
  let next = 1;
  return () => `id-${next++}`;
}

function cellAt(sheet: SheetDocument, row: number, column: number) {
  return sheet.cells.find(cell => cell.row === row && cell.column === column);
}

describe('CSV / TSV codec', () => {
  it('parses RFC 4180 records with quoted delimiters, escaped quotes, embedded newlines, and trailing EOF newline', () => {
    const input = 'Name,Note,Amount\r\n"Acme, Inc.","He said ""hello""\nLine 2",42\r\n"Trailing",,';
    const { rows, hasMoreRows } = parseCsvRecords(input, ',');
    expect(hasMoreRows).toBe(false);
    expect(rows).toEqual([
      ['Name', 'Note', 'Amount'],
      ['Acme, Inc.', 'He said "hello"\nLine 2', '42'],
      ['Trailing', '', ''],
    ]);

    const withFinalNewline = 'a,b\n1,2\n';
    expect(parseCsvRecords(withFinalNewline, ',').rows).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ]);
  });

  it('auto-detects comma, tab (.tsv), and semicolon delimiters and validates custom delimiters', () => {
    expect(detectCsvDelimiter('a,b,c\n1,2,3\n', 'data.csv')).toBe('comma');
    expect(detectCsvDelimiter('a\tb\tc\n1\t2\t3\n', 'data.tsv')).toBe('tab');
    expect(detectCsvDelimiter('a;b;c\n1;2;3\n', 'euro.csv')).toBe('semicolon');
    expect(resolveCsvDelimiter('custom', '|')).toBe('|');
    expect(() => resolveCsvDelimiter('custom', '')).toThrow(CsvCodecError);
    expect(() => resolveCsvDelimiter('custom', '||')).toThrow(CsvCodecError);
    expect(() => resolveCsvDelimiter('custom', '"')).toThrow(CsvCodecError);
    expect(() => resolveCsvDelimiter('custom', '\n')).toThrow(CsvCodecError);
  });

  it('detects, encodes, and decodes UTF-8, UTF-8 BOM, UTF-16LE, and Windows-1252', () => {
    const sample = 'City,Price,Note\nMünchen,€12,em—dash';

    const utf8Bytes = encodeCsvText(sample, 'utf-8');
    expect(detectCsvEncoding(utf8Bytes)).toBe('utf-8');
    expect(decodeCsvBytes(utf8Bytes, 'utf-8')).toBe(sample);

    const bomBytes = encodeCsvText(sample, 'utf-8-bom');
    expect(Array.from(bomBytes.subarray(0, 3))).toEqual([0xef, 0xbb, 0xbf]);
    expect(detectCsvEncoding(bomBytes)).toBe('utf-8-bom');
    expect(decodeCsvBytes(bomBytes, 'utf-8-bom')).toBe(sample);

    const utf16Bytes = encodeCsvText(sample, 'utf-16le');
    expect(Array.from(utf16Bytes.subarray(0, 2))).toEqual([0xff, 0xfe]);
    expect(detectCsvEncoding(utf16Bytes)).toBe('utf-16le');
    expect(decodeCsvBytes(utf16Bytes, 'utf-16le')).toBe(sample);

    const cp1252Bytes = encodeCsvText(sample, 'windows-1252');
    expect(detectCsvEncoding(cp1252Bytes)).toBe('windows-1252');
    expect(decodeCsvBytes(cp1252Bytes, 'windows-1252')).toBe(sample);
  });

  it('parses locale numbers, booleans, explicit dates (including serial 60), and text-only mode', () => {
    const euroCsv = 'Item;Price;Active;Date;Formula;Code\nWidget;1 234,50;TRUE;29/02/1900;=SUM(A1:A2);00123\nOther;9,99;false;15/06/2026;=PY("x");00456';
    const bytes = encodeCsvText(euroCsv, 'utf-8');
    const defaults = defaultCsvImportOptions(bytes, 'euro.csv');
    expect(defaults.delimiterPreset).toBe('semicolon');
    expect(defaults.decimalSeparator).toBe(',');

    const preview = previewCsvBytes(bytes, defaults, 1);
    expect(preview.rows).toEqual([['Item', 'Price', 'Active', 'Date', 'Formula', 'Code']]);
    expect(preview.hasMoreRows).toBe(true);

    const result = buildWorkbookFromCsv(
      bytes,
      'euro.csv',
      {
        encoding: 'utf-8',
        delimiterPreset: 'semicolon',
        customDelimiter: '',
        decimalSeparator: ',',
        thousandsSeparator: ' ',
        dateOrder: 'DMY',
        parseTypes: true,
      },
      makeIdFactory(),
    );

    const sheet = result.document.sheets[0]!;
    expect(sheet.name).toBe('euro');
    expect(result.rowCount).toBe(3);
    expect(result.columnCount).toBe(6);

    expect(cellAt(sheet, 2, 2)?.content).toEqual({ kind: 'number', value: 1234.5 });
    expect(cellAt(sheet, 2, 3)?.content).toEqual({ kind: 'boolean', value: true });
    expect(cellAt(sheet, 2, 4)?.content).toEqual({ kind: 'number', value: 60 });
    expect(cellAt(sheet, 2, 4)?.style?.numberFormat).toBe('d/m/yyyy');
    // Formula-text safeguard: never create formula or Python cells from CSV.
    expect(cellAt(sheet, 2, 5)?.content).toEqual({ kind: 'text', value: '=SUM(A1:A2)' });
    expect(cellAt(sheet, 3, 5)?.content).toEqual({ kind: 'text', value: '=PY("x")' });

    const textOnly = buildWorkbookFromCsv(
      bytes,
      'euro_text.csv',
      {
        encoding: 'utf-8',
        delimiterPreset: 'semicolon',
        customDelimiter: '',
        decimalSeparator: ',',
        thousandsSeparator: ' ',
        dateOrder: 'DMY',
        parseTypes: false,
      },
      makeIdFactory(),
    );
    const textSheet = textOnly.document.sheets[0]!;
    expect(cellAt(textSheet, 2, 2)?.content).toEqual({ kind: 'text', value: '1 234,50' });
    expect(cellAt(textSheet, 2, 2)?.style?.numberFormat).toBe('@');
    expect(cellAt(textSheet, 2, 6)?.content).toEqual({ kind: 'text', value: '00123' });
  });

  it('rejects oversized payloads, too many cells, and overly long cell values', () => {
    const tooManyCols = new Array(csvLimits.maxColumns + 1).fill('x').join(',');
    expect(() => parseCsvRecords(tooManyCols, ',')).toThrow(CsvCodecError);

    const longCell = encodeCsvText('a'.repeat(csvLimits.maxCellTextLength + 1), 'utf-8');
    expect(() =>
      buildWorkbookFromCsv(longCell, 'long.csv', defaultCsvImportOptions(longCell, 'long.csv'), makeIdFactory()),
    ).toThrow(CsvCodecError);

    const fakeLarge = new Uint8Array(csvLimits.maxBytes + 1);
    expect(() =>
      buildWorkbookFromCsv(fakeLarge, 'huge.csv', {
        encoding: 'utf-8',
        delimiterPreset: 'comma',
        customDelimiter: '',
        decimalSeparator: '.',
        thousandsSeparator: ',',
        dateOrder: 'auto',
        parseTypes: false,
      }, makeIdFactory()),
    ).toThrow(CsvCodecError);
  });

  it('serializes active sheet with formatted or raw values, axis formats, cached formulas, RFC 4180 quoting, and formula neutralization', () => {
    const sheet: SheetDocument = {
      id: 'sheet-1',
      name: 'Report',
      rows: [],
      columns: [{ index: 2, style: { numberFormat: '0.00' } }],
      merges: [],
      frozenPanes: { rows: 0, columns: 0 },
      cells: [
        { id: 'c1', row: 1, column: 1, content: { kind: 'text', value: 'Name, "Full"' } },
        { id: 'c2', row: 1, column: 2, content: { kind: 'text', value: 'Amount' } },
        { id: 'c3', row: 1, column: 3, content: { kind: 'text', value: 'Note' } },
        { id: 'c4', row: 2, column: 1, content: { kind: 'text', value: 'Alpha' } },
        {
          id: 'c5',
          row: 2,
          column: 2,
          content: { kind: 'formula', source: '=1+1.5' },
          cache: { kind: 'number', value: 2.5 },
        },
        { id: 'c6', row: 2, column: 3, content: { kind: 'text', value: '=cmd|calc' } },
      ],
    };

    const formatted = serializeSheetToCsv(sheet, {
      delimiterPreset: 'comma',
      customDelimiter: '',
      encoding: 'utf-8',
      lineEnding: 'crlf',
      valueMode: 'formatted',
      neutralizeFormulas: false,
    });
    expect(formatted.extension).toBe('.csv');
    expect(formatted.rowCount).toBe(2);
    expect(formatted.columnCount).toBe(3);
    expect(formatted.text).toBe('"Name, ""Full""",Amount,Note\r\nAlpha,2.50,=cmd|calc');

    const rawNeutralizedTsv = serializeSheetToCsv(sheet, {
      delimiterPreset: 'tab',
      customDelimiter: '',
      encoding: 'utf-8-bom',
      lineEnding: 'lf',
      valueMode: 'raw',
      neutralizeFormulas: true,
    });
    expect(rawNeutralizedTsv.extension).toBe('.tsv');
    expect(rawNeutralizedTsv.text).toBe('"Name, ""Full"""\tAmount\tNote\nAlpha\t2.5\t\'=cmd|calc');

    const empty = serializeSheetToCsv(
      { id: 'empty', name: 'Empty', cells: [], rows: [], columns: [], merges: [], frozenPanes: { rows: 0, columns: 0 } },
      {
        delimiterPreset: 'comma',
        customDelimiter: '',
        encoding: 'utf-8',
        lineEnding: 'crlf',
        valueMode: 'formatted',
        neutralizeFormulas: false,
      },
    );
    expect(empty.text).toBe('');
    expect(empty.rowCount).toBe(0);
    expect(empty.columnCount).toBe(0);
  });

  it('imports a 6,500-row CSV with Czech diacritics, hyphenated names, and quoted strings quickly without hanging', () => {
    const rows = ['pocet_osob,pocet_exekuci,nazev_obce,kod_obce_zuj,obvod_orp,okres,kraj'];
    for (let i = 0; i < 6500; i++) {
      rows.push(`${i % 50000},${i * 3},"České Budějovice",${540000 + i},3102,Ostrava-město,"Moravskoslezský kraj"`);
    }
    const bytes = encodeCsvText(rows.join('\n'), 'utf-8');
    const defaults = defaultCsvImportOptions(bytes, 'Open-Data-obce.csv');
    const start = performance.now();
    const result = buildWorkbookFromCsv(bytes, 'Open-Data-obce.csv', defaults, makeIdFactory());
    const elapsedMs = performance.now() - start;

    expect(result.rowCount).toBe(6501);
    expect(result.columnCount).toBe(7);
    expect(result.populatedCellCount).toBe(6501 * 7);
    const sheet = result.document.sheets[0]!;
    expect(cellAt(sheet, 2, 1)?.content).toEqual({ kind: 'number', value: 0 });
    expect(cellAt(sheet, 2, 3)?.content).toEqual({ kind: 'text', value: 'České Budějovice' });
    expect(cellAt(sheet, 2, 6)?.content).toEqual({ kind: 'text', value: 'Ostrava-město' });
    expect(elapsedMs).toBeLessThan(1500);
  });
});
