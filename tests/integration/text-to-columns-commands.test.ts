import { describe, expect, it } from 'vitest';
import {
  inspectTextToColumnsDestination,
  parseTextToColumnsDestination,
  resolveTextToColumnsSource,
  textToColumns,
} from '../../src/application/data-commands';
import { createTable } from '../../src/application/table-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { defaultTextToColumnsOptions } from '../../src/core/text-to-columns';
import { emptySheet, findCell, newWorkbook, worksheetViewport, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function ids() {
  let n = 0;
  return () => 'ttc-' + ++n;
}

function cell(row: number, column: number, value: string): CellDocument {
  return { id: `c-${row}-${column}`, row, column, content: { kind: 'text', value } };
}

function setupBook(cells: readonly CellDocument[], extraSheets = false) {
  const makeId = ids();
  let document: WorkbookDocument = newWorkbook(makeId);
  const first = document.sheets[0]!;
  document = {
    ...document,
    sheets: [
      { ...first, cells },
      ...(extraSheets ? [emptySheet(makeId(), 'Sheet2')] : []),
    ],
  };
  const session = new WorkbookSession(document, { makeId });
  return { session, makeId, sheetId: first.id };
}

describe('Text to Columns commands and validation', () => {
  it('splits delimited rows in-place, respects Text/Date/Skip/Advanced formats, and undoes atomically', () => {
    const { session, makeId, sheetId } = setupBook([
      cell(1, 1, '"Doe, Jane";0042;skip-me;15/03/2026;1.234,50-'),
      cell(2, 1, '"Roe, Bob";0007;ignore;01/02/2026;98,25'),
    ]);

    const source = resolveTextToColumnsSource(session.active, sheetId, {
      row: 1,
      column: 1,
      rows: worksheetViewport.rows,
      columns: 1,
    });
    expect(source.extent).toEqual({ row: 1, column: 1, rows: 2, columns: 1 });

    const base = defaultTextToColumnsOptions();
    const options = {
      ...base,
      delimiters: { ...base.delimiters, tab: false, semicolon: true },
      columnFormats: [
        { kind: 'general' as const },
        { kind: 'text' as const },
        { kind: 'skip' as const },
        { kind: 'date' as const, order: 'DMY' as const },
        { kind: 'general' as const },
      ],
      numericOptions: { decimalSeparator: ',', thousandsSeparator: '.', trailingMinus: true },
    };

    const dest = parseTextToColumnsDestination('$A$1', session.active, sheetId);
    const inspection = inspectTextToColumnsDestination(session.active, source, dest, options);
    expect(inspection.willOverwrite).toBe(false);
    expect(inspection.outputExtent).toEqual({ row: 1, column: 1, rows: 2, columns: 4 });

    const result = textToColumns(session.capture(), source, dest, options, makeId, 'en-US');
    session.execute(result.command);

    const sheet = session.active.sheets[0]!;
    expect(findCell(sheet, { row: 1, column: 1 })?.content).toEqual({ kind: 'text', value: 'Doe, Jane' });
    expect(findCell(sheet, { row: 1, column: 2 })?.content).toEqual({ kind: 'text', value: '0042' });
    expect(findCell(sheet, { row: 1, column: 2 })?.style?.numberFormat).toBe('@');
    expect(findCell(sheet, { row: 1, column: 3 })?.content.kind).toBe('number');
    expect(findCell(sheet, { row: 1, column: 3 })?.style?.numberFormat).toBe('d/m/yyyy');
    expect(findCell(sheet, { row: 1, column: 4 })?.content).toEqual({ kind: 'number', value: -1234.5 });
    expect(findCell(sheet, { row: 2, column: 4 })?.content).toEqual({ kind: 'number', value: 98.25 });

    session.undo();
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 1 })?.content).toEqual({
      kind: 'text',
      value: '"Doe, Jane";0042;skip-me;15/03/2026;1.234,50-',
    });
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 2 })).toBeUndefined();

    session.redo();
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 4 })?.content).toEqual({ kind: 'number', value: -1234.5 });
  });

  it('supports fixed-width splitting, cross-sheet destinations, and overwrite detection', () => {
    const { session, makeId, sheetId } = setupBook(
      [
        cell(1, 1, 'ABC 100'),
        cell(2, 1, 'DEF 200'),
        cell(1, 3, 'Existing'),
      ],
      true,
    );

    const source = resolveTextToColumnsSource(session.active, sheetId, { row: 1, column: 1, rows: 2, columns: 1 });
    const base = defaultTextToColumnsOptions();
    const options = { ...base, mode: 'fixedWidth' as const, fixedBreaks: [4] };

    const overlapDest = parseTextToColumnsDestination('B1', session.active, sheetId);
    expect(inspectTextToColumnsDestination(session.active, source, overlapDest, options).willOverwrite).toBe(true);

    const sheet2Dest = parseTextToColumnsDestination('Sheet2!$B$2', session.active, sheetId);
    expect(inspectTextToColumnsDestination(session.active, source, sheet2Dest, options).willOverwrite).toBe(false);

    const result = textToColumns(session.capture(), source, sheet2Dest, options, makeId);
    session.execute(result.command);

    const sheet2 = session.active.sheets[1]!;
    expect(findCell(sheet2, { row: 2, column: 2 })?.content).toEqual({ kind: 'text', value: 'ABC ' });
    expect(findCell(sheet2, { row: 2, column: 3 })?.content).toEqual({ kind: 'number', value: 100 });
    expect(findCell(sheet2, { row: 3, column: 3 })?.content).toEqual({ kind: 'number', value: 200 });
  });

  it('guards against multi-column selections, empty selections, merges, spills, and table boundaries', () => {
    const { session, makeId, sheetId } = setupBook([
      cell(1, 1, 'Header'),
      cell(2, 1, 'a,b'),
      cell(1, 2, 'Col2'),
    ]);

    expect(() =>
      resolveTextToColumnsSource(session.active, sheetId, { row: 1, column: 1, rows: 2, columns: 2 }),
    ).toThrow(/one column at a time/i);

    expect(() =>
      resolveTextToColumnsSource(session.active, sheetId, { row: 5, column: 1, rows: 2, columns: 1 }),
    ).toThrow(/No data was selected/i);

    // Table boundary guard: splitting inside a 1-column table into 2 columns crosses the table edge.
    const tableCmd = createTable(
      session.capture(),
      { id: makeId(), name: 'Table_1', area: { sheetId, row: 1, column: 1, rows: 2, columns: 1 }, isTable: true },
      true,
      makeId,
    );
    session.execute(tableCmd);

    const source = resolveTextToColumnsSource(session.active, sheetId, { row: 2, column: 1, rows: 1, columns: 1 });
    const base = defaultTextToColumnsOptions();
    const commaOpts = { ...base, delimiters: { ...base.delimiters, tab: false, comma: true } };
    const dest = parseTextToColumnsDestination('A2', session.active, sheetId);

    expect(() => textToColumns(session.capture(), source, dest, commaOpts, makeId)).toThrow(/Table boundary/i);

    // Merge guard
    session.undo();
    const withMerge: WorkbookDocument = {
      ...session.active,
      sheets: [
        {
          ...session.active.sheets[0]!,
          merges: [{ row: 2, column: 2, rows: 1, columns: 2 }],
        },
      ],
    };
    const mergedSession = new WorkbookSession(withMerge, { makeId });
    expect(() => textToColumns(mergedSession.capture(), source, dest, commaOpts, makeId)).toThrow(/Unmerge cells/i);

    // Spill guard
    const withSpill: WorkbookDocument = {
      ...session.active,
      sheets: [
        {
          ...session.active.sheets[0]!,
          cells: [
            ...session.active.sheets[0]!.cells,
            {
              id: 'anchor-1',
              row: 2,
              column: 2,
              content: { kind: 'formula', source: '=SEQUENCE(1,2)' },
              spillExtent: { rows: 1, columns: 2 },
            },
            {
              id: 'sp-1',
              row: 2,
              column: 3,
              content: { kind: 'number', value: 2 },
              spillOwner: 'anchor-1',
              spillKind: 'formula',
            },
          ],
        },
      ],
    };
    const spillSession = new WorkbookSession(withSpill, { makeId });
    expect(() => textToColumns(spillSession.capture(), source, dest, commaOpts, makeId)).toThrow(/spill or PivotTable/i);
  });
});
