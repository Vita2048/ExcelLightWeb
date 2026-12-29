import { describe, expect, it } from 'vitest';
import {
  builtinCustomSortLists, clearSortState, columnColors, columnValues, compareSortKeys, currentRegion, duplicateKeyFor,
  extractCustomListFromRange, filterKey, filterRange, filteredRows, flashFill, headerLabel, localeTextOrder, looksLikeHeader, recordSummary,
  removeDuplicates, setFilter, sortColumnIcons, sortData, sortDataMulti, sortKeyFor,
} from '../../src/application/data-commands';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';
import { changeDimensions } from '../../src/application/structure-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { createTable, changeTableDesign } from '../../src/application/table-commands';
import { calculateNative } from '../../src/calculation/native-calculator';
import { changeSheet } from '../../src/application/structure-commands';
import { emptySheet, findCell, newWorkbook, type CellDocument, type SheetFilter, type WorkbookDocument, type WorkbookName } from '../../src/core/workbook';

const order = localeTextOrder('en-US');

function ids() {
  let n = 0;
  return () => 'id-' + ++n;
}

function cell(row: number, column: number, content: CellDocument['content'], style?: CellDocument['style'],
  cache?: CellDocument['cache']): CellDocument {
  return { id: 'c-' + row + '-' + column, row, column, content, ...(style && { style }), ...(cache && { cache }) };
}

function book(cells: readonly CellDocument[] = [], names: WorkbookDocument['names'] = [],
  rows: WorkbookDocument['sheets'][number]['rows'] = []) {
  const makeId = ids();
  const document = newWorkbook(makeId);
  const sheet = document.sheets[0]!;
  const session = new WorkbookSession({ ...document, sheets: [{ ...sheet, cells, rows }], names }, { makeId });
  return { session, makeId, sheetId: sheet.id };
}

function range(sheetId: string, row: number, column: number, rows: number, columns: number) {
  return { sheetId, row, column, rows, columns };
}

function text(document: WorkbookDocument, row: number, column: number) {
  const sheet = document.sheets[0]!;
  return findCell(sheet, { row, column })?.content;
}

describe('single-key row sort', () => {
  it('orders number, text, boolean, error and blank groups and keeps blanks last in both directions', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'number', value: 10 }),
      cell(2, 1, { kind: 'formula', source: '=1/0' }, undefined, { kind: 'error', value: '#DIV/0!' }),
      cell(3, 1, { kind: 'boolean', value: true }),
      cell(4, 1, { kind: 'text', value: 'm' }),
      cell(6, 1, { kind: 'number', value: 2 }),
      cell(7, 1, { kind: 'boolean', value: false }),
    ]);
    const target = range(sheetId, 1, 1, 7, 1);
    session.execute(sortData(session.capture(), target, 1, false, true, false, order));
    expect(Array.from({ length: 7 }, (_, index) => text(session.active, index + 1, 1)))
      .toEqual([{ kind: 'number', value: 2 }, { kind: 'number', value: 10 }, { kind: 'text', value: 'm' },
        { kind: 'boolean', value: false }, { kind: 'boolean', value: true },
        { kind: 'formula', source: '=1/0' }, undefined]);
    expect(findCell(session.active.sheets[0]!, { row: 6, column: 1 })?.cache).toEqual({ kind: 'error', value: '#DIV/0!' });

    session.execute(sortData(session.capture(), target, 1, false, false, false, order));
    expect(Array.from({ length: 7 }, (_, index) => text(session.active, index + 1, 1)))
      .toEqual([{ kind: 'formula', source: '=1/0' }, { kind: 'boolean', value: true }, { kind: 'boolean', value: false },
        { kind: 'text', value: 'm' }, { kind: 'number', value: 10 }, { kind: 'number', value: 2 }, undefined]);
  });

  it('keeps equal keys stable when case is ignored and follows the display culture when it is not', () => {
    const cases = (caseSensitive: boolean, ascending: boolean) => {
      const { session, sheetId } = book([
        cell(1, 1, { kind: 'text', value: 'b' }), cell(1, 2, { kind: 'text', value: 'first' }),
        cell(2, 1, { kind: 'text', value: 'B' }), cell(2, 2, { kind: 'text', value: 'second' }),
        cell(3, 1, { kind: 'text', value: 'a' }), cell(3, 2, { kind: 'text', value: 'third' }),
      ]);
      session.execute(sortData(session.capture(), range(sheetId, 1, 1, 3, 2), 1, false, ascending, caseSensitive, order));
      return Array.from({ length: 3 }, (_, index) => text(session.active, index + 1, 2));
    };
    expect(cases(false, true)).toEqual([
      { kind: 'text', value: 'third' }, { kind: 'text', value: 'first' }, { kind: 'text', value: 'second' },
    ]);
    const compare = new Intl.Collator('en-US', { sensitivity: 'variant' }).compare('B', 'b');
    expect(cases(true, true)).toEqual(compare < 0 ? [
      { kind: 'text', value: 'third' }, { kind: 'text', value: 'second' }, { kind: 'text', value: 'first' },
    ] : [
      { kind: 'text', value: 'third' }, { kind: 'text', value: 'first' }, { kind: 'text', value: 'second' },
    ]);
    expect(cases(true, false)).toEqual(compare < 0 ? [
      { kind: 'text', value: 'first' }, { kind: 'text', value: 'second' }, { kind: 'text', value: 'third' },
    ] : [
      { kind: 'text', value: 'second' }, { kind: 'text', value: 'first' }, { kind: 'text', value: 'third' },
    ]);
  });

  it('moves records with their identities and relocates only the formulas that change row', () => {
    const style = { bold: true, fillRgb: 'FFEE00' } as const;
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'number', value: 2 }),
      { ...cell(1, 2, { kind: 'formula', source: '=A1' }, style), id: 'kept' },
      { ...cell(2, 1, { kind: 'number', value: 1 }), id: 'moved' },
      cell(2, 2, { kind: 'formula', source: '=$A$1' }),
      cell(3, 1, { kind: 'number', value: 3 }),
      cell(3, 2, { kind: 'formula', source: '=A3' }),
      cell(1, 3, { kind: 'formula', source: '=A1' }),
      cell(2, 3, { kind: 'formula', source: '=B2' }),
      cell(4, 1, { kind: 'formula', source: '=A1' }),
    ]);
    session.execute(sortData(session.capture(), range(sheetId, 1, 1, 3, 2), 1, false, true, false, order));
    const sheet = session.active.sheets[0]!;
    expect(findCell(sheet, { row: 1, column: 1 })).toMatchObject({ id: 'moved', content: { kind: 'number', value: 1 } });
    expect(findCell(sheet, { row: 1, column: 2 })?.content).toEqual({ kind: 'formula', source: '=$A$1' });
    expect(findCell(sheet, { row: 2, column: 2 })).toMatchObject({
      id: 'kept', content: { kind: 'formula', source: '=A2' }, style,
    });
    expect(findCell(sheet, { row: 3, column: 2 })?.content).toEqual({ kind: 'formula', source: '=A3' });
    expect(findCell(sheet, { row: 1, column: 3 })?.content).toEqual({ kind: 'formula', source: '=A1' });
    expect(findCell(sheet, { row: 2, column: 3 })?.content).toEqual({ kind: 'formula', source: '=B2' });
    expect(findCell(sheet, { row: 4, column: 1 })?.content).toEqual({ kind: 'formula', source: '=A1' });
  });

  it('rejects merged ranges, table header moves, partial table records and malformed formulas without changing the workbook', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Name' }), cell(1, 2, { kind: 'text', value: 'Amount' }),
      cell(2, 1, { kind: 'text', value: 'Tea' }), cell(2, 2, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'Coffee' }), cell(3, 2, { kind: 'number', value: 20 }),
    ]);
    const table: WorkbookName = {
      id: 'sales', name: 'SalesTable', isTable: true,
      area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 },
    };
    session.execute(createTable(session.capture(), table, true, ids()));
    const before = session.active;
    const undo = session.undoCount;
    expect(() => session.execute(sortData(session.capture(), range(sheetId, 1, 1, 3, 1), 1, true, true, false, order)))
      .toThrow(/all table columns/);
    expect(() => session.execute(sortData(session.capture(), range(sheetId, 1, 1, 3, 2), 1, false, true, false, order)))
      .toThrow(/header/);
    expect(() => session.execute(sortData(session.capture(), range(sheetId, 1, 1, 3, 1), 1, true, true, false, order)))
      .toThrow(/all table columns/);
    expect(session.active).toBe(before);
    expect(session.undoCount).toBe(undo);

    const merged = book([cell(1, 1, { kind: 'number', value: 2 })]);
    const mergedSheet = merged.session.active.sheets[0]!;
    merged.session.execute({ kind: 'structure', label: 'Merge',
      document: { ...merged.session.active, sheets: [{ ...mergedSheet, merges: [{ row: 1, column: 1, rows: 2, columns: 1 }] }] } });
    expect(() => merged.session.execute(sortData(merged.session.capture(), range(merged.sheetId, 1, 1, 2, 1), 1, false, true, false, order)))
      .toThrow(/Unmerge/);

    const malformed = book([
      cell(1, 1, { kind: 'formula', source: '=SUM(' }), cell(2, 1, { kind: 'number', value: 2 }),
    ]);
    expect(() => malformed.session.execute(sortData(malformed.session.capture(), range(malformed.sheetId, 1, 1, 2, 1), 1, false, true, false, order)))
      .toThrow();
    expect(malformed.session.active.sheets[0]!.cells[0]!.content).toEqual({ kind: 'formula', source: '=SUM(' });
  });

  it('sorts a full table record set while keeping its header, extent and total row out of the sort', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Name' }), cell(1, 2, { kind: 'text', value: 'Amount' }),
      cell(2, 1, { kind: 'text', value: 'Tea' }), cell(2, 2, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'Coffee' }), cell(3, 2, { kind: 'number', value: 20 }),
    ]);
    const table: WorkbookName = {
      id: 'sales', name: 'SalesTable', isTable: true,
      area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 },
    };
    session.execute(createTable(session.capture(), table, true, makeId));
    session.execute(changeTableDesign(session.capture(), 'sales', { totalRow: true }, makeId));
    const before = session.active.names;
    session.execute(sortData(session.capture(), range(sheetId, 1, 1, 4, 2), 1, true, false, false, order));
    expect(session.active.names).toEqual(before);
    expect(text(session.active, 2, 1)).toEqual({ kind: 'text', value: 'Tea' });
    expect(text(session.active, 3, 1)).toEqual({ kind: 'text', value: 'Coffee' });
    expect(text(session.active, 4, 1)).toEqual({ kind: 'text', value: 'Total' });
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 2 })?.content)
      .toEqual({ kind: 'formula', source: '=SUBTOTAL(109,B2:B3)' });
  });
});

describe('AutoFilter criteria and visibility', () => {
  function filteredBook() {
    const result = book([
      cell(1, 1, { kind: 'text', value: 'Name' }), cell(1, 2, { kind: 'text', value: 'Dept' }),
      cell(1, 3, { kind: 'text', value: 'Amount' }),
      cell(2, 1, { kind: 'text', value: 'zzz' }), cell(2, 2, { kind: 'text', value: 'Sales' }), cell(2, 3, { kind: 'number', value: 5 }),
      cell(3, 1, { kind: 'text', value: 'aaa' }), cell(3, 2, { kind: 'text', value: 'Ops' }), cell(3, 3, { kind: 'number', value: 10 }),
      cell(4, 1, { kind: 'text', value: 'mmm' }), cell(4, 2, { kind: 'text', value: 'Ops' }), cell(4, 3, { kind: 'number', value: 20 }),
      cell(5, 1, { kind: 'text', value: 'outside' }), cell(5, 3, { kind: 'number', value: 99 }),
    ]);
    return result;
  }

  it('combines criteria, spares the header and counts visible records', () => {
    const { session, sheetId } = filteredBook();
    const filter: SheetFilter = { row: 1, column: 1, rows: 4, columns: 3,
      criteria: [{ column: 2, allowed: ['Ops'] }, { column: 3, allowed: ['10', '20'] }] };
    const basis = session.capture();
    const before = session.active;
    session.execute(setFilter(basis, sheetId, filter));
    const hidden = filteredRows(session.active.sheets[0]!);
    expect(hidden.size).toBe(1);
    expect(hidden.has(2)).toBe(true);
    expect(hidden.has(3)).toBe(false);
    expect(recordSummary(session.active.sheets[0]!)).toBe('2 of 3 records');
    expect(session.undoCount).toBe(1);
    expect(session.undo()).toBe(true);
    expect(session.active).toEqual(before);
  });

  it('offers other-column values and retains selected keys that another column hides', () => {
    const { session, sheetId } = filteredBook();
    const filter: SheetFilter = { row: 1, column: 1, rows: 4, columns: 3,
      criteria: [{ column: 2, allowed: ['Ops'] }] };
    session.execute(setFilter(session.capture(), sheetId, filter));
    const sheet = session.active.sheets[0]!;
    expect(columnValues(sheet, sheet.filter!, 3, order).map(value => value.key)).toEqual(['10', '20']);
    expect(columnValues(sheet, sheet.filter!, 1, order).map(value => value.label)).toEqual(['aaa', 'mmm']);
    expect(headerLabel(sheet, 1, 2)).toBe('Dept');
    expect(headerLabel(sheet, 1, 5)).toBe('Column E');
  });

  it('formats filter keys with the stored number format so display values select rows', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Amount' }),
      cell(2, 1, { kind: 'number', value: 10 }, { numberFormat: '0.00' }),
      cell(3, 1, { kind: 'number', value: 20 }, { numberFormat: '0.00' }),
    ]);
    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 3, columns: 1, criteria: [{ column: 1, allowed: ['10.00'] }],
    }));
    const sheet = session.active.sheets[0]!;
    const hidden = filteredRows(sheet);
    expect(hidden.size).toBe(1);
    expect(hidden.has(3)).toBe(true);
    expect(columnValues(sheet, sheet.filter!, 1, order).map(value => value.key)).toEqual(['10.00', '20.00']);
  });

  it('sorts filter-hidden and manually hidden rows, retargets criteria and undoes cells and filter together', () => {
    const { session, sheetId } = filteredBook();
    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 4, columns: 3, criteria: [{ column: 2, allowed: ['Ops'] }],
    }));
    session.execute(changeDimensions(session.capture(), sheetId, 'row', [{ index: 3, hidden: true }]));
    const before = session.active;
    const undo = session.undoCount;
    session.execute(sortData(session.capture(), range(sheetId, 1, 1, 4, 3), 1, true, true, false, order));
    const sheet = session.active.sheets[0]!;
    expect(sheet.filter?.sort).toEqual({ column: 1, ascending: true });
    expect(text(session.active, 2, 1)).toEqual({ kind: 'text', value: 'aaa' });
    expect(text(session.active, 3, 1)).toEqual({ kind: 'text', value: 'mmm' });
    expect(text(session.active, 4, 1)).toEqual({ kind: 'text', value: 'zzz' });
    expect(sheet.rows.find(row => row.index === 3)?.hidden).toBe(true);
    const hidden = filteredRows(sheet);
    expect(hidden.size).toBe(1);
    expect(hidden.has(4)).toBe(true);
    expect(session.undoCount).toBe(undo + 1);
    expect(session.undo()).toBe(true);
    expect(session.active).toEqual(before);
  });

  it('clears criteria without unhiding manual rows and leaves the range in place', () => {
    const { session, sheetId } = filteredBook();
    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 4, columns: 3, criteria: [{ column: 2, allowed: ['Ops'] }],
    }));
    session.execute(changeDimensions(session.capture(), sheetId, 'row', [{ index: 3, hidden: true }]));
    const filter = session.active.sheets[0]!.filter!;
    session.execute(setFilter(session.capture(), sheetId, { ...filter, criteria: [] }));
    const sheet = session.active.sheets[0]!;
    expect(sheet.filter).toMatchObject({ row: 1, column: 1, rows: 4, columns: 3, criteria: [] });
    expect(filteredRows(sheet).size).toBe(0);
    expect(sheet.rows.find(row => row.index === 3)?.hidden).toBe(true);
  });

  it('treats a million-row blank run as one mask and finishes within the time budget', () => {
    const base = emptySheet('tall', 'Tall');
    const hiding = {
      ...base,
      cells: [
        cell(2, 1, { kind: 'text', value: 'keep' }),
        cell(5, 1, { kind: 'number', value: 3 }),
      ],
      filter: { row: 1, column: 1, rows: 1_048_576, columns: 1, criteria: [{ column: 1, allowed: ['keep'] }] },
    };
    const started = performance.now();
    const hidden = filteredRows(hiding);
    const summary = recordSummary(hiding);
    const values = columnValues(hiding, hiding.filter, 1, order);
    expect(performance.now() - started).toBeLessThan(50);
    expect(hidden.has(2)).toBe(false);
    expect(hidden.has(5)).toBe(true);
    expect(hidden.has(1_048_576)).toBe(true);
    expect(hidden.size).toBe(1_048_575 - 1);
    expect(hidden.exceptions).toBe(1);
    expect(hidden.spans().length).toBeLessThan(5);
    expect(summary).toBe('1 of 1048575 records');
    expect(values.map(value => value.key)).toEqual(['3', 'keep', '']);
    expect(values.map(value => value.label)).toEqual(['3', 'keep', '(Blanks)']);
    const showing = {
      ...hiding,
      filter: { ...hiding.filter, criteria: [{ column: 1, allowed: ['keep', '3', ''] }] },
    };
    const blanks = filteredRows(showing);
    expect(blanks.size).toBe(0);
    expect(columnValues(showing, showing.filter, 1, order).map(value => value.label)).toEqual(['3', 'keep', '(Blanks)']);
  });

  it('recalculates SUBTOTAL for visible rows when a filter hides records', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Name' }), cell(1, 2, { kind: 'text', value: 'Amount' }),
      cell(2, 1, { kind: 'text', value: 'a' }), cell(2, 2, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'b' }), cell(3, 2, { kind: 'number', value: 20 }),
      cell(5, 1, { kind: 'formula', source: '=SUBTOTAL(109,B2:B3)' }),
    ]);
    const before = calculateNative(session.active).updates.find(update => update.target.row === 5)?.cache;
    expect(before).toEqual({ kind: 'number', value: 30 });
    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 3, columns: 2, criteria: [{ column: 1, allowed: ['b'] }],
    }));
    const after = calculateNative(session.active).updates.find(update => update.target.row === 5)?.cache;
    expect(after).toEqual({ kind: 'number', value: 20 });
  });
});

describe('range discovery and header detection', () => {
  it('detects a header row from text over numbers and grows a region around one cell', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Name' }), cell(1, 2, { kind: 'text', value: 'Score' }),
      cell(2, 1, { kind: 'text', value: 'b' }), cell(2, 2, { kind: 'number', value: 2 }),
      cell(3, 1, { kind: 'text', value: 'a' }), cell(3, 2, { kind: 'number', value: 1 }),
    ]);
    expect(looksLikeHeader(session.capture(), range(sheetId, 1, 1, 3, 2))).toBe(true);
    expect(currentRegion(session.active, { sheetId, row: 2, column: 2, rows: 1, columns: 1 }))
      .toEqual({ sheetId, row: 1, column: 1, rows: 3, columns: 2 });
    expect(filterRange(session.active, { sheetId, row: 2, column: 2, rows: 1, columns: 1 }))
      .toEqual({ sheetId, row: 1, column: 1, rows: 3, columns: 2 });
    expect(looksLikeHeader(session.capture(), range(sheetId, 2, 1, 2, 2))).toBe(false);
  });

  it('seeds a tall region from populated cells instead of every coordinate', () => {
    const { session, sheetId } = book([
      cell(2, 1, { kind: 'number', value: 1 }),
      cell(2, 2, { kind: 'number', value: 2 }),
    ]);
    const started = performance.now();
    const region = currentRegion(session.active, { sheetId, row: 1, column: 1, rows: 1_048_576, columns: 2 });
    expect(performance.now() - started).toBeLessThan(50);
    expect(region).toEqual({ sheetId, row: 2, column: 1, rows: 1, columns: 2 });
  });

  it('uses a table input rectangle for the filter range', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Name' }), cell(1, 2, { kind: 'text', value: 'Amount' }),
      cell(2, 1, { kind: 'text', value: 'Tea' }), cell(2, 2, { kind: 'number', value: 10 }),
    ]);
    const table: WorkbookName = {
      id: 'sales', name: 'SalesTable', isTable: true,
      area: { sheetId, row: 1, column: 1, rows: 2, columns: 2 },
    };
    session.execute(createTable(session.capture(), table, true, makeId));
    session.execute(changeTableDesign(session.capture(), 'sales', { totalRow: true }, makeId));
    expect(filterRange(session.active, { sheetId, row: 1, column: 2, rows: 1, columns: 1 }))
      .toEqual({ sheetId, row: 1, column: 1, rows: 2, columns: 2 });
  });

  it('copies filter ranges and a sort indicator with a copied sheet and drops them with the table', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Name' }),
      cell(2, 1, { kind: 'text', value: 'a' }),
      cell(3, 1, { kind: 'text', value: 'b' }),
    ]);
    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 3, columns: 1, criteria: [], sort: { column: 1, ascending: true },
    }));
    const copied = changeSheet(session.capture(), sheetId, { kind: 'place', before: '', copy: true }, makeId);
    session.execute(copied.command);
    expect(session.active.sheets.find(sheet => sheet.id === copied.active)?.filter).toEqual({
      row: 1, column: 1, rows: 3, columns: 1, criteria: [], sort: { column: 1, ascending: true },
    });
  });
});

describe('sort keys', () => {
  it('reads blanks, cached formula values and display filter keys', () => {
    expect(sortKeyFor(undefined, 3)).toEqual({ kind: 'blank', number: 0, text: '', flag: false, index: 3 });
    expect(sortKeyFor(cell(1, 1, { kind: 'text', value: '' }), 1).kind).toBe('blank');
    expect(sortKeyFor({ ...cell(1, 1, { kind: 'formula', source: '=A1' }), cache: { kind: 'number', value: 4 } }, 1))
      .toMatchObject({ kind: 'number', number: 4 });
    expect(compareSortKeys({ kind: 'text', number: 0, text: 'b', flag: false, index: 1 },
      { kind: 'text', number: 0, text: 'B', flag: false, index: 2 }, true, false, order)).toBeLessThan(0);
    expect(filterKey(cell(1, 1, { kind: 'boolean', value: true }))).toBe('TRUE');
    expect(filterKey(undefined)).toBe('');
  });
});

describe('remove duplicates', () => {
  it('removes duplicate rows by one or multiple columns, keeps first occurrence, compacts rows and clears bottom', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Region' }), cell(1, 2, { kind: 'text', value: 'Product' }), cell(1, 3, { kind: 'text', value: 'Qty' }),
      cell(2, 1, { kind: 'text', value: 'East' }), cell(2, 2, { kind: 'text', value: 'Pen' }), cell(2, 3, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'east' }), cell(3, 2, { kind: 'text', value: 'PEN' }), cell(3, 3, { kind: 'number', value: 99 }),
      cell(4, 1, { kind: 'text', value: 'East' }), cell(4, 2, { kind: 'text', value: 'Book' }), cell(4, 3, { kind: 'number', value: 5 }),
      cell(5, 1, { kind: 'text', value: 'West' }), cell(5, 2, { kind: 'text', value: 'Pen' }), cell(5, 3, { kind: 'number', value: 7 }),
      cell(3, 4, { kind: 'text', value: 'Adjacent' }),
    ]);
    const before = session.active;
    const result = removeDuplicates(session.capture(), range(sheetId, 1, 1, 5, 3), [1, 2], true);
    expect(result.removedCount).toBe(1);
    expect(result.uniqueCount).toBe(3);
    expect(result.command).toBeDefined();
    session.execute(result.command!);

    expect(text(session.active, 1, 1)).toEqual({ kind: 'text', value: 'Region' });
    expect(text(session.active, 2, 1)).toEqual({ kind: 'text', value: 'East' });
    expect(text(session.active, 2, 3)).toEqual({ kind: 'number', value: 10 });
    expect(text(session.active, 3, 1)).toEqual({ kind: 'text', value: 'East' });
    expect(text(session.active, 3, 2)).toEqual({ kind: 'text', value: 'Book' });
    expect(text(session.active, 4, 1)).toEqual({ kind: 'text', value: 'West' });
    expect(text(session.active, 4, 2)).toEqual({ kind: 'text', value: 'Pen' });
    // Vacated row 5 cleared inside range; adjacent column D untouched.
    expect(text(session.active, 5, 1)).toBeUndefined();
    expect(text(session.active, 5, 2)).toBeUndefined();
    expect(text(session.active, 5, 3)).toBeUndefined();
    expect(text(session.active, 3, 4)).toEqual({ kind: 'text', value: 'Adjacent' });

    // Single atomic undo and redo.
    expect(session.undo()).toBe(true);
    expect(session.active).toEqual(before);
    expect(session.redo()).toBe(true);
    expect(text(session.active, 4, 1)).toEqual({ kind: 'text', value: 'West' });
  });

  it('normalizes duplicate keys consistently (case-insensitive text, unformatted numbers, blank vs empty string, booleans, errors, formulas)', () => {
    expect(duplicateKeyFor(cell(1, 1, { kind: 'text', value: 'Alpha' }))).toBe(
      duplicateKeyFor(cell(2, 1, { kind: 'text', value: 'alpha' })),
    );
    expect(duplicateKeyFor(cell(1, 1, { kind: 'number', value: 42 }, { numberFormat: '$#,##0.00' }))).toBe(
      duplicateKeyFor(cell(2, 1, { kind: 'number', value: 42 })),
    );
    expect(duplicateKeyFor(cell(1, 1, { kind: 'number', value: -0 }))).toBe(
      duplicateKeyFor(cell(2, 1, { kind: 'number', value: 0 })),
    );
    expect(duplicateKeyFor(undefined)).toBe(duplicateKeyFor(cell(1, 1, { kind: 'text', value: '' })));
    expect(duplicateKeyFor(cell(1, 1, { kind: 'number', value: 1 }))).not.toBe(
      duplicateKeyFor(cell(2, 1, { kind: 'text', value: '1' })),
    );
    expect(duplicateKeyFor(cell(1, 1, { kind: 'boolean', value: true }))).not.toBe(
      duplicateKeyFor(cell(2, 1, { kind: 'text', value: 'TRUE' })),
    );
    expect(duplicateKeyFor(cell(1, 1, { kind: 'formula', source: '=1/0' }, undefined, { kind: 'error', value: '#DIV/0!' }))).toBe(
      duplicateKeyFor(cell(2, 1, { kind: 'formula', source: '=2/0' }, undefined, { kind: 'error', value: '#DIV/0!' })),
    );
  });

  it('relocates relative formula references on shifted kept rows and supports hasHeader = false', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'A' }), cell(1, 2, { kind: 'formula', source: '=A1&"!"' }, undefined, { kind: 'text', value: 'A!' }),
      cell(2, 1, { kind: 'text', value: 'a' }), cell(2, 2, { kind: 'formula', source: '=A2&"?"' }, undefined, { kind: 'text', value: 'a?' }),
      cell(3, 1, { kind: 'text', value: 'B' }), cell(3, 2, { kind: 'formula', source: '=A3&"*"' }, undefined, { kind: 'text', value: 'B*' }),
    ]);
    const result = removeDuplicates(session.capture(), range(sheetId, 1, 1, 3, 2), [1], false);
    expect(result.removedCount).toBe(1);
    expect(result.uniqueCount).toBe(2);
    session.execute(result.command!);
    expect(text(session.active, 2, 1)).toEqual({ kind: 'text', value: 'B' });
    expect(text(session.active, 2, 2)).toEqual({ kind: 'formula', source: '=A2&"*"' });
    expect(text(session.active, 3, 1)).toBeUndefined();
  });

  it('returns command: undefined without adding undo history when no duplicates exist', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Item' }),
      cell(2, 1, { kind: 'text', value: 'One' }),
      cell(3, 1, { kind: 'text', value: 'Two' }),
    ]);
    const undoBefore = session.undoCount;
    const result = removeDuplicates(session.capture(), range(sheetId, 1, 1, 3, 1), [1], true);
    expect(result.removedCount).toBe(0);
    expect(result.uniqueCount).toBe(2);
    expect(result.command).toBeUndefined();
    expect(session.undoCount).toBe(undoBefore);
  });

  it('shrinks an Excel Table, updates its owned filter and relocates its Total Row SUBTOTAL', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Name' }), cell(1, 2, { kind: 'text', value: 'Amount' }),
      cell(2, 1, { kind: 'text', value: 'Tea' }), cell(2, 2, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'tea' }), cell(3, 2, { kind: 'number', value: 20 }),
      cell(4, 1, { kind: 'text', value: 'Coffee' }), cell(4, 2, { kind: 'number', value: 30 }),
    ]);
    const table: WorkbookName = {
      id: 'sales', name: 'SalesTable', isTable: true,
      area: { sheetId, row: 1, column: 1, rows: 4, columns: 2 },
    };
    session.execute(createTable(session.capture(), table, true, makeId));
    session.execute(changeTableDesign(session.capture(), 'sales', { totalRow: true }, makeId));
    expect(session.active.names.find(n => n.id === 'sales')?.area).toEqual({ sheetId, row: 1, column: 1, rows: 5, columns: 2 });

    const result = removeDuplicates(session.capture(), range(sheetId, 1, 1, 5, 2), [1], true);
    expect(result.removedCount).toBe(1);
    expect(result.uniqueCount).toBe(2);
    session.execute(result.command!);

    const updatedTable = session.active.names.find(n => n.id === 'sales')!;
    expect(updatedTable.area).toEqual({ sheetId, row: 1, column: 1, rows: 4, columns: 2 });
    expect(session.active.sheets[0]!.filter).toMatchObject({ row: 1, column: 1, rows: 3, columns: 2 });
    expect(text(session.active, 2, 1)).toEqual({ kind: 'text', value: 'Tea' });
    expect(text(session.active, 3, 1)).toEqual({ kind: 'text', value: 'Coffee' });
    expect(text(session.active, 4, 1)).toEqual({ kind: 'text', value: 'Total' });
    expect(text(session.active, 4, 2)).toEqual({ kind: 'formula', source: '=SUBTOTAL(109,B2:B3)' });
    expect(text(session.active, 5, 1)).toBeUndefined();
    expect(text(session.active, 5, 2)).toBeUndefined();

    const calc = calculateNative(session.active).updates.find(u => u.target.row === 4 && u.target.column === 2)?.cache;
    expect(calc).toEqual({ kind: 'number', value: 40 });
  });

  it('remaps conditional formats, data validations and sparklines when duplicate rows are removed', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Key' }), cell(1, 2, { kind: 'text', value: 'Val' }),
      cell(2, 1, { kind: 'text', value: 'A' }), cell(2, 2, { kind: 'number', value: 1 }),
      cell(3, 1, { kind: 'text', value: 'A' }), cell(3, 2, { kind: 'number', value: 2 }),
      cell(4, 1, { kind: 'text', value: 'B' }), cell(4, 2, { kind: 'number', value: 3 }),
    ]);
    const sheet = session.active.sheets[0]!;
    const enriched = {
      ...sheet,
      conditionalFormats: [{
        id: 'cf1',
        priority: 1,
        kind: 'cellIs' as const,
        operator: 'greaterThan' as const,
        formula1: '0',
        dxf: { fillRgb: 'FF0000' },
        appliesTo: [{ row: 2, column: 2, rows: 3, columns: 1 }],
      }],
      dataValidations: [{
        id: 'dv1',
        sqref: [{ row: 2, column: 2, rows: 3, columns: 1 }],
        type: 'whole' as const,
        operator: 'greaterThan' as const,
        formula1: '0',
      }],
      sparklineGroups: [{
        id: 'sg1',
        type: 'line' as const,
        sparklines: [
          { location: { row: 2, column: 3 }, formula: 'B2:B2' },
          { location: { row: 3, column: 3 }, formula: 'B3:B3' },
          { location: { row: 4, column: 3 }, formula: 'B4:B4' },
        ],
      }],
    };
    const nextDoc = { ...session.active, sheets: [enriched] };
    session.execute({ kind: 'structure', label: 'Seed metadata', document: nextDoc });

    const result = removeDuplicates(session.capture(), range(sheetId, 1, 1, 4, 3), [1], true);
    expect(result.removedCount).toBe(1);
    session.execute(result.command!);

    const after = session.active.sheets[0]!;
    expect(after.conditionalFormats?.[0]?.appliesTo).toEqual([{ row: 2, column: 2, rows: 2, columns: 1 }]);
    expect(after.dataValidations?.[0]?.sqref).toEqual([{ row: 2, column: 2, rows: 2, columns: 1 }]);
    expect(after.sparklineGroups?.[0]?.sparklines).toEqual([
      { location: { row: 2, column: 3 }, formula: 'B2:B2' },
      { location: { row: 3, column: 3 }, formula: 'B3:B3' },
    ]);
  });

  it('rejects empty key columns, merged ranges, Python/Pivot spills and partial table records', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Name' }), cell(1, 2, { kind: 'text', value: 'Val' }),
      cell(2, 1, { kind: 'text', value: 'a' }), cell(2, 2, { kind: 'number', value: 1 }),
      cell(3, 1, { kind: 'text', value: 'a' }), cell(3, 2, { kind: 'number', value: 2 }),
    ]);
    expect(() => removeDuplicates(session.capture(), range(sheetId, 1, 1, 3, 2), [], true)).toThrow(/at least one column/i);
    expect(() => removeDuplicates(session.capture(), range(sheetId, 1, 1, 3, 2), [3], true)).toThrow(/inside the selection/i);

    const table: WorkbookName = {
      id: 't1', name: 'Tbl', isTable: true,
      area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 },
    };
    session.execute(createTable(session.capture(), table, true, makeId));
    expect(() => removeDuplicates(session.capture(), range(sheetId, 1, 1, 3, 1), [1], true)).toThrow(/complete table records/i);

    const mergedDoc = {
      ...session.active,
      names: [],
      sheets: [{
        ...session.active.sheets[0]!,
        cells: session.active.sheets[0]!.cells.filter(c => !(c.row === 2 && c.column === 2)),
        merges: [{ row: 2, column: 1, rows: 1, columns: 2 }],
      }],
    };
    session.execute({ kind: 'structure', label: 'Add merge', document: mergedDoc });
    expect(() => removeDuplicates(session.capture(), range(sheetId, 1, 1, 3, 2), [1], true)).toThrow(/Unmerge/i);

    const spillDoc = {
      ...session.active,
      sheets: [{
        ...session.active.sheets[0]!,
        merges: [],
        cells: [
          ...session.active.sheets[0]!.cells.filter(c => c.column !== 1 || (c.row !== 2 && c.row !== 3)),
          {
            id: 'sp-anchor',
            row: 2,
            column: 1,
            content: { kind: 'formula' as const, source: '=SEQUENCE(2)' },
            spillExtent: { rows: 2, columns: 1 },
            cache: { kind: 'number' as const, value: 1 },
          },
          {
            id: 'sp-child',
            row: 3,
            column: 1,
            content: { kind: 'blank' as const },
            spillKind: 'formula' as const,
            spillOwner: 'sp-anchor',
            cache: { kind: 'number' as const, value: 2 },
          },
        ],
      }],
    };
    const spillOutcome = session.execute({ kind: 'structure', label: 'Add spill', document: spillDoc });
    expect(spillOutcome.changed).toBe(true);
    expect(() => removeDuplicates(session.capture(), range(sheetId, 1, 1, 3, 2), [1], true)).toThrow(/spill/i);
  });
});

describe('flash fill', () => {
  it('fills blank cells below an example, preserves headers, parses numeric results, and undoes atomically', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Full Name' }), cell(1, 2, { kind: 'text', value: 'First' }),
      cell(2, 1, { kind: 'text', value: 'John Smith' }), cell(2, 2, { kind: 'text', value: 'John' }),
      cell(3, 1, { kind: 'text', value: 'Jane Doe' }),
      cell(4, 1, { kind: 'text', value: 'Alan Turing' }),
    ]);
    const before = session.active;
    const result = flashFill(session.capture(), range(sheetId, 3, 2, 1, 1), makeId, 'en-US');
    expect(result.filledCount).toBe(2);
    expect(result.range).toEqual({ row: 1, column: 2, rows: 4, columns: 1 });
    session.execute(result.command);

    expect(text(session.active, 1, 2)).toEqual({ kind: 'text', value: 'First' });
    expect(text(session.active, 2, 2)).toEqual({ kind: 'text', value: 'John' });
    expect(text(session.active, 3, 2)).toEqual({ kind: 'text', value: 'Jane' });
    expect(text(session.active, 4, 2)).toEqual({ kind: 'text', value: 'Alan' });

    expect(session.undo()).toBe(true);
    expect(session.active).toEqual(before);
    expect(session.redo()).toBe(true);
    expect(text(session.active, 4, 2)).toEqual({ kind: 'text', value: 'Alan' });
  });

  it('works when active cell is on the example, uses source columns on the right, and preserves leading zeros', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 2, { kind: 'text', value: 'Order #0042' }), cell(1, 1, { kind: 'text', value: '0042' }),
      cell(2, 2, { kind: 'text', value: 'Order #0099' }),
      cell(3, 2, { kind: 'text', value: 'Order #1200' }),
    ]);
    const result = flashFill(session.capture(), range(sheetId, 1, 1, 1, 1), makeId, 'en-US');
    expect(result.filledCount).toBe(2);
    session.execute(result.command);

    expect(text(session.active, 2, 1)).toEqual({ kind: 'text', value: '0099' });
    expect(text(session.active, 3, 1)).toEqual({ kind: 'number', value: 1200 });
  });

  it('reads formatted values from adjacent source columns and respects multi-example disambiguation', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'number', value: 12 }, { numberFormat: '000' }),
      cell(1, 2, { kind: 'text', value: 'A' }),
      cell(1, 3, { kind: 'text', value: '012-A' }),
      cell(2, 1, { kind: 'number', value: 5 }, { numberFormat: '000' }),
      cell(2, 2, { kind: 'text', value: 'B' }),
    ]);
    const result = flashFill(session.capture(), range(sheetId, 2, 3, 1, 1), makeId, 'en-US');
    expect(result.filledCount).toBe(1);
    session.execute(result.command);
    expect(text(session.active, 2, 3)).toEqual({ kind: 'text', value: '005-B' });
  });

  it('operates inside an Excel Table excluding header and total rows', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Full' }), cell(1, 2, { kind: 'text', value: 'Initials' }),
      cell(2, 1, { kind: 'text', value: 'John Smith' }), cell(2, 2, { kind: 'text', value: 'JS' }),
      cell(3, 1, { kind: 'text', value: 'Ada Lovelace' }),
    ]);
    const table: WorkbookName = {
      id: 'tbl1', name: 'People', isTable: true,
      area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 },
    };
    session.execute(createTable(session.capture(), table, true, makeId));
    session.execute(changeTableDesign(session.capture(), 'tbl1', { totalRow: true }, makeId));

    const result = flashFill(session.capture(), range(sheetId, 3, 2, 1, 1), makeId, 'en-US');
    expect(result.filledCount).toBe(1);
    session.execute(result.command);
    expect(text(session.active, 3, 2)).toEqual({ kind: 'text', value: 'AL' });
    // Total row at row 4 untouched.
    expect(text(session.active, 4, 1)).toEqual({ kind: 'text', value: 'Total' });
  });

  it('rejects multi-column selections, already-filled columns, merges, spills, and uninferable patterns', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'abc' }), cell(1, 2, { kind: 'text', value: 'xyz' }),
      cell(2, 1, { kind: 'text', value: 'def' }),
    ]);
    expect(() => flashFill(session.capture(), range(sheetId, 1, 1, 2, 2), makeId)).toThrow(/single-column/i);
    expect(() => flashFill(session.capture(), range(sheetId, 2, 2, 1, 1), makeId)).toThrow(/didn't see a pattern/i);

    const filledBook = book([
      cell(1, 1, { kind: 'text', value: 'John' }), cell(1, 2, { kind: 'text', value: 'J' }),
    ]);
    expect(() => flashFill(filledBook.session.capture(), range(filledBook.sheetId, 1, 2, 1, 1), filledBook.makeId))
      .toThrow(/already contain values/i);

    const mergedDoc = {
      ...session.active,
      sheets: [{
        ...session.active.sheets[0]!,
        cells: [cell(1, 1, { kind: 'text', value: 'John' }), cell(2, 1, { kind: 'text', value: 'Jane' })],
        merges: [{ row: 2, column: 2, rows: 1, columns: 2 }],
      }],
    };
    session.execute({ kind: 'structure', label: 'Add merge', document: mergedDoc });
    expect(() => flashFill(session.capture(), range(sheetId, 1, 2, 1, 1), makeId)).toThrow(/Unmerge/i);

    const spillDoc = {
      ...session.active,
      sheets: [{
        ...session.active.sheets[0]!,
        merges: [],
        cells: [
          cell(1, 1, { kind: 'text', value: 'John Smith' }),
          cell(1, 2, { kind: 'text', value: 'John' }),
          cell(2, 1, { kind: 'text', value: 'Jane Doe' }),
          {
            id: 'sp-a',
            row: 3,
            column: 1,
            content: { kind: 'text' as const, value: 'Ada Lovelace' },
          },
          {
            id: 'sp-b',
            row: 3,
            column: 2,
            content: { kind: 'formula' as const, source: '=SEQUENCE(2)' },
            spillExtent: { rows: 2, columns: 1 },
            cache: { kind: 'number' as const, value: 1 },
          },
          {
            id: 'sp-c',
            row: 4,
            column: 2,
            content: { kind: 'blank' as const },
            spillKind: 'formula' as const,
            spillOwner: 'sp-b',
            cache: { kind: 'number' as const, value: 2 },
          },
        ],
      }],
    };
    session.execute({ kind: 'structure', label: 'Add spill', document: spillDoc });
    expect(() => flashFill(session.capture(), range(sheetId, 1, 2, 1, 1), makeId)).toThrow(/spill/i);
  });
});

describe('Sprint 1.1 multi-level sort and conditional/color AutoFilter', () => {
  it('sorts stably across multiple levels including Cell Color, Font Color, custom lists, and undo/redo', () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Dept' }), cell(1, 2, { kind: 'text', value: 'Day' }), cell(1, 3, { kind: 'text', value: 'Score' }),
      cell(2, 1, { kind: 'text', value: 'Ops' }, { fillRgb: '2266AA' }), cell(2, 2, { kind: 'text', value: 'Fri' }), cell(2, 3, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'Sales' }), cell(3, 2, { kind: 'text', value: 'Mon' }), cell(3, 3, { kind: 'number', value: 30 }),
      cell(4, 1, { kind: 'text', value: 'Ops' }), cell(4, 2, { kind: 'text', value: 'Tue' }, { textRgb: 'FFCC00' }), cell(4, 3, { kind: 'number', value: 50 }),
      cell(5, 1, { kind: 'text', value: 'Ops' }, { fillRgb: '2266AA' }), cell(5, 2, { kind: 'text', value: 'Mon' }), cell(5, 3, { kind: 'number', value: 25 }),
    ]);
    const target = range(sheetId, 1, 1, 5, 3);
    const shortWeekdays = builtinCustomSortLists[0]!.values;

    session.execute(sortDataMulti(session.capture(), target, [
      { column: 1, on: 'cellColor', ascending: true, color: '2266AA' },
      { column: 2, on: 'values', ascending: true, customList: shortWeekdays },
      { column: 3, on: 'values', ascending: false },
    ], true, false, order));

    const sorted = session.active.sheets[0]!;
    const rowsOut = [2, 3, 4, 5].map(r => [
      findCell(sorted, { row: r, column: 1 })?.content,
      findCell(sorted, { row: r, column: 2 })?.content,
      findCell(sorted, { row: r, column: 3 })?.content,
    ]);
    expect(rowsOut).toEqual([
      [{ kind: 'text', value: 'Ops' }, { kind: 'text', value: 'Mon' }, { kind: 'number', value: 25 }],
      [{ kind: 'text', value: 'Ops' }, { kind: 'text', value: 'Fri' }, { kind: 'number', value: 10 }],
      [{ kind: 'text', value: 'Sales' }, { kind: 'text', value: 'Mon' }, { kind: 'number', value: 30 }],
      [{ kind: 'text', value: 'Ops' }, { kind: 'text', value: 'Tue' }, { kind: 'number', value: 50 }],
    ]);

    session.execute(sortDataMulti(session.capture(), target, [
      { column: 2, on: 'fontColor', ascending: true, color: 'FFCC00' },
    ], true, false, order));
    expect(findCell(session.active.sheets[0]!, { row: 2, column: 2 })?.content).toEqual({ kind: 'text', value: 'Tue' });

    session.undo();
    session.undo();
    expect(findCell(session.active.sheets[0]!, { row: 2, column: 2 })?.content).toEqual({ kind: 'text', value: 'Fri' });
  });

  it('evaluates custom, wildcard, top10, average, and color filters with SUBTOTAL and .exlt persistence', async () => {
    const { session, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Tag' }), cell(1, 2, { kind: 'text', value: 'Value' }),
      cell(2, 1, { kind: 'text', value: 'alpha-1' }, { fillRgb: '2266AA' }), cell(2, 2, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'beta-2' }), cell(3, 2, { kind: 'number', value: 40 }),
      cell(4, 1, { kind: 'text', value: 'alpha-9' }, { textRgb: 'FF8800' }), cell(4, 2, { kind: 'number', value: 40 }),
      cell(5, 1, { kind: 'text', value: 'gamma' }, { fillRgb: '2266AA' }), cell(5, 2, { kind: 'number', value: 100 }),
      cell(7, 1, { kind: 'formula', source: '=SUBTOTAL(109,B2:B5)' }),
    ]);

    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 5, columns: 2,
      criteria: [{ column: 1, condition: { kind: 'custom', logic: 'and', first: { op: 'beginsWith', value: 'alpha-' } } }],
    }));
    expect(filteredRows(session.active.sheets[0]!).spans()).toEqual([{ start: 3, end: 3 }, { start: 5, end: 5 }]);
    expect(calculateNative(session.active).updates.find(u => u.target.row === 7)?.cache).toEqual({ kind: 'number', value: 50 });

    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 5, columns: 2,
      criteria: [{ column: 2, condition: { kind: 'custom', logic: 'and', first: { op: 'gte', value: 20 }, second: { op: 'lte', value: 80 } } }],
    }));
    expect(filteredRows(session.active.sheets[0]!).spans()).toEqual([{ start: 2, end: 2 }, { start: 5, end: 5 }]);
    expect(calculateNative(session.active).updates.find(u => u.target.row === 7)?.cache).toEqual({ kind: 'number', value: 80 });

    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 5, columns: 2,
      criteria: [{ column: 2, condition: { kind: 'top10', top: true, percent: false, count: 2 } }],
    }));
    expect(filteredRows(session.active.sheets[0]!).spans()).toEqual([{ start: 2, end: 2 }]);

    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 5, columns: 2,
      criteria: [{ column: 2, condition: { kind: 'average', above: true } }],
    }));
    expect(filteredRows(session.active.sheets[0]!).spans()).toEqual([{ start: 2, end: 4 }]);
    expect(calculateNative(session.active).updates.find(u => u.target.row === 7)?.cache).toEqual({ kind: 'number', value: 100 });

    const activeFilter = session.active.sheets[0]!.filter!;
    // Column 2 currently hides row 4 (FF8800 font), leaving only row 5's 2266AA fill visible in column 1.
    expect(columnColors(session.active.sheets[0]!, activeFilter, 1)).toEqual({ fills: ['2266AA'], fonts: [] });
    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 5, columns: 2, criteria: [],
    }));
    expect(columnColors(session.active.sheets[0]!, session.active.sheets[0]!.filter!, 1)).toEqual({ fills: ['2266AA'], fonts: ['FF8800'] });
    session.execute(setFilter(session.capture(), sheetId, {
      row: 1, column: 1, rows: 5, columns: 2,
      criteria: [{ column: 1, condition: { kind: 'color', target: 'fill', rgb: '2266AA' } }],
    }));
    expect(filteredRows(session.active.sheets[0]!).spans()).toEqual([{ start: 3, end: 4 }]);
    expect(calculateNative(session.active).updates.find(u => u.target.row === 7)?.cache).toEqual({ kind: 'number', value: 110 });

    const nativeDoc: WorkbookDocument = {
      id: '11111111-1111-4111-8111-111111111110',
      formatVersion: 1,
      dateSystem: '1900',
      sheets: [{
        ...session.active.sheets[0]!,
        id: '11111111-1111-4111-8111-111111111111',
        cells: session.active.sheets[0]!.cells.map((entry, idx) => ({
          ...entry,
          id: '22222222-2222-4222-8222-' + String(idx + 1).padStart(12, '0'),
        })),
      }],
      names: [],
    };
    const saved = await saveNativePackage(nativeDoc);
    const loaded = await loadNativePackage(saved);
    expect(loaded.sheets[0]!.filter).toEqual(nativeDoc.sheets[0]!.filter);
  });

  it('sorts by Conditional Formatting Icon and persists multi-level table sortLevels across .exlt v1 and .xlsx', async () => {
    const { session, sheetId, makeId } = book([
      cell(1, 1, { kind: 'text', value: 'Region' }), cell(1, 2, { kind: 'text', value: 'Units' }),
      cell(2, 1, { kind: 'text', value: 'West' }), cell(2, 2, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'East' }), cell(3, 2, { kind: 'number', value: 90 }),
      cell(4, 1, { kind: 'text', value: 'East' }), cell(4, 2, { kind: 'number', value: 50 }),
    ]);
    const table: WorkbookName = {
      id: 't1', name: 'Orders', isTable: true,
      area: { sheetId, row: 1, column: 1, rows: 4, columns: 2 },
    };
    session.execute(createTable(session.capture(), table, true, makeId));
    // Add a 3Arrows icon set on B2:B4 (index 0 = <33%, index 1 = >=33%, index 2 = >=67%)
    const cfRule = {
      id: 'cf-icons',
      kind: 'iconSet' as const,
      priority: 1,
      appliesTo: [{ row: 2, column: 2, rows: 3, columns: 1 }],
      iconSet: '3Arrows' as const,
      thresholds: [
        { type: 'percent' as const, value: '33', gte: true },
        { type: 'percent' as const, value: '67', gte: true },
      ],
    };
    session.execute({
      kind: 'structure',
      label: 'Add icon CF',
      document: {
        ...session.active,
        sheets: [{ ...session.active.sheets[0]!, conditionalFormats: [cfRule] }],
      },
    });

    const icons = sortColumnIcons(session.active, session.active.sheets[0]!, { row: 1, column: 1, rows: 4, columns: 2 }, 2, true);
    expect(icons.map(i => i.key)).toEqual(['3Arrows:2', '3Arrows:1', '3Arrows:0']);

    session.execute(sortDataMulti(session.capture(), { sheetId, row: 1, column: 1, rows: 4, columns: 2 }, [
      { column: 2, on: 'icon', ascending: true, icon: '3Arrows:1' },
      { column: 1, on: 'values', ascending: true },
    ], true, false, order));

    // Row with middle icon (Units=50) moves to top (row 2).
    expect(findCell(session.active.sheets[0]!, { row: 2, column: 2 })?.content).toEqual({ kind: 'number', value: 50 });
    expect(session.active.sheets[0]!.filter?.sortLevels).toEqual([
      { column: 2, on: 'icon', ascending: true, icon: '3Arrows:1' },
      { column: 1, on: 'values', ascending: true },
    ]);

    // Multi-level value sort round-trips cleanly through XLSX <sortState> and .exlt v1.
    session.execute(sortDataMulti(session.capture(), { sheetId, row: 1, column: 1, rows: 4, columns: 2 }, [
      { column: 1, on: 'values', ascending: true },
      { column: 2, on: 'values', ascending: false },
    ], true, false, order));
    const sortedSheet = session.active.sheets[0]!;
    expect(sortedSheet.filter?.sortLevels).toHaveLength(2);

    const exported = await writeXlsx(session.active);
    const reimported = await importXlsx(exported.blob);
    expect(reimported.report.has('filter-freeze')).toBe(false);
    expect(reimported.document.sheets[0]!.filter?.sortLevels).toEqual([
      { column: 1, on: 'values', ascending: true },
      { column: 2, on: 'values', ascending: false },
    ]);

    // Clearing all sort levels removes filter.sort, filter.sortLevels, and sheet.sortState.
    session.execute(clearSortState(session.capture(), sheetId, { row: 1, column: 1, rows: 4, columns: 2 }));
    expect(session.active.sheets[0]!.filter?.sort).toBeUndefined();
    expect(session.active.sheets[0]!.filter?.sortLevels).toBeUndefined();
    expect(session.active.sheets[0]!.sortState).toBeUndefined();

    // Non-table sort saves sheet.sortState with header/caseSensitive and round-trips via .exlt v1.
    const guidSheetId = '11111111-1111-4111-8111-111111111111';
    const { session: rangeSession } = {
      session: new WorkbookSession({
        id: '11111111-1111-4111-8111-111111111110',
        formatVersion: 1,
        dateSystem: '1900',
        sheets: [{
          ...emptySheet(guidSheetId, 'RangeSort'),
          cells: [
            { id: '22222222-2222-4222-8222-000000000001', row: 1, column: 1, content: { kind: 'text', value: 'K' } },
            { id: '22222222-2222-4222-8222-000000000002', row: 2, column: 1, content: { kind: 'text', value: 'b' } },
            { id: '22222222-2222-4222-8222-000000000003', row: 3, column: 1, content: { kind: 'text', value: 'a' } },
          ],
        }],
        names: [],
      }, { makeId }),
    };
    rangeSession.execute(sortDataMulti(rangeSession.capture(), { sheetId: guidSheetId, row: 1, column: 1, rows: 3, columns: 1 }, [
      { column: 1, on: 'values', ascending: true, customList: ['b', 'a'] },
    ], true, true, order));
    expect(rangeSession.active.sheets[0]!.sortState).toEqual({
      range: { row: 1, column: 1, rows: 3, columns: 1 },
      header: true,
      caseSensitive: true,
      levels: [{ column: 1, on: 'values', ascending: true, customList: ['b', 'a'] }],
    });
    const roundTripped = await loadNativePackage(await saveNativePackage(rangeSession.active));
    expect(roundTripped.sheets[0]!.sortState).toEqual(rangeSession.active.sheets[0]!.sortState);
  });

  it('currentRegion resolves dense multi-row/column regions in linear time from a single cell', () => {
    const denseCells: CellDocument[] = [];
    for (let r = 1; r <= 40; r++) {
      for (let c = 1; c <= 15; c++) {
        denseCells.push(cell(r, c, { kind: 'number', value: r * 100 + c }));
      }
    }
    const { session, sheetId } = book(denseCells);
    const start = performance.now();
    const detected = currentRegion(session.active, { sheetId, row: 20, column: 7, rows: 1, columns: 1 });
    const elapsedMs = performance.now() - start;

    expect(detected).toEqual({ sheetId, row: 1, column: 1, rows: 40, columns: 15 });
    expect(elapsedMs).toBeLessThan(100);
  });

  it('extractCustomListFromRange extracts entries across rows, sheets, cached formulas, and rejects invalid/short ranges', () => {
    const base = book([
      cell(1, 1, { kind: 'text', value: 'High' }),
      cell(2, 1, { kind: 'text', value: '  ' }),
      cell(3, 1, { kind: 'formula', source: '=A1' }, undefined, { kind: 'text', value: 'Medium' }),
      cell(4, 1, { kind: 'number', value: 1 }),
      cell(5, 1, { kind: 'boolean', value: true }),
      cell(1, 3, { kind: 'text', value: 'OnlyOne' }),
    ]);
    const sheet2Id = 'sheet-2';
    const docWithSheet2: WorkbookDocument = {
      ...base.session.active,
      sheets: [
        base.session.active.sheets[0]!,
        {
          ...emptySheet(sheet2Id, 'Lists'),
          cells: [
            cell(1, 1, { kind: 'text', value: 'Alpha' }),
            cell(1, 2, { kind: 'text', value: 'Beta' }),
            cell(1, 3, { kind: 'text', value: 'Gamma' }),
          ],
        },
      ],
    };

    expect(extractCustomListFromRange(docWithSheet2, base.sheetId, '=A1:A5')).toEqual({
      ok: true,
      entries: ['High', 'Medium', '1', 'TRUE'],
    });
    expect(extractCustomListFromRange(docWithSheet2, base.sheetId, 'Lists!A1:C1')).toEqual({
      ok: true,
      entries: ['Alpha', 'Beta', 'Gamma'],
    });
    expect(extractCustomListFromRange(docWithSheet2, base.sheetId, 'C1:C2').ok).toBe(false);
    expect(extractCustomListFromRange(docWithSheet2, base.sheetId, 'NoSuchSheet!A1:A3').ok).toBe(false);
    expect(extractCustomListFromRange(docWithSheet2, base.sheetId, 'not-a-ref').ok).toBe(false);
  });
});
