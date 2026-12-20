import { describe, expect, it } from 'vitest';
import {
  applyNames, createNamesFromSelection, createTable, defineName, deleteNames, pasteNameList,
} from '../../src/application/table-commands';
import { changeSheet } from '../../src/application/structure-commands';
import { referenceSlot } from '../../src/features/formulas/reference-pick';
import { WorkbookSession } from '../../src/application/workbook-session';
import { calculateNative } from '../../src/calculation/native-calculator';
import { findCell, newWorkbook, type CellDocument, type SheetDocument, type WorkbookName } from '../../src/core/workbook';
import {
  inferCreateFromSelectionDefaults, isValidWorkbookIdentifier, matchingTableStructuredReference, planCreateNamesFromSelection, sanitizeDefinedName,
} from '../../src/core/workbook-names';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native';

function ids() {
  let n = 0;
  return () => 'dn-' + ++n;
}

function cell(row: number, column: number, content: CellDocument['content']): CellDocument {
  return { id: `c-${row}-${column}`, row, column, content };
}

function book(cells: readonly CellDocument[] = [], names: readonly WorkbookName[] = []) {
  const makeId = ids();
  const doc = newWorkbook(makeId);
  const sheet = doc.sheets[0]!;
  const session = new WorkbookSession({ ...doc, sheets: [{ ...sheet, cells }], names: [...names] }, { makeId });
  return { session, makeId, sheetId: sheet.id };
}

function twoSheetBook(sheet1Cells: readonly CellDocument[], sheet2Cells: readonly CellDocument[] = []) {
  const makeId = ids();
  const doc = newWorkbook(makeId);
  const sheet1 = { ...doc.sheets[0]!, cells: sheet1Cells };
  const sheet2: SheetDocument = {
    ...doc.sheets[0]!,
    id: makeId(),
    name: 'Sheet2',
    cells: sheet2Cells,
  };
  const session = new WorkbookSession({ ...doc, sheets: [sheet1, sheet2] }, { makeId });
  return { session, makeId, sheet1Id: sheet1.id, sheet2Id: sheet2.id };
}

describe('defined names: Create from Selection, Apply Names, Paste List, and Space Intersection', () => {
  it('sanitizes header labels into valid Excel defined names', () => {
    expect(sanitizeDefinedName('Gel pens #12')).toBe('Gel_pens__12');
    expect(sanitizeDefinedName('Notebook A5')).toBe('Notebook_A5');
    expect(sanitizeDefinedName('2024')).toBe('_2024');
    expect(sanitizeDefinedName('Q1')).toBe('Q1_');
    expect(sanitizeDefinedName('R')).toBe('R_');
    expect(sanitizeDefinedName('C')).toBe('C_');
    expect(sanitizeDefinedName('R1C1')).toBe('R1C1_');
    expect(sanitizeDefinedName('   ')).toBeUndefined();
  });

  it('infers Create from Selection header defaults across edge combinations', () => {
    // Top row and left column
    const both = book([
      cell(1, 1, { kind: 'text', value: 'Region' }), cell(1, 2, { kind: 'text', value: 'I' }), cell(1, 3, { kind: 'text', value: 'II' }),
      cell(2, 1, { kind: 'text', value: 'North' }), cell(2, 2, { kind: 'number', value: 10 }), cell(2, 3, { kind: 'number', value: 20 }),
      cell(3, 1, { kind: 'text', value: 'South' }), cell(3, 2, { kind: 'number', value: 30 }), cell(3, 3, { kind: 'number', value: 40 }),
    ]);
    expect(inferCreateFromSelectionDefaults(both.session.active, both.sheetId, {
      row: 1, column: 1, rows: 3, columns: 3,
    })).toEqual({ topRow: true, leftColumn: true, bottomRow: false, rightColumn: false });

    // Top row only
    const topOnly = book([
      cell(1, 1, { kind: 'text', value: 'Jan' }), cell(1, 2, { kind: 'text', value: 'Feb' }),
      cell(2, 1, { kind: 'number', value: 10 }), cell(2, 2, { kind: 'number', value: 20 }),
    ]);
    expect(inferCreateFromSelectionDefaults(topOnly.session.active, topOnly.sheetId, {
      row: 1, column: 1, rows: 2, columns: 2,
    })).toEqual({ topRow: true, leftColumn: false, bottomRow: false, rightColumn: false });

    // Left column only
    const leftOnly = book([
      cell(1, 1, { kind: 'text', value: 'North' }), cell(1, 2, { kind: 'number', value: 10 }),
      cell(2, 1, { kind: 'text', value: 'South' }), cell(2, 2, { kind: 'number', value: 20 }),
    ]);
    expect(inferCreateFromSelectionDefaults(leftOnly.session.active, leftOnly.sheetId, {
      row: 1, column: 1, rows: 2, columns: 2,
    })).toEqual({ topRow: false, leftColumn: true, bottomRow: false, rightColumn: false });

    // Bottom row & right column
    const bottomRight = book([
      cell(1, 1, { kind: 'number', value: 10 }), cell(1, 2, { kind: 'number', value: 20 }), cell(1, 3, { kind: 'text', value: 'North' }),
      cell(2, 1, { kind: 'number', value: 30 }), cell(2, 2, { kind: 'number', value: 40 }), cell(2, 3, { kind: 'text', value: 'South' }),
      cell(3, 1, { kind: 'text', value: 'I' }), cell(3, 2, { kind: 'text', value: 'II' }), cell(3, 3, { kind: 'text', value: 'Region' }),
    ]);
    expect(inferCreateFromSelectionDefaults(bottomRight.session.active, bottomRight.sheetId, {
      row: 1, column: 1, rows: 3, columns: 3,
    })).toEqual({ topRow: false, leftColumn: false, bottomRow: true, rightColumn: true });

    // All numeric
    const numeric = book([
      cell(1, 1, { kind: 'number', value: 1 }), cell(1, 2, { kind: 'number', value: 2 }),
      cell(2, 1, { kind: 'number', value: 3 }), cell(2, 2, { kind: 'number', value: 4 }),
    ]);
    expect(inferCreateFromSelectionDefaults(numeric.session.active, numeric.sheetId, {
      row: 1, column: 1, rows: 2, columns: 2,
    })).toEqual({ topRow: false, leftColumn: false, bottomRow: false, rightColumn: false });
  });

  it('creates names from selection, updates existing definitions, rejects table overwrite, and undoes atomically', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Region' }), cell(1, 2, { kind: 'text', value: 'I' }), cell(1, 3, { kind: 'text', value: 'II' }),
      cell(2, 1, { kind: 'text', value: 'North' }), cell(2, 2, { kind: 'number', value: 10 }), cell(2, 3, { kind: 'number', value: 20 }),
      cell(3, 1, { kind: 'text', value: 'South' }), cell(3, 2, { kind: 'number', value: 30 }), cell(3, 3, { kind: 'number', value: 40 }),
    ]);
    const extent = { row: 1, column: 1, rows: 3, columns: 3 };
    const candidates = planCreateNamesFromSelection(session.active, sheetId, extent, {
      topRow: true, leftColumn: true, bottomRow: false, rightColumn: false,
    });
    expect(candidates.map(c => ({ name: c.name, area: c.area }))).toEqual([
      { name: 'Region', area: { sheetId, row: 2, column: 2, rows: 2, columns: 2 } },
      { name: 'I', area: { sheetId, row: 2, column: 2, rows: 2, columns: 1 } },
      { name: 'II', area: { sheetId, row: 2, column: 3, rows: 2, columns: 1 } },
      { name: 'North', area: { sheetId, row: 2, column: 2, rows: 1, columns: 2 } },
      { name: 'South', area: { sheetId, row: 3, column: 2, rows: 1, columns: 2 } },
    ]);

    session.execute(createNamesFromSelection(session.capture(), candidates, makeId));
    expect(session.active.names.map(n => n.name)).toEqual(['Region', 'I', 'II', 'North', 'South']);

    // Existing name conflict retains id & comment when replaced
    const northId = session.active.names.find(n => n.name === 'North')!.id;
    session.execute(defineName(session.capture(), {
      id: northId,
      name: 'North',
      comment: 'Keep comment',
      area: { sheetId, row: 2, column: 2, rows: 1, columns: 2 },
    }));
    const rePlan = planCreateNamesFromSelection(session.active, sheetId, extent, {
      topRow: false, leftColumn: true, bottomRow: false, rightColumn: false,
    });
    const northCandidate = rePlan.find(c => c.name === 'North')!;
    expect(northCandidate.existing?.id).toBe(northId);
    expect(northCandidate.area).toEqual({ sheetId, row: 2, column: 2, rows: 1, columns: 2 });
    session.execute(createNamesFromSelection(session.capture(), rePlan, makeId));
    expect(session.active.names.find(n => n.id === northId)?.comment).toBe('Keep comment');

    // Undo restores prior state atomically
    expect(session.undo()).toBe(true);
    expect(session.undo()).toBe(true);
    expect(session.undo()).toBe(true);
    expect(session.active.names).toEqual([]);

    // Rejects overwriting an existing table
    const withTable = book([
      cell(1, 1, { kind: 'text', value: 'Sales' }), cell(2, 1, { kind: 'number', value: 5 }),
      cell(4, 1, { kind: 'text', value: 'Header' }), cell(5, 1, { kind: 'number', value: 9 }),
    ]);
    withTable.session.execute(createTable(withTable.session.capture(), {
      id: 'tbl-1', name: 'Sales', area: { sheetId: withTable.sheetId, row: 4, column: 1, rows: 2, columns: 1 }, isTable: true,
    }, true, withTable.makeId));
    expect(() => planCreateNamesFromSelection(withTable.session.active, withTable.sheetId, {
      row: 1, column: 1, rows: 2, columns: 1,
    }, { topRow: true, leftColumn: false, bottomRow: false, rightColumn: false })).toThrow(/Cannot replace table "Sales"/);
  });

  it('applies direct names and row/column intersections with all Excel options', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Region' }), cell(1, 2, { kind: 'text', value: 'I' }), cell(1, 3, { kind: 'text', value: 'II' }),
      cell(2, 1, { kind: 'text', value: 'North' }), cell(2, 2, { kind: 'number', value: 10 }), cell(2, 3, { kind: 'number', value: 20 }),
      cell(3, 1, { kind: 'text', value: 'South' }), cell(3, 2, { kind: 'number', value: 30 }), cell(3, 3, { kind: 'number', value: 40 }),
      cell(2, 4, { kind: 'formula', source: '=SUM(B2:C2)' }), // row-total in row 2
      cell(4, 2, { kind: 'formula', source: '=B2+B3' }), // same column (B) -> omits col name if omitColumnNameIfSameColumn
      cell(4, 5, { kind: 'formula', source: '=B2+$C$3' }), // intersection + absolute
      cell(5, 2, { kind: 'formula', source: '=B2' }),
    ]);
    const candidates = planCreateNamesFromSelection(session.capture().document, sheetId, {
      row: 1, column: 1, rows: 3, columns: 3,
    }, { topRow: true, leftColumn: true, bottomRow: false, rightColumn: false });
    session.execute(createNamesFromSelection(session.capture(), candidates, makeId));
    const allIds = session.active.names.map(n => n.id);

    // 1) Ignore Relative/Absolute = false leaves relative references alone, replaces only $C$3
    session.execute(applyNames(session.capture(), sheetId, [{ row: 4, column: 5, rows: 1, columns: 1 }], {
      nameIds: allIds,
      ignoreRelativeAbsolute: false,
      useRowAndColumnNames: true,
      omitColumnNameIfSameColumn: true,
      omitRowNameIfSameRow: true,
      nameOrder: 'rowColumn',
    }));
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 5 })?.content).toEqual({ kind: 'formula', source: '=B2+South II' });
    expect(findCell(session.active.sheets[0]!, { row: 2, column: 4 })?.content).toEqual({ kind: 'formula', source: '=SUM(B2:C2)' });
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 2 })?.content).toEqual({ kind: 'formula', source: '=B2+B3' });

    // Undo and test Ignore Relative/Absolute = true across entire sheet (1x1 selection)
    session.undo();
    session.execute(applyNames(session.capture(), sheetId, [{ row: 4, column: 5, rows: 1, columns: 1 }], {
      nameIds: allIds,
      ignoreRelativeAbsolute: true,
      useRowAndColumnNames: true,
      omitColumnNameIfSameColumn: true,
      omitRowNameIfSameRow: true,
      nameOrder: 'rowColumn',
    }));
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 5 })?.content).toEqual({ kind: 'formula', source: '=North I+South II' });
    expect(findCell(session.active.sheets[0]!, { row: 2, column: 4 })?.content).toEqual({ kind: 'formula', source: '=SUM(North)' });
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 2 })?.content).toEqual({ kind: 'formula', source: '=North+South' });

    // Undo and test multi-cell selection scope (only row 4 col 5, leaving row 2 col 4 untouched)
    session.undo();
    session.execute(applyNames(session.capture(), sheetId, [{ row: 4, column: 5, rows: 1, columns: 2 }], {
      nameIds: allIds,
      ignoreRelativeAbsolute: true,
      useRowAndColumnNames: true,
      omitColumnNameIfSameColumn: false,
      omitRowNameIfSameRow: false,
      nameOrder: 'columnRow',
    }));
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 5 })?.content).toEqual({ kind: 'formula', source: '=I North+II South' });
    expect(findCell(session.active.sheets[0]!, { row: 2, column: 4 })?.content).toEqual({ kind: 'formula', source: '=SUM(B2:C2)' });

    // No match throws clear error
    expect(() => applyNames(session.capture(), sheetId, [{ row: 2, column: 2, rows: 1, columns: 2 }], {
      nameIds: allIds,
      ignoreRelativeAbsolute: true,
      useRowAndColumnNames: true,
      omitColumnNameIfSameColumn: true,
      omitRowNameIfSameRow: true,
      nameOrder: 'rowColumn',
    })).toThrow(/Cannot find any references to replace/);
  });

  it('evaluates space intersection operator on named ranges, A1 ranges, and disjoint ranges', () => {
    const { session, makeId, sheet1Id, sheet2Id } = twoSheetBook([
      cell(1, 1, { kind: 'text', value: 'Region' }), cell(1, 2, { kind: 'text', value: 'I' }), cell(1, 3, { kind: 'text', value: 'II' }),
      cell(2, 1, { kind: 'text', value: 'North' }), cell(2, 2, { kind: 'number', value: 10 }), cell(2, 3, { kind: 'number', value: 20 }),
      cell(3, 1, { kind: 'text', value: 'South' }), cell(3, 2, { kind: 'number', value: 30 }), cell(3, 3, { kind: 'number', value: 40 }),
      cell(5, 1, { kind: 'formula', source: '=North II' }),
      cell(5, 2, { kind: 'formula', source: '=SUM(A1:C3 B2:C3)' }),
      cell(5, 3, { kind: 'formula', source: '=North South' }),
      cell(5, 4, { kind: 'formula', source: '=Sheet1!B2:C3 Sheet2!B2:C3' }),
    ]);
    const candidates = planCreateNamesFromSelection(session.active, sheet1Id, {
      row: 1, column: 1, rows: 3, columns: 3,
    }, { topRow: true, leftColumn: true, bottomRow: false, rightColumn: false });
    session.execute(createNamesFromSelection(session.capture(), candidates, makeId));

    const results = calculateNative(session.active).updates;
    const at = (row: number, col: number) => results.find(u => u.target.sheetId === sheet1Id && u.target.row === row && u.target.column === col)?.cache;
    expect(at(5, 1)).toEqual({ kind: 'number', value: 20 });
    expect(at(5, 2)).toEqual({ kind: 'number', value: 100 });
    expect(at(5, 3)).toEqual({ kind: 'error', value: '#NULL!' });
    expect(at(5, 4)).toEqual({ kind: 'error', value: '#NULL!' });
    expect(sheet2Id).toBeTruthy();
  });

  it('pastes an alphabetical two-column name list and undoes atomically', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'number', value: 1 }),
      cell(1, 2, { kind: 'number', value: 2 }),
    ]);
    session.execute(defineName(session.capture(), {
      id: 'n1', name: 'Zebra', area: { sheetId, row: 1, column: 1, rows: 1, columns: 1 },
    }));
    session.execute(defineName(session.capture(), {
      id: 'n2', name: 'Alpha', area: { sheetId, row: 1, column: 1, rows: 1, columns: 2 },
    }));
    session.execute(pasteNameList(session.capture(), sheetId, { row: 3, column: 1 }, makeId));
    expect(findCell(session.active.sheets[0]!, { row: 3, column: 1 })?.content).toEqual({ kind: 'text', value: 'Alpha' });
    expect(findCell(session.active.sheets[0]!, { row: 3, column: 2 })?.content).toEqual({ kind: 'text', value: "='Sheet1'!$A$1:$B$1" });
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 1 })?.content).toEqual({ kind: 'text', value: 'Zebra' });
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 2 })?.content).toEqual({ kind: 'text', value: "='Sheet1'!$A$1" });

    expect(session.undo()).toBe(true);
    expect(findCell(session.active.sheets[0]!, { row: 3, column: 1 })).toBeUndefined();
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 2 })).toBeUndefined();
  });

  it('deletes multiple names atomically, rejects tables in multi-delete, and accepts defined-name spans in referenceSlot', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'number', value: 10 }),
      cell(1, 2, { kind: 'number', value: 20 }),
      cell(3, 1, { kind: 'text', value: 'Col' }),
      cell(4, 1, { kind: 'number', value: 1 }),
    ]);
    session.execute(defineName(session.capture(), {
      id: 'n1', name: 'One', area: { sheetId, row: 1, column: 1, rows: 1, columns: 1 },
    }));
    session.execute(defineName(session.capture(), {
      id: 'n2', name: 'Two', area: { sheetId, row: 1, column: 2, rows: 1, columns: 1 },
    }));
    session.execute(createTable(session.capture(), {
      id: 'tbl', name: 'Tbl', area: { sheetId, row: 3, column: 1, rows: 2, columns: 1 }, isTable: true,
    }, true, makeId));

    expect(() => session.execute(deleteNames(session.capture(), ['n1', 'tbl']))).toThrow(/Select the entire table/);
    session.execute(deleteNames(session.capture(), ['n1', 'n2']));
    expect(session.active.names.map(n => n.name)).toEqual(['Tbl']);
    expect(session.undo()).toBe(true);
    expect(session.active.names.map(n => n.name)).toEqual(['One', 'Two', 'Tbl']);

    expect(referenceSlot('=SUM(North', { start: 5, end: 10 })).toEqual({ start: 5, end: 10 });
    expect(referenceSlot('=SUM(North,B3', { start: 11, end: 13 })).toEqual({ start: 11, end: 13 });
    expect(referenceSlot('=SUM(Orders[Amount]', { start: 5, end: 19 })).toEqual({ start: 5, end: 19 });
  });

  it('infers Top row when top-row headers are date-formatted numbers (e.g. mmm)', () => {
    const doc = book([
      cell(1, 1, { kind: 'text', value: 'Region' }),
      { id: 'd1', row: 1, column: 2, content: { kind: 'number', value: 45658 }, style: { numberFormat: 'mmm' } },
      { id: 'd2', row: 1, column: 3, content: { kind: 'number', value: 45689 }, style: { numberFormat: 'mmm' } },
      cell(2, 1, { kind: 'text', value: 'Germany' }),
      cell(2, 2, { kind: 'number', value: 18124 }),
      cell(2, 3, { kind: 'number', value: 1810 }),
    ]);
    expect(inferCreateFromSelectionDefaults(doc.session.active, doc.sheetId, {
      row: 1, column: 1, rows: 2, columns: 3,
    })).toEqual({ topRow: true, leftColumn: true, bottomRow: false, rightColumn: false });
  });

  it('supports worksheet-scoped names: shadowing, copy/delete, and .exlt persistence', async () => {
    const makeGuid = () => crypto.randomUUID();
    const doc = newWorkbook(makeGuid);
    const sheet1 = {
      ...doc.sheets[0]!,
      cells: [
        cell(1, 1, { kind: 'number', value: 10 }),
        cell(1, 2, { kind: 'number', value: 50 }),
        cell(2, 1, { kind: 'formula', source: '=Rate' }),
      ].map(c => ({ ...c, id: makeGuid() })),
    };
    const sheet2: SheetDocument = {
      ...doc.sheets[0]!,
      id: makeGuid(),
      name: 'Sheet2',
      cells: [{ ...cell(2, 1, { kind: 'formula', source: '=Rate' }), id: makeGuid() }],
    };
    const session = new WorkbookSession({ ...doc, sheets: [sheet1, sheet2] }, { makeId: makeGuid });
    const globalId = makeGuid();
    const localS2Id = makeGuid();

    session.execute(defineName(session.capture(), {
      id: globalId,
      name: 'Rate',
      area: { sheetId: sheet1.id, row: 1, column: 1, rows: 1, columns: 1 },
      isTable: false,
    }));
    session.execute(defineName(session.capture(), {
      id: localS2Id,
      name: 'Rate',
      scopeSheetId: sheet2.id,
      area: { sheetId: sheet1.id, row: 1, column: 2, rows: 1, columns: 1 },
      isTable: false,
    }));

    expect(() => session.execute(defineName(session.capture(), {
      id: makeGuid(),
      name: 'rate',
      scopeSheetId: sheet2.id,
      area: { sheetId: sheet1.id, row: 1, column: 1, rows: 1, columns: 1 },
    }))).toThrow(/Duplicate workbook name/);

    const calc = calculateNative(session.active).updates;
    expect(calc.find(u => u.target.sheetId === sheet1.id && u.target.row === 2)?.cache).toEqual({ kind: 'number', value: 10 });
    expect(calc.find(u => u.target.sheetId === sheet2.id && u.target.row === 2)?.cache).toEqual({ kind: 'number', value: 50 });

    const blob = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(blob);
    expect(loaded.names.find(n => n.id === localS2Id)?.scopeSheetId).toBe(sheet2.id);

    const copied = changeSheet(session.capture(), sheet2.id, { kind: 'place', before: '', copy: true }, makeGuid);
    session.execute(copied.command);
    const copiedLocal = session.active.names.find(n => n.scopeSheetId === copied.active);
    expect(copiedLocal?.name).toBe('Rate');

    const deleted = changeSheet(session.capture(), sheet2.id, { kind: 'delete' }, makeGuid);
    session.execute(deleted.command);
    expect(session.active.names.some(n => n.scopeSheetId === sheet2.id)).toBe(false);
    expect(session.active.names.some(n => n.scopeSheetId === copied.active)).toBe(true);
  });

  it('matches complete table columns and specifiers as structured references', () => {
    const { session, makeId, sheetId } = book([
      cell(1, 1, { kind: 'text', value: 'Region' }), cell(1, 2, { kind: 'text', value: 'Amount' }),
      cell(2, 1, { kind: 'text', value: 'North' }), cell(2, 2, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'South' }), cell(3, 2, { kind: 'number', value: 25 }),
    ]);
    session.execute(createTable(session.capture(), {
      id: 't1',
      name: 'Orders',
      area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 },
      isTable: true,
    }, true, makeId));

    expect(matchingTableStructuredReference(session.active, sheetId, { row: 2, column: 2, rows: 2, columns: 1 })).toBe('Orders[Amount]');
    expect(matchingTableStructuredReference(session.active, sheetId, { row: 2, column: 1, rows: 2, columns: 2 })).toBe('Orders[#Data]');
    expect(matchingTableStructuredReference(session.active, sheetId, { row: 1, column: 1, rows: 3, columns: 2 })).toBe('Orders[#All]');
    expect(matchingTableStructuredReference(session.active, sheetId, { row: 1, column: 1, rows: 1, columns: 2 })).toBe('Orders[#Headers]');
    expect(matchingTableStructuredReference(session.active, sheetId, { row: 2, column: 2, rows: 1, columns: 1 })).toBeUndefined();
  });

  it('accepts default Excel table names while still rejecting valid A1 and R1C1 references', () => {
    expect(isValidWorkbookIdentifier('Table1')).toBe(true);
    expect(isValidWorkbookIdentifier('Table2')).toBe(true);
    expect(isValidWorkbookIdentifier('Sales2025')).toBe(true);
    expect(isValidWorkbookIdentifier('XFE1')).toBe(true);
    expect(isValidWorkbookIdentifier('A1')).toBe(false);
    expect(isValidWorkbookIdentifier('XFD1048576')).toBe(false);
    expect(isValidWorkbookIdentifier('R1C1')).toBe(false);
    expect(isValidWorkbookIdentifier('R')).toBe(false);
    expect(isValidWorkbookIdentifier('C')).toBe(false);
  });
});
