import { describe, expect, it } from 'vitest';
import {
  evaluateDataValidationCell,
  evaluateSheetInvalidValidationCells,
  resolveValidationListItems,
} from '../../src/calculation/data-validation';
import { withDataValidations, type DataValidationOperator, type DataValidationRule } from '../../src/core/data-validation';
import { cellKey, emptySheet, newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function makeDoc(cells: readonly CellDocument[], rules: readonly DataValidationRule[] = [], extraSheets: WorkbookDocument['sheets'] = []): WorkbookDocument {
  const makeId = makeGuidFactory();
  const base = newWorkbook(makeId);
  const sheet = withDataValidations({ ...base.sheets[0]!, cells }, rules);
  return { ...base, sheets: [sheet, ...extraSheets] };
}

describe('data validation pure evaluator', () => {
  it('lists and validates source values using the source cells number format (P1-P4)', () => {
    const makeId = makeGuidFactory();
    const sourceCells: CellDocument[] = [1, 2, 3, 4].map((value, i) => ({
      id: makeId(), row: i + 2, column: 1, content: { kind: 'number' as const, value }, style: { numberFormat: 'P#' },
    }));
    const validators = { ...emptySheet(makeId(), 'Validators'), cells: sourceCells };
    const doc = makeDoc([], [], [validators]);
    const sheetId = doc.sheets[0]!.id;
    const rule: DataValidationRule = {
      id: makeId(), sqref: [{ row: 6, column: 5, rows: 1, columns: 1 }], type: 'list',
      formula1: "='Validators'!$A$2:$A$5",
    };
    const at = { row: 6, column: 5 };
    expect(resolveValidationListItems(doc, sheetId, at, rule)).toEqual(['P1', 'P2', 'P3', 'P4']);
    const check = (content: CellDocument['content']) => evaluateDataValidationCell(doc, sheetId, at, { content }, rule).valid;
    expect(check({ kind: 'text', value: 'P3' })).toBe(true);
    expect(check({ kind: 'number', value: 3 })).toBe(true);
    expect(check({ kind: 'text', value: 'P5' })).toBe(false);
    expect(check({ kind: 'number', value: 5 })).toBe(false);

    const named = { ...doc, names: [{ id: makeId(), name: 'Prio', area: { sheetId: validators.id, row: 2, column: 1, rows: 4, columns: 1 } }] };
    expect(resolveValidationListItems(named, sheetId, at, { ...rule, formula1: '=Prio' })).toEqual(['P1', 'P2', 'P3', 'P4']);
  });
  it('resolves inline lists, >4-row range lists, dynamic array spill lists, and cross-sheet lists', () => {
    const makeId = makeGuidFactory();
    const listCells: CellDocument[] = Array.from({ length: 7 }, (_, i) => ({
      id: makeId(),
      row: i + 1,
      column: 1,
      content: { kind: 'text' as const, value: `Item${i + 1}` },
    }));
    const listSheet = { ...emptySheet(makeId(), 'Lists'), cells: listCells };
    const doc = makeDoc([
      { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Beta' } },
      { id: makeId(), row: 2, column: 2, content: { kind: 'text', value: 'Alpha' } },
      { id: makeId(), row: 3, column: 2, content: { kind: 'text', value: 'Beta' } },
    ], [], [listSheet]);
    const sheetId = doc.sheets[0]!.id;

    const csvRule: DataValidationRule = {
      id: makeId(),
      sqref: [{ row: 1, column: 4, rows: 1, columns: 1 }],
      type: 'list',
      formula1: '"Red,Green,Blue"',
    };
    expect(resolveValidationListItems(doc, sheetId, { row: 1, column: 4 }, csvRule)).toEqual(['Red', 'Green', 'Blue']);

    // Cross-sheet 7-row range must NOT be truncated at 4 rows
    const rangeRule: DataValidationRule = {
      id: makeId(),
      sqref: [{ row: 1, column: 4, rows: 1, columns: 1 }],
      type: 'list',
      formula1: '=Lists!$A$1:$A$7',
    };
    expect(resolveValidationListItems(doc, sheetId, { row: 1, column: 4 }, rangeRule))
      .toEqual(['Item1', 'Item2', 'Item3', 'Item4', 'Item5', 'Item6', 'Item7']);

    // Dynamic array formula list source
    const uniqueRule: DataValidationRule = {
      id: makeId(),
      sqref: [{ row: 1, column: 4, rows: 1, columns: 1 }],
      type: 'list',
      formula1: '=SORT(UNIQUE(B1:B3))',
    };
    expect(resolveValidationListItems(doc, sheetId, { row: 1, column: 4 }, uniqueRule)).toEqual(['Alpha', 'Beta']);

    // Case-insensitive list match + formula candidate evaluation
    expect(evaluateDataValidationCell(doc, sheetId, { row: 1, column: 4 }, { kind: 'text', value: 'green' }, csvRule).valid).toBe(true);
    expect(evaluateDataValidationCell(doc, sheetId, { row: 1, column: 4 }, { kind: 'text', value: 'yellow' }, csvRule).valid).toBe(false);
    expect(evaluateDataValidationCell(doc, sheetId, { row: 1, column: 4 }, { content: { kind: 'formula', source: '="Blue"' } }, csvRule).valid).toBe(true);
  });

  it('evaluates whole, decimal, textLength, date, time, custom, and all 8 operators', () => {
    const makeId = makeGuidFactory();
    const doc = makeDoc([
      { id: makeId(), row: 1, column: 2, content: { kind: 'number', value: 100 } },
    ]);
    const sheetId = doc.sheets[0]!.id;
    const coord = { row: 2, column: 1 };

    const wholeBetween: DataValidationRule = {
      id: makeId(), sqref: [{ row: 2, column: 1, rows: 1, columns: 1 }],
      type: 'whole', operator: 'between', formula1: '1', formula2: '10',
    };
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'number', value: 5 }, wholeBetween).valid).toBe(true);
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'number', value: 5.5 }, wholeBetween).valid).toBe(false);
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'number', value: 11 }, wholeBetween).valid).toBe(false);
    expect(evaluateDataValidationCell(doc, sheetId, coord, { content: { kind: 'formula', source: '=2+3' } }, wholeBetween).valid).toBe(true);

    const decimalRule: DataValidationRule = {
      id: makeId(), sqref: [{ row: 2, column: 1, rows: 1, columns: 1 }],
      type: 'decimal', operator: 'greaterThanOrEqual', formula1: '1.5',
    };
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'number', value: 1.5 }, decimalRule).valid).toBe(true);
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'number', value: 1.49 }, decimalRule).valid).toBe(false);

    // All 8 operators
    const opCases: readonly [DataValidationOperator, number, boolean][] = [
      ['between', 5, true],
      ['notBetween', 5, false],
      ['notBetween', 15, true],
      ['equal', 1, true],
      ['notEqual', 2, true],
      ['greaterThan', 1, false],
      ['lessThan', 0, true],
      ['greaterThanOrEqual', 1, true],
      ['lessThanOrEqual', 1, true],
    ];
    for (const [operator, val, expected] of opCases) {
      const opRule: DataValidationRule = {
        id: makeId(), sqref: [{ row: 2, column: 1, rows: 1, columns: 1 }],
        type: 'decimal', operator, formula1: '1', formula2: '10',
      };
      expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'number', value: val }, opRule).valid, `${operator}:${val}`).toBe(expected);
    }

    // Text length
    const lenRule: DataValidationRule = {
      id: makeId(), sqref: [{ row: 2, column: 1, rows: 1, columns: 1 }],
      type: 'textLength', operator: 'lessThanOrEqual', formula1: '5',
    };
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'text', value: 'hello' }, lenRule).valid).toBe(true);
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'text', value: 'toolong' }, lenRule).valid).toBe(false);

    // Date bounds (ISO date text and DATE formula)
    const dateRule: DataValidationRule = {
      id: makeId(), sqref: [{ row: 2, column: 1, rows: 1, columns: 1 }],
      type: 'date', operator: 'between', formula1: '2026-01-01', formula2: '=DATE(2026,12,31)',
    };
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'text', value: '2026-06-15' }, dateRule).valid).toBe(true);
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'text', value: '2025-12-31' }, dateRule).valid).toBe(false);

    // Time bounds
    const timeRule: DataValidationRule = {
      id: makeId(), sqref: [{ row: 2, column: 1, rows: 1, columns: 1 }],
      type: 'time', operator: 'between', formula1: '09:00', formula2: '=TIME(17,0,0)',
    };
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'number', value: 0.5 }, timeRule).valid).toBe(true);
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'text', value: '6:00 PM' }, timeRule).valid).toBe(false);

    // Custom formula relative to anchor A2 evaluated at A3 (translates A2 -> A3, $B$1 stays fixed)
    const customRule: DataValidationRule = {
      id: makeId(), sqref: [{ row: 2, column: 1, rows: 3, columns: 1 }],
      type: 'custom', formula1: '=AND(A2>0,A2<=$B$1)',
    };
    expect(evaluateDataValidationCell(doc, sheetId, { row: 3, column: 1 }, { kind: 'number', value: 50 }, customRule).valid).toBe(true);
    expect(evaluateDataValidationCell(doc, sheetId, { row: 3, column: 1 }, { kind: 'number', value: 150 }, customRule).valid).toBe(false);

    // allowBlank = false rejects blanks
    const strictRule: DataValidationRule = { ...wholeBetween, allowBlank: false };
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'blank' }, strictRule).valid).toBe(false);
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'blank' }, wholeBetween).valid).toBe(true);

    // Any always valid
    const anyRule: DataValidationRule = { id: makeId(), sqref: [{ row: 2, column: 1, rows: 1, columns: 1 }], type: 'any' };
    expect(evaluateDataValidationCell(doc, sheetId, coord, { kind: 'text', value: 'anything' }, anyRule).valid).toBe(true);
  });

  it('identifies invalid populated cells across a sheet while skipping styled blank cells when allowBlank is true', () => {
    const makeId = makeGuidFactory();
    const rule: DataValidationRule = {
      id: makeId(),
      sqref: [{ row: 1, column: 1, rows: 4, columns: 1 }],
      type: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '10',
      allowBlank: true,
    };
    const doc = makeDoc([
      { id: makeId(), row: 1, column: 1, content: { kind: 'number', value: 5 } },
      { id: makeId(), row: 2, column: 1, content: { kind: 'number', value: 99 } },
      { id: makeId(), row: 3, column: 1, content: { kind: 'blank' }, style: { bold: true } },
      { id: makeId(), row: 4, column: 1, content: { kind: 'formula', source: '=5+20' }, cache: { kind: 'number', value: 25 } },
    ], [rule]);

    const invalid = evaluateSheetInvalidValidationCells(doc, doc.sheets[0]!.id);
    expect(invalid.has(cellKey({ row: 1, column: 1 }))).toBe(false);
    expect(invalid.has(cellKey({ row: 2, column: 1 }))).toBe(true);
    expect(invalid.has(cellKey({ row: 3, column: 1 }))).toBe(false);
    expect(invalid.has(cellKey({ row: 4, column: 1 }))).toBe(true);
  });

  it('flags empty and styled blank cells when allowBlank is false and caps whole-column circles at 255', () => {
    const makeId = makeGuidFactory();
    const strictTextLen: DataValidationRule = {
      id: makeId(),
      sqref: [{ row: 1, column: 1, rows: 3, columns: 1 }],
      type: 'textLength',
      operator: 'between',
      formula1: '1',
      formula2: '5',
      allowBlank: false,
    };
    const doc = makeDoc([
      { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'ok' } },
      { id: makeId(), row: 3, column: 1, content: { kind: 'blank' }, style: { bold: true } },
    ], [strictTextLen]);

    const invalid = evaluateSheetInvalidValidationCells(doc, doc.sheets[0]!.id);
    expect(invalid.has(cellKey({ row: 1, column: 1 }))).toBe(false);
    expect(invalid.has(cellKey({ row: 2, column: 1 }))).toBe(true); // unpopulated blank A2
    expect(invalid.has(cellKey({ row: 3, column: 1 }))).toBe(true); // styled blank A3

    const wholeColRule: DataValidationRule = {
      id: makeId(),
      sqref: [{ row: 1, column: 2, rows: 500, columns: 1 }],
      type: 'textLength',
      operator: 'between',
      formula1: '1',
      formula2: '5',
      allowBlank: false,
    };
    const bigDoc = makeDoc([], [wholeColRule]);
    const capped = evaluateSheetInvalidValidationCells(bigDoc, bigDoc.sheets[0]!.id);
    expect(capped.size).toBe(255);
  });
});
