import { describe, expect, it } from 'vitest';
import {
  clearDataValidationsInExtents,
  cloneDataValidationsForSheetCopy,
  dataValidationSettingsEqual,
  findDataValidationAt,
  remapDataValidationsForSort,
  rewriteDataValidationFormula,
  rewriteDataValidationsForAxisEdit,
  rewriteDataValidationsForSheetChange,
  withDataValidations,
  type DataValidationRule,
} from '../../src/core/data-validation';
import { rewriteSheetReferences } from '../../src/core/formula-references';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { diffWorkbook, sameAuthoredWorkbook } from '../../src/core/workbook-delta';
import { validateWorkbook } from '../../src/core/workbook-validation';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function makeRule(id: string, overrides: Partial<DataValidationRule> = {}): DataValidationRule {
  return {
    id,
    sqref: [{ row: 1, column: 1, rows: 3, columns: 2 }],
    type: 'whole',
    operator: 'between',
    formula1: '1',
    formula2: '10',
    ...overrides,
  };
}

describe('data validation core model & structural rewrites', () => {
  it('validates schema limits, IDs, sqref, and optional fields cleanly', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const rule: DataValidationRule = {
      id: makeId(),
      sqref: [{ row: 1, column: 1, rows: 3, columns: 2 }],
      type: 'list',
      formula1: '"North,South"',
      showDropDown: true,
      allowBlank: false,
      showInputMessage: true,
      inputTitle: 'Region',
      inputMessage: 'Pick one',
      showErrorMessage: true,
      errorStyle: 'warning',
      errorTitle: 'Check value',
      errorMessage: 'Not in list',
      imeMode: 'off',
    };
    const doc: WorkbookDocument = {
      ...base,
      sheets: [withDataValidations(base.sheets[0]!, [rule])],
    };
    expect(() => validateWorkbook(doc)).not.toThrow();

    // Empty sqref rejected
    expect(() => validateWorkbook({
      ...base,
      sheets: [withDataValidations(base.sheets[0]!, [{ ...rule, sqref: [] }])],
    })).toThrow(/range areas/i);

    // Invalid type rejected
    expect(() => validateWorkbook({
      ...base,
      sheets: [withDataValidations(base.sheets[0]!, [{ ...rule, type: 'bogus' as DataValidationRule['type'] }])],
    })).toThrow(/type/i);

    // Duplicate rule ID rejected
    expect(() => validateWorkbook({
      ...base,
      sheets: [withDataValidations(base.sheets[0]!, [rule, { ...rule, sqref: [{ row: 5, column: 1, rows: 1, columns: 1 }] }])],
    })).toThrow(/unique/i);

    // Delta detects dataValidation changes
    expect(sameAuthoredWorkbook(base, doc)).toBe(false);
    expect(diffWorkbook(base, doc).kind).toBe('sheets');
  });

  it('finds rules by coordinate, compares settings, and splits rectangles on clear', () => {
    const makeId = makeGuidFactory();
    const r1 = makeRule(makeId(), { sqref: [{ row: 1, column: 1, rows: 3, columns: 3 }] });
    const r2 = makeRule(makeId(), {
      sqref: [{ row: 5, column: 1, rows: 1, columns: 1 }],
      allowBlank: true,
      errorStyle: 'stop',
    });
    expect(dataValidationSettingsEqual(r1, r2)).toBe(true);
    expect(dataValidationSettingsEqual(r1, { ...r2, errorStyle: 'warning' })).toBe(false);

    const sheet = withDataValidations(newWorkbook(makeId).sheets[0]!, [r1]);
    expect(findDataValidationAt(sheet, { row: 2, column: 2 })?.id).toBe(r1.id);
    expect(findDataValidationAt(sheet, { row: 4, column: 2 })).toBeUndefined();

    // Punching out center cell B2 leaves 4 surrounding pieces
    const cleared = clearDataValidationsInExtents([r1], [{ row: 2, column: 2, rows: 1, columns: 1 }]);
    expect(cleared).toHaveLength(1);
    expect(cleared[0]!.sqref).toHaveLength(4);
    const updatedSheet = withDataValidations(sheet, cleared);
    expect(findDataValidationAt(updatedSheet, { row: 2, column: 2 })).toBeUndefined();
    expect(findDataValidationAt(updatedSheet, { row: 1, column: 1 })?.id).toBe(r1.id);
    expect(findDataValidationAt(updatedSheet, { row: 3, column: 3 })?.id).toBe(r1.id);

    // Clearing the entire range drops the rule and omits dataValidations
    const empty = clearDataValidationsInExtents(cleared, [{ row: 1, column: 1, rows: 3, columns: 3 }]);
    expect(empty).toEqual([]);
    expect(withDataValidations(updatedSheet, empty).dataValidations).toBeUndefined();
  });

  it('preserves inline list strings while rewriting list formulas, non-list formulas, axis edits, sheet changes & sorts', () => {
    const makeId = makeGuidFactory();
    const rewrite = (src: string) => rewriteSheetReferences(src, 'Source', 'Renamed');
    expect(rewriteDataValidationFormula('"Source,Other"', rewrite, true)).toBe('"Source,Other"');
    expect(rewriteDataValidationFormula('=Source!$A$1:$A$5', rewrite, true)).toBe("='Renamed'!$A$1:$A$5");
    expect(rewriteDataValidationFormula('Source!B1+1', rewrite, false)).toBe("'Renamed'!B1+1");

    const rules: DataValidationRule[] = [
      {
        id: makeId(),
        sqref: [{ row: 3, column: 2, rows: 4, columns: 1 }],
        type: 'custom',
        formula1: '=B3>Sheet2!A1',
      },
      {
        id: makeId(),
        sqref: [{ row: 1, column: 1, rows: 1, columns: 1 }],
        type: 'list',
        formula1: '"North,South"',
      },
    ];

    // Insert 2 rows at row 2 on Sheet1 shifts sqref B3:B6 -> B5:B8 and formula B3 -> B5
    const shifted = rewriteDataValidationsForAxisEdit(
      rules,
      { axis: 'row', start: 2, count: 2, delete: false },
      'Sheet1',
      'Sheet1',
    )!;
    expect(shifted[0]!.sqref).toEqual([{ row: 5, column: 2, rows: 4, columns: 1 }]);
    expect(shifted[0]!.formula1).toBe('=B5>Sheet2!A1');
    expect(shifted[1]!.formula1).toBe('"North,South"');

    // Cross-sheet axis edit shifts Sheet2!A1 -> Sheet2!A3 without moving Sheet1 sqref
    const crossShifted = rewriteDataValidationsForAxisEdit(
      shifted,
      { axis: 'row', start: 1, count: 2, delete: false },
      'Sheet2',
      'Sheet1',
    )!;
    expect(crossShifted[0]!.sqref).toEqual([{ row: 5, column: 2, rows: 4, columns: 1 }]);
    expect(crossShifted[0]!.formula1).toBe('=B5>Sheet2!A3');

    // Sheet rename & delete
    const renamed = rewriteDataValidationsForSheetChange(crossShifted, 'Sheet2', 'Lookup')!;
    expect(renamed[0]!.formula1).toBe("=B5>'Lookup'!A3");
    const deleted = rewriteDataValidationsForSheetChange(renamed, 'Lookup', undefined, ['Sheet1', 'Lookup'])!;
    expect(deleted[0]!.formula1).toBe('=B5>#REF!');

    // Sheet copy assigns new IDs and rewrites self-sheet refs
    const selfRefRule: DataValidationRule = {
      id: makeId(),
      sqref: [{ row: 2, column: 1, rows: 2, columns: 1 }],
      type: 'list',
      formula1: '=Sheet1!$D$1:$D$5',
    };
    const cloned = cloneDataValidationsForSheetCopy([selfRefRule], 'Sheet1', 'Sheet1 (2)', makeId)!;
    expect(cloned[0]!.id).not.toBe(selfRefRule.id);
    expect(cloned[0]!.formula1).toBe("='Sheet1 (2)'!$D$1:$D$5");

    // Sort remap moves row 2 inside [2..4] to row 4
    const sorted = remapDataValidationsForSort(
      [makeRule(makeId(), { sqref: [{ row: 2, column: 1, rows: 1, columns: 1 }] })],
      2, 4, 1, 2,
      [4, 3, 2],
      [2, 3, 4],
    )!;
    expect(sorted[0]!.sqref).toEqual([{ row: 4, column: 1, rows: 1, columns: 1 }]);
  });
});
