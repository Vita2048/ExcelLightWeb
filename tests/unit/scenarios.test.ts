import { describe, expect, it } from 'vitest';
import { columnIndex } from '../../src/core/formula-references';
import {
  SCENARIO_TOO_MANY_CELLS_MESSAGE,
  expandChangingCells,
  formatChangingCellsRef,
  isScenarioEditableOnSheet,
  isScenarioVisibleOnSheet,
  parseChangingCellsRef,
  parseResultCellsRef,
  resolveScenarioCellLabel,
  uniqueScenarioName,
} from '../../src/core/what-if';
import { documentLimits, emptySheet } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';

describe('Scenario Manager core helpers and validation', () => {
  it('parses, expands, deduplicates, and formats multi-area changing cells', () => {
    const extents = parseChangingCellsRef('$B$2:$B$3, D2, Sheet1!E2:E2', 'Sheet1', columnIndex, documentLimits);
    expect(extents).toEqual([
      { row: 2, column: 2, rows: 2, columns: 1 },
      { row: 2, column: 4, rows: 1, columns: 1 },
      { row: 2, column: 5, rows: 1, columns: 1 },
    ]);
    expect(formatChangingCellsRef(extents)).toBe('$B$2:$B$3,$D$2,$E$2');
    expect(expandChangingCells([
      { row: 1, column: 1, rows: 2, columns: 2 },
      { row: 2, column: 2, rows: 1, columns: 2 },
    ])).toHaveLength(5);
  });

  it('enforces the 32 changing-cell limit and rejects cross-sheet refs', () => {
    expect(() => expandChangingCells([{ row: 1, column: 1, rows: 33, columns: 1 }]))
      .toThrow(SCENARIO_TOO_MANY_CELLS_MESSAGE);
    expect(() => parseChangingCellsRef('A1:A33', 'Sheet1', columnIndex, documentLimits))
      .toThrow(SCENARIO_TOO_MANY_CELLS_MESSAGE);
    expect(() => parseChangingCellsRef('Other!A1', 'Sheet1', columnIndex, documentLimits))
      .toThrow(/not valid/i);
  });

  it('computes locked and hidden protection visibility rules', () => {
    const base = { id: 's1', name: 'Base', changingCells: [{ row: 1, column: 1, rows: 1, columns: 1 }], values: [{ row: 1, column: 1, value: '1' }] };
    expect(isScenarioVisibleOnSheet({ ...base, hidden: true }, false)).toBe(true);
    expect(isScenarioVisibleOnSheet({ ...base, hidden: true }, true)).toBe(false);
    expect(isScenarioEditableOnSheet({ ...base, locked: true }, false)).toBe(true);
    expect(isScenarioEditableOnSheet({ ...base, locked: true }, true)).toBe(false);
  });

  it('validates duplicate scenario names on WorkbookDocument', () => {
    const s = { id: 'sc-1', name: 'Base', changingCells: [{ row: 1, column: 1, rows: 1, columns: 1 }], values: [{ row: 1, column: 1, value: '10' }] };
    const validDoc = {
      id: 'wb-1',
      formatVersion: 1 as const,
      dateSystem: '1900' as const,
      names: [],
      sheets: [{ ...emptySheet('sh-1', 'Sheet1'), scenarios: [s] }],
    };
    expect(() => validateWorkbook(validDoc)).not.toThrow();

    const dupDoc = {
      ...validDoc,
      sheets: [{ ...emptySheet('sh-1', 'Sheet1'), scenarios: [s, { ...s, id: 'sc-2', name: 'base' }] }],
    };
    expect(() => validateWorkbook(dupDoc)).toThrow(/Duplicate scenario name/i);
  });

  it('disambiguates merged names, parses optional result cells, and resolves labels', () => {
    const existing = [{ id: 's1', name: 'Base', changingCells: [{ row: 1, column: 1, rows: 1, columns: 1 }], values: [{ row: 1, column: 1, value: '1' }] }];
    expect(uniqueScenarioName(existing, 'NewCase')).toBe('NewCase');
    expect(uniqueScenarioName(existing, 'base')).toBe('base (2)');
    expect(parseResultCellsRef('  ', 'Sheet1', columnIndex, documentLimits)).toEqual([]);
    expect(parseResultCellsRef('C1, D2', 'Sheet1', columnIndex, documentLimits)).toHaveLength(2);

    const sheet = {
      ...emptySheet('sh-1', 'Sheet1'),
      cells: [
        { id: 'lbl-left', row: 2, column: 1, content: { kind: 'text' as const, value: 'Revenue' } },
        { id: 'lbl-top', row: 1, column: 4, content: { kind: 'text' as const, value: 'Rate' } },
      ],
    };
    const doc = {
      id: 'wb-lbl',
      formatVersion: 1 as const,
      dateSystem: '1900' as const,
      sheets: [sheet],
      names: [{
        id: 'n1',
        name: 'TotalProfit',
        area: { sheetId: 'sh-1', row: 5, column: 3, rows: 1, columns: 1, invalid: false },
        isTable: false,
      }],
    };
    expect(resolveScenarioCellLabel(doc, sheet, { row: 5, column: 3 })).toBe('TotalProfit');
    expect(resolveScenarioCellLabel(doc, sheet, { row: 2, column: 2 })).toBe('Revenue');
    expect(resolveScenarioCellLabel(doc, sheet, { row: 2, column: 4 })).toBe('Rate');
    expect(resolveScenarioCellLabel(doc, sheet, { row: 10, column: 10 })).toBe('$J$10');
  });
});
