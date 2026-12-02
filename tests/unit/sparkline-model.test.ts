import { describe, expect, it } from 'vitest';
import {
  cloneSparklineGroupsForSheetCopy,
  findSparklineAt,
  normalizeSparklineFormula,
  removeSparklinesInExtents,
  rewriteSparklineFormula,
  rewriteSparklineGroupsForSheetChange,
  shiftSparklineGroups,
  type SparklineGroup,
} from '../../src/core/sparkline';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function docWithSparklines(groups: readonly SparklineGroup[], makeId = makeIds()): WorkbookDocument {
  const doc = newWorkbook(makeId);
  return {
    ...doc,
    sheets: [{ ...doc.sheets[0]!, sparklineGroups: groups }],
  };
}

describe('sparkline model & validation', () => {
  it('validates all 3 sparkline types and rich group options', () => {
    const makeId = makeIds();
    const groups: SparklineGroup[] = [
      {
        id: makeId(),
        type: 'line',
        sparklines: [
          { location: { row: 1, column: 5 }, formula: 'A1:D1' },
          { location: { row: 2, column: 5 }, formula: 'A2:D2' },
        ],
        stylePreset: 'accent1-dark',
        lineWeight: 1.5,
        displayEmptyCellsAs: 'span',
        displayHidden: true,
        rightToLeft: false,
        displayXAxis: true,
        markers: true,
        high: true,
        low: true,
        first: true,
        last: true,
        negative: true,
        dateAxis: true,
        dateAxisRange: 'A10:D10',
        minAxisType: 'group',
        maxAxisType: 'custom',
        manualMax: 100,
        colors: {
          series: '376092',
          negative: 'D00000',
          axis: '808080',
          markers: '376092',
          first: '00B050',
          last: '00B050',
          high: 'FFC000',
          low: 'C00000',
        },
      },
      {
        id: makeId(),
        type: 'column',
        sparklines: [{ location: { row: 3, column: 5 }, formula: 'Sheet1!A3:D3' }],
        minAxisType: 'individual',
        maxAxisType: 'individual',
      },
      {
        id: makeId(),
        type: 'stacked',
        sparklines: [{ location: { row: 4, column: 5 }, formula: 'A4:D4' }],
        displayEmptyCellsAs: 'zero',
      },
    ];
    expect(() => validateWorkbook(docWithSparklines(groups, makeId))).not.toThrow();
  });

  it('rejects duplicate locations, invalid weights, invalid colors, and malformed groups', () => {
    const makeId = makeIds();
    const baseGroup = (overrides: Record<string, unknown> = {}): SparklineGroup => ({
      id: makeId(),
      type: 'line',
      sparklines: [{ location: { row: 1, column: 5 }, formula: 'A1:D1' }],
      ...overrides,
    }) as SparklineGroup;

    // Duplicate location within same group
    expect(() => validateWorkbook(docWithSparklines([
      baseGroup({
        sparklines: [
          { location: { row: 1, column: 5 }, formula: 'A1:D1' },
          { location: { row: 1, column: 5 }, formula: 'A2:D2' },
        ],
      }),
    ], makeId))).toThrow(/one sparkline/i);

    // Duplicate location across groups
    expect(() => validateWorkbook(docWithSparklines([
      baseGroup(),
      baseGroup(),
    ], makeId))).toThrow(/one sparkline/i);

    // Empty sparklines
    expect(() => validateWorkbook(docWithSparklines([
      baseGroup({ sparklines: [] }),
    ], makeId))).toThrow(/at least one/i);

    // Invalid type
    expect(() => validateWorkbook(docWithSparklines([
      baseGroup({ type: 'pie' }),
    ], makeId))).toThrow(/type/i);

    // Out-of-bounds lineWeight
    expect(() => validateWorkbook(docWithSparklines([
      baseGroup({ lineWeight: 0.1 }),
    ], makeId))).toThrow(/lineWeight/i);
    expect(() => validateWorkbook(docWithSparklines([
      baseGroup({ lineWeight: 6.5 }),
    ], makeId))).toThrow(/lineWeight/i);

    // Non-finite manualMin
    expect(() => validateWorkbook(docWithSparklines([
      baseGroup({ manualMin: Number.NaN }),
    ], makeId))).toThrow(/manualMin/i);

    // Invalid hex color
    expect(() => validateWorkbook(docWithSparklines([
      baseGroup({ colors: { series: '#376092' } }),
    ], makeId))).toThrow(/hex/i);

    // Empty formula
    expect(() => validateWorkbook(docWithSparklines([
      baseGroup({ sparklines: [{ location: { row: 1, column: 5 }, formula: '   ' }] }),
    ], makeId))).toThrow(/data range/i);
  });

  it('supports formula normalization, lookup, extent removal, and structural/sheet rewrites', () => {
    const makeId = makeIds();
    expect(normalizeSparklineFormula(' =Sheet1!A1:D1 ')).toBe('Sheet1!A1:D1');
    expect(rewriteSparklineFormula('A1:D1', src => src.replace('A1:D1', 'B1:E1'))).toBe('B1:E1');

    const g1: SparklineGroup = {
      id: makeId(),
      type: 'line',
      sparklines: [
        { location: { row: 2, column: 5 }, formula: 'A2:D2' },
        { location: { row: 3, column: 5 }, formula: 'Sheet2!A3:D3' },
      ],
      dateAxis: true,
      dateAxisRange: 'A1:D1',
    };
    const doc = docWithSparklines([g1], makeId);
    expect(findSparklineAt(doc.sheets[0]!, { row: 3, column: 5 })?.item.formula).toBe('Sheet2!A3:D3');
    expect(findSparklineAt(doc.sheets[0]!, { row: 1, column: 1 })).toBeUndefined();

    // Insert row at 2 -> locations shift down by 1, A2:D2 -> A3:D3, A1:D1 stays A1:D1, Sheet2!A3:D3 stays
    const shifted = shiftSparklineGroups(
      [g1],
      'Sheet1',
      'Sheet1',
      true,
      { axis: 'row', start: 2, count: 1, delete: false },
    )!;
    expect(shifted[0]!.sparklines).toEqual([
      { location: { row: 3, column: 5 }, formula: 'A3:D3' },
      { location: { row: 4, column: 5 }, formula: 'Sheet2!A3:D3' },
    ]);
    expect(shifted[0]!.dateAxisRange).toBe('A1:D1');

    // Delete row 3 -> removes row 3 item, keeps row 4 shifted to row 3
    const deletedRow = shiftSparklineGroups(
      shifted,
      'Sheet1',
      'Sheet1',
      true,
      { axis: 'row', start: 3, count: 1, delete: true },
    )!;
    expect(deletedRow[0]!.sparklines).toEqual([
      { location: { row: 3, column: 5 }, formula: 'Sheet2!A3:D3' },
    ]);

    // Rename Sheet2 -> Sales
    const renamed = rewriteSparklineGroupsForSheetChange(deletedRow, 'Sheet2', 'Sales')!;
    expect(renamed[0]!.sparklines[0]!.formula).toBe("'Sales'!A3:D3");

    // Delete Sales -> #REF!
    const deletedSheet = rewriteSparklineGroupsForSheetChange(renamed, 'Sales', undefined, ['Sheet1', 'Sales'])!;
    expect(deletedSheet[0]!.sparklines[0]!.formula).toBe('#REF!');

    // Clone for sheet copy allocates new ID and rewrites self-sheet refs
    const copied = cloneSparklineGroupsForSheetCopy([g1], 'Sheet1', 'Sheet1 (2)', makeId)!;
    expect(copied[0]!.id).not.toBe(g1.id);

    // removeSparklinesInExtents drops empty groups
    expect(removeSparklinesInExtents([g1], [{ row: 2, column: 5, rows: 2, columns: 1 }])).toBeUndefined();
  });
});
