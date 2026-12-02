import { describe, expect, it } from 'vitest';
import { evaluateSheetSparklines } from '../../src/calculation/sparkline';
import type { SparklineGroup } from '../../src/core/sparkline';
import { newWorkbook, type CellDocument, type SheetDocument, type WorkbookDocument } from '../../src/core/workbook';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function numCell(makeId: () => string, row: number, column: number, value: number): CellDocument {
  return { id: makeId(), row, column, content: { kind: 'number', value } };
}

describe('sparkline evaluator', () => {
  it('evaluates Line, Column, and Win/Loss sparklines with marker flags and axis bounds', () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const gLine: SparklineGroup = {
      id: makeId(),
      type: 'line',
      sparklines: [{ location: { row: 1, column: 6 }, formula: 'A1:E1' }],
      markers: true,
      high: true,
      low: true,
      first: true,
      last: true,
      negative: true,
    };
    const gCol: SparklineGroup = {
      id: makeId(),
      type: 'column',
      sparklines: [{ location: { row: 2, column: 6 }, formula: 'A2:E2' }],
    };
    const gWinLoss: SparklineGroup = {
      id: makeId(),
      type: 'stacked',
      sparklines: [{ location: { row: 3, column: 6 }, formula: 'A3:E3' }],
    };
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [
        numCell(makeId, 1, 1, 10),
        numCell(makeId, 1, 2, -5),
        numCell(makeId, 1, 3, 25),
        numCell(makeId, 1, 4, -5),
        numCell(makeId, 1, 5, 15),
        // All-positive column sparkline -> minValue anchored at 0
        numCell(makeId, 2, 1, 10),
        numCell(makeId, 2, 2, 30),
        numCell(makeId, 2, 3, 20),
        // Win/Loss -> normalized to 1, -1, 0
        numCell(makeId, 3, 1, 50),
        numCell(makeId, 3, 2, -2),
        numCell(makeId, 3, 3, 0),
      ],
      sparklineGroups: [gLine, gCol, gWinLoss],
    };
    const doc: WorkbookDocument = { ...base, sheets: [sheet] };

    const res = evaluateSheetSparklines(doc, sheet);
    // WeakMap memoization
    expect(evaluateSheetSparklines(doc, sheet)).toBe(res);

    const line = res.get(1, 6)!;
    expect(line.minValue).toBe(-5);
    expect(line.maxValue).toBe(25);
    expect(line.points.map(p => p.value)).toEqual([10, -5, 25, -5, 15]);
    expect(line.points[0]!.isFirst).toBe(true);
    expect(line.points[4]!.isLast).toBe(true);
    expect(line.points[2]!.isHigh).toBe(true);
    expect(line.points[1]!.isLow).toBe(true);
    expect(line.points[3]!.isLow).toBe(true);
    expect(line.points[1]!.isNegative).toBe(true);

    const col = res.get(2, 6)!;
    expect(col.minValue).toBe(0);
    expect(col.maxValue).toBe(30);

    const winLoss = res.get(3, 6)!;
    expect(winLoss.minValue).toBe(-1);
    expect(winLoss.maxValue).toBe(1);
    expect(winLoss.points.slice(0, 3).map(p => p.value)).toEqual([1, -1, 0]);
    expect(winLoss.points[1]!.isNegative).toBe(true);
  });

  it('handles empty cell display modes (gap, zero, span) and non-numeric cells', () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [
        numCell(makeId, 1, 1, 4),
        // B1 blank
        { id: makeId(), row: 1, column: 3, content: { kind: 'text', value: 'N/A' } },
        // Formula cell with cached numeric value
        { id: makeId(), row: 1, column: 4, content: { kind: 'formula', source: '=A1*2' }, cache: { kind: 'number', value: 8 } },
      ],
      sparklineGroups: [
        { id: makeId(), type: 'line', sparklines: [{ location: { row: 2, column: 1 }, formula: 'A1:D1' }], displayEmptyCellsAs: 'gap' },
        { id: makeId(), type: 'line', sparklines: [{ location: { row: 2, column: 2 }, formula: 'A1:D1' }], displayEmptyCellsAs: 'zero' },
        { id: makeId(), type: 'line', sparklines: [{ location: { row: 2, column: 3 }, formula: 'A1:D1' }], displayEmptyCellsAs: 'span' },
      ],
    };
    const doc: WorkbookDocument = { ...base, sheets: [sheet] };
    const res = evaluateSheetSparklines(doc, sheet);

    expect(res.get(2, 1)!.points.map(p => p.value)).toEqual([4, null, null, 8]);
    expect(res.get(2, 2)!.points.map(p => p.value)).toEqual([4, 0, null, 8]);
    expect(res.get(2, 2)!.points[1]!.isLow).toBe(true);
    expect(res.get(2, 3)!.points.map(p => p.value)).toEqual([4, null, null, 8]);
    expect(res.get(2, 3)!.points[1]!.isBlank).toBe(true);
  });

  it('respects displayHidden for manually hidden axes and filter masks, plus cross-sheet & named ranges', () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const dataSheetId = makeId();
    const mainSheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [
        { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Keep' } },
        numCell(makeId, 1, 2, 0),
        { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'A' } },
        numCell(makeId, 2, 2, 10),
        { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'B' } },
        numCell(makeId, 3, 2, 20), // filtered out
        { id: makeId(), row: 4, column: 1, content: { kind: 'text', value: 'A' } },
        numCell(makeId, 4, 2, 30), // manually hidden row 4
      ],
      rows: [{ index: 4, hidden: true }],
      filter: {
        row: 1,
        column: 1,
        rows: 3,
        columns: 2,
        criteria: [{ column: 1, allowed: ['A'] }],
      },
      sparklineGroups: [
        { id: makeId(), type: 'line', sparklines: [{ location: { row: 1, column: 5 }, formula: 'B2:B4' }], displayHidden: false },
        { id: makeId(), type: 'line', sparklines: [{ location: { row: 2, column: 5 }, formula: 'B2:B4' }], displayHidden: true },
        { id: makeId(), type: 'line', sparklines: [{ location: { row: 3, column: 5 }, formula: "'Data Sheet'!A1:C1" }] },
        { id: makeId(), type: 'line', sparklines: [{ location: { row: 4, column: 5 }, formula: 'NamedSeries' }] },
      ],
    };
    const dataSheet: SheetDocument = {
      id: dataSheetId,
      name: 'Data Sheet',
      cells: [
        numCell(makeId, 1, 1, 5),
        numCell(makeId, 1, 2, 15),
        numCell(makeId, 1, 3, 25),
      ],
      rows: [],
      columns: [],
      merges: [],
      frozenPanes: { rows: 0, columns: 0 },
    };
    const doc: WorkbookDocument = {
      ...base,
      sheets: [mainSheet, dataSheet],
      names: [{
        id: makeId(),
        name: 'NamedSeries',
        area: { sheetId: dataSheetId, row: 1, column: 1, rows: 1, columns: 2 },
      }],
    };
    const res = evaluateSheetSparklines(doc, mainSheet);
    expect(res.get(1, 5)!.points.map(p => p.value)).toEqual([10]);
    expect(res.get(2, 5)!.points.map(p => p.value)).toEqual([10, 20, 30]);
    expect(res.get(3, 5)!.points.map(p => p.value)).toEqual([5, 15, 25]);
    expect(res.get(4, 5)!.points.map(p => p.value)).toEqual([5, 15]);
  });

  it('applies group/custom vertical scaling, dateAxis serials, and #REF! fallback', () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [
        numCell(makeId, 1, 1, 2),
        numCell(makeId, 1, 2, 8),
        numCell(makeId, 2, 1, 1),
        numCell(makeId, 2, 2, 20),
        numCell(makeId, 3, 1, 45292),
        numCell(makeId, 3, 2, 45323),
      ],
      sparklineGroups: [
        {
          id: makeId(),
          type: 'line',
          sparklines: [
            { location: { row: 1, column: 4 }, formula: 'A1:B1' },
            { location: { row: 2, column: 4 }, formula: 'A2:B2' },
          ],
          minAxisType: 'group',
          maxAxisType: 'group',
          dateAxis: true,
          dateAxisRange: 'A3:B3',
        },
        {
          id: makeId(),
          type: 'line',
          sparklines: [{ location: { row: 3, column: 4 }, formula: 'A1:B1' }],
          minAxisType: 'custom',
          maxAxisType: 'custom',
          manualMin: -10,
          manualMax: 50,
        },
        {
          id: makeId(),
          type: 'line',
          sparklines: [{ location: { row: 4, column: 4 }, formula: '#REF!' }],
        },
      ],
    };
    const doc: WorkbookDocument = { ...base, sheets: [sheet] };
    const res = evaluateSheetSparklines(doc, sheet);

    const g1a = res.get(1, 4)!;
    const g1b = res.get(2, 4)!;
    expect(g1a.minValue).toBe(1);
    expect(g1a.maxValue).toBe(20);
    expect(g1b.minValue).toBe(1);
    expect(g1b.maxValue).toBe(20);
    expect(g1a.hasDateAxis).toBe(true);
    expect(g1a.minDate).toBe(45292);
    expect(g1a.maxDate).toBe(45323);
    expect(g1a.points.map(p => p.dateSerial)).toEqual([45292, 45323]);

    const custom = res.get(3, 4)!;
    expect(custom.minValue).toBe(-10);
    expect(custom.maxValue).toBe(50);

    const broken = res.get(4, 4)!;
    expect(broken.points).toEqual([]);
  });

  it('computes Win/Loss high and low points from underlying numeric values rather than sign-normalized bars', () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [
        numCell(makeId, 1, 1, 2240),
        numCell(makeId, 1, 2, 5252),
        numCell(makeId, 1, 3, 346),
        numCell(makeId, 1, 4, 7330),
        numCell(makeId, 2, 1, 3252),
        numCell(makeId, 2, 2, 0),
        numCell(makeId, 2, 3, 4772),
        numCell(makeId, 2, 4, 906),
      ],
      sparklineGroups: [
        {
          id: makeId(),
          type: 'stacked',
          high: true,
          low: true,
          sparklines: [
            { location: { row: 1, column: 5 }, formula: 'A1:D1' },
            { location: { row: 2, column: 5 }, formula: 'A2:D2' },
          ],
        },
      ],
    };
    const doc: WorkbookDocument = { ...base, sheets: [sheet] };
    const res = evaluateSheetSparklines(doc, sheet);

    const row1 = res.get(1, 5)!;
    expect(row1.minValue).toBe(-1);
    expect(row1.maxValue).toBe(1);
    expect(row1.points.map(p => p.value)).toEqual([1, 1, 1, 1]);
    expect(row1.points.map(p => p.isHigh)).toEqual([false, false, false, true]);
    expect(row1.points.map(p => p.isLow)).toEqual([false, false, true, false]);

    const row2 = res.get(2, 5)!;
    expect(row2.points.map(p => p.value)).toEqual([1, 0, 1, 1]);
    expect(row2.points.map(p => p.isHigh)).toEqual([false, false, true, false]);
    expect(row2.points.map(p => p.isLow)).toEqual([false, true, false, false]);
  });
});
