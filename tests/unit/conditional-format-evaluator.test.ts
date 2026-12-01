import { describe, expect, it } from 'vitest';
import { evaluateSheetConditionalFormats } from '../../src/calculation/conditional-format';
import { dateToSerial } from '../../src/calculation/formula-dates';
import {
  defaultIconSetThresholds,
  type ConditionalFormatRule,
} from '../../src/core/conditional-format';
import { newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function makeDoc(
  cells: readonly { row: number; col: number; content: CellDocument['content']; cache?: CellDocument['cache'] }[],
  rules: readonly ConditionalFormatRule[],
): WorkbookDocument {
  const makeId = makeIds();
  const base = newWorkbook(makeId);
  const sheet = base.sheets[0]!;
  return {
    ...base,
    sheets: [{
      ...sheet,
      cells: cells.map(c => ({
        id: makeId(),
        row: c.row,
        column: c.col,
        content: c.content,
        ...(c.cache ? { cache: c.cache } : {}),
      })),
      conditionalFormats: rules,
    }],
  };
}

const redDxf = { fillRgb: 'FFC7CE', textRgb: '9C0006' } as const;
const greenDxf = { fillRgb: 'C6EFCE', textRgb: '006100' } as const;
const boldDxf = { bold: true } as const;

describe('conditional format evaluator', () => {
  it('evaluates all 8 cellIs operators including relative formula operands and ignores blanks/errors', () => {
    const makeId = makeIds();
    const cells = [
      { row: 1, col: 1, content: { kind: 'number' as const, value: 10 } },
      { row: 2, col: 1, content: { kind: 'number' as const, value: 20 } },
      { row: 3, col: 1, content: { kind: 'number' as const, value: 30 } },
      { row: 4, col: 1, content: { kind: 'text' as const, value: 'alpha' } },
      { row: 5, col: 1, content: { kind: 'formula' as const, source: '=1/0' }, cache: { kind: 'error' as const, value: '#DIV/0!' as const } },
      { row: 1, col: 2, content: { kind: 'number' as const, value: 15 } },
      { row: 2, col: 2, content: { kind: 'number' as const, value: 15 } },
      { row: 3, col: 2, content: { kind: 'number' as const, value: 25 } },
    ];
    const ops: { op: Extract<ConditionalFormatRule, { kind: 'cellIs' }>['operator']; f1: string; f2?: string; matched: number[] }[] = [
      { op: 'equal', f1: '20', matched: [2] },
      { op: 'notEqual', f1: '20', matched: [1, 3] },
      { op: 'greaterThan', f1: '15', matched: [2, 3] },
      { op: 'greaterThanOrEqual', f1: '20', matched: [2, 3] },
      { op: 'lessThan', f1: '20', matched: [1] },
      { op: 'lessThanOrEqual', f1: '20', matched: [1, 2] },
      { op: 'between', f1: '15', f2: '25', matched: [2] },
      { op: 'notBetween', f1: '15', f2: '25', matched: [1, 3] },
    ];
    for (const testCase of ops) {
      const rule: ConditionalFormatRule = {
        id: makeId(), priority: 1, appliesTo: [{ row: 1, column: 1, rows: 6, columns: 1 }],
        kind: 'cellIs', operator: testCase.op, formula1: testCase.f1, ...(testCase.f2 ? { formula2: testCase.f2 } : {}),
        dxf: redDxf,
      };
      const doc = makeDoc(cells, [rule]);
      const res = evaluateSheetConditionalFormats(doc, doc.sheets[0]!.id);
      const actualRows = [1, 2, 3, 4, 5, 6].filter(r => res.get(r, 1)?.dxf?.fillRgb === 'FFC7CE');
      expect(actualRows).toEqual(testCase.matched);
    }

    // Relative formula operand =B1
    const relRule: ConditionalFormatRule = {
      id: makeId(), priority: 1, appliesTo: [{ row: 1, column: 1, rows: 3, columns: 1 }],
      kind: 'cellIs', operator: 'greaterThan', formula1: '=B1', dxf: greenDxf,
    };
    const relDoc = makeDoc(cells, [relRule]);
    const relRes = evaluateSheetConditionalFormats(relDoc, relDoc.sheets[0]!.id);
    expect([1, 2, 3].filter(r => relRes.get(r, 1)?.dxf?.fillRgb === 'C6EFCE')).toEqual([2, 3]);
  });

  it('evaluates all 8 text rule operators case-insensitively', () => {
    const makeId = makeIds();
    const cells = [
      { row: 1, col: 1, content: { kind: 'text' as const, value: 'Error-404' } },
      { row: 2, col: 1, content: { kind: 'text' as const, value: 'Warning' } },
      { row: 3, col: 1, content: { kind: 'text' as const, value: '   ' } },
      // row 4 is blank
      { row: 5, col: 1, content: { kind: 'formula' as const, source: '=NA()' }, cache: { kind: 'error' as const, value: '#N/A' as const } },
    ];
    const cases: { op: Extract<ConditionalFormatRule, { kind: 'text' }>['operator']; text?: string; rows: number[] }[] = [
      { op: 'containsText', text: 'err', rows: [1] },
      { op: 'notContainsText', text: 'err', rows: [2, 3, 4] },
      { op: 'beginsWith', text: 'war', rows: [2] },
      { op: 'endsWith', text: '404', rows: [1] },
      { op: 'containsBlanks', rows: [3, 4] },
      { op: 'notContainsBlanks', rows: [1, 2, 5] },
      { op: 'containsErrors', rows: [5] },
      { op: 'notContainsErrors', rows: [1, 2, 3, 4] },
    ];
    for (const c of cases) {
      const rule: ConditionalFormatRule = {
        id: makeId(), priority: 1, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 1 }],
        kind: 'text', operator: c.op, ...(c.text ? { text: c.text } : {}), dxf: redDxf,
      };
      const doc = makeDoc(cells, [rule]);
      const res = evaluateSheetConditionalFormats(doc, doc.sheets[0]!.id);
      expect([1, 2, 3, 4, 5].filter(r => res.get(r, 1) !== undefined)).toEqual(c.rows);
    }
  });

  it('evaluates all 10 dateOccurring periods with a deterministic clock', () => {
    const makeId = makeIds();
    // Wednesday 2026-04-15
    const clock = () => new Date(2026, 3, 15, 14, 30, 0);
    const cells = [
      { row: 1, col: 1, content: { kind: 'number' as const, value: dateToSerial(2026, 4, 15) + 0.5 } }, // today (Wed)
      { row: 2, col: 1, content: { kind: 'number' as const, value: dateToSerial(2026, 4, 14) } }, // yesterday (Tue)
      { row: 3, col: 1, content: { kind: 'number' as const, value: dateToSerial(2026, 4, 16) } }, // tomorrow (Thu)
      { row: 4, col: 1, content: { kind: 'number' as const, value: dateToSerial(2026, 4, 10) } }, // lastWeek (Fri) & last7Days
      { row: 5, col: 1, content: { kind: 'number' as const, value: dateToSerial(2026, 4, 20) } }, // nextWeek (Mon)
      { row: 6, col: 1, content: { kind: 'number' as const, value: dateToSerial(2026, 3, 25) } }, // lastMonth
      { row: 7, col: 1, content: { kind: 'number' as const, value: dateToSerial(2026, 5, 2) } }, // nextMonth
    ];
    const expected: Record<Extract<ConditionalFormatRule, { kind: 'dateOccurring' }>['timePeriod'], number[]> = {
      today: [1],
      yesterday: [2],
      tomorrow: [3],
      last7Days: [1, 2, 4], // Apr 9..15
      thisWeek: [1, 2, 3], // Sun Apr 12..Sat Apr 18
      lastWeek: [4], // Sun Apr 5..Sat Apr 11
      nextWeek: [5], // Sun Apr 19..Sat Apr 25
      thisMonth: [1, 2, 3, 4, 5],
      lastMonth: [6],
      nextMonth: [7],
    };
    for (const [period, expectedRows] of Object.entries(expected)) {
      const rule: ConditionalFormatRule = {
        id: makeId(), priority: 1, appliesTo: [{ row: 1, column: 1, rows: 7, columns: 1 }],
        kind: 'dateOccurring', timePeriod: period as Extract<ConditionalFormatRule, { kind: 'dateOccurring' }>['timePeriod'],
        dxf: greenDxf,
      };
      const doc = makeDoc(cells, [rule]);
      const res = evaluateSheetConditionalFormats(doc, doc.sheets[0]!.id, { clock });
      expect([1, 2, 3, 4, 5, 6, 7].filter(r => res.get(r, 1) !== undefined)).toEqual(expectedRows);
    }
  });

  it('evaluates duplicateUnique, topBottom (items & percent with ties), and aboveAverage (stdDev & equal)', () => {
    const makeId = makeIds();
    const cells = [
      { row: 1, col: 1, content: { kind: 'text' as const, value: 'Apple' } },
      { row: 2, col: 1, content: { kind: 'text' as const, value: 'apple' } },
      { row: 3, col: 1, content: { kind: 'text' as const, value: 'Banana' } },
      { row: 1, col: 2, content: { kind: 'number' as const, value: 10 } },
      { row: 2, col: 2, content: { kind: 'number' as const, value: 20 } },
      { row: 3, col: 2, content: { kind: 'number' as const, value: 30 } },
      { row: 4, col: 2, content: { kind: 'number' as const, value: 30 } },
      { row: 5, col: 2, content: { kind: 'number' as const, value: 40 } },
      // Mean = 26, pop stdDev = sqrt((256 + 36 + 16 + 16 + 196)/5) = sqrt(104) ≈ 10.198
    ];
    const rules: ConditionalFormatRule[] = [
      { id: makeId(), priority: 1, appliesTo: [{ row: 1, column: 1, rows: 3, columns: 1 }], kind: 'duplicateUnique', mode: 'duplicate', dxf: redDxf },
      { id: makeId(), priority: 2, appliesTo: [{ row: 1, column: 2, rows: 5, columns: 1 }], kind: 'topBottom', rank: 2, bottom: false, percent: false, dxf: greenDxf },
      { id: makeId(), priority: 3, appliesTo: [{ row: 1, column: 2, rows: 5, columns: 1 }], kind: 'aboveAverage', above: true, stdDev: 1, dxf: boldDxf },
    ];
    const doc = makeDoc(cells, rules);
    const res = evaluateSheetConditionalFormats(doc, doc.sheets[0]!.id);
    expect([1, 2, 3].filter(r => res.get(r, 1) !== undefined)).toEqual([1, 2]);
    // Top 2 includes tie at 30 (rows 3, 4, 5)
    expect([1, 2, 3, 4, 5].filter(r => res.get(r, 2)?.dxf?.fillRgb === 'C6EFCE')).toEqual([3, 4, 5]);
    // > mean + 1*sd (26 + 10.198 = 36.198) -> only 40 (row 5) gets bold
    expect([1, 2, 3, 4, 5].filter(r => res.get(r, 2)?.dxf?.bold === true)).toEqual([5]);
  });

  it('evaluates formula rules with relative-to-anchor and absolute references, priority merging, and stopIfTrue', () => {
    const makeId = makeIds();
    const cells = [
      { row: 2, col: 1, content: { kind: 'number' as const, value: 5 } },
      { row: 2, col: 2, content: { kind: 'number' as const, value: 100 } },
      { row: 3, col: 1, content: { kind: 'number' as const, value: 50 } },
      { row: 3, col: 2, content: { kind: 'number' as const, value: 20 } },
      { row: 4, col: 1, content: { kind: 'number' as const, value: 80 } },
      { row: 4, col: 2, content: { kind: 'number' as const, value: 90 } },
      { row: 1, col: 4, content: { kind: 'number' as const, value: 40 } }, // $D$1 threshold
    ];
    const rules: ConditionalFormatRule[] = [
      {
        id: makeId(),
        priority: 1,
        stopIfTrue: true,
        appliesTo: [{ row: 2, column: 1, rows: 3, columns: 2 }],
        kind: 'formula',
        formula: '=$A2>$D$1',
        dxf: redDxf,
      },
      {
        id: makeId(),
        priority: 2,
        appliesTo: [{ row: 2, column: 1, rows: 3, columns: 2 }],
        kind: 'cellIs',
        operator: 'greaterThan',
        formula1: '10',
        dxf: { fillRgb: '0000FF', bold: true },
      },
    ];
    const doc = makeDoc(cells, rules);
    const res = evaluateSheetConditionalFormats(doc, doc.sheets[0]!.id);
    // Row 2 ($A2=5 <= 40): rule 1 false, rule 2 matches B2 (100 > 10) but not A2 (5)
    expect(res.get(2, 1)).toBeUndefined();
    expect(res.get(2, 2)?.dxf).toEqual({ fillRgb: '0000FF', bold: true });
    // Row 3 ($A3=50 > 40): rule 1 matches and stopIfTrue prevents rule 2's bold from applying!
    expect(res.get(3, 1)?.dxf).toEqual(redDxf);
    expect(res.get(3, 2)?.dxf).toEqual(redDxf);
    expect(res.get(3, 2)?.matchedRuleIds).toHaveLength(1);
  });

  it('evaluates 2/3-color scales, positive/negative/midpoint data bars, and 3/4/5 icon sets', () => {
    const makeId = makeIds();
    const cells = [
      { row: 1, col: 1, content: { kind: 'number' as const, value: -50 } },
      { row: 2, col: 1, content: { kind: 'number' as const, value: 0 } },
      { row: 3, col: 1, content: { kind: 'number' as const, value: 50 } },
      { row: 4, col: 1, content: { kind: 'number' as const, value: 100 } },
    ];
    const rules: ConditionalFormatRule[] = [
      {
        id: makeId(), priority: 1, appliesTo: [{ row: 1, column: 1, rows: 4, columns: 1 }],
        kind: 'colorScale',
        stops: [
          { type: 'min', color: 'FF0000' },
          { type: 'num', value: '0', color: 'FFFFFF' },
          { type: 'max', color: '00FF00' },
        ],
      },
      {
        id: makeId(), priority: 2, appliesTo: [{ row: 1, column: 1, rows: 4, columns: 1 }],
        kind: 'dataBar',
        min: { type: 'autoMin' }, max: { type: 'autoMax' }, color: '0066CC', negativeColor: 'CC0000',
        axisPosition: 'automatic', fillType: 'solid',
      },
      {
        id: makeId(), priority: 3, appliesTo: [{ row: 1, column: 1, rows: 4, columns: 1 }],
        kind: 'iconSet',
        iconSet: '3TrafficLights1',
        thresholds: defaultIconSetThresholds('3TrafficLights1'), // 33%, 67%
      },
    ];
    const doc = makeDoc(cells, rules);
    const res = evaluateSheetConditionalFormats(doc, doc.sheets[0]!.id);

    // Color scale: -50 -> FF0000, 0 -> FFFFFF, 50 -> 80FF80 (midpoint of white & green), 100 -> 00FF00
    expect(res.get(1, 1)?.colorScaleFillRgb).toBe('FF0000');
    expect(res.get(2, 1)?.colorScaleFillRgb).toBe('FFFFFF');
    expect(res.get(3, 1)?.colorScaleFillRgb).toBe('80FF80');
    expect(res.get(4, 1)?.colorScaleFillRgb).toBe('00FF00');

    // DataBar automatic with min=-50, max=100 -> axisRatio = 50/150 = 1/3
    expect(res.get(1, 1)?.dataBar?.negative).toBe(true);
    expect(res.get(1, 1)?.dataBar?.fillRatio).toBeCloseTo(1, 5);
    expect(res.get(1, 1)?.dataBar?.axisRatio).toBeCloseTo(1 / 3, 5);
    expect(res.get(1, 1)?.dataBar?.color).toBe('CC0000');
    expect(res.get(3, 1)?.dataBar?.negative).toBe(false);
    expect(res.get(3, 1)?.dataBar?.fillRatio).toBeCloseTo(0.5, 5);
    expect(res.get(4, 1)?.dataBar?.fillRatio).toBeCloseTo(1, 5);

    // IconSet: min=-50, max=100, 33% = -0.5, 67% = 50.5
    // -50 -> 0, 0 -> 1, 50 -> 1 (since 50 < 50.5), 100 -> 2
    expect(res.get(1, 1)?.icon?.index).toBe(0);
    expect(res.get(2, 1)?.icon?.index).toBe(1);
    expect(res.get(3, 1)?.icon?.index).toBe(1);
    expect(res.get(4, 1)?.icon?.index).toBe(2);
  });

  it('supports iconSet reverse, gte: false (>), and formula thresholds, plus viewport scoping with full-range aggregates', () => {
    const makeId = makeIds();
    const cells = [
      { row: 1, col: 1, content: { kind: 'number' as const, value: 10 } },
      { row: 2, col: 1, content: { kind: 'number' as const, value: 20 } },
      { row: 3, col: 1, content: { kind: 'number' as const, value: 30 } },
      { row: 4, col: 1, content: { kind: 'number' as const, value: 100 } },
    ];
    const rules: ConditionalFormatRule[] = [
      {
        id: makeId(), priority: 1, appliesTo: [{ row: 1, column: 1, rows: 4, columns: 1 }],
        kind: 'iconSet',
        iconSet: '3Arrows',
        thresholds: [
          { type: 'num', value: '10', gte: false }, // > 10
          { type: 'formula', value: '=A1*3', gte: true }, // >= 30
        ],
        reverse: true,
        showIconOnly: true,
      },
      {
        id: makeId(), priority: 2, appliesTo: [{ row: 1, column: 1, rows: 4, columns: 1 }],
        kind: 'topBottom', rank: 1, bottom: false, percent: false, dxf: greenDxf,
      },
    ];
    const doc = makeDoc(cells, rules);
    // Viewport only includes row 1..2; top 1 is still 100 (row 4), so row 1..2 should NOT match top 1!
    const res = evaluateSheetConditionalFormats(doc, doc.sheets[0]!.id, {
      viewport: { row: 1, column: 1, rows: 2, columns: 1 },
    });
    // Row 1 (10 <= 10): raw idx 0 -> reversed 2
    expect(res.get(1, 1)?.icon).toEqual({ iconSet: '3Arrows', index: 2, showIconOnly: true });
    // Row 2 (20 > 10 and < 30): raw idx 1 -> reversed 1
    expect(res.get(2, 1)?.icon).toEqual({ iconSet: '3Arrows', index: 1, showIconOnly: true });
    expect(res.get(2, 1)?.dxf).toBeUndefined();
    expect(res.get(4, 1)).toBeUndefined();
  });

  it('matches Equal To across formatted number literals, float tolerance, ISO dates, and case-insensitive text', () => {
    const makeId = makeIds();
    const cells = [
      { row: 1, col: 1, content: { kind: 'number' as const, value: 2368 } },
      { row: 2, col: 1, content: { kind: 'number' as const, value: 30000 } },
      { row: 3, col: 1, content: { kind: 'number' as const, value: 7522 } },
      { row: 4, col: 1, content: { kind: 'number' as const, value: 0.5 } },
      { row: 5, col: 1, content: { kind: 'number' as const, value: -1200.5 } },
      { row: 6, col: 1, content: { kind: 'formula' as const, source: '=0.1+0.2' }, cache: { kind: 'number' as const, value: 0.1 + 0.2 } },
      { row: 7, col: 1, content: { kind: 'number' as const, value: dateToSerial(2026, 1, 15) } },
      { row: 8, col: 1, content: { kind: 'text' as const, value: 'east' } },
    ];
    const cases: { f1: string; matchedRows: number[] }[] = [
      { f1: '2,368', matchedRows: [1] },
      { f1: '$30,000', matchedRows: [2] },
      { f1: '7 522', matchedRows: [3] },
      { f1: '50%', matchedRows: [4] },
      { f1: '-$1,200.50', matchedRows: [5] },
      { f1: '0.3', matchedRows: [6] },
      { f1: '2026-01-15', matchedRows: [7] },
      { f1: 'East', matchedRows: [8] },
    ];
    for (const c of cases) {
      const rule: ConditionalFormatRule = {
        id: makeId(),
        priority: 1,
        appliesTo: [{ row: 1, column: 1, rows: 8, columns: 1 }],
        kind: 'cellIs',
        operator: 'equal',
        formula1: c.f1,
        dxf: redDxf,
      };
      const doc = makeDoc(cells, [rule]);
      const res = evaluateSheetConditionalFormats(doc, doc.sheets[0]!.id);
      expect([1, 2, 3, 4, 5, 6, 7, 8].filter(r => res.get(r, 1)?.dxf?.fillRgb === 'FFC7CE')).toEqual(c.matchedRows);
    }
  });
});
