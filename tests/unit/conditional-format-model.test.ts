import { describe, expect, it } from 'vitest';
import {
  defaultIconSetThresholds,
  iconSetCount,
  normalizeDxfStyle,
  normalizeRulePriorities,
  shiftConditionalFormats,
  subtractExtent,
  subtractExtents,
  type ConditionalFormatRule,
} from '../../src/core/conditional-format';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function docWithRules(rules: readonly ConditionalFormatRule[], makeId = makeIds()): WorkbookDocument {
  const doc = newWorkbook(makeId);
  return {
    ...doc,
    sheets: [{ ...doc.sheets[0]!, conditionalFormats: rules }],
  };
}

const dxf = { fillRgb: 'FFEB9C', textRgb: '9C6500', bold: true } as const;

describe('conditional format model & validation', () => {
  it('validates all 10 rule kinds cleanly', () => {
    const makeId = makeIds();
    const rules: ConditionalFormatRule[] = [
      { id: makeId(), priority: 1, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'cellIs', operator: 'between', formula1: '10', formula2: '20', dxf },
      { id: makeId(), priority: 2, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'text', operator: 'containsText', text: 'warn', dxf },
      { id: makeId(), priority: 3, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'dateOccurring', timePeriod: 'thisMonth', dxf },
      { id: makeId(), priority: 4, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'duplicateUnique', mode: 'duplicate', dxf },
      { id: makeId(), priority: 5, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'topBottom', rank: 10, bottom: false, percent: true, dxf },
      { id: makeId(), priority: 6, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'aboveAverage', above: true, equalAverage: true, stdDev: 2, dxf },
      { id: makeId(), priority: 7, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'formula', formula: '=A1>100', dxf },
      {
        id: makeId(), priority: 8, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'colorScale',
        stops: [{ type: 'min', color: 'F8696B' }, { type: 'percentile', value: '50', color: 'FFEB84' }, { type: 'max', color: '63BE7B' }],
      },
      {
        id: makeId(), priority: 9, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'dataBar',
        min: { type: 'autoMin' }, max: { type: 'autoMax' }, color: '638EC6', fillType: 'gradient', negativeColor: 'FF0000', axisPosition: 'automatic',
      },
      {
        id: makeId(), priority: 10, appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }], kind: 'iconSet',
        iconSet: '4TrafficLights', thresholds: defaultIconSetThresholds('4TrafficLights'), reverse: true, showIconOnly: true,
      },
    ];
    expect(() => validateWorkbook(docWithRules(rules, makeId))).not.toThrow();
    expect(iconSetCount('3Arrows')).toBe(3);
    expect(iconSetCount('4Rating')).toBe(4);
    expect(iconSetCount('5Boxes')).toBe(5);
  });

  it('rejects invalid rule definitions during validation', () => {
    const makeId = makeIds();
    const base = { id: makeId(), priority: 1, appliesTo: [{ row: 1, column: 1, rows: 2, columns: 2 }] };

    expect(() => validateWorkbook(docWithRules([
      { ...base, kind: 'cellIs', operator: 'between', formula1: '1', dxf },
    ], makeId))).toThrow(/formula2/i);

    expect(() => validateWorkbook(docWithRules([
      { ...base, kind: 'formula', formula: 'A1>5', dxf },
    ], makeId))).toThrow(/start with =/i);

    expect(() => validateWorkbook(docWithRules([
      { ...base, kind: 'topBottom', rank: 101, bottom: false, percent: true, dxf },
    ], makeId))).toThrow(/rank/i);

    expect(() => validateWorkbook(docWithRules([
      { ...base, kind: 'aboveAverage', above: true, stdDev: 4, dxf },
    ], makeId))).toThrow(/stdDev/i);

    expect(() => validateWorkbook(docWithRules([
      { ...base, kind: 'colorScale', stops: [{ type: 'min', color: 'red' }, { type: 'max', color: '00FF00' }] },
    ], makeId))).toThrow(/hex/i);

    expect(() => validateWorkbook(docWithRules([
      { ...base, kind: 'iconSet', iconSet: '5Quarters', thresholds: defaultIconSetThresholds('3Arrows') },
    ], makeId))).toThrow(/requires 4 thresholds/i);

    expect(() => validateWorkbook(docWithRules([
      { ...base, appliesTo: [], kind: 'duplicateUnique', mode: 'unique', dxf },
    ], makeId))).toThrow(/at least one target range/i);
  });

  it('subtracts rectangular extents cleanly into non-overlapping pieces', () => {
    const target = { row: 1, column: 1, rows: 5, columns: 5 };
    const center = { row: 2, column: 2, rows: 3, columns: 3 };
    const pieces = subtractExtent(target, center);
    expect(pieces).toEqual([
      { row: 1, column: 1, rows: 1, columns: 5 }, // top strip
      { row: 5, column: 1, rows: 1, columns: 5 }, // bottom strip
      { row: 2, column: 1, rows: 3, columns: 1 }, // left strip
      { row: 2, column: 5, rows: 3, columns: 1 }, // right strip
    ]);
    expect(subtractExtents([target], [target])).toEqual([]);
  });

  it('normalizes priorities stably and strips default dxf false flags', () => {
    const makeId = makeIds();
    const id1 = makeId();
    const id2 = makeId();
    const id3 = makeId();
    const rules: ConditionalFormatRule[] = [
      { id: id1, priority: 10, appliesTo: [{ row: 1, column: 1, rows: 1, columns: 1 }], kind: 'duplicateUnique', mode: 'duplicate', dxf },
      { id: id2, priority: 2, appliesTo: [{ row: 2, column: 1, rows: 1, columns: 1 }], kind: 'duplicateUnique', mode: 'unique', dxf },
      { id: id3, priority: 10, appliesTo: [{ row: 3, column: 1, rows: 1, columns: 1 }], kind: 'text', operator: 'containsBlanks', dxf },
    ];
    const normalized = normalizeRulePriorities(rules);
    expect(normalized.map(r => [r.id, r.priority])).toEqual([
      [id2, 1],
      [id1, 2],
      [id3, 3],
    ]);
    expect(normalizeDxfStyle({ bold: false, italic: true, textRotation: 0, indent: 0, fillRgb: '112233' })).toEqual({
      italic: true,
      fillRgb: '112233',
    });
  });

  it('shifts appliesTo and formula references on axis edits including whole-column clamping', () => {
    const makeId = makeIds();
    const rules: ConditionalFormatRule[] = [
      {
        id: makeId(),
        priority: 1,
        appliesTo: [{ row: 2, column: 2, rows: 4, columns: 1 }],
        kind: 'formula',
        formula: '=B2>$E$1',
        dxf,
      },
      {
        id: makeId(),
        priority: 2,
        appliesTo: [{ row: 1, column: 1, rows: 1_048_576, columns: 1 }],
        kind: 'cellIs',
        operator: 'greaterThan',
        formula1: '=C1',
        dxf,
      },
    ];
    const inserted = shiftConditionalFormats(rules, 'Sheet1', 'Sheet1', true, {
      axis: 'row', start: 3, count: 2, delete: false,
    });
    expect(inserted).toHaveLength(2);
    expect(inserted![0]!.appliesTo).toEqual([{ row: 2, column: 2, rows: 6, columns: 1 }]);
    expect((inserted![0] as Extract<ConditionalFormatRule, { kind: 'formula' }>).formula).toBe('=B2>$E$1');
    expect(inserted![1]!.appliesTo).toEqual([{ row: 1, column: 1, rows: 1_048_576, columns: 1 }]);
    expect((inserted![1] as Extract<ConditionalFormatRule, { kind: 'cellIs' }>).formula1).toBe('=C1');

    const deleted = shiftConditionalFormats(rules, 'Sheet1', 'Sheet1', true, {
      axis: 'column', start: 2, count: 1, delete: true,
    });
    // First rule's appliesTo B2:B5 was completely deleted, so only rule 2 remains with priority normalized to 1
    expect(deleted).toHaveLength(1);
    expect(deleted![0]!.priority).toBe(1);
    expect((deleted![0] as Extract<ConditionalFormatRule, { kind: 'cellIs' }>).formula1).toBe('=B1');
  });
});
