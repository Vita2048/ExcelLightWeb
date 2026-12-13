import { describe, expect, it } from 'vitest';
import {
  computeOutlineGroups, effectiveOutlineSettings, isDimensionEmpty, maxOutlineLevel,
} from '../../src/core/outline';
import { emptySheet, newWorkbook, type AxisDimension, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('outline core helpers & validation', () => {
  it('defaults summaryBelow and summaryRight to true', () => {
    const sheet = emptySheet('s1', 'Sheet1');
    expect(effectiveOutlineSettings(sheet)).toEqual({ summaryBelow: true, summaryRight: true });
    expect(effectiveOutlineSettings({ ...sheet, outline: { summaryBelow: false } })).toEqual({
      summaryBelow: false,
      summaryRight: true,
    });
    expect(effectiveOutlineSettings({ ...sheet, outline: { summaryRight: false } })).toEqual({
      summaryBelow: true,
      summaryRight: false,
    });
  });

  it('computes nested outline groups with summaryAfter=true and summaryAfter=false', () => {
    const dims: AxisDimension[] = [
      { index: 2, outlineLevel: 2 },
      { index: 3, outlineLevel: 2 },
      { index: 4, outlineLevel: 1 },
      { index: 5, outlineLevel: 1 },
      { index: 6, collapsed: true },
    ];
    expect(maxOutlineLevel(dims)).toBe(2);
    expect(computeOutlineGroups(dims, true, 100)).toEqual([
      { level: 1, start: 2, end: 5, summaryIndex: 6, collapsed: true },
      { level: 2, start: 2, end: 3, summaryIndex: 4, collapsed: false },
    ]);

    const aboveDims: AxisDimension[] = [
      { index: 1, collapsed: true },
      { index: 2, outlineLevel: 1 },
      { index: 3, outlineLevel: 2, hidden: true },
      { index: 4, outlineLevel: 2, hidden: true },
    ];
    expect(computeOutlineGroups(aboveDims, false, 100)).toEqual([
      { level: 1, start: 2, end: 4, summaryIndex: 1, collapsed: true },
      { level: 2, start: 3, end: 4, summaryIndex: 2, collapsed: true },
    ]);
  });

  it('detects empty dimensions only when size, hidden, style, outlineLevel, and collapsed are absent', () => {
    expect(isDimensionEmpty({ index: 1 })).toBe(true);
    expect(isDimensionEmpty({ index: 1, outlineLevel: 1 })).toBe(false);
    expect(isDimensionEmpty({ index: 1, collapsed: true })).toBe(false);
    expect(isDimensionEmpty({ index: 1, hidden: true })).toBe(false);
    expect(isDimensionEmpty({ index: 1, size: 30 })).toBe(false);
    expect(isDimensionEmpty({ index: 1, style: { bold: true } })).toBe(false);
  });

  it('validates outlineLevel range 1..7, collapsed boolean, and sheet.outline object', () => {
    const base = newWorkbook(makeIds());
    const validDoc: WorkbookDocument = {
      ...base,
      sheets: [
        {
          ...base.sheets[0]!,
          outline: { summaryBelow: false, summaryRight: true },
          rows: [{ index: 2, outlineLevel: 7 }, { index: 3, collapsed: true }],
          columns: [{ index: 1, outlineLevel: 1 }],
        },
      ],
    };
    expect(() => validateWorkbook(validDoc)).not.toThrow();

    const invalidLevel: WorkbookDocument = {
      ...base,
      sheets: [{ ...base.sheets[0]!, rows: [{ index: 2, outlineLevel: 8 }] }],
    };
    expect(() => validateWorkbook(invalidLevel)).toThrow();

    const zeroLevel: WorkbookDocument = {
      ...base,
      sheets: [{ ...base.sheets[0]!, rows: [{ index: 2, outlineLevel: 0 }] }],
    };
    expect(() => validateWorkbook(zeroLevel)).toThrow();

    const badOutlineSettings = {
      ...base,
      sheets: [{ ...base.sheets[0]!, outline: { summaryBelow: true, extra: true } }],
    } as unknown as WorkbookDocument;
    expect(() => validateWorkbook(badOutlineSettings)).toThrow();
  });
});
