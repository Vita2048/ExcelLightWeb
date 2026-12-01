import { describe, expect, it } from 'vitest';
import {
  buildColorScaleRuleInput,
  buildDataBarRuleInput,
  buildIconSetRuleInput,
  colorScalePresets,
  computeQuickThresholdDefaults,
  dataBarPresets,
  iconSetPresets,
  quickFormatStylePresets,
} from '../../src/features/formatting/conditional-format-presets';
import {
  buildQuickRuleInput,
  createInitialQuickDraft,
} from '../../src/features/formatting/QuickConditionalFormatDialog';
import { newWorkbook } from '../../src/core/workbook';
import { applyConditionalFormatStyle } from '../../src/grid/cell-appearance';
import { describeConditionalFormat } from '../../src/grid/conditional-format-rendering';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('conditional format rendering helpers & presets', () => {
  it('merges CF dxf and color scale fills over authored/table styles without mutating unrelated fields', () => {
    const base = {
      fillRgb: 'FFFFFF',
      textRgb: '111111',
      fontSize: 12,
      borderDetails: { top: { style: 'thin', rgb: '000000' } },
    };
    const merged = applyConditionalFormatStyle(base, {
      dxf: {
        fillRgb: 'FFC7CE',
        bold: true,
        borderDetails: { bottom: { style: 'medium', rgb: 'FF0000' } },
      },
      matchedRuleIds: ['r1'],
    });
    expect(merged).toEqual({
      fillRgb: 'FFC7CE',
      textRgb: '111111',
      fontSize: 12,
      bold: true,
      borderDetails: {
        top: { style: 'thin', rgb: '000000' },
        bottom: { style: 'medium', rgb: 'FF0000' },
      },
    });

    const withScale = applyConditionalFormatStyle(
      { fillDetails: { pattern: 'gray125', patternRgb: '000000' }, textRgb: 'FFFFFF' },
      { colorScaleFillRgb: '63BE7B', matchedRuleIds: ['r2'] },
    );
    expect(withScale).toEqual({ fillRgb: '63BE7B', textRgb: 'FFFFFF' });
  });

  it('produces concise accessible descriptions for evaluated conditional formats', () => {
    expect(describeConditionalFormat(undefined)).toBeUndefined();
    expect(describeConditionalFormat({
      dxf: { fillRgb: 'FFC7CE' },
      dataBar: {
        fillRatio: 0.5,
        negative: false,
        axisRatio: 0,
        color: '638EC6',
        fillType: 'gradient',
        direction: 'context',
        showValue: true,
      },
      icon: { iconSet: '3Arrows', index: 2, showIconOnly: false },
      matchedRuleIds: ['r1', 'r2', 'r3'],
    })).toBe('Conditional fill #FFC7CE, Data bar 50%, Icon 3Arrows 3/3');
  });

  it('computes smart threshold defaults and builds quick, bar, scale, and icon presets', () => {
    const makeId = makeIds();
    const doc = newWorkbook(makeId);
    const sheet = {
      ...doc.sheets[0]!,
      cells: [
        { id: makeId(), row: 1, column: 1, content: { kind: 'number' as const, value: 10 } },
        { id: makeId(), row: 2, column: 1, content: { kind: 'number' as const, value: 50 } },
        { id: makeId(), row: 3, column: 1, content: { kind: 'number' as const, value: 90 } },
      ],
    };
    const areas = [{ row: 1, column: 1, rows: 3, columns: 1 }];
    const defaults = computeQuickThresholdDefaults(sheet, areas, { row: 1, column: 1 });
    expect(defaults).toEqual({
      midpoint: '50',
      lowQuartile: '30',
      highQuartile: '70',
      anchorText: '10',
      hasNumbers: true,
    });

    const textOnlyEqualDraft = createInitialQuickDraft('equalTo', areas, {
      midpoint: '0',
      lowQuartile: '0',
      highQuartile: '10',
      anchorText: 'East',
      hasNumbers: false,
    });
    expect(textOnlyEqualDraft.value1).toBe('East');

    const gtDraft = createInitialQuickDraft('greaterThan', areas, defaults);
    expect(buildQuickRuleInput(gtDraft)).toEqual({
      kind: 'cellIs',
      operator: 'greaterThan',
      formula1: '50',
      appliesTo: areas,
      dxf: quickFormatStylePresets[0]!.dxf,
    });

    const customRule = buildQuickRuleInput({
      ...gtDraft,
      stylePresetId: 'custom',
      customDxf: { fillRgb: '00B050', bold: true },
    });
    expect(customRule).toMatchObject({
      kind: 'cellIs',
      dxf: { fillRgb: '00B050', bold: true },
    });

    const betweenDraft = createInitialQuickDraft('between', areas, defaults);
    expect(buildQuickRuleInput(betweenDraft)).toMatchObject({
      kind: 'cellIs',
      operator: 'between',
      formula1: '30',
      formula2: '70',
    });

    expect(dataBarPresets).toHaveLength(12);
    expect(colorScalePresets).toHaveLength(12);
    expect(iconSetPresets).toHaveLength(20);
    expect(buildDataBarRuleInput(dataBarPresets[0]!, areas).kind).toBe('dataBar');
    expect(buildColorScaleRuleInput(colorScalePresets[0]!, areas).kind).toBe('colorScale');
    expect(buildIconSetRuleInput(iconSetPresets[0]!.iconSet, areas).kind).toBe('iconSet');
  });
});
