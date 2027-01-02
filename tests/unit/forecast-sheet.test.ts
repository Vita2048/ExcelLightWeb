import { describe, expect, it } from 'vitest';
import { dateToSerial } from '../../src/calculation/formula-dates';
import { detectForecastSelection, planForecastSheet } from '../../src/calculation/forecast-sheet';
import { columnIndex } from '../../src/core/formula-references';
import { parseUnboundedRangeRef } from '../../src/core/what-if';
import { documentLimits, emptySheet, newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function makeMonthlyWorkbook(): WorkbookDocument {
  const wb = newWorkbook(() => crypto.randomUUID());
  const sheet = wb.sheets[0]!;
  const cells: CellDocument[] = [
    { id: 'h1', row: 1, column: 1, content: { kind: 'text', value: 'Month' } },
    { id: 'h2', row: 1, column: 2, content: { kind: 'text', value: 'Sales' } },
  ];
  const pat = [10, 22, 35, 50, 65, 82, 70, 58, 42, 30, 18, 14];
  for (let i = 0; i < 36; i++) {
    cells.push({
      id: `t-${i}`,
      row: 2 + i,
      column: 1,
      content: { kind: 'number', value: dateToSerial(2022 + Math.floor(i / 12), (i % 12) + 1, 1) },
      style: { numberFormat: 'yyyy-mm-dd' },
    });
    cells.push({
      id: `v-${i}`,
      row: 2 + i,
      column: 2,
      content: { kind: 'number', value: 100 + i * 2 + pat[i % 12]! },
      style: { numberFormat: '$#,##0' },
    });
  }
  return {
    ...wb,
    sheets: [{ ...emptySheet(sheet.id, sheet.name), cells }],
  };
}

describe('forecast-sheet planner', () => {
  it('auto-detects a 2-column vertical selection and expands from a single active cell', () => {
    const wb = makeMonthlyWorkbook();
    const sheet = wb.sheets[0]!;
    expect(detectForecastSelection(sheet, { row: 1, column: 1, rows: 37, columns: 2 })).toEqual({
      timelineRange: { row: 1, column: 1, rows: 37, columns: 1 },
      valuesRange: { row: 1, column: 2, rows: 37, columns: 1 },
    });
    expect(detectForecastSelection(sheet, { row: 5, column: 2, rows: 1, columns: 1 })).toEqual({
      timelineRange: { row: 1, column: 1, rows: 37, columns: 1 },
      valuesRange: { row: 1, column: 2, rows: 37, columns: 1 },
    });
    // Full multi-column table selection (e.g. A1:F37 with blanks/text in C:F)
    const tableWithNotes: WorkbookDocument = {
      ...wb,
      sheets: [{
        ...sheet,
        cells: [
          ...sheet.cells,
          ...Array.from({ length: 36 }, (_, i) => ({
            id: `n-${i}`,
            row: 2 + i,
            column: 6,
            content: { kind: 'text' as const, value: 'Historical' },
          })),
        ],
      }],
    };
    expect(detectForecastSelection(tableWithNotes.sheets[0]!, { row: 1, column: 1, rows: 37, columns: 6 })).toEqual({
      timelineRange: { row: 1, column: 1, rows: 37, columns: 1 },
      valuesRange: { row: 1, column: 2, rows: 37, columns: 1 },
    });
    // Unbounded range parsing accepts >32 cells (no Scenario Manager cap)
    expect(parseUnboundedRangeRef('$A$3:$A$39', 'Sheet1', columnIndex, documentLimits)).toEqual([
      { row: 3, column: 1, rows: 37, columns: 1 },
    ]);
  });

  it('plans a monthly calendar-step forecast with header skipping, seasonality detection, and confidence bounds', () => {
    const wb = makeMonthlyWorkbook();
    const sheetId = wb.sheets[0]!.id;
    const plan = planForecastSheet(wb, sheetId, {
      timelineRange: { row: 1, column: 1, rows: 37, columns: 1 },
      valuesRange: { row: 1, column: 2, rows: 37, columns: 1 },
      confidenceInterval: true,
      confidenceLevel: 0.95,
      seasonalityMode: 'auto',
      seasonalityValue: 0,
      includeStats: true,
      fillMissing: 1,
      aggregation: 1,
      chartKind: 'line',
    });
    expect(plan.timelineHeader).toBe('Month');
    expect(plan.valuesHeader).toBe('Sales');
    expect(plan.timelineNumberFormat).toBe('yyyy-mm-dd');
    expect(plan.valuesNumberFormat).toBe('$#,##0');
    expect(plan.detectedSeasonality).toBe(12);
    expect(plan.effectiveSeasonality).toBe(12);
    expect(plan.timeline.kind).toBe('calendar');
    expect(plan.historicalPoints).toHaveLength(36);
    // Excel default for seasonal series: at least 2 full seasonal cycles (24 months)
    expect(plan.futureSerials).toHaveLength(24);
    expect(plan.forecastEndSerial).toBe(dateToSerial(2026, 12, 1));
    expect(plan.previewPoints[plan.previewPoints.length - 1]!.forecast).toBeDefined();
    expect(plan.previewPoints[plan.previewPoints.length - 1]!.lower).toBeDefined();
    expect(plan.previewPoints[plan.previewPoints.length - 1]!.upper).toBeDefined();
  });

  it('rejects irregular timelines, mismatched lengths, and invalid confidence levels', () => {
    const wb = makeMonthlyWorkbook();
    const sheetId = wb.sheets[0]!.id;
    expect(() => planForecastSheet(wb, sheetId, {
      timelineRange: { row: 1, column: 1, rows: 10, columns: 1 },
      valuesRange: { row: 1, column: 2, rows: 12, columns: 1 },
      confidenceInterval: true,
      confidenceLevel: 0.95,
      seasonalityMode: 'auto',
      seasonalityValue: 0,
      includeStats: false,
      fillMissing: 1,
      aggregation: 1,
      chartKind: 'line',
    })).toThrow(/same number of cells/i);

    expect(() => planForecastSheet(wb, sheetId, {
      timelineRange: { row: 1, column: 1, rows: 37, columns: 1 },
      valuesRange: { row: 1, column: 2, rows: 37, columns: 1 },
      confidenceInterval: true,
      confidenceLevel: 1.2,
      seasonalityMode: 'auto',
      seasonalityValue: 0,
      includeStats: false,
      fillMissing: 1,
      aggregation: 1,
      chartKind: 'line',
    })).toThrow(/Confidence Interval/i);

    const irregularWb: WorkbookDocument = {
      ...wb,
      sheets: [{
        ...wb.sheets[0]!,
        cells: [
          { id: 't1', row: 1, column: 1, content: { kind: 'number', value: dateToSerial(2024, 1, 1) } },
          { id: 't2', row: 2, column: 1, content: { kind: 'number', value: dateToSerial(2024, 1, 10) } },
          { id: 't3', row: 3, column: 1, content: { kind: 'number', value: dateToSerial(2024, 2, 15) } },
          { id: 'v1', row: 1, column: 2, content: { kind: 'number', value: 10 } },
          { id: 'v2', row: 2, column: 2, content: { kind: 'number', value: 20 } },
          { id: 'v3', row: 3, column: 2, content: { kind: 'number', value: 30 } },
        ],
      }],
    };
    expect(() => planForecastSheet(irregularWb, sheetId, {
      timelineRange: { row: 1, column: 1, rows: 3, columns: 1 },
      valuesRange: { row: 1, column: 2, rows: 3, columns: 1 },
      confidenceInterval: false,
      confidenceLevel: 0.95,
      seasonalityMode: 'auto',
      seasonalityValue: 0,
      includeStats: false,
      fillMissing: 1,
      aggregation: 1,
      chartKind: 'line',
    })).toThrow(/consistent step/i);
  });
});
