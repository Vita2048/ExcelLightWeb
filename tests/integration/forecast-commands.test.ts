import { describe, expect, it } from 'vitest';
import { createForecastSheet } from '../../src/application/forecast-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { calculateNative } from '../../src/calculation/native-calculator';
import { newWorkbook } from '../../src/core/workbook';

describe('createForecastSheet command', () => {
  it('creates a Forecast Sheet with live FORECAST.ETS formulas, stats block, linked chart, and undo/redo', () => {
    const makeId = () => crypto.randomUUID();
    const session = new WorkbookSession(newWorkbook(makeId), { makeId });
    const sheetId = session.active.sheets[0]!.id;

    session.execute({
      kind: 'set-cells',
      label: 'Seed series',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'text', value: 'Period' } },
        { target: { sheetId, row: 1, column: 2 }, content: { kind: 'text', value: 'Value' } },
        ...Array.from({ length: 12 }, (_, i) => [
          { target: { sheetId, row: 2 + i, column: 1 }, content: { kind: 'number' as const, value: i + 1 } },
          { target: { sheetId, row: 2 + i, column: 2 }, content: { kind: 'number' as const, value: 100 + i * 10 } },
        ]).flat(),
      ],
    });

    const created = createForecastSheet(session.capture(), sheetId, {
      timelineRange: { row: 1, column: 1, rows: 13, columns: 1 },
      valuesRange: { row: 1, column: 2, rows: 13, columns: 1 },
      forecastStart: 12,
      forecastEnd: 15,
      confidenceInterval: true,
      confidenceLevel: 0.95,
      seasonalityMode: 'manual',
      seasonalityValue: 0,
      includeStats: true,
      fillMissing: 1,
      aggregation: 1,
      chartKind: 'column',
    }, makeId);
    session.execute(created.command);

    const fcSheet = session.active.sheets.find(s => s.id === created.sheetId)!;
    expect(fcSheet.name).toBe('Forecast Sheet');
    expect(fcSheet.cells.find(c => c.row === 1 && c.column === 3)?.content).toEqual({ kind: 'text', value: 'Forecast' });
    expect(fcSheet.cells.find(c => c.row === 1 && c.column === 4)?.content).toEqual({ kind: 'text', value: 'Lower Confidence Bound' });
    expect(fcSheet.cells.find(c => c.row === 1 && c.column === 5)?.content).toEqual({ kind: 'text', value: 'Upper Confidence Bound' });
    expect(fcSheet.cells.find(c => c.row === 14 && c.column === 3)?.content).toEqual({
      kind: 'formula',
      source: '=FORECAST.ETS(A14,$B$2:$B$13,$A$2:$A$13,0,1,1)',
    });
    expect(fcSheet.cells.find(c => c.row === 2 && c.column === 7)?.content).toEqual({ kind: 'text', value: 'Alpha' });
    expect(fcSheet.cells.find(c => c.row === 2 && c.column === 8)?.content).toEqual({
      kind: 'formula',
      source: '=FORECAST.ETS.STAT($B$2:$B$13,$A$2:$A$13,1,0,1,1)',
    });

    // Verify linked native chart binds Timeline (col A) as categoriesRef, NOT as a data series
    const chart = session.active.charts?.find(c => c.id === created.chartId);
    expect(chart).toBeDefined();
    expect(chart!.chartType).toBe('clusteredColumn');
    expect(chart!.placement.sheetId).toBe(created.sheetId);
    expect(chart!.hiddenEmptyMode).toBe('gaps');
    expect(chart!.series).toHaveLength(4);
    expect(chart!.series.map(s => s.nameRef)).toEqual([
      "'Forecast Sheet'!$B$1",
      "'Forecast Sheet'!$C$1",
      "'Forecast Sheet'!$D$1",
      "'Forecast Sheet'!$E$1",
    ]);
    expect(chart!.series[0]!.categoriesRef).toBe("'Forecast Sheet'!$A$2:$A$16");
    expect(chart!.series[0]!.valuesRef).toBe("'Forecast Sheet'!$B$2:$B$16");
    expect(chart!.series[0]!.borderRgb).toBe('#4F81BD');
    expect(chart!.series[1]!.borderRgb).toBe('#E06C53');
    expect(chart!.series[2]!.borderRgb).toBe('#E8B84B');
    expect(chart!.series[3]!.borderRgb).toBe('#6EC4A7');
    expect(new Set(chart!.series.map(s => s.borderRgb)).size).toBe(4);

    // Verify native calculation evaluates the generated linear forecast to 220, 230, 240
    const calc = calculateNative(session.active, { locale: 'en-US' });
    const c14 = calc.updates.find(u => u.target.sheetId === created.sheetId && u.target.row === 14 && u.target.column === 3)?.cache;
    const c16 = calc.updates.find(u => u.target.sheetId === created.sheetId && u.target.row === 16 && u.target.column === 3)?.cache;
    expect(c14?.kind).toBe('number');
    expect(c14?.value).toBeCloseTo(220, 4);
    expect(c16?.kind).toBe('number');
    expect(c16?.value).toBeCloseTo(240, 4);

    // Undo / Redo
    expect(session.undo()).toBe(true);
    expect(session.active.sheets.some(s => s.id === created.sheetId)).toBe(false);
    expect(session.active.charts?.some(c => c.id === created.chartId) ?? false).toBe(false);
    expect(session.redo()).toBe(true);
    expect(session.active.sheets.some(s => s.id === created.sheetId)).toBe(true);

    // Workbook structure protection blocks Forecast Sheet creation
    const b = session.capture();
    session.tryAdopt(b, { ...b.document, protection: { lockStructure: true } }, false);
    expect(() => createForecastSheet(session.capture(), sheetId, {
      timelineRange: { row: 1, column: 1, rows: 13, columns: 1 },
      valuesRange: { row: 1, column: 2, rows: 13, columns: 1 },
      confidenceInterval: false,
      confidenceLevel: 0.95,
      seasonalityMode: 'auto',
      seasonalityValue: 0,
      includeStats: false,
      fillMissing: 1,
      aggregation: 1,
      chartKind: 'line',
    }, makeId)).toThrow(/protected/i);
  });
});
