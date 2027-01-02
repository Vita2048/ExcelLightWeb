import { describe, expect, it } from 'vitest';
import forecastEtsOracle from '../fixtures/formulas/forecast-ets-calendar.json';
import { calculateNative } from '../../src/calculation/native-calculator';
import { emptySheet, ownDto, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function cellsFromOracle(data: readonly (readonly (number | boolean | string)[])[]): CellDocument[] {
  return data.map(([row, column, value], i) => ({
    id: `ets-cal-${i}`,
    row: Number(row),
    column: Number(column),
    content:
      typeof value === 'number'
        ? { kind: 'number', value }
        : typeof value === 'boolean'
          ? { kind: 'boolean', value }
          : { kind: 'text', value: String(value) },
  }));
}

function makeWorkbook(cells: readonly CellDocument[]): WorkbookDocument {
  return ownDto({
    id: 'forecast-ets-calendar-oracle',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [{ ...emptySheet('one', 'Sheet1'), cells }],
    names: [],
  });
}

describe(`FORECAST.ETS calendar/seasonality oracle (Excel ${forecastEtsOracle.excelVersion} build ${forecastEtsOracle.excelBuild})`, () => {
  const baseCells = cellsFromOracle(forecastEtsOracle.cells as (number | boolean | string)[][]);

  for (const entry of forecastEtsOracle.cases) {
    it(`${entry.expression} matches Excel`, () => {
      const testCell: CellDocument = {
        id: 'test-target',
        row: 1,
        column: 26,
        content: { kind: 'formula', source: entry.expression },
      };
      const result = calculateNative(makeWorkbook([...baseCells, testCell]), { locale: 'en-US' });
      const cache = result.updates.find(u => u.target.row === 1 && u.target.column === 26)?.cache;
      expect(cache?.kind).toBe(entry.kind);
      if (entry.kind === 'number') {
        const expected = Number(entry.value);
        // Step size (STAT type 8) matches to nearest day/fraction; ETS models match to 4 decimal places.
        const isStep = /FORECAST\.ETS\.STAT\([^)]*,\s*8(?:\s*,|\s*\))/iu.test(entry.expression);
        const isSeason = /FORECAST\.ETS\.SEASONALITY\(/iu.test(entry.expression);
        if (isSeason) {
          expect(cache?.value).toBe(expected);
        } else if (isStep) {
          expect(cache?.value).toBeCloseTo(expected, 4);
        } else {
          expect(cache?.value).toBeCloseTo(expected, 4);
        }
      } else {
        expect(cache?.value).toBe(entry.value);
      }
    });
  }
});
