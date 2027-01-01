import { describe, expect, it } from 'vitest';
import {
  collectFieldCollapsibleKeys,
  computePivotOverlays,
  evaluatePivotTable,
  extractPivotCellDrillDown,
  extractPivotRecords,
  queryPivotData,
  resolveActivePivotField,
  resolvePivotCellSortContext,
  resolvePivotHeaderCaptionTarget,
} from '../../src/calculation/pivot-engine';
import { defaultPivotValueLabel, nextPivotName, pivotStyles, type PivotTableDocument } from '../../src/core/pivot';
import { newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function sampleWorkbook(): WorkbookDocument {
  let next = 0;
  const base = newWorkbook(() => `id-${++next}`);
  const sheet = base.sheets[0]!;
  const rows: (readonly (string | number)[])[] = [
    ['Region', 'Category', 'Product', 'Amount'],
    ['East', 'Hardware', 'Laptop', 100],
    ['East', 'Hardware', 'Monitor', 200],
    ['East', 'Software', 'Editor', 50],
    ['West', 'Hardware', 'Laptop', 150],
    ['West', 'Software', 'Suite', 300],
    ['West', 'Software', 'Editor', 100],
  ];
  const cells: CellDocument[] = [];
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r]!.length; c++) {
      const value = rows[r]![c]!;
      cells.push({
        id: `c-${r}-${c}`,
        row: r + 1,
        column: c + 1,
        content: typeof value === 'number' ? { kind: 'number', value } : { kind: 'text', value },
      });
    }
  }
  return {
    ...base,
    sheets: [{ ...sheet, cells }],
  };
}

function makePivot(doc: WorkbookDocument, overrides: Partial<PivotTableDocument> = {}): PivotTableDocument {
  const sheetId = doc.sheets[0]!.id;
  return {
    id: 'pivot-1',
    name: 'PivotTable1',
    source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 7, columns: 4 } },
    target: { sheetId, row: 1, column: 6 },
    filters: [],
    columns: [{ fieldName: 'Region' }],
    rows: [{ fieldName: 'Product' }],
    values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'sum' }],
    reportLayout: 'compact',
    subtotals: 'top',
    grandTotals: { rows: true, columns: true },
    style: 'PivotStyleMedium16',
    styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
    ...overrides,
  };
}

function gridMap(result: ReturnType<typeof evaluatePivotTable>) {
  const map = new Map<string, typeof result.cells[number]>();
  for (const cell of result.cells) map.set(`${cell.rowOffset}:${cell.colOffset}`, cell);
  return map;
}

describe('pivot engine', () => {
  it('computes all 11 Excel aggregations and labels accurately', () => {
    const doc = sampleWorkbook();
    expect(defaultPivotValueLabel('Amount', 'sum')).toBe('Sum of Amount');
    expect(nextPivotName(doc)).toBe('PivotTable1');

    const { fields, records } = extractPivotRecords(doc, {
      kind: 'range', area: { sheetId: doc.sheets[0]!.id, row: 1, column: 1, rows: 7, columns: 4 },
    });
    expect(fields).toEqual(['Region', 'Category', 'Product', 'Amount']);
    expect(records).toHaveLength(6);

    const expected: Record<string, number> = {
      sum: 900,
      count: 6,
      average: 150,
      max: 300,
      min: 50,
      product: 100 * 200 * 50 * 150 * 300 * 100,
      countNumbers: 6,
      varp: ((50 ** 2) * 2 + (0 ** 2) * 0 + (50 ** 2) + (150 ** 2) + (100 ** 2)) / 6,
    };
    const vals = [100, 200, 50, 150, 300, 100];
    const mean = 150;
    const ss = vals.reduce((acc, v) => acc + (v - mean) ** 2, 0);
    expected.varp = ss / 6;
    expected.stdDevp = Math.sqrt(ss / 6);
    expected.var = ss / 5;
    expected.stdDev = Math.sqrt(ss / 5);

    for (const [agg, want] of Object.entries(expected)) {
      const pivot = makePivot(doc, {
        columns: [],
        rows: [],
        grandTotals: { rows: false, columns: true },
        values: [{ id: 'v1', fieldName: 'Amount', aggregation: agg as PivotTableDocument['values'][number]['aggregation'] }],
      });
      const res = evaluatePivotTable(doc, pivot);
      const dataCell = res.cells.find(cell => cell.role === 'data');
      expect(dataCell?.content).toEqual({ kind: 'number', value: expect.closeTo(want, 6) });
    }
  });

  it('evaluates compact layout with Column/Row labels and grand totals', () => {
    const doc = sampleWorkbook();
    const res = evaluatePivotTable(doc, makePivot(doc));
    const grid = gridMap(res);

    expect(grid.get('0:0')?.content).toEqual({ kind: 'text', value: 'Sum of Amount' });
    expect(grid.get('0:1')?.content).toEqual({ kind: 'text', value: 'Column Labels' });
    expect(grid.get('1:0')?.content).toEqual({ kind: 'text', value: 'Row Labels' });
    expect(grid.get('1:1')?.content).toEqual({ kind: 'text', value: 'East' });
    expect(grid.get('1:2')?.content).toEqual({ kind: 'text', value: 'West' });
    expect(grid.get('1:3')?.content).toEqual({ kind: 'text', value: 'Grand Total' });

    // Sorted ascending: Editor, Laptop, Monitor, Suite, Grand Total
    expect(grid.get('2:0')?.content).toEqual({ kind: 'text', value: 'Editor' });
    expect(grid.get('2:1')?.content).toEqual({ kind: 'number', value: 50 });
    expect(grid.get('2:2')?.content).toEqual({ kind: 'number', value: 100 });
    expect(grid.get('2:3')?.content).toEqual({ kind: 'number', value: 150 });

    expect(grid.get('6:0')?.content).toEqual({ kind: 'text', value: 'Grand Total' });
    expect(grid.get('6:1')?.content).toEqual({ kind: 'number', value: 350 });
    expect(grid.get('6:2')?.content).toEqual({ kind: 'number', value: 550 });
    expect(grid.get('6:3')?.content).toEqual({ kind: 'number', value: 900 });
  });

  it('supports hierarchies, subtotals (top/bottom/off), outline/tabular layouts, collapsedKeys, and report filters', () => {
    const doc = sampleWorkbook();
    const multi = makePivot(doc, {
      columns: [],
      rows: [{ fieldName: 'Region' }, { fieldName: 'Category' }],
      filters: [{ fieldName: 'Product', hiddenItems: ['Monitor'] }],
      reportLayout: 'tabular',
      subtotals: 'bottom',
    });
    const res = evaluatePivotTable(doc, multi);
    const texts = res.cells.map(c => c.content.kind === 'text' ? c.content.value : c.content.kind === 'number' ? c.content.value : '');
    expect(texts).toContain('Product');
    expect(texts).toContain('(Multiple Items)');
    expect(texts).toContain('East Total');
    expect(texts).toContain('West Total');
    // Monitor (200) is filtered out -> East = 150, West = 550, Grand Total = 700
    expect(res.cells.find(c => c.role === 'grandTotal' && c.content.kind === 'number')?.content).toEqual({ kind: 'number', value: 700 });

    const collapsed = evaluatePivotTable(doc, { ...multi, collapsedKeys: ['East'] });
    const eastCollapsedTexts = collapsed.cells.map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(eastCollapsedTexts).not.toContain('East Total');
    const eastHeader = collapsed.cells.find(c => c.collapsibleKey === 'East');
    expect(eastHeader?.collapsed).toBe(true);
  });

  it('supports Show Values As calculations and table sources excluding totalRow', () => {
    const doc = sampleWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const withTable: WorkbookDocument = {
      ...doc,
      names: [{
        id: 't1',
        name: 'SalesTable',
        area: { sheetId, row: 1, column: 1, rows: 7, columns: 4 },
        isTable: true,
        design: { style: 'TableStyleMedium2', headerRow: true, totalRow: false, bandedRows: true },
      }],
    };
    const pctPivot = makePivot(withTable, {
      source: { kind: 'table', tableId: 't1' },
      columns: [],
      rows: [{ fieldName: 'Region', sort: { direction: 'desc', byValueFieldId: 'v1' } }],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'sum', showValuesAs: 'percentOfColumnTotal' }],
    });
    const res = evaluatePivotTable(withTable, pctPivot);
    const grid = gridMap(res);
    // West (550) sorted first descending by Amount: 550/900
    expect(grid.get('1:0')?.content).toEqual({ kind: 'text', value: 'West' });
    expect(grid.get('1:1')?.content).toEqual({ kind: 'number', value: expect.closeTo(550 / 900, 6) });
    expect(grid.get('1:1')?.style?.numberFormat).toBe('0.00%');
    expect(grid.get('2:0')?.content).toEqual({ kind: 'text', value: 'East' });
    expect(grid.get('2:1')?.content).toEqual({ kind: 'number', value: expect.closeTo(350 / 900, 6) });
  });

  it('supports Compact indent, Outline repeatLabels/blankRows, and Tabular side-by-side rows', () => {
    const doc = sampleWorkbook();

    const tabular = makePivot(doc, {
      columns: [],
      rows: [{ fieldName: 'Region' }, { fieldName: 'Category' }],
      reportLayout: 'tabular',
      subtotals: 'bottom',
      blankRows: true,
      repeatLabels: true,
    });
    const tabRes = evaluatePivotTable(doc, tabular);
    const tabGrid = gridMap(tabRes);
    // Tabular row 1 starts immediately with East + Hardware on the same row
    expect(tabGrid.get('1:0')?.content).toEqual({ kind: 'text', value: 'East' });
    expect(tabGrid.get('1:1')?.content).toEqual({ kind: 'text', value: 'Hardware' });
    expect(tabGrid.get('1:2')?.content).toEqual({ kind: 'number', value: 300 });
    // Repeat labels keeps East in col 0 on row 2
    expect(tabGrid.get('2:0')?.content).toEqual({ kind: 'text', value: 'East' });
    expect(tabGrid.get('2:1')?.content).toEqual({ kind: 'text', value: 'Software' });
    // Subtotal on row 3, blank separator on row 4, West starts on row 5
    expect(tabGrid.get('3:0')?.content).toEqual({ kind: 'text', value: 'East Total' });
    expect(tabGrid.get('4:0')).toBeUndefined();
    expect(tabGrid.get('5:0')?.content).toEqual({ kind: 'text', value: 'West' });

    const outline = makePivot(doc, {
      columns: [],
      rows: [{ fieldName: 'Region' }, { fieldName: 'Category' }],
      reportLayout: 'outline',
      subtotals: 'off',
      repeatLabels: false,
    });
    const outGrid = gridMap(evaluatePivotTable(doc, outline));
    expect(outGrid.get('1:0')?.content).toEqual({ kind: 'text', value: 'East' });
    expect(outGrid.get('1:1')?.content).toEqual({ kind: 'blank' });
    expect(outGrid.get('1:1')?.style?.fillRgb).toBe('B4C7E7');
    expect(outGrid.get('2:0')?.content).toEqual({ kind: 'text', value: '' });
    expect(outGrid.get('2:1')?.content).toEqual({ kind: 'text', value: 'Hardware' });

    const compact = makePivot(doc, {
      columns: [],
      rows: [{ fieldName: 'Region' }, { fieldName: 'Category' }],
      reportLayout: 'compact',
    });
    const compRes = evaluatePivotTable(doc, compact);
    const eastCell = compRes.cells.find(c => c.content.kind === 'text' && c.content.value === 'East');
    const hardwareCell = compRes.cells.find(c => c.content.kind === 'text' && c.content.value === 'Hardware');
    const grandRowCell = compRes.cells.find(c => c.content.kind === 'text' && c.content.value === 'Grand Total' && c.colOffset === 0);
    expect(eastCell?.style?.alignment).toBe('left');
    expect(eastCell?.style?.indent).toBe(1);
    expect(hardwareCell?.style?.alignment).toBe('left');
    expect(hardwareCell?.style?.indent).toBe(2);
    expect(grandRowCell?.style?.indent).toBeUndefined();
  });

  it('computes interactive overlays and drill-down record buckets', () => {
    const doc = sampleWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const pivot = makePivot(doc, {
      target: { sheetId, row: 1, column: 6 },
      filters: [{ fieldName: 'Category' }],
      columns: [{ fieldName: 'Region' }],
      rows: [{ fieldName: 'Category' }, { fieldName: 'Product' }],
    });
    const withPivot: WorkbookDocument = { ...doc, pivots: [pivot] };

    const overlays = computePivotOverlays(withPivot, sheetId);
    expect(overlays).toHaveLength(1);
    const ov = overlays[0]!;
    expect(ov.toggles.some(t => t.key === 'Hardware' && !t.collapsed && t.level === 0)).toBe(true);
    expect(ov.filters.map(f => f.kind)).toEqual(['reportFilter', 'rowLabel', 'colLabel']);

    const hiddenButtons: WorkbookDocument = {
      ...doc,
      pivots: [{ ...pivot, showButtons: false, showFieldHeaders: false }],
    };
    const suppressed = computePivotOverlays(hiddenButtons, sheetId)[0]!;
    expect(suppressed.toggles).toEqual([]);
    expect(suppressed.filters).toEqual([]);

    // Data area cell drill-down returns matching records; header returns undefined.
    const evaluated = evaluatePivotTable(doc, pivot);
    const headerCell = evaluated.cells.find(c => c.role === 'header')!;
    expect(extractPivotCellDrillDown(doc, pivot, {
      sheetId, row: pivot.target.row + headerCell.rowOffset, column: pivot.target.column + headerCell.colOffset,
    })).toBeUndefined();

    const dataCell = evaluated.cells.find(c => c.role === 'data' && c.content.kind === 'number' && c.content.value === 100)!;
    const drill = extractPivotCellDrillDown(doc, pivot, {
      sheetId, row: pivot.target.row + dataCell.rowOffset, column: pivot.target.column + dataCell.colOffset,
    });
    expect(drill).toBeDefined();
    expect(drill!.fields).toEqual(['Region', 'Category', 'Product', 'Amount']);
    expect(drill!.records).toHaveLength(1);
    expect(drill!.records[0]!.Amount).toBe(100);

    const grandCell = evaluated.cells.find(c => c.role === 'grandTotal' && c.content.kind === 'number' && c.content.value === 900)!;
    const allDrill = extractPivotCellDrillDown(doc, pivot, {
      sheetId, row: pivot.target.row + grandCell.rowOffset, column: pivot.target.column + grandCell.colOffset,
    });
    expect(allDrill?.records).toHaveLength(6);
  });

  it('defaults numeric value fields to General matching Excel and preserves explicit overrides', () => {
    const base = sampleWorkbook();
    const sheet = base.sheets[0]!;
    const formatted: WorkbookDocument = {
      ...base,
      sheets: [{
        ...sheet,
        cells: sheet.cells.map(cell => cell.column === 4 && cell.row > 1
          ? { ...cell, style: { ...cell.style, numberFormat: '$#,##0.00' } }
          : cell),
      }],
    };
    const sumPivot = makePivot(formatted, {
      columns: [],
      rows: [{ fieldName: 'Region' }],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'sum' }],
    });
    const sumRes = evaluatePivotTable(formatted, sumPivot);
    const dataCell = sumRes.cells.find(c => c.role === 'data');
    expect(dataCell?.style?.numberFormat).toBeUndefined();
    expect(sumRes.cells.find(c => c.role === 'grandTotal' && c.content.kind === 'number')?.style?.numberFormat).toBeUndefined();

    // Count aggregations also remain unformatted (General).
    const countPivot = makePivot(formatted, {
      columns: [],
      rows: [{ fieldName: 'Region' }],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'count' }],
    });
    expect(evaluatePivotTable(formatted, countPivot).cells.find(c => c.role === 'data')?.style?.numberFormat).toBeUndefined();

    // Show Values As percent modes still default to 0.00%.
    const pctPivot = makePivot(formatted, {
      columns: [],
      rows: [{ fieldName: 'Region' }],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'sum', showValuesAs: 'percentOfGrandTotal' }],
    });
    expect(evaluatePivotTable(formatted, pctPivot).cells.find(c => c.role === 'data')?.style?.numberFormat).toBe('0.00%');

    // Explicit value field format applies directly, and explicit 'General' clears formatting.
    const overridePivot = makePivot(formatted, {
      columns: [],
      rows: [{ fieldName: 'Region' }],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'sum', numberFormat: '0.0' }],
    });
    expect(evaluatePivotTable(formatted, overridePivot).cells.find(c => c.role === 'data')?.style?.numberFormat).toBe('0.0');

    const generalOverride = makePivot(formatted, {
      columns: [],
      rows: [{ fieldName: 'Region' }],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'sum', numberFormat: 'General' }],
    });
    expect(evaluatePivotTable(formatted, generalOverride).cells.find(c => c.role === 'data')?.style?.numberFormat).toBeUndefined();

    // Numeric axis fields inherit source format or apply explicit PivotAxisField.numberFormat without breaking canonical filtering.
    const axisInherited = evaluatePivotTable(formatted, makePivot(formatted, {
      columns: [],
      rows: [{ fieldName: 'Amount' }],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'count' }],
    }));
    const inheritedLabels = axisInherited.cells.filter(c => c.role === 'rowLabel').map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(inheritedLabels).toContain('$100.00');

    const axisFormatted = evaluatePivotTable(formatted, makePivot(formatted, {
      columns: [],
      rows: [{ fieldName: 'Amount', numberFormat: '$#,##0.00', hiddenItems: ['200'] }],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'count' }],
    }));
    const rowLabels = axisFormatted.cells.filter(c => c.role === 'rowLabel').map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(rowLabels).toContain('$100.00');
    expect(rowLabels).not.toContain('$200.00');
  });

  it('renders emptyCellText on blank data intersections, supports 8 styles, and resolves active fields & collapsible keys', () => {
    const doc = sampleWorkbook();
    const sheetId = doc.sheets[0]!.id;

    // Sparse cross-tab: East has Hardware/Software, Monitor only in East, Suite only in West -> West × Monitor is blank.
    for (const style of pivotStyles) {
      const styled = evaluatePivotTable(doc, makePivot(doc, { style }));
      expect(styled.cells.some(c => c.role === 'header' && c.style?.fillRgb)).toBe(true);
    }

    const sparse = makePivot(doc, {
      emptyCellText: '--',
      filters: [{ fieldName: 'Category' }],
      columns: [{ fieldName: 'Region' }],
      rows: [{ fieldName: 'Category' }, { fieldName: 'Product' }],
    });
    const res = evaluatePivotTable(doc, sparse);
    expect(res.cells.some(c => c.role === 'data' && c.content.kind === 'text' && c.content.value === '--')).toBe(true);

    const keys = collectFieldCollapsibleKeys(doc, sparse, 'Category');
    expect(keys).toEqual(['Hardware', 'Software']);
    expect(collectFieldCollapsibleKeys(doc, sparse, 'Product')).toEqual([]);

    // Active field resolution across filter, column banner, row label, value cell, and outside.
    expect(resolveActivePivotField(doc, sparse, { sheetId, row: 1, column: 6 })?.area).toBe('filters');
    expect(resolveActivePivotField(doc, sparse, { sheetId, row: 3, column: 7 })?.fieldName).toBe('Region');
    expect(resolveActivePivotField(doc, sparse, { sheetId, row: 5, column: 6 })?.canExpandCollapse).toBe(true);
    const activeData = resolveActivePivotField(doc, sparse, { sheetId, row: 5, column: 7 });
    expect(activeData?.area).toBe('values');
    expect(activeData?.displayName).toBe('Sum of Amount');
    expect(resolveActivePivotField(doc, sparse, { sheetId, row: 1, column: 1 })).toBeUndefined();
  });

  it('hides Column Labels and Row Labels banners when showFieldHeaders is false while keeping values and item headers', () => {
    const doc = sampleWorkbook();

    const compactWithCols = evaluatePivotTable(doc, makePivot(doc, {
      columns: [{ fieldName: 'Region' }],
      rows: [{ fieldName: 'Product' }],
      showFieldHeaders: false,
    }));
    const texts = compactWithCols.cells.map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(texts).not.toContain('Column Labels');
    expect(texts).not.toContain('Row Labels');
    expect(compactWithCols.cells.find(c => c.rowOffset === 0 && c.colOffset === 0)?.content).toEqual({ kind: 'text', value: 'Sum of Amount' });
    expect(compactWithCols.cells.find(c => c.rowOffset === 0 && c.colOffset === 1)?.content).toEqual({ kind: 'text', value: 'East' });

    const tabularRowsOnly = evaluatePivotTable(doc, makePivot(doc, {
      columns: [],
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      reportLayout: 'tabular',
      showFieldHeaders: false,
    }));
    const tabTexts = tabularRowsOnly.cells.map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(tabTexts).not.toContain('Region');
    expect(tabularRowsOnly.cells.find(c => c.rowOffset === 0 && c.colOffset === 2)?.content).toEqual({ kind: 'text', value: 'Sum of Amount' });
  });

  it('keeps parent group row headers when subtotals are at bottom and applies rowHeaders fill when enabled', () => {
    const doc = sampleWorkbook();

    for (const reportLayout of ['compact', 'outline'] as const) {
      const bottom = evaluatePivotTable(doc, makePivot(doc, {
        columns: [],
        rows: [{ fieldName: 'Region' }, { fieldName: 'Category' }],
        reportLayout,
        subtotals: 'bottom',
        emptyCellText: '--',
      }));
      const col0 = bottom.cells
        .filter(c => c.colOffset === 0 && c.rowOffset >= 1)
        .sort((a, b) => a.rowOffset - b.rowOffset)
        .map(c => ({ row: c.rowOffset, text: c.content.kind === 'text' ? c.content.value : '', role: c.role, key: c.collapsibleKey }));
      const eastHeader = col0.find(c => c.text === 'East');
      const eastTotal = col0.find(c => c.text === 'East Total');
      const westHeader = col0.find(c => c.text === 'West');
      const westTotal = col0.find(c => c.text === 'West Total');
      expect(eastHeader?.role).toBe('rowLabel');
      expect(eastHeader?.key).toBe('East');
      expect(eastTotal?.role).toBe('subtotal');
      expect(westHeader?.role).toBe('rowLabel');
      expect(westHeader?.key).toBe('West');
      expect(westTotal?.role).toBe('subtotal');
      expect(eastHeader!.row).toBeLessThan(eastTotal!.row);
      expect(eastTotal!.row).toBeLessThan(westHeader!.row);
      expect(westHeader!.row).toBeLessThan(westTotal!.row);
      // Parent header row keeps data cells blank instead of emptyCellText while carrying rowHeaderFill on header
      expect(bottom.cells.some(c => c.rowOffset === eastHeader!.row && c.colOffset > 0 && c.content.kind !== 'blank')).toBe(false);
      expect(bottom.cells.find(c => c.rowOffset === eastHeader!.row && c.colOffset === 0)?.style?.fillRgb).toBe('B4C7E7');
    }

    const multiRowHeaders = evaluatePivotTable(doc, makePivot(doc, {
      columns: [{ fieldName: 'Category' }],
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      subtotals: 'bottom',
      style: 'PivotStyleMedium16',
      styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
    }));
    const eastRow = multiRowHeaders.cells.find(c => c.content.kind === 'text' && c.content.value === 'East')!.rowOffset;
    const leafRow = multiRowHeaders.cells.find(c => c.content.kind === 'text' && c.content.value === 'Laptop')!.rowOffset;
    const med16RowHdrFill = multiRowHeaders.cells.find(c => c.rowOffset === eastRow && c.colOffset === 0)?.style?.fillRgb;
    expect(med16RowHdrFill).toBeDefined();
    expect(multiRowHeaders.cells.find(c => c.rowOffset === eastRow && c.colOffset === 1)?.style?.fillRgb).toBe(med16RowHdrFill);
    expect(multiRowHeaders.cells.find(c => c.rowOffset === leafRow && c.colOffset === 0)?.style?.fillRgb).not.toBe(med16RowHdrFill);

    const multiNoRowHeaders = evaluatePivotTable(doc, makePivot(doc, {
      columns: [{ fieldName: 'Category' }],
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      subtotals: 'bottom',
      style: 'PivotStyleMedium16',
      styleOptions: { rowHeaders: false, columnHeaders: true, bandedRows: false, bandedColumns: false },
    }));
    const noHdrEastRow = multiNoRowHeaders.cells.find(c => c.content.kind === 'text' && c.content.value === 'East')!.rowOffset;
    expect(multiNoRowHeaders.cells.find(c => c.rowOffset === noHdrEastRow && c.colOffset === 0)?.style?.fillRgb).toBe('DAE3F3');
    expect(multiNoRowHeaders.cells.find(c => c.rowOffset === noHdrEastRow && c.colOffset === 1)?.style?.fillRgb).toBe('DAE3F3');

    const withRowHeaders = evaluatePivotTable(doc, makePivot(doc, {
      columns: [],
      rows: [{ fieldName: 'Region' }],
      style: 'PivotStyleMedium16',
      styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
    }));
    const greenRowHeaders = evaluatePivotTable(doc, makePivot(doc, {
      columns: [],
      rows: [{ fieldName: 'Region' }],
      style: 'PivotStyleMedium7',
      styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
    }));
    const noRowHeaders = evaluatePivotTable(doc, makePivot(doc, {
      columns: [],
      rows: [{ fieldName: 'Region' }],
      style: 'PivotStyleMedium16',
      styleOptions: { rowHeaders: false, columnHeaders: true, bandedRows: false, bandedColumns: false },
    }));
    expect(withRowHeaders.cells.find(c => c.role === 'rowLabel')?.style?.fillRgb).toBe(med16RowHdrFill);
    expect(greenRowHeaders.cells.find(c => c.role === 'rowLabel')?.style?.fillRgb).toBeDefined();
    expect(greenRowHeaders.cells.find(c => c.role === 'rowLabel')?.style?.fillRgb).not.toBe(med16RowHdrFill);
    expect(noRowHeaders.cells.find(c => c.role === 'rowLabel')?.style?.fillRgb).not.toBe(med16RowHdrFill);
  });

  it('fills Outline/Tabular banner and total row gaps and keeps parent header row Grand Total consistent with rowHeaders', () => {
    const doc = sampleWorkbook();
    for (const reportLayout of ['outline', 'tabular'] as const) {
      const evalRes = evaluatePivotTable(doc, makePivot(doc, {
        columns: [{ fieldName: 'Region' }],
        rows: [{ fieldName: 'Category' }, { fieldName: 'Product' }],
        reportLayout,
        subtotals: 'bottom',
        grandTotals: { rows: true, columns: true },
        style: 'PivotStyleMedium16',
        styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
      }));
      const grid = gridMap(evalRes);
      const hdrFill = grid.get('0:0')?.style?.fillRgb;
      // Banner row col 1 between Sum of Revenue (0:0) and Column Labels (0:2) has header fill
      expect(grid.get('0:1')?.role).toBe('header');
      expect(grid.get('0:1')?.style?.fillRgb).toBe(hdrFill);
      // Subtotal row fills both label columns (col 0 and col 1) continuously with subtotalFill
      const subRow = evalRes.cells.find(c => c.content.kind === 'text' && c.content.value === 'Hardware Total')!.rowOffset;
      const subFill = grid.get(`${subRow}:0`)?.style?.fillRgb;
      expect(subFill).toBeDefined();
      expect(grid.get(`${subRow}:1`)?.style?.fillRgb).toBe(subFill);
      expect(grid.get(`${subRow}:1`)?.content).toEqual({ kind: 'blank' });
      // Grand Total row fills both label columns (col 0 and col 1) continuously with totalFill
      const gtRow = evalRes.cells.find(c => c.colOffset === 0 && c.role === 'grandTotal')!.rowOffset;
      expect(grid.get(`${gtRow}:0`)?.style?.fillRgb).toBe(hdrFill);
      expect(grid.get(`${gtRow}:1`)?.style?.fillRgb).toBe(hdrFill);
      expect(grid.get(`${gtRow}:1`)?.content).toEqual({ kind: 'blank' });
    }

    // With rowHeaders ON: parent-header-only row extends rowHeaderFill through the Grand Total column cleanly
    const withRowHdrGt = evaluatePivotTable(doc, makePivot(doc, {
      columns: [{ fieldName: 'Region' }],
      rows: [{ fieldName: 'Category' }, { fieldName: 'Product' }],
      reportLayout: 'compact',
      subtotals: 'bottom',
      grandTotals: { rows: true, columns: true },
      style: 'PivotStyleMedium16',
      styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
    }));
    const gtColHdr = withRowHdrGt.cells.find(c => c.role === 'grandTotal' && c.content.kind === 'text' && c.content.value === 'Grand Total')!;
    const hwParentRow = withRowHdrGt.cells.find(c => c.content.kind === 'text' && c.content.value === 'Hardware')!.rowOffset;
    const hwLabelCell = withRowHdrGt.cells.find(c => c.rowOffset === hwParentRow && c.colOffset === 0);
    const hwGrandCellOn = withRowHdrGt.cells.find(c => c.rowOffset === hwParentRow && c.colOffset === gtColHdr.colOffset);
    expect(hwGrandCellOn?.style?.fillRgb).toBe(hwLabelCell?.style?.fillRgb);

    // With rowHeaders OFF: leaf row Grand Total column inherits row plainFill with bold emphasis
    const withoutRowHdrGt = evaluatePivotTable(doc, makePivot(doc, {
      columns: [{ fieldName: 'Region' }],
      rows: [{ fieldName: 'Category' }, { fieldName: 'Product' }],
      reportLayout: 'compact',
      subtotals: 'bottom',
      grandTotals: { rows: true, columns: true },
      style: 'PivotStyleMedium16',
      styleOptions: { rowHeaders: false, columnHeaders: true, bandedRows: false, bandedColumns: false },
    }));
    const noHdrLeafRow = withoutRowHdrGt.cells.find(c => c.content.kind === 'text' && c.content.value === 'Laptop')!.rowOffset;
    const leafDataCell = withoutRowHdrGt.cells.find(c => c.rowOffset === noHdrLeafRow && c.colOffset === 1);
    const leafGrandCell = withoutRowHdrGt.cells.find(c => c.rowOffset === noHdrLeafRow && c.colOffset === gtColHdr.colOffset);
    expect(leafGrandCell?.style?.fillRgb).toBe(leafDataCell?.style?.fillRgb);
    expect(leafGrandCell?.style?.bold).toBe(true);
  });

  it('supports percentOf with baseField/baseItem, case-insensitive grouping, itemOrder, and calendar sorting', () => {
    const base = newWorkbook(() => `p-${Math.random().toString(36).slice(2, 10)}`);
    const sheet = base.sheets[0]!;
    const rows = [
      ['Name', 'Month', 'Orders'],
      ['Croissant', 'Apr', 150],
      ['Bearclaw', 'Apr', 134],
      ['Scone', 'Apr', 135],
      ['SconE', 'May', 122],
      ['SCONE', 'Jun', 243],
      ['Bearclaw', 'May', 184],
      ['Bearclaw', 'Jun', 124],
      ['Danish', 'Apr', 394],
    ];
    const cells = rows.flatMap((row, r) => row.map((val, c) => ({
      id: `c-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof val === 'number'
        ? { kind: 'number' as const, value: val }
        : { kind: 'text' as const, value: val },
    })));
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const pivot = makePivot(doc, {
      source: { kind: 'range', area: { sheetId: sheet.id, row: 1, column: 1, rows: rows.length, columns: 3 } },
      rows: [{ fieldName: 'Name', itemOrder: ['Croissant', 'Bearclaw', 'Danish', 'Scone'] }],
      columns: [{ fieldName: 'Month' }],
      values: [{
        id: 'v-pct',
        fieldName: 'Orders',
        aggregation: 'sum',
        showValuesAs: 'percentOf',
        baseField: 'Name',
        baseItem: 'Bearclaw',
        numberFormat: '0%',
      }],
      grandTotals: { rows: true, columns: true },
    });
    const res = evaluatePivotTable(doc, pivot);
    const cellText = (row: number, col: number) => {
      const c = res.cells.find(item => item.rowOffset === row && item.colOffset === col);
      if (!c) return '';
      if (c.content.kind === 'blank') return '';
      if (c.content.kind === 'number') return `${Math.round(c.content.value * 100)}%`;
      if (c.content.kind === 'text') return c.content.value;
      if (c.cache?.kind === 'error') return c.cache.value;
      return '';
    };

    // Chronological month order: Apr, May, Jun (not Apr, Jun, May)
    expect([cellText(1, 1), cellText(1, 2), cellText(1, 3)]).toEqual(['Apr', 'May', 'Jun']);
    // Preserved itemOrder + case-insensitive grouping merges Scone / SconE / SCONE -> Scone
    expect([cellText(2, 0), cellText(3, 0), cellText(4, 0), cellText(5, 0)]).toEqual([
      'Croissant', 'Bearclaw', 'Danish', 'Scone',
    ]);
    // % Of Bearclaw
    expect(cellText(2, 1)).toBe('112%'); // 150 / 134
    expect(cellText(3, 1)).toBe('100%'); // 134 / 134
    expect(cellText(4, 1)).toBe('294%'); // 394 / 134
    expect(cellText(5, 1)).toBe('101%'); // 135 / 134
    expect(cellText(5, 2)).toBe('66%');  // 122 / 184
    expect(cellText(5, 3)).toBe('196%'); // 243 / 124
    // Grand Total row blanked when baseField is on row axis
    expect(cellText(6, 0)).toBe('Grand Total');
    expect([cellText(6, 1), cellText(6, 2), cellText(6, 3), cellText(6, 4)]).toEqual(['', '', '', '']);
  });

  it('scopes nested percentOf baseItem lookup to the same parent group and matches collapsedKeys/filters case-insensitively', () => {
    const base = newWorkbook(() => `p-${Math.random().toString(36).slice(2, 10)}`);
    const sheet = base.sheets[0]!;
    const rows = [
      ['Month', 'Name', 'Orders'],
      ['Apr', 'Bearclaw', 100],
      ['Apr', 'Croissant', 150],
      ['May', 'Bearclaw', 200],
      ['May', 'Croissant', 250],
    ];
    const cells = rows.flatMap((row, r) => row.map((val, c) => ({
      id: `c-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof val === 'number'
        ? { kind: 'number' as const, value: val }
        : { kind: 'text' as const, value: val },
    })));
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const nested = makePivot(doc, {
      source: { kind: 'range', area: { sheetId: sheet.id, row: 1, column: 1, rows: rows.length, columns: 3 } },
      rows: [],
      columns: [{ fieldName: 'Month', itemOrder: ['Apr', 'May'] }, { fieldName: 'Name', itemOrder: ['Bearclaw', 'Croissant'] }],
      values: [{
        id: 'v-pct',
        fieldName: 'Orders',
        aggregation: 'sum',
        showValuesAs: 'percentOf',
        baseField: 'Name',
        baseItem: 'Bearclaw',
        numberFormat: '0%',
      }],
      grandTotals: { rows: false, columns: false },
    });
    const res = evaluatePivotTable(doc, nested);
    const dataCells = res.cells.filter(c => c.role === 'data').sort((a, b) => a.colOffset - b.colOffset);
    // Apr: Bearclaw=100%, Croissant=150%
    expect(dataCells[0]?.content).toEqual({ kind: 'number', value: 1 });
    expect(dataCells[1]?.content).toEqual({ kind: 'number', value: 1.5 });
    // May: Bearclaw=100% (200/200), Croissant=125% (250/200, NOT 250/100=250%!)
    expect(dataCells[2]?.content).toEqual({ kind: 'number', value: 1 });
    expect(dataCells[3]?.content).toEqual({ kind: 'number', value: 1.25 });

    const collapsedFiltered = makePivot(doc, {
      source: { kind: 'range', area: { sheetId: sheet.id, row: 1, column: 1, rows: rows.length, columns: 3 } },
      rows: [{ fieldName: 'Month' }, { fieldName: 'Name' }],
      columns: [],
      filters: [{ fieldName: 'Name', hiddenItems: ['bearclaw'] }],
      collapsedKeys: ['apr'],
      values: [{ id: 'v-sum', fieldName: 'Orders', aggregation: 'sum' }],
    });
    const cfRes = evaluatePivotTable(doc, collapsedFiltered);
    const rowLabels = cfRes.cells
      .filter(c => c.colOffset === 0 && (c.role === 'rowLabel' || c.role === 'subtotal'))
      .map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(rowLabels).toContain('Apr');
    expect(rowLabels).toContain('May');
    // Apr is collapsed so only 1 Apr row appears (no child Croissant under Apr)
    expect(rowLabels.filter(l => l === 'Croissant').length).toBe(1);
  });

  it('supports custom rowHeaderCaption/colHeaderCaption and outer Values ordering (valuesPosition: 0)', () => {
    const base = newWorkbook(() => `p-${Math.random().toString(36).slice(2, 10)}`);
    const sheet = base.sheets[0]!;
    const rows = [
      ['Name', 'Month', 'Orders', 'Quality'],
      ['Croissant', 'Apr', 150, 60],
      ['Bearclaw', 'Apr', 134, 50],
      ['Croissant', 'May', 250, 70],
      ['Bearclaw', 'May', 184, 80],
    ];
    const cells = rows.flatMap((row, r) => row.map((val, c) => ({
      id: `c-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof val === 'number'
        ? { kind: 'number' as const, value: val }
        : { kind: 'text' as const, value: val },
    })));
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const pivot = makePivot(doc, {
      source: { kind: 'range', area: { sheetId: sheet.id, row: 1, column: 1, rows: rows.length, columns: 4 } },
      rows: [{ fieldName: 'Name', itemOrder: ['Croissant', 'Bearclaw'] }],
      columns: [{ fieldName: 'Month', itemOrder: ['Apr', 'May'] }],
      values: [
        { id: 'v-orders', fieldName: 'Orders', customName: 'Total Orders', aggregation: 'sum' },
        { id: 'v-quality', fieldName: 'Quality', customName: 'Total Quality', aggregation: 'sum' },
      ],
      valuesInRows: true,
      valuesPosition: 0,
      rowHeaderCaption: 'Pastry name',
      colHeaderCaption: 'Months',
      grandTotals: { rows: false, columns: true },
    });
    const res = evaluatePivotTable(doc, pivot);
    const textAt = (r: number, c: number) => {
      const cell = res.cells.find(item => item.rowOffset === r && item.colOffset === c);
      return cell?.content.kind === 'text' ? cell.content.value : '';
    };
    expect(textAt(0, 1)).toBe('Months');
    expect(textAt(1, 0)).toBe('Pastry name');
    // Outer Values groups: Total Orders (Croissant, Bearclaw) then Total Quality (Croissant, Bearclaw)
    expect([textAt(2, 0), textAt(3, 0), textAt(4, 0), textAt(5, 0), textAt(6, 0), textAt(7, 0)]).toEqual([
      'Total Orders', 'Croissant', 'Bearclaw', 'Total Quality', 'Croissant', 'Bearclaw',
    ]);
    const pivotWithExtent: PivotTableDocument = {
      ...pivot,
      extent: { row: pivot.target.row, column: pivot.target.column, rows: res.rows, columns: res.columns },
    };
    const docWithPivot: WorkbookDocument = { ...doc, pivots: [pivotWithExtent] };
    expect(resolvePivotHeaderCaptionTarget(docWithPivot, { sheetId: sheet.id, row: pivot.target.row, column: pivot.target.column + 1 }))
      .toEqual({ pivotId: pivot.id, axis: 'column' });
    expect(resolvePivotHeaderCaptionTarget(docWithPivot, { sheetId: sheet.id, row: pivot.target.row + 1, column: pivot.target.column }))
      .toEqual({ pivotId: pivot.id, axis: 'row' });
    expect(resolvePivotHeaderCaptionTarget(docWithPivot, { sheetId: sheet.id, row: pivot.target.row + 3, column: pivot.target.column }))
      .toBeUndefined();
    expect(queryPivotData(docWithPivot, pivotWithExtent, 'Total Orders', [['Name', 'Croissant'], ['Month', 'Apr']])).toBe(150);
    expect(queryPivotData(docWithPivot, pivotWithExtent, 'Total Quality', [['Name', 'Bearclaw'], ['Month', 'May']])).toBe(80);
  });

  it('sorts rows by a scoped column value including negative numbers and places blanks last', () => {
    let next = 0;
    const base = newWorkbook(() => `s-${++next}`);
    const sheet = base.sheets[0]!;
    const rows: (readonly (string | number)[])[] = [
      ['Name', 'Month', 'Quality'],
      ['Doughnut', 'Apr', 89.99],
      ['Doughnut', 'May', 70.00],
      ['Croissant', 'Apr', 60.20],
      ['Croissant', 'May', 50.42],
      ['Bearclaw', 'Apr', 10.24],
      ['Bearclaw', 'May', 33.33],
      ['Danish', 'Apr', -20.24],
      ['Danish', 'May', 60.00], // Grand Total higher than Scone and Bearclaw
      ['Scone', 'Apr', 0.00],
      ['Scone', 'May', 5.19],
      ['Muffin', 'May', 99.00], // Blank in Apr
    ];
    const cells = rows.flatMap((row, r) => row.map((val, c) => ({
      id: `sc-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof val === 'number'
        ? { kind: 'number' as const, value: val }
        : { kind: 'text' as const, value: val },
    })));
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const area = { sheetId: sheet.id, row: 1, column: 1, rows: rows.length, columns: 3 };

    const makeScopedPivot = (direction: 'asc' | 'desc') => makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{
        fieldName: 'Name',
        sort: {
          direction,
          byValueFieldId: 'v-qual',
          byScope: [{ fieldName: 'Month', itemLabel: 'Apr' }],
        },
      }],
      columns: [{ fieldName: 'Month', itemOrder: ['Apr', 'May'] }],
      values: [{ id: 'v-qual', fieldName: 'Quality', customName: 'Average of Quality', aggregation: 'average' }],
    });

    const rowLabelsOf = (res: ReturnType<typeof evaluatePivotTable>) => res.cells
      .filter(c => c.colOffset === 0 && c.role === 'rowLabel')
      .sort((a, b) => a.rowOffset - b.rowOffset)
      .map(c => c.content.kind === 'text' ? c.content.value : '');

    // Descending by Apr: 89.99, 60.20, 10.24, 0.00, -20.24, (blank) Muffin last
    expect(rowLabelsOf(evaluatePivotTable(doc, makeScopedPivot('desc')))).toEqual([
      'Doughnut', 'Croissant', 'Bearclaw', 'Scone', 'Danish', 'Muffin',
    ]);
    // Ascending by Apr: -20.24, 0.00, 10.24, 60.20, 89.99, (blank) Muffin last
    expect(rowLabelsOf(evaluatePivotTable(doc, makeScopedPivot('asc')))).toEqual([
      'Danish', 'Scone', 'Bearclaw', 'Croissant', 'Doughnut', 'Muffin',
    ]);

    const descPivot = makeScopedPivot('desc');
    // Column B (colOffset 1) is Apr; column D (colOffset 3) is Grand Total
    const aprCtx = resolvePivotCellSortContext(doc, descPivot, {
      sheetId: sheet.id,
      row: descPivot.target.row + 2,
      column: descPivot.target.column + 1,
    });
    expect(aprCtx?.rowFieldName).toBe('Name');
    expect(aprCtx?.colFieldName).toBe('Month');
    expect(aprCtx?.colScope).toEqual([{ fieldName: 'Month', itemLabel: 'Apr' }]);
    expect(aprCtx?.colScopeLabel).toBe('Apr');
    expect(aprCtx?.rowScopeLabel).toBe('Doughnut');
    expect(aprCtx?.valueLabel).toBe('Average of Quality');
    expect(aprCtx?.canSortTopToBottom).toBe(true);
    expect(aprCtx?.canSortLeftToRight).toBe(true);

    const gtCtx = resolvePivotCellSortContext(doc, descPivot, {
      sheetId: sheet.id,
      row: descPivot.target.row + 2,
      column: descPivot.target.column + 3,
    });
    expect(gtCtx?.colScope).toEqual([]);
    expect(gtCtx?.colScopeLabel).toBe('Grand Total');
  });

  it('applies Sprint 6.3 options: mergeLabels, compactIndent, filterLayout, errorCellText, useCustomLists, hideValuesRow, showEmptyLabels', () => {
    const doc = sampleWorkbook();

    // 1. useCustomLists: true (calendar order) vs false (alphabetical order)
    let next = 0;
    const base = newWorkbook(() => `cl-${++next}`);
    const s0 = base.sheets[0]!;
    const monthCells = [
      ['Month', 'Val'],
      ['May', 1],
      ['Apr', 2],
      ['Jun', 3],
    ].flatMap((row, r) => row.map((v, c) => ({
      id: `mc-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof v === 'number' ? { kind: 'number' as const, value: v } : { kind: 'text' as const, value: v },
    })));
    const monthDoc = { ...base, sheets: [{ ...s0, cells: monthCells }] };
    const monthArea = { sheetId: s0.id, row: 1, column: 1, rows: 4, columns: 2 };
    const monthLabels = (useCustomLists: boolean) => evaluatePivotTable(monthDoc, makePivot(monthDoc, {
      source: { kind: 'range', area: monthArea },
      rows: [{ fieldName: 'Month' }],
      values: [{ id: 'vm', fieldName: 'Val', aggregation: 'sum' }],
      useCustomLists,
    })).cells.filter(c => c.colOffset === 0 && c.role === 'rowLabel').map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(monthLabels(true)).toEqual(['Apr', 'May', 'Jun']);
    expect(monthLabels(false)).toEqual(['Apr', 'Jun', 'May']);

    // 2. mergeLabels in outline layout merges repeated outer row labels vertically and centers them
    const mergedRes = evaluatePivotTable(doc, makePivot(doc, {
      rows: [{ fieldName: 'Region' }, { fieldName: 'Category' }],
      reportLayout: 'outline',
      subtotals: 'bottom',
      mergeLabels: true,
    }));
    expect(mergedRes.merges && mergedRes.merges.length > 0).toBe(true);
    const firstMerge = mergedRes.merges![0]!;
    const anchor = mergedRes.cells.find(c => c.rowOffset === firstMerge.rowOffset && c.colOffset === firstMerge.colOffset);
    expect(anchor?.style?.alignment).toBe('center');

    // 3. compactIndent scales indent level in compact layout
    const indentRes = evaluatePivotTable(doc, makePivot(doc, {
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      reportLayout: 'compact',
      showButtons: false,
      compactIndent: 3,
    }));
    const childRow = indentRes.cells.find(c => c.role === 'rowLabel' && c.content.kind === 'text' && c.content.value === 'Laptop');
    expect(childRow?.style?.indent).toBe(3);

    // 4. filterLayout: overThenDown + filterFieldsPerColumn: 2
    const filterRes = evaluatePivotTable(doc, makePivot(doc, {
      filters: [{ fieldName: 'Region' }, { fieldName: 'Category' }, { fieldName: 'Product' }],
      filterLayout: 'overThenDown',
      filterFieldsPerColumn: 2,
    }));
    const filterLabelPos = (name: string) => {
      const cell = filterRes.cells.find(c => c.role === 'filter' && c.content.kind === 'text' && c.content.value === name);
      return cell ? [cell.rowOffset, cell.colOffset] : undefined;
    };
    expect(filterLabelPos('Region')).toEqual([0, 0]);
    expect(filterLabelPos('Category')).toEqual([0, 3]);
    expect(filterLabelPos('Product')).toEqual([1, 0]);

    // 5. showEmptyLabels: false omits row/col items when no values are assigned
    const emptyRes = evaluatePivotTable(doc, makePivot(doc, {
      rows: [{ fieldName: 'Region' }],
      values: [],
      showEmptyLabels: false,
    }));
    expect(emptyRes.cells.some(c => c.role === 'rowLabel')).toBe(false);

    // 6. hideValuesRow suppresses standalone Values banner text
    const hideValRes = evaluatePivotTable(doc, makePivot(doc, {
      rows: [{ fieldName: 'Region' }],
      values: [
        { id: 'v1', fieldName: 'Amount', aggregation: 'sum' },
        { id: 'v2', fieldName: 'Amount', aggregation: 'count' },
      ],
      valuesInRows: true,
      reportLayout: 'tabular',
      hideValuesRow: true,
    }));
    expect(hideValRes.cells.some(c => c.role === 'header' && c.content.kind === 'text' && c.content.value === 'Values')).toBe(false);
  });

  it('produces stable logical formatKey values across sorting and expand/collapse', () => {
    const doc = sampleWorkbook();
    const asc = evaluatePivotTable(doc, makePivot(doc, {
      rows: [{ fieldName: 'Region', sort: { direction: 'asc' } }, { fieldName: 'Product' }],
      values: [{ id: 'v-amt', fieldName: 'Amount', aggregation: 'sum' }],
    }));
    const desc = evaluatePivotTable(doc, makePivot(doc, {
      rows: [{ fieldName: 'Region', sort: { direction: 'desc' } }, { fieldName: 'Product' }],
      values: [{ id: 'v-amt', fieldName: 'Amount', aggregation: 'sum' }],
    }));
    const ascMonitor = asc.cells.find(c => c.role === 'rowLabel' && c.content.kind === 'text' && c.content.value === 'Monitor');
    const descMonitor = desc.cells.find(c => c.role === 'rowLabel' && c.content.kind === 'text' && c.content.value === 'Monitor');
    expect(ascMonitor?.formatKey).toBeDefined();
    expect(descMonitor?.formatKey).toBe(ascMonitor?.formatKey);

    const ascData = asc.cells.find(c => c.rowOffset === ascMonitor!.rowOffset && c.role === 'data');
    const descData = desc.cells.find(c => c.rowOffset === descMonitor!.rowOffset && c.role === 'data');
    expect(ascData?.formatKey).toBeDefined();
    expect(descData?.formatKey).toBe(ascData?.formatKey);
    expect(ascMonitor!.rowOffset).not.toBe(descMonitor!.rowOffset);
  });

  it('fixes pvtHideSubTotals column hierarchy layout, empty-row Values labels, canonical itemOrder casing, and PivotStyleLight16 inner borders', async () => {
    const { resolvePivotStylePalette } = await import('../../src/core/pivot-style');
    expect(resolvePivotStylePalette('PivotStyleLight16').hasInnerGrid).toBeUndefined();

    let next = 0;
    const base = newWorkbook(() => `hs-${++next}`);
    const sheet = base.sheets[0]!;
    const rows: (readonly (string | number)[])[] = [
      ['Month', 'Name', 'Orders', 'Quality'],
      ['Apr', 'Scone', 135, 0],
      ['May', 'SconE', 122, 10],
    ];
    const cells = rows.flatMap((row, r) => row.map((v, c) => ({
      id: `hc-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof v === 'number' ? { kind: 'number' as const, value: v } : { kind: 'text' as const, value: v },
    })));
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const area = { sheetId: sheet.id, row: 1, column: 1, rows: rows.length, columns: 4 };

    const res = evaluatePivotTable(doc, makePivot(doc, {
      source: { kind: 'range', area },
      rows: [],
      columns: [
        { fieldName: 'Month', subtotal: 'none', itemOrder: ['Apr', 'May'] },
        { fieldName: 'Name', itemOrder: ['Scone'] },
      ],
      values: [
        { id: 'v1', fieldName: 'Orders', customName: 'Sum of Orders', aggregation: 'sum' },
        { id: 'v2', fieldName: 'Quality', customName: 'Sum of Quality', aggregation: 'sum' },
      ],
      valuesInRows: true,
      subtotals: 'off',
      grandTotals: { rows: true, columns: true },
    }));

    // 1. No empty parent-header-only columns: Apr sits directly above its first child column (colOffset 1)
    const aprCell = res.cells.find(c => c.role === 'colLabel' && c.content.kind === 'text' && c.content.value === 'Apr');
    const mayCell = res.cells.find(c => c.role === 'colLabel' && c.content.kind === 'text' && c.content.value === 'May');
    expect(aprCell?.colOffset).toBe(1);
    expect(mayCell?.colOffset).toBe(2);

    // 2. Canonical casing from itemOrder: 'SconE' in May renders as 'Scone'
    const childLabels = res.cells
      .filter(c => c.role === 'colLabel' && c.fieldName === 'Name' && c.content.kind === 'text')
      .map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(childLabels).toEqual(['Scone', 'Scone']);

    // 3. Clean 'Values' header and value field names without parentheses or duplicate Grand Total rows
    const col0Texts = res.cells
      .filter(c => c.colOffset === 0 && c.content.kind === 'text')
      .sort((a, b) => a.rowOffset - b.rowOffset)
      .map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(col0Texts).toEqual(['Values', 'Sum of Orders', 'Sum of Quality']);
  });

  it('evaluates labelFilter, valueFilter comparison, and topN (items/percent/sum) filters', () => {
    let next = 0;
    const base = newWorkbook(() => `vf-${++next}`);
    const sheet = base.sheets[0]!;
    const rows: (readonly (string | number)[])[] = [
      ['Product', 'Sales'],
      ['Alpha', 500],
      ['Apricot', 300],
      ['Banana', 150],
      ['Berry', 50],
      ['Cherry', 100],
    ];
    const cells = rows.flatMap((row, r) => row.map((v, c) => ({
      id: `vfc-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof v === 'number' ? { kind: 'number' as const, value: v } : { kind: 'text' as const, value: v },
    })));
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const area = { sheetId: sheet.id, row: 1, column: 1, rows: rows.length, columns: 2 };
    const rowLabelsOf = (p: PivotTableDocument) => evaluatePivotTable(doc, p).cells
      .filter(c => c.colOffset === 0 && c.role === 'rowLabel')
      .sort((a, b) => a.rowOffset - b.rowOffset)
      .map(c => c.content.kind === 'text' ? c.content.value : '');

    // Label filter: beginsWith 'a'
    expect(rowLabelsOf(makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{ fieldName: 'Product', labelFilter: { op: 'beginsWith', value: 'a' } }],
      values: [{ id: 'vs', fieldName: 'Sales', aggregation: 'sum' }],
    }))).toEqual(['Alpha', 'Apricot']);

    // Value comparison filter: > 120
    expect(rowLabelsOf(makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{ fieldName: 'Product', valueFilter: { kind: 'comparison', op: 'greaterThan', valueFieldId: 'vs', value: 120 } }],
      values: [{ id: 'vs', fieldName: 'Sales', aggregation: 'sum' }],
    }))).toEqual(['Alpha', 'Apricot', 'Banana']);

    // Top 2 items sorted descending
    expect(rowLabelsOf(makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{
        fieldName: 'Product',
        sort: { direction: 'desc', byValueFieldId: 'vs' },
        valueFilter: { kind: 'topN', direction: 'top', count: 2, mode: 'items', valueFieldId: 'vs' },
      }],
      values: [{ id: 'vs', fieldName: 'Sales', aggregation: 'sum' }],
    }))).toEqual(['Alpha', 'Apricot']);

    // Bottom 1 item
    expect(rowLabelsOf(makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{
        fieldName: 'Product',
        valueFilter: { kind: 'topN', direction: 'bottom', count: 1, mode: 'items', valueFieldId: 'vs' },
      }],
      values: [{ id: 'vs', fieldName: 'Sales', aggregation: 'sum' }],
    }))).toEqual(['Berry']);

    // Top 70% (total = 1100, target = 770 => Alpha 500 + Apricot 300 = 800)
    expect(rowLabelsOf(makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{
        fieldName: 'Product',
        sort: { direction: 'desc', byValueFieldId: 'vs' },
        valueFilter: { kind: 'topN', direction: 'top', count: 70, mode: 'percent', valueFieldId: 'vs' },
      }],
      values: [{ id: 'vs', fieldName: 'Sales', aggregation: 'sum' }],
    }))).toEqual(['Alpha', 'Apricot']);

    // Top sum 600 (Alpha 500 + Apricot 300)
    expect(rowLabelsOf(makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{
        fieldName: 'Product',
        sort: { direction: 'desc', byValueFieldId: 'vs' },
        valueFilter: { kind: 'topN', direction: 'top', count: 600, mode: 'sum', valueFieldId: 'vs' },
      }],
      values: [{ id: 'vs', fieldName: 'Sales', aggregation: 'sum' }],
    }))).toEqual(['Alpha', 'Apricot']);
  });

  it('evaluates PivotTable calculatedFields over bucket sums including Grand Total ratios and #DIV/0!', () => {
    let next = 0;
    const base = newWorkbook(() => `cf-${++next}`);
    const sheet = base.sheets[0]!;
    const rows: (readonly (string | number)[])[] = [
      ['Region', 'Sales', 'Profit', 'Unit Price'],
      ['East', 100, 20, 10],
      ['East', 300, 80, 15],
      ['West', 200, 10, 20],
      ['Zero', 0, 5, 1],
    ];
    const cells = rows.flatMap((row, r) => row.map((v, c) => ({
      id: `cfc-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof v === 'number' ? { kind: 'number' as const, value: v } : { kind: 'text' as const, value: v },
    })));
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const area = { sheetId: sheet.id, row: 1, column: 1, rows: rows.length, columns: 4 };

    const res = evaluatePivotTable(doc, makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{ fieldName: 'Region', itemOrder: ['East', 'West', 'Zero'] }],
      columns: [],
      calculatedFields: [
        { name: 'Profit%', formula: 'Profit/Sales' },
        { name: 'Markup', formula: "'Unit Price' * 1.1" },
        { name: 'SafeMargin', formula: 'IF(Sales>0, Profit/Sales, 0)' },
      ],
      values: [
        { id: 'v-margin', fieldName: 'Profit%', aggregation: 'sum' },
        { id: 'v-markup', fieldName: 'Markup', aggregation: 'sum' },
        { id: 'v-safe', fieldName: 'SafeMargin', aggregation: 'sum' },
      ],
    }));

    const valAt = (rowLabel: string, colOffset: number) => {
      const r = res.cells.find(c => c.colOffset === 0 && c.content.kind === 'text' && c.content.value === rowLabel)!.rowOffset;
      return res.cells.find(c => c.rowOffset === r && c.colOffset === colOffset);
    };

    // East: Profit=100, Sales=400 => 0.25 (NOT sum of individual ratios!)
    expect(valAt('East', 1)?.content).toEqual({ kind: 'number', value: 0.25 });
    const eastMarkup = valAt('East', 2);
    expect(eastMarkup?.content.kind === 'number' ? eastMarkup.content.value : NaN).toBeCloseTo(27.5, 6);
    // West: Profit=10, Sales=200 => 0.05
    expect(valAt('West', 1)?.content).toEqual({ kind: 'number', value: 0.05 });
    // Zero: Sales=0 => #DIV/0! for Profit%, 0 for SafeMargin
    expect(valAt('Zero', 1)?.cache).toEqual({ kind: 'error', value: '#DIV/0!' });
    expect(valAt('Zero', 3)?.content).toEqual({ kind: 'number', value: 0 });
    // Grand Total: SUM(Profit)=115 / SUM(Sales)=600 => ~0.1916667
    const gt = valAt('Grand Total', 1);
    expect(gt?.content.kind === 'number' ? gt.content.value : NaN).toBeCloseTo(115 / 600, 6);
  });

  it('synthesizes date (Years/Quarters/Months) and numeric range fieldGroups', () => {
    let next = 0;
    const base = newWorkbook(() => `fg-${++next}`);
    const sheet = base.sheets[0]!;
    const rows: (readonly (string | number)[])[] = [
      ['OrderDate', 'Amount'],
      [43831, 100], // 2020-01-01
      [43922, 200], // 2020-04-01
      [44197, 300], // 2021-01-01
    ];
    const cells = rows.flatMap((row, r) => row.map((v, c) => ({
      id: `fgc-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof v === 'number' ? { kind: 'number' as const, value: v } : { kind: 'text' as const, value: v },
      ...(c === 0 && r > 0 && { style: { numberFormat: 'yyyy-mm-dd' } }),
    })));
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const area = { sheetId: sheet.id, row: 1, column: 1, rows: rows.length, columns: 2 };

    // Date grouping: Years + Quarters + Months (in-place on OrderDate)
    const dateRes = evaluatePivotTable(doc, makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{ fieldName: 'Years' }, { fieldName: 'Quarters' }, { fieldName: 'OrderDate' }],
      columns: [],
      fieldGroups: [
        { name: 'Years', baseField: 'OrderDate', groupBy: 'years' },
        { name: 'Quarters', baseField: 'OrderDate', groupBy: 'quarters' },
        { name: 'OrderDate', baseField: 'OrderDate', groupBy: 'months' },
      ],
      values: [{ id: 'va', fieldName: 'Amount', aggregation: 'sum' }],
      reportLayout: 'outline',
    }));
    const dateLabels = dateRes.cells
      .filter(c => (c.role === 'rowLabel' || c.role === 'subtotal') && c.content.kind === 'text')
      .map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(dateLabels).toContain('2020');
    expect(dateLabels).toContain('2021');
    expect(dateLabels).toContain('Qtr1');
    expect(dateLabels).toContain('Qtr2');
    expect(dateLabels).toContain('Jan');
    expect(dateLabels).toContain('Apr');

    // Numeric range grouping: step 150 starting at 0 => 0-150, 150-300, 300-450
    const rangeRes = evaluatePivotTable(doc, makePivot(doc, {
      source: { kind: 'range', area },
      rows: [{ fieldName: 'Amount' }],
      columns: [],
      fieldGroups: [
        { name: 'Amount', baseField: 'Amount', groupBy: 'range', start: 0, end: 500, step: 150 },
      ],
      values: [{ id: 'vc', fieldName: 'Amount', aggregation: 'count' }],
    }));
    const buckets = rangeRes.cells
      .filter(c => c.colOffset === 0 && c.role === 'rowLabel' && c.content.kind === 'text')
      .map(c => c.content.kind === 'text' ? c.content.value : '');
    expect(buckets).toEqual(['0-150', '150-300', '300-450']);
  });

  it('unpivots multiple consolidation range sets across sheets with Page1 filtering', () => {
    let next = 0;
    const base = newWorkbook(() => `mc-${++next}`);
    const sEast = base.sheets[0]!;
    const sWestId = '00000000-0000-4000-8000-000000009999';
    const doc: WorkbookDocument = {
      ...base,
      sheets: [
        {
          ...sEast,
          name: 'East',
          cells: [
            { id: 'e1', row: 1, column: 1, content: { kind: 'text', value: 'Date' } },
            { id: 'e2', row: 1, column: 2, content: { kind: 'text', value: 'Sales' } },
            { id: 'e3', row: 2, column: 1, content: { kind: 'text', value: 'Jan' } },
            { id: 'e4', row: 2, column: 2, content: { kind: 'number', value: 100 } },
          ],
        },
        {
          ...sEast,
          id: sWestId,
          name: 'West',
          cells: [
            { id: 'w1', row: 1, column: 1, content: { kind: 'text', value: 'Date' } },
            { id: 'w2', row: 1, column: 2, content: { kind: 'text', value: 'Sales' } },
            { id: 'w3', row: 2, column: 1, content: { kind: 'text', value: 'Jan' } },
            { id: 'w4', row: 2, column: 2, content: { kind: 'number', value: 250 } },
          ],
        },
      ],
    };
    const source: PivotTableDocument['source'] = {
      kind: 'consolidation',
      pageFieldNames: ['Page1'],
      rangeSets: [
        { area: { sheetId: sEast.id, row: 1, column: 1, rows: 2, columns: 2 }, pageItems: ['Item1'] },
        { area: { sheetId: sWestId, row: 1, column: 1, rows: 2, columns: 2 }, pageItems: ['Item2'] },
      ],
    };
    const allRes = evaluatePivotTable(doc, makePivot(doc, {
      source,
      rows: [{ fieldName: 'Row' }],
      columns: [{ fieldName: 'Column' }],
      values: [{ id: 'vs', fieldName: 'Value', aggregation: 'sum' }],
    }));
    const totalAll = allRes.cells.find(c => c.role === 'grandTotal' && c.content.kind === 'number');
    expect(totalAll?.content).toEqual({ kind: 'number', value: 350 });

    const filteredRes = evaluatePivotTable(doc, makePivot(doc, {
      source,
      rows: [{ fieldName: 'Row' }],
      columns: [{ fieldName: 'Column' }],
      filters: [{ fieldName: 'Page1', hiddenItems: ['Item1'] }],
      values: [{ id: 'vs', fieldName: 'Value', aggregation: 'sum' }],
    }));
    const totalWest = filteredRes.cells.find(c => c.role === 'grandTotal' && c.content.kind === 'number');
    expect(totalWest?.content).toEqual({ kind: 'number', value: 250 });
  });

  it('eliminates IEEE-754 float dust when summing many two-decimal values', () => {
    let n = 0;
    const makeId = () => `id-dust-${++n}`;
    const doc0 = newWorkbook(makeId);
    const sheet = doc0.sheets[0]!;
    const cells: CellDocument[] = [
      { id: 'h1', row: 1, column: 1, content: { kind: 'text', value: 'Segment' } },
      { id: 'h2', row: 1, column: 2, content: { kind: 'text', value: 'Sales' } },
    ];
    // 1000 rows of 0.1 and 0.2 — naive sum drifts to 300.000000000004...
    for (let i = 0; i < 1000; i++) {
      cells.push(
        { id: `r${i}a`, row: i + 2, column: 1, content: { kind: 'text', value: 'Corporate' } },
        { id: `r${i}b`, row: i + 2, column: 2, content: { kind: 'number', value: i % 2 === 0 ? 0.1 : 0.2 } },
      );
    }
    const doc: WorkbookDocument = {
      ...doc0,
      sheets: [{ ...sheet, cells }],
    };
    const res = evaluatePivotTable(doc, makePivot(doc, {
      source: { kind: 'range', area: { sheetId: sheet.id, row: 1, column: 1, rows: 1001, columns: 2 } },
      rows: [{ fieldName: 'Segment' }],
      values: [{ id: 'vs', fieldName: 'Sales', aggregation: 'sum' }],
    }));
    const grandTotal = res.cells.find(c => c.role === 'grandTotal' && c.content.kind === 'number');
    expect(grandTotal?.content).toEqual({ kind: 'number', value: 150 });
  });

  it('renders Excel-style multi-row column headers when Columns has fields and multiple Values', () => {
    let n = 0;
    const base = newWorkbook(() => `mv-${++n}`);
    const sheet = base.sheets[0]!;
    const rows: (readonly (string | number)[])[] = [
      ['Region', 'Category', 'Revenue', 'Discount'],
      ['Czechia', 'Compute', 100, 10],
      ['France', 'Compute', 200, 20],
    ];
    const cells = rows.flatMap((row, r) => row.map((val, c) => ({
      id: `mvc-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof val === 'number'
        ? { kind: 'number' as const, value: val }
        : { kind: 'text' as const, value: val },
    })));
    const doc: WorkbookDocument = { ...base, sheets: [{ ...sheet, cells }] };
    const pivot = makePivot(doc, {
      source: { kind: 'range', area: { sheetId: sheet.id, row: 1, column: 1, rows: 3, columns: 4 } },
      rows: [{ fieldName: 'Category' }],
      columns: [{ fieldName: 'Region' }],
      calculatedFields: [{ name: 'NotDiscounted', formula: 'Revenue + Discount' }],
      values: [
        { id: 'v-rev', fieldName: 'Revenue', aggregation: 'sum' },
        { id: 'v-nd', fieldName: 'NotDiscounted', aggregation: 'sum' },
      ],
    });
    const res = evaluatePivotTable(doc, pivot);
    const textAt = (r: number, c: number) => {
      const cell = res.cells.find(item => item.rowOffset === r && item.colOffset === c);
      return cell?.content.kind === 'text' ? cell.content.value : '';
    };
    // Row 0: Column Labels banner; Col A filled blank header
    expect(textAt(0, 1)).toBe('Column Labels');
    expect(res.cells.find(item => item.rowOffset === 0 && item.colOffset === 0)?.role).toBe('header');
    // Row 1: Region items + Total Sum of ... headers
    expect([1, 2, 3, 4, 5, 6].map(c => textAt(1, c))).toEqual([
      'Czechia', '', 'France', '', 'Total Sum of Revenue', 'Total Sum of NotDiscounted',
    ]);
    // Row 2: Row Labels + value field headers under each region
    expect([0, 1, 2, 3, 4, 5, 6].map(c => textAt(2, c))).toEqual([
      'Row Labels',
      'Sum of Revenue', 'Sum of NotDiscounted',
      'Sum of Revenue', 'Sum of NotDiscounted',
      '', '',
    ]);
    // Verify overlays, active field resolution, and GETPIVOTDATA compatibility
    const pivotWithExtent: PivotTableDocument = {
      ...pivot,
      extent: { row: pivot.target.row, column: pivot.target.column, rows: res.rows, columns: res.columns },
    };
    const docWithPivot: WorkbookDocument = { ...doc, pivots: [pivotWithExtent] };
    const overlays = computePivotOverlays(docWithPivot, sheet.id);
    expect(overlays[0]?.filters.some(f => f.kind === 'colLabel' && f.row === pivot.target.row)).toBe(true);
    expect(overlays[0]?.filters.some(f => f.kind === 'rowLabel' && f.row === pivot.target.row + 2)).toBe(true);
    expect(resolveActivePivotField(docWithPivot, pivotWithExtent, {
      sheetId: sheet.id, row: pivot.target.row + 2, column: pivot.target.column + 2,
    })?.displayName).toBe('Sum of NotDiscounted');
    expect(queryPivotData(docWithPivot, pivotWithExtent, 'Sum of NotDiscounted', [['Category', 'Compute'], ['Region', 'France']])).toBe(220);

    // mergeLabels merges Region header across its two value columns
    const mergedRes = evaluatePivotTable(doc, { ...pivot, mergeLabels: true });
    expect(mergedRes.merges).toContainEqual({ rowOffset: 1, colOffset: 1, rows: 1, columns: 2 });
    expect(mergedRes.merges).toContainEqual({ rowOffset: 1, colOffset: 3, rows: 1, columns: 2 });

    // valuesPosition: 0 (Σ Values outer, Region inner)
    const outerRes = evaluatePivotTable(doc, { ...pivot, valuesPosition: 0 });
    const outerText = (r: number, c: number) => {
      const cell = outerRes.cells.find(item => item.rowOffset === r && item.colOffset === c);
      return cell?.content.kind === 'text' ? cell.content.value : '';
    };
    expect([1, 2, 3, 4, 5, 6].map(c => outerText(1, c))).toEqual([
      'Sum of Revenue', '', 'Sum of NotDiscounted', '', 'Total Sum of Revenue', 'Total Sum of NotDiscounted',
    ]);
    expect([0, 1, 2, 3, 4, 5, 6].map(c => outerText(2, c))).toEqual([
      'Row Labels', 'Czechia', 'France', 'Czechia', 'France', '', '',
    ]);
  });

  it('renders 3 column label rows below Column Labels for 2 column fields + 2 values', () => {
    let n = 0;
    const base = newWorkbook(() => `mv2-${++n}`);
    const sheet = base.sheets[0]!;
    const rows: (readonly (string | number)[])[] = [
      ['Region', 'Year', 'Category', 'Revenue', 'Cost'],
      ['Czechia', '2025', 'Compute', 100, 60],
      ['Czechia', '2026', 'Compute', 150, 80],
    ];
    const cells = rows.flatMap((row, r) => row.map((val, c) => ({
      id: `mv2c-${r}-${c}`,
      row: r + 1,
      column: c + 1,
      content: typeof val === 'number'
        ? { kind: 'number' as const, value: val }
        : { kind: 'text' as const, value: val },
    })));
    const doc: WorkbookDocument = { ...base, sheets: [{ ...sheet, cells }] };
    const pivot = makePivot(doc, {
      source: { kind: 'range', area: { sheetId: sheet.id, row: 1, column: 1, rows: 3, columns: 5 } },
      rows: [{ fieldName: 'Category' }],
      columns: [{ fieldName: 'Region' }, { fieldName: 'Year' }],
      values: [
        { id: 'v-rev', fieldName: 'Revenue', aggregation: 'sum' },
        { id: 'v-cost', fieldName: 'Cost', aggregation: 'sum' },
      ],
    });
    const res = evaluatePivotTable(doc, pivot);
    const textAt = (r: number, c: number) => {
      const cell = res.cells.find(item => item.rowOffset === r && item.colOffset === c);
      return cell?.content.kind === 'text' ? cell.content.value : '';
    };
    expect(textAt(0, 1)).toBe('Column Labels');
    expect(textAt(1, 1)).toBe('Czechia');
    expect(textAt(2, 1)).toBe('2025');
    expect(textAt(3, 0)).toBe('Row Labels');
    expect(textAt(3, 1)).toBe('Sum of Revenue');
    expect(textAt(3, 2)).toBe('Sum of Cost');
  });

  it('renders standalone Values banner row for multiple values in Columns with no column fields unless hideValuesRow is true', () => {
    const doc = sampleWorkbook();
    const shownPivot = makePivot(doc, {
      rows: [{ fieldName: 'Region' }],
      columns: [],
      values: [
        { id: 'v1', fieldName: 'Amount', aggregation: 'sum' },
        { id: 'v2', fieldName: 'Qty', aggregation: 'sum' },
      ],
      hideValuesRow: false,
    });
    const shown = evaluatePivotTable(doc, shownPivot);
    const valBanner = shown.cells.find(c => c.role === 'header' && c.rowOffset === 0 && c.colOffset === 1);
    expect(valBanner?.content).toEqual({ kind: 'text', value: 'Values' });
    const rowHeader = shown.cells.find(c => c.role === 'header' && c.rowOffset === 1 && c.colOffset === 0);
    expect(rowHeader?.content).toEqual({ kind: 'text', value: 'Row Labels' });

    const hidden = evaluatePivotTable(doc, { ...shownPivot, hideValuesRow: true });
    expect(hidden.cells.some(c => c.role === 'header' && c.content.kind === 'text' && c.content.value === 'Values')).toBe(false);
    const rowHeaderHidden = hidden.cells.find(c => c.role === 'header' && c.rowOffset === 0 && c.colOffset === 0);
    expect(rowHeaderHidden?.content).toEqual({ kind: 'text', value: 'Row Labels' });

    // Single value field column header must remain visible even when hideValuesRow is true
    const singleValHidden = evaluatePivotTable(doc, makePivot(doc, {
      rows: [{ fieldName: 'Region' }],
      columns: [],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'sum' }],
      hideValuesRow: true,
    }));
    const singleValHeader = singleValHidden.cells.find(c => c.role === 'header' && c.rowOffset === 0 && c.colOffset === 1);
    expect(singleValHeader?.content).toEqual({ kind: 'text', value: 'Sum of Amount' });
  });

  it('emits contextual tooltip overlays on value cells when showTooltips is enabled and omits them when false', () => {
    const doc = sampleWorkbook();
    const pivot = makePivot(doc, {
      rows: [{ fieldName: 'Region' }],
      columns: [{ fieldName: 'Category' }],
      values: [{ id: 'v1', fieldName: 'Amount', aggregation: 'sum' }],
      showTooltips: true,
    });
    const enabled = computePivotOverlays({ ...doc, pivots: [pivot] }, pivot.target.sheetId)[0]!;
    expect(enabled.tooltips && enabled.tooltips.length > 0).toBe(true);
    const sampleTip = enabled.tooltips!.find(t => t.rowLabel === 'East' && t.colLabel === 'Hardware');
    expect(sampleTip).toBeDefined();
    expect(sampleTip!.title).toBe('Sum of Amount');
    expect(sampleTip!.valueText).toBeTruthy();

    const disabled = computePivotOverlays({ ...doc, pivots: [{ ...pivot, showTooltips: false }] }, pivot.target.sheetId)[0]!;
    expect(disabled.tooltips).toBeUndefined();
  });

  it('materializes single numeric and date Report Filter values as numbers with source numberFormat', () => {
    let next = 0;
    const base = newWorkbook(() => `rf-${++next}`);
    const sheet = base.sheets[0]!;
    const rows: (readonly [string, number, number, number])[] = [
      ['Month', 100, 5.19, 42858],
      ['May', 20, 4.10, 42481],
    ];
    const cells = [
      { id: 'h1', row: 1, column: 1, content: { kind: 'text' as const, value: 'Month' } },
      { id: 'h2', row: 1, column: 2, content: { kind: 'text' as const, value: 'Orders' } },
      { id: 'h3', row: 1, column: 3, content: { kind: 'text' as const, value: 'Quality' } },
      { id: 'h4', row: 1, column: 4, content: { kind: 'text' as const, value: 'BakeDate' } },
      ...rows.flatMap((r, idx) => [
        { id: `r${idx}-1`, row: idx + 2, column: 1, content: { kind: 'text' as const, value: r[0] } },
        { id: `r${idx}-2`, row: idx + 2, column: 2, content: { kind: 'number' as const, value: r[1] } },
        { id: `r${idx}-3`, row: idx + 2, column: 3, content: { kind: 'number' as const, value: r[2] } },
        { id: `r${idx}-4`, row: idx + 2, column: 4, content: { kind: 'number' as const, value: r[3] }, style: { numberFormat: 'm/d/yyyy' } },
      ]),
    ];
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const area = { sheetId: sheet.id, row: 1, column: 1, rows: 3, columns: 4 };

    // Filter using canonical raw keys
    const byRaw = evaluatePivotTable(doc, makePivot(doc, {
      source: { kind: 'range', area },
      filters: [
        { fieldName: 'Quality', hiddenItems: ['4.1'] },
        { fieldName: 'BakeDate', hiddenItems: ['42481'] },
      ],
      rows: [{ fieldName: 'Month' }],
      values: [{ id: 'v1', fieldName: 'Orders', aggregation: 'sum' }],
    }));
    const qualityVal = byRaw.cells.find(c => c.role === 'filter' && c.formatKey === 'filter:Quality:val');
    const bakeDateVal = byRaw.cells.find(c => c.role === 'filter' && c.formatKey === 'filter:BakeDate:val');
    expect(qualityVal?.content).toEqual({ kind: 'number', value: 5.19 });
    expect(bakeDateVal?.content).toEqual({ kind: 'number', value: 42858 });
    expect(bakeDateVal?.style?.numberFormat).toBe('m/d/yyyy');

    // Filter using formatted date string also matches
    const byFormatted = evaluatePivotTable(doc, makePivot(doc, {
      source: { kind: 'range', area },
      filters: [
        { fieldName: 'BakeDate', hiddenItems: ['4/21/2016'] },
      ],
      rows: [{ fieldName: 'Month' }],
      values: [{ id: 'v1', fieldName: 'Orders', aggregation: 'sum' }],
    }));
    const bakeDateFmtVal = byFormatted.cells.find(c => c.role === 'filter' && c.formatKey === 'filter:BakeDate:val');
    expect(bakeDateFmtVal?.content).toEqual({ kind: 'number', value: 42858 });
    expect(bakeDateFmtVal?.style?.numberFormat).toBe('m/d/yyyy');
  });

  it('keeps Timeline date detection, bounds, and filtering working when the date field is grouped in-place by month', async () => {
    const { detectPivotDateFields, extractTimelineDateBounds } = await import('../../src/calculation/pivot-engine');
    let next = 0;
    const base = newWorkbook(() => `tl-${++next}`);
    const sheet = base.sheets[0]!;
    const cells = [
      { id: 'h1', row: 1, column: 1, content: { kind: 'text' as const, value: 'Date' } },
      { id: 'h2', row: 1, column: 2, content: { kind: 'text' as const, value: 'Revenue' } },
      { id: 'r1-1', row: 2, column: 1, content: { kind: 'number' as const, value: 45658 }, style: { numberFormat: 'yyyy-mm-dd' } }, // 2025-01-01
      { id: 'r1-2', row: 2, column: 2, content: { kind: 'number' as const, value: 100 } },
      { id: 'r2-1', row: 3, column: 1, content: { kind: 'number' as const, value: 45717 }, style: { numberFormat: 'yyyy-mm-dd' } }, // 2025-03-01
      { id: 'r2-2', row: 3, column: 2, content: { kind: 'number' as const, value: 250 } },
    ];
    const pivot = makePivot(base, {
      id: 'pvt-tl',
      source: { kind: 'range', area: { sheetId: sheet.id, row: 1, column: 1, rows: 3, columns: 2 } },
      columns: [{ fieldName: 'Date' }],
      fieldGroups: [{ name: 'Date', baseField: 'Date', groupBy: 'months' }],
      values: [{ id: 'v1', fieldName: 'Revenue', aggregation: 'sum' }],
    });
    const doc = {
      ...base,
      sheets: [{ ...sheet, cells }],
      pivots: [pivot],
      timelines: [{
        id: 'tl-1',
        name: 'Timeline 1',
        sheetId: sheet.id,
        caption: 'Date',
        fieldName: 'Date',
        pivotIds: ['pvt-tl'],
        anchor: { sheetId: sheet.id, row: 1, column: 5, width: 320, height: 140 },
        level: 'months' as const,
        style: 'TimeSlicerStyleLight1' as const,
        showHeader: true,
        showSelectionLabel: true,
        showTimeLevel: true,
        showScrollbar: true,
        startDate: '2025-01-01',
        endDate: '2025-01-31',
      }],
    };

    expect(detectPivotDateFields(doc, pivot)).toEqual(['Date']);
    const bounds = extractTimelineDateBounds(doc, ['pvt-tl'], 'Date');
    expect(bounds?.minDate).toBe('2025-01-01');
    expect(bounds?.maxDate).toBe('2025-03-01');

    const res = evaluatePivotTable(doc, pivot);
    const grandTotal = res.cells.find(c => c.role === 'grandTotal' && c.content.kind === 'number');
    expect(grandTotal?.content).toEqual({ kind: 'number', value: 100 });
  });
});
