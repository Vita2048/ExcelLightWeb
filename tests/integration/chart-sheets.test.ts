import { existsSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createChart, moveChartToNewChartSheet, moveChartToSheet, nextChartSheetName } from '../../src/application/chart-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { calculateNative } from '../../src/calculation/native-calculator';
import { resolveChartData } from '../../src/charts/chart-data';
import { computeChartLayout } from '../../src/charts/layout/advanced-layout';
import { formatNumber } from '../../src/core/formats/cell-format';
import { buildPrintJobPages } from '../../src/features/page-layout/print-renderer';
import { isChartSheet, newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { readProbeParts } from '../../src/persistence/bounded-zip';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function makeSeededSession(makeId: () => string) {
  const base = newWorkbook(makeId);
  const sheetId = base.sheets[0]!.id;
  const doc: WorkbookDocument = {
    ...base,
    sheets: [{
      ...base.sheets[0]!,
      name: 'Data',
      cells: [
        { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Quarter' } },
        { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Sales' } },
        { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Q1' } },
        { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 120 } },
        { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'Q2' } },
        { id: makeId(), row: 3, column: 2, content: { kind: 'number', value: 180 } },
      ],
    }],
  };
  const session = new WorkbookSession(doc, { makeId });
  const chartCmd = createChart(session.capture(), {
    chartType: 'clusteredColumn',
    source: { kind: 'range', formula: '=Data!$A$1:$B$3' },
    placement: { sheetId, row: 2, column: 4, width: 480, height: 300 },
  }, makeId);
  session.execute(chartCmd);
  return { session, dataSheetId: sheetId, chartId: session.active.charts![0]!.id };
}

async function partsOf(blob: Blob): Promise<ReadonlyMap<string, string>> {
  const raw = await readProbeParts(blob);
  return new Map([...raw].map(([name, bytes]) => [name, new TextDecoder().decode(bytes)]));
}

describe('Chart sheets: commands & validation', () => {
  it('moves a chart to a new chart sheet to the left, supports undo/redo, and removes empty chart sheet when moved back', () => {
    const makeId = makeGuidFactory();
    const { session, dataSheetId, chartId } = makeSeededSession(makeId);

    expect(nextChartSheetName(session.active.sheets)).toBe('Chart1');

    const basis1 = session.capture();
    const moved = moveChartToNewChartSheet(basis1, chartId, 'SalesChart', makeId);
    session.execute(moved.command);

    expect(session.active.sheets.map(s => s.name)).toEqual(['SalesChart', 'Data']);
    const chartSheet = session.active.sheets[0]!;
    expect(isChartSheet(chartSheet)).toBe(true);
    expect(chartSheet.cells).toHaveLength(0);
    expect(session.active.charts![0]!.placement.sheetId).toBe(chartSheet.id);
    expect(session.active.charts![0]!.placement.mode).toBe('freeFloating');
    expect(() => validateWorkbook(session.active)).not.toThrow();

    // Moving back to a worksheet removes the now-empty chart sheet
    const basis2 = session.capture();
    session.execute(moveChartToSheet(basis2, chartId, dataSheetId));
    expect(session.active.sheets.map(s => s.name)).toEqual(['Data']);
    expect(session.active.charts![0]!.placement.sheetId).toBe(dataSheetId);

    // Undo restores the chart sheet and chart placement
    expect(session.undo()).toBe(true);
    expect(session.active.sheets.map(s => s.name)).toEqual(['SalesChart', 'Data']);
    expect(session.active.charts![0]!.placement.sheetId).toBe(moved.sheetId);

    // Undo again returns to initial worksheet-only workbook
    expect(session.undo()).toBe(true);
    expect(session.active.sheets.map(s => s.name)).toEqual(['Data']);
  });

  it('rejects invalid/duplicate chart sheet names and chart-sheet destinations for Object in', () => {
    const makeId = makeGuidFactory();
    const { session, chartId } = makeSeededSession(makeId);

    expect(() => moveChartToNewChartSheet(session.capture(), chartId, '   ', makeId)).toThrow();
    expect(() => moveChartToNewChartSheet(session.capture(), chartId, 'Data', makeId)).toThrow();
    expect(() => moveChartToNewChartSheet(session.capture(), chartId, 'Bad/Name', makeId)).toThrow();

    const moved = moveChartToNewChartSheet(session.capture(), chartId, 'Chart1', makeId);
    session.execute(moved.command);
    expect(() => moveChartToSheet(session.capture(), chartId, moved.sheetId)).toThrow(/worksheet/i);
  });

  it('round-trips a chart sheet through native .exlt v1 persistence', async () => {
    const makeId = makeGuidFactory();
    const { session, chartId } = makeSeededSession(makeId);
    const moved = moveChartToNewChartSheet(session.capture(), chartId, 'Chart1', makeId);
    session.execute(moved.command);

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.sheets.map(s => s.name)).toEqual(['Chart1', 'Data']);
    expect(isChartSheet(loaded.sheets[0]!)).toBe(true);
    expect(loaded.charts).toHaveLength(1);
    expect(loaded.charts![0]!.placement.sheetId).toBe(loaded.sheets[0]!.id);
  });
});

describe('Chart sheets: XLSX round-trip & real POI fixtures', () => {
  it('exports native xl/chartsheets/ XML with absoluteAnchor and re-imports cleanly with zero warnings', async () => {
    const makeId = makeGuidFactory();
    const { session, chartId } = makeSeededSession(makeId);
    const moved = moveChartToNewChartSheet(session.capture(), chartId, 'Chart1', makeId);
    session.execute(moved.command);

    const exported = await writeXlsx(session.active);
    const parts = await partsOf(exported.blob);

    expect(parts.get('[Content_Types].xml')).toContain('PartName="/xl/chartsheets/sheet1.xml"');
    expect(parts.get('[Content_Types].xml')).toContain('chartsheet+xml');
    expect(parts.get('xl/_rels/workbook.xml.rels')).toContain('relationships/chartsheet');
    expect(parts.get('xl/_rels/workbook.xml.rels')).toContain('Target="chartsheets/sheet1.xml"');
    expect(parts.get('xl/chartsheets/sheet1.xml')).toContain('<chartsheet');
    expect(parts.get('xl/chartsheets/_rels/sheet1.xml.rels')).toContain('../drawings/drawing1.xml');
    expect(parts.get('xl/drawings/drawing1.xml')).toContain('<xdr:absoluteAnchor>');

    const reimported = await importXlsx(exported.blob, { makeId });
    expect(reimported.document.sheets.map(s => s.name)).toEqual(['Chart1', 'Data']);
    expect(isChartSheet(reimported.document.sheets[0]!)).toBe(true);
    expect(reimported.document.charts).toHaveLength(1);
    expect(reimported.document.charts![0]!.placement.sheetId).toBe(reimported.document.sheets[0]!.id);
    expect(reimported.report.issues).toHaveLength(0);
  });

  const poiDir = 'C:\\Temp\\Excel tests\\Grok\\fixtures_apache_poi';
  const poiCases = [
    { file: 'poi_47813.xlsx', chartSheetName: 'Chart', expectedSheets: ['Numbers', 'Chart', 'SomeJunk'] },
    { file: 'poi_SimpleScatterChart.xlsx', chartSheetName: 'Chart1', expectedSheets: ['Sheet1', 'Chart1'] },
    { file: 'poi_WithChartSheet.xlsx', chartSheetName: 'Chart2', expectedSheets: ['Sheet1', 'Sheet6', 'Sheet5', 'Sheet4', 'Sheet3', 'Sheet2', 'Chart2'] },
  ];

  for (const tc of poiCases) {
    const fullPath = `${poiDir}\\${tc.file}`;
    it.skipIf(!existsSync(fullPath))(`imports real POI chart sheet fixture ${tc.file}`, async () => {
      const bytes = readFileSync(fullPath);
      const blob = new Blob([bytes]);
      const result = await importXlsx(blob, { makeId: makeGuidFactory() });

      expect(result.document.sheets.map(s => s.name)).toEqual(tc.expectedSheets);
      const cs = result.document.sheets.find(s => s.name === tc.chartSheetName);
      expect(cs).toBeDefined();
      expect(isChartSheet(cs!)).toBe(true);
      expect(cs!.cells).toHaveLength(0);
      expect((result.document.charts ?? []).some(c => c.placement.sheetId === cs!.id)).toBe(true);
      expect(result.report.issues.some(item => item.code === 'charts')).toBe(false);
      if (tc.file === 'poi_47813.xlsx') {
        expect(result.report.issues).toHaveLength(0);
        expect(result.document.dateSystem).toBe('1904');
        expect(cs!.pageSetup?.orientation).toBe('landscape');
        expect(cs!.pageSetup?.zoomScale).toBeUndefined();
        const chart = (result.document.charts ?? []).find(c => c.placement.sheetId === cs!.id)!;
        expect(chart.series.map(s => s.colorIndex)).toEqual([1, 2]);
      }
      if (tc.file === 'poi_SimpleScatterChart.xlsx') {
        const charts = result.document.charts ?? [];
        expect(charts.length).toBe(2);
        for (const ch of charts) {
          expect(ch.chartType).toBe('scatter');
          expect(ch.elements.title?.show).toBe(true);
          expect(resolveChartData(result.document, ch).title).toBe('Y');
        }
      }
      if (tc.file === 'poi_WithChartSheet.xlsx') {
        expect(result.report.issues.some(item => item.code === 'pivots')).toBe(false);
        const chart = (result.document.charts ?? []).find(c => c.placement.sheetId === cs!.id)!;
        expect(chart.source.kind).toBe('pivot');
        expect(chart.series).toHaveLength(1);
        expect(chart.series[0]!.fillRgb).toBe('#9999FF');
        const resolved = resolveChartData(result.document, chart);
        expect(resolved.title).toBe('Total');
        expect(resolved.series[0]!.name).toBe('Total');
        expect(resolved.categories).toEqual([
          '2005 Sum of Cost',
          '2005 Sum of Revenue',
          '2006 Sum of Cost',
          '2006 Sum of Revenue',
          '2007 Sum of Cost',
          '2007 Sum of Revenue',
        ]);
        expect(resolved.categoryLevels).toEqual([
          ['Sum of Cost', 'Sum of Revenue', 'Sum of Cost', 'Sum of Revenue', 'Sum of Cost', 'Sum of Revenue'],
          ['2005', '2005', '2006', '2006', '2007', '2007'],
        ]);
        const layout = computeChartLayout(resolved, chart, 900, 500);
        expect(layout.xAxis?.groupDividers?.length).toBeGreaterThanOrEqual(4);
        const tickLabels = layout.xAxis?.ticks.map(t => t.label) ?? [];
        expect(tickLabels).toEqual(expect.arrayContaining(['2005', '2006', '2007', 'Sum of Cost', 'Sum of Revenue']));
        expect(resolved.series[0]!.points).toHaveLength(6);
        const maxVal = Math.max(...resolved.series[0]!.points.map(p => p.value ?? 0));
        expect(maxVal).toBeLessThan(30_000_000);
      }
    });
  }

  it('evaluates and formats dates natively in the 1904 date system and round-trips through XLSX', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc1904: WorkbookDocument = {
      ...base,
      dateSystem: '1904',
      sheets: [{
        ...base.sheets[0]!,
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'formula', source: '=DATE(2026,1,1)' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'formula', source: '=YEAR(0)' } },
          { id: makeId(), row: 1, column: 3, content: { kind: 'formula', source: '=MONTH(0)' } },
          { id: makeId(), row: 1, column: 4, content: { kind: 'formula', source: '=DAY(0)' } },
          { id: makeId(), row: 1, column: 5, content: { kind: 'formula', source: '=TEXT(1.5,"yyyy-mm-dd hh:mm")' } },
        ],
      }],
    };
    const calc = calculateNative(doc1904, { locale: 'en-US' });
    const get = (col: number) =>
      calc.updates.find(u => u.target.sheetId === sheetId && u.target.row === 1 && u.target.column === col)?.cache;
    expect(get(1)).toEqual({ kind: 'number', value: 44561 });
    expect(get(2)).toEqual({ kind: 'number', value: 1904 });
    expect(get(3)).toEqual({ kind: 'number', value: 1 });
    expect(get(4)).toEqual({ kind: 'number', value: 1 });
    expect(get(5)).toEqual({ kind: 'text', value: '1904-01-02 12:00' });
    expect(formatNumber(1.5, '[$-405]dd.mm.yyyy', 'en-US', '1904').text).toBe('02.01.1904');
    expect(formatNumber(1.5, 'yyyy-mm-dd hh:mm', 'en-US', '1904').text).toBe('1904-01-02 12:00');

    const exported = await writeXlsx(doc1904);
    const parts = await partsOf(exported.blob);
    expect(parts.get('xl/workbook.xml')).toContain('date1904="1"');
    const reimported = await importXlsx(exported.blob, { makeId });
    expect(reimported.document.dateSystem).toBe('1904');
    expect(reimported.report.issues).toHaveLength(0);
  });

  it('paginates any chart sheet to exactly 1 landscape page by default (or portrait when overridden)', () => {
    const makeId = makeGuidFactory();
    const { session, chartId } = makeSeededSession(makeId);
    const moved = moveChartToNewChartSheet(session.capture(), chartId, 'Chart1', makeId);
    session.execute(moved.command);

    const pagesLandscape = buildPrintJobPages(session.active, moved.sheetId, 'activeSheet');
    expect(pagesLandscape).toHaveLength(1);
    expect(pagesLandscape[0]!.pagination.paperWidthPx).toBeGreaterThan(pagesLandscape[0]!.pagination.paperHeightPx);

    const pagesPortrait = buildPrintJobPages(session.active, moved.sheetId, 'activeSheet', {
      setupOverride: { orientation: 'portrait' },
    });
    expect(pagesPortrait).toHaveLength(1);
    expect(pagesPortrait[0]!.pagination.paperHeightPx).toBeGreaterThan(pagesPortrait[0]!.pagination.paperWidthPx);
  });

  it('uses proportional non-overlapping bar widths on high-density clustered column charts', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const count = 720;
    const cells: WorkbookDocument['sheets'][0]['cells'][number][] = [
      { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Angle' } },
      { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Sine' } },
      { id: makeId(), row: 1, column: 3, content: { kind: 'text', value: 'Cosine' } },
    ];
    for (let i = 1; i <= count; i += 1) {
      cells.push(
        { id: makeId(), row: i + 1, column: 1, content: { kind: 'text', value: String(i) } },
        { id: makeId(), row: i + 1, column: 2, content: { kind: 'number', value: Math.sin((i * Math.PI) / 180) } },
        { id: makeId(), row: i + 1, column: 3, content: { kind: 'number', value: Math.cos((i * Math.PI) / 180) } },
      );
    }
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{ ...base.sheets[0]!, name: 'Numbers', cells }],
    };
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createChart(session.capture(), {
      chartType: 'clusteredColumn',
      source: { kind: 'range', formula: '=Numbers!$A$1:$C$721' },
      placement: { sheetId, row: 1, column: 5, width: 900, height: 500 },
    }, makeId));
    const chart = session.active.charts![0]!;
    const layout = computeChartLayout(resolveChartData(session.active, chart), chart, 900, 500);
    const bandW = layout.plotArea.width / count;
    expect(layout.bars.length).toBe(count * 2);
    expect(layout.bars[0]!.width).toBeLessThanOrEqual(bandW / 2);
    expect(layout.bars[0]!.width).toBeGreaterThanOrEqual(0.25);
  });
});
