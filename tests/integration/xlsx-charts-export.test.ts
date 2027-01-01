import { describe, expect, it } from 'vitest';
import { defaultChartElements, type ChartDocument } from '../../src/core/chart';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';
import { exchangeCodes, importXlsx, inspectXlsxExport, writeXlsx } from '../../src/persistence/xlsx';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

async function partsOf(blob: Blob): Promise<ReadonlyMap<string, string>> {
  const raw = await readProbeParts(blob);
  return new Map([...raw].map(([name, bytes]) => [name, new TextDecoder().decode(bytes)]));
}

function baseDocWithData(makeId: () => string): WorkbookDocument {
  const base = newWorkbook(makeId);
  return {
    ...base,
    sheets: [{
      ...base.sheets[0]!,
      name: 'Data',
      cells: [
        { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Month' } },
        { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Revenue' } },
        { id: makeId(), row: 1, column: 3, content: { kind: 'text', value: 'Margin' } },
        { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Jan' } },
        { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 100 } },
        { id: makeId(), row: 2, column: 3, content: { kind: 'number', value: 0.25 } },
        { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'Feb' } },
        { id: makeId(), row: 3, column: 2, content: { kind: 'number', value: 150 } },
        { id: makeId(), row: 3, column: 3, content: { kind: 'number', value: 0.30 } },
        { id: makeId(), row: 4, column: 1, content: { kind: 'text', value: 'Mar' } },
        { id: makeId(), row: 4, column: 2, content: { kind: 'number', value: 180 } },
        { id: makeId(), row: 4, column: 3, content: { kind: 'number', value: 0.35 } },
      ],
    }],
  };
}

describe('XLSX export parity: Live 2D Charts', () => {
  it('round-trips a column chart with cached values, title, legend, data labels, trendline, and error bars', async () => {
    const makeId = makeGuidFactory();
    const base = baseDocWithData(makeId);
    const sheetId = base.sheets[0]!.id;
    const chart: ChartDocument = {
      id: makeId(),
      name: 'Revenue Chart',
      chartType: 'clusteredColumn',
      placement: { sheetId, row: 2, column: 5, offsetX: 10, offsetY: 8, width: 520, height: 320 },
      source: { kind: 'range', formula: '=Data!$A$1:$B$4' },
      seriesBy: 'columns',
      series: [{
        id: makeId(),
        nameRef: '=Data!$B$1',
        categoriesRef: '=Data!$A$2:$A$4',
        valuesRef: '=Data!$B$2:$B$4',
        fillRgb: '#4472C4',
        dataLabels: { show: true, position: 'outsideEnd', showValue: true },
        trendlines: [{ id: makeId(), type: 'linear', displayEquation: true, displayRSquared: true }],
        errorBars: { direction: 'both', type: 'percentage', value: 10, cap: true },
      }],
      elements: {
        ...defaultChartElements('clusteredColumn'),
        title: { show: true, text: 'Quarterly Revenue' },
        legend: { show: true, position: 'top' },
        gridlines: { primaryMajorHorizontal: true, primaryMinorHorizontal: false, primaryMajorVertical: false, primaryMinorVertical: false },
      },
      hiddenEmptyMode: 'gaps',
      showHiddenCells: false,
      styleId: 1,
      paletteId: 'colorful-1',
    };

    const { blob, report } = await writeXlsx({ ...base, charts: [chart] });
    expect(report.has(exchangeCodes.charts)).toBe(false);
    const parts = await partsOf(blob);

    expect(parts.get('[Content_Types].xml')).toContain('PartName="/xl/charts/chart1.xml"');
    expect(parts.get('[Content_Types].xml')).toContain('PartName="/xl/drawings/drawing1.xml"');
    const chartXml = parts.get('xl/charts/chart1.xml')!;
    expect(chartXml).toContain('<c:barChart>');
    expect(chartXml).toContain('<c:strCache>');
    expect(chartXml).toContain('<c:v>Jan</c:v>');
    expect(chartXml).toContain('<c:numCache>');
    expect(chartXml).toContain('<c:v>150</c:v>');
    expect(chartXml).toContain('Quarterly Revenue');
    expect(chartXml).toContain('<c:trendline>');
    expect(chartXml).toContain('<c:errBars>');

    const reimported = await importXlsx(blob, { makeId });
    expect(reimported.report.has(exchangeCodes.charts)).toBe(false);
    expect(reimported.document.charts).toHaveLength(1);
    const got = reimported.document.charts![0]!;
    expect(got.chartType).toBe('clusteredColumn');
    expect(got.elements.title?.text).toBe('Quarterly Revenue');
    expect(got.elements.legend).toEqual({ show: true, position: 'top' });
    expect(got.series[0]?.nameRef).toBe('=Data!$B$1');
    expect(got.series[0]?.categoriesRef).toBe('=Data!$A$2:$A$4');
    expect(got.series[0]?.valuesRef).toBe('=Data!$B$2:$B$4');
    expect(got.series[0]?.fillRgb).toBe('#4472C4');
    expect(got.series[0]?.dataLabels).toMatchObject({ show: true, position: 'outsideEnd', showValue: true });
    expect(got.series[0]?.trendlines?.[0]).toMatchObject({ type: 'linear', displayEquation: true, displayRSquared: true });
    expect(got.series[0]?.errorBars).toMatchObject({ direction: 'both', type: 'percentage', value: 10, cap: true });
  });

  it('round-trips a combo chart with secondary axis alongside a drawing shape in one drawing part', async () => {
    const makeId = makeGuidFactory();
    const base = baseDocWithData(makeId);
    const sheetId = base.sheets[0]!.id;
    const combo: ChartDocument = {
      id: makeId(),
      name: 'Combo Chart',
      chartType: 'combo',
      placement: { sheetId, row: 2, column: 5, offsetX: 0, offsetY: 0, width: 480, height: 300 },
      source: { kind: 'range', formula: '=Data!$A$1:$C$4' },
      seriesBy: 'columns',
      series: [
        {
          id: makeId(),
          nameRef: '=Data!$B$1',
          categoriesRef: '=Data!$A$2:$A$4',
          valuesRef: '=Data!$B$2:$B$4',
          chartType: 'clusteredColumn',
        },
        {
          id: makeId(),
          nameRef: '=Data!$C$1',
          categoriesRef: '=Data!$A$2:$A$4',
          valuesRef: '=Data!$C$2:$C$4',
          chartType: 'lineMarkers',
          secondaryAxis: true,
        },
      ],
      elements: defaultChartElements('combo'),
      hiddenEmptyMode: 'gaps',
      showHiddenCells: false,
      styleId: 1,
      paletteId: 'colorful-1',
    };

    const doc: WorkbookDocument = {
      ...base,
      charts: [combo],
      drawings: [{
        id: makeId(),
        kind: 'shape',
        name: 'Banner',
        preset: 'rect',
        placement: { sheetId, row: 1, column: 6, offsetX: 0, offsetY: 0, width: 160, height: 48 },
        fill: { kind: 'solid', colorRgb: '2F5597' },
      }],
    };

    const { blob, report } = await writeXlsx(doc);
    expect(report.has(exchangeCodes.charts)).toBe(false);
    expect(report.has(exchangeCodes.drawings)).toBe(false);
    const parts = await partsOf(blob);
    expect(parts.has('xl/drawings/drawing1.xml')).toBe(true);
    expect(parts.has('xl/drawings/drawing2.xml')).toBe(false);
    expect(parts.get('xl/drawings/drawing1.xml')).toContain('<xdr:sp>');
    expect(parts.get('xl/drawings/drawing1.xml')).toContain('<xdr:graphicFrame');

    const reimported = await importXlsx(blob, { makeId });
    expect(reimported.report.has(exchangeCodes.charts)).toBe(false);
    expect(reimported.report.has(exchangeCodes.drawings)).toBe(false);
    expect(reimported.document.charts).toHaveLength(1);
    expect(reimported.document.drawings).toHaveLength(1);
    const got = reimported.document.charts![0]!;
    expect(got.chartType).toBe('combo');
    expect(got.series).toHaveLength(2);
    expect(got.series[0]?.chartType).toBe('clusteredColumn');
    expect(got.series[1]?.chartType).toBe('lineMarkers');
    expect(got.series[1]?.secondaryAxis).toBe(true);
  });

  it('round-trips pie, scatter, radar, and stacked area chart types, exports chartEx types cleanly, and flags unexportable charts', async () => {
    const makeId = makeGuidFactory();
    const base = baseDocWithData(makeId);
    const sheetId = base.sheets[0]!.id;
    const charts: ChartDocument[] = [
      {
        id: makeId(), name: 'Pie', chartType: 'pie',
        placement: { sheetId, row: 1, column: 5, offsetX: 0, offsetY: 0, width: 320, height: 240 },
        source: { kind: 'range', formula: '=Data!$A$1:$B$4' }, seriesBy: 'columns',
        series: [{ id: makeId(), categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$B$2:$B$4' }],
        elements: defaultChartElements('pie'), hiddenEmptyMode: 'gaps', showHiddenCells: false, styleId: 1, paletteId: 'colorful-1',
      },
      {
        id: makeId(), name: 'Scatter', chartType: 'scatterSmoothLinesMarkers',
        placement: { sheetId, row: 10, column: 5, offsetX: 0, offsetY: 0, width: 320, height: 240 },
        source: { kind: 'range', formula: '=Data!$B$1:$C$4' }, seriesBy: 'columns',
        series: [{ id: makeId(), xValuesRef: '=Data!$B$2:$B$4', valuesRef: '=Data!$C$2:$C$4' }],
        elements: defaultChartElements('scatterSmoothLinesMarkers'), hiddenEmptyMode: 'gaps', showHiddenCells: false, styleId: 1, paletteId: 'colorful-1',
      },
      {
        id: makeId(), name: 'Radar', chartType: 'filledRadar',
        placement: { sheetId, row: 20, column: 5, offsetX: 0, offsetY: 0, width: 320, height: 240 },
        source: { kind: 'range', formula: '=Data!$A$1:$B$4' }, seriesBy: 'columns',
        series: [{ id: makeId(), categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$B$2:$B$4' }],
        elements: defaultChartElements('filledRadar'), hiddenEmptyMode: 'gaps', showHiddenCells: false, styleId: 1, paletteId: 'colorful-1',
      },
      {
        id: makeId(), name: 'Area', chartType: 'stackedArea',
        placement: { sheetId, row: 30, column: 5, offsetX: 0, offsetY: 0, width: 320, height: 240 },
        source: { kind: 'range', formula: '=Data!$A$1:$B$4' }, seriesBy: 'columns',
        series: [{ id: makeId(), categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$B$2:$B$4' }],
        elements: defaultChartElements('stackedArea'), hiddenEmptyMode: 'zero', showHiddenCells: true, styleId: 1, paletteId: 'colorful-1',
      },
    ];

    const { blob, report } = await writeXlsx({ ...base, charts });
    expect(report.has(exchangeCodes.charts)).toBe(false);
    const reimported = await importXlsx(blob, { makeId });
    expect(reimported.document.charts?.map(c => c.chartType)).toEqual([
      'pie', 'scatterSmoothLinesMarkers', 'filledRadar', 'stackedArea',
    ]);
    expect(reimported.document.charts?.[3]?.hiddenEmptyMode).toBe('zero');
    expect(reimported.document.charts?.[3]?.showHiddenCells).toBe(true);

    const reportWithChartEx = inspectXlsxExport({
      ...base,
      charts: [{
        id: makeId(), name: 'Treemap', chartType: 'treemap',
        placement: { sheetId, row: 1, column: 5, offsetX: 0, offsetY: 0, width: 320, height: 240 },
        source: { kind: 'range', formula: '=Data!$A$1:$B$4' }, seriesBy: 'columns',
        series: [{ id: makeId(), categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$B$2:$B$4' }],
        elements: defaultChartElements('treemap'), hiddenEmptyMode: 'gaps', showHiddenCells: false, styleId: 1, paletteId: 'colorful-1',
      }],
    });
    expect(reportWithChartEx.has(exchangeCodes.charts)).toBe(false);

    const reportWithUnsupported = inspectXlsxExport({
      ...base,
      charts: [{
        id: makeId(), name: 'Unsupported Combo', chartType: 'combo',
        placement: { sheetId, row: 1, column: 5, offsetX: 0, offsetY: 0, width: 320, height: 240 },
        source: { kind: 'range', formula: '=Data!$A$1:$B$4' }, seriesBy: 'columns',
        series: [{ id: makeId(), chartType: 'treemap', categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$B$2:$B$4' }],
        elements: defaultChartElements('combo'), hiddenEmptyMode: 'gaps', showHiddenCells: false, styleId: 1, paletteId: 'colorful-1',
      }],
    });
    expect(reportWithUnsupported.has(exchangeCodes.charts)).toBe(true);
  });

  it('preserves interleaved Z-order across charts and shapes on XLSX export and re-import', async () => {
    const makeId = makeGuidFactory();
    const base = baseDocWithData(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc: WorkbookDocument = {
      ...base,
      charts: [
        {
          id: makeId(), name: 'Chart 1', chartType: 'clusteredColumn',
          placement: { sheetId, row: 1, column: 5, offsetX: 0, offsetY: 0, width: 320, height: 200, zIndex: 2 },
          source: { kind: 'range', formula: '=Data!$A$1:$B$4' }, seriesBy: 'columns',
          series: [{ id: makeId(), categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$B$2:$B$4' }],
          elements: defaultChartElements('clusteredColumn'), hiddenEmptyMode: 'gaps', showHiddenCells: false, styleId: 1, paletteId: 'colorful-1',
        },
        {
          id: makeId(), name: 'Chart 2', chartType: 'line',
          placement: { sheetId, row: 1, column: 10, offsetX: 0, offsetY: 0, width: 320, height: 200, zIndex: 9 },
          source: { kind: 'range', formula: '=Data!$A$1:$C$4' }, seriesBy: 'columns',
          series: [{ id: makeId(), categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$C$2:$C$4' }],
          elements: defaultChartElements('line'), hiddenEmptyMode: 'gaps', showHiddenCells: false, styleId: 1, paletteId: 'colorful-1',
        },
      ],
      drawings: [{
        id: makeId(),
        kind: 'shape',
        name: 'Sun',
        preset: 'sun',
        placement: { sheetId, row: 1, column: 7, offsetX: 0, offsetY: 0, width: 140, height: 140, zIndex: 7 },
        fill: { kind: 'solid', colorRgb: '4472C4' },
      }],
    };

    const { blob } = await writeXlsx(doc);
    const parts = await partsOf(blob);
    const drawingXml = parts.get('xl/drawings/drawing1.xml')!;
    const idxChart1 = drawingXml.indexOf('name="Chart 1"');
    const idxSun = drawingXml.indexOf('name="Sun"');
    const idxChart2 = drawingXml.indexOf('name="Chart 2"');
    expect(idxChart1).toBeGreaterThan(-1);
    expect(idxSun).toBeGreaterThan(idxChart1);
    expect(idxChart2).toBeGreaterThan(idxSun);

    const reimported = await importXlsx(blob, { makeId });
    const c1 = reimported.document.charts!.find(c => c.chartType === 'clusteredColumn')!;
    const c2 = reimported.document.charts!.find(c => c.chartType === 'line')!;
    const sun = reimported.document.drawings!.find(d => d.name === 'Sun')!;
    expect(c1.placement.zIndex).toBeLessThan(sun.placement.zIndex!);
    expect(sun.placement.zIndex).toBeLessThan(c2.placement.zIndex!);
  });

  it('preserves oneCellAnchor mode and exact ext for charts imported without editAs', async () => {
    const makeId = makeGuidFactory();
    const base = baseDocWithData(makeId);
    const sheetId = base.sheets[0]!.id;
    const chart: ChartDocument = {
      id: makeId(),
      name: 'Monthly revenue',
      chartType: 'line',
      placement: {
        sheetId,
        row: 15,
        column: 13,
        offsetX: 40,
        offsetY: 0,
        width: 348,
        height: 250,
        mode: 'moveOnly',
      },
      source: { kind: 'range', formula: '=Data!$A$1:$B$4' },
      seriesBy: 'columns',
      series: [{ id: makeId(), categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$B$2:$B$4' }],
      elements: defaultChartElements('line'),
      hiddenEmptyMode: 'gaps',
      showHiddenCells: false,
      styleId: 1,
      paletteId: 'colorful-1',
    };

    const { blob } = await writeXlsx({ ...base, charts: [chart] });
    const parts = await partsOf(blob);
    const drawingXml = parts.get('xl/drawings/drawing1.xml')!;
    expect(drawingXml).toContain('<xdr:oneCellAnchor>');
    expect(drawingXml).toContain('<xdr:ext cx="3314700" cy="2381250"/>');

    const reimported = await importXlsx(blob, { makeId });
    const got = reimported.document.charts![0]!;
    expect(got.placement.mode).toBe('moveOnly');
    expect(got.placement.row).toBe(15);
    expect(got.placement.column).toBe(13);
    expect(got.placement.offsetX).toBeCloseTo(40, 0);
    expect(got.placement.offsetY).toBeCloseTo(0, 0);
    expect(got.placement.width).toBe(348);
    expect(got.placement.height).toBe(250);
  });

  it('ignores auxiliary xl/charts style/colors/rels parts and binds <c:pivotSource> PivotCharts', async () => {
    const makeId = makeGuidFactory();
    const base = baseDocWithData(makeId);
    const sheetId = base.sheets[0]!.id;
    const pivotId = makeId();
    const pivotDoc: WorkbookDocument = {
      ...base,
      pivots: [{
        id: pivotId,
        name: 'PivotTable1',
        source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
        target: { sheetId, row: 1, column: 1 },
        extent: { row: 1, column: 1, rows: 5, columns: 3 },
        filters: [],
        columns: [],
        rows: [{ fieldName: 'Month' }],
        values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
        reportLayout: 'compact',
        subtotals: 'top',
        grandTotals: { rows: true, columns: true },
        showButtons: true,
        showFieldHeaders: true,
        style: 'PivotStyleMedium16',
        styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
      }],
      charts: [{
        id: makeId(),
        name: 'Chart 1',
        chartType: 'lineMarkers',
        placement: { sheetId, row: 1, column: 5, offsetX: 0, offsetY: 0, width: 320, height: 200 },
        source: { kind: 'range', formula: '=Data!$A$1:$C$4' },
        seriesBy: 'columns',
        series: [
          { id: makeId(), categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$B$2:$B$4' },
          { id: makeId(), categoriesRef: '=Data!$A$2:$A$4', valuesRef: '=Data!$C$2:$C$4' },
        ],
        elements: { ...defaultChartElements('lineMarkers'), title: { show: false } },
        hiddenEmptyMode: 'gaps',
        showHiddenCells: false,
        styleId: 1,
        paletteId: 'colorful-1',
      }],
    };
    const { blob } = await writeXlsx(pivotDoc);
    const rawParts = await readProbeParts(blob);
    const encoder = new TextEncoder();
    const decoder = new TextDecoder();
    const patchedParts = new Map<string, Uint8Array<ArrayBuffer>>();
    for (const [name, data] of rawParts) {
      if (name.toLowerCase() === 'xl/charts/chart1.xml') {
        const xml = decoder.decode(data)
          .replace('<c:chart>', '<c:pivotSource><c:name>[book.xlsx]Data!PivotTable1</c:name><c:fmtId val="0"/></c:pivotSource><c:chart>')
          .replace('<c:autoTitleDeleted val="1"/>', '<c:autoTitleDeleted val="0"/>');
        patchedParts.set(name, encoder.encode(xml) as Uint8Array<ArrayBuffer>);
      } else {
        patchedParts.set(name, data as Uint8Array<ArrayBuffer>);
      }
    }
    patchedParts.set('xl/charts/style1.xml', encoder.encode('<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle"/>') as Uint8Array<ArrayBuffer>);
    patchedParts.set('xl/charts/colors1.xml', encoder.encode('<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle"/>') as Uint8Array<ArrayBuffer>);
    const patchedBlob = await writeProbeParts(patchedParts);
    const reimported = await importXlsx(patchedBlob, { makeId });
    expect(reimported.report.has(exchangeCodes.charts)).toBe(false);
    const importedPivot = reimported.document.pivots![0]!;
    const importedChart = reimported.document.charts![0]!;
    expect(importedChart.source).toEqual({ kind: 'pivot', pivotId: importedPivot.id });
    expect(importedChart.showFieldButtons).toBe(true);
    expect(importedChart.series).toEqual([]);
    expect(importedChart.elements.title?.show).toBe(false);
  });
});
