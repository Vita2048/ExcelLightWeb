import { describe, expect, it } from 'vitest';
import { defaultChartElements, type ChartDocument } from '../../src/core/chart';
import { emptySheet, ownDto, type WorkbookDocument } from '../../src/core/workbook';
import { resolveChartData } from '../../src/charts/chart-data';
import { computeChartLayout } from '../../src/charts/layout/advanced-layout';
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

function sampleHierarchyWorkbook(chartType: 'sunburst' | 'treemap'): { doc: WorkbookDocument; chart: ChartDocument } {
  const rows: [string, string, string, number][] = [
    ['Best', 'First', 'A', 3],
    ['', '', 'B', 4],
    ['', '', 'C', 2],
    ['', '', 'D', 3],
    ['', '', 'E', 4],
    ['', 'Second', 'C', 5],
    ['', '', 'D', 6],
    ['Worst', 'Third', 'E', 4],
    ['', 'Fourth', '', 3],
    ['', 'Fifth', '', 4],
    ['', 'Sixth', 'F', 5],
  ];

  const cells: WorkbookDocument['sheets'][0]['cells'][number][] = [];
  let id = 0;
  rows.forEach(([b, c, d, val], idx) => {
    const row = idx + 4;
    if (b) cells.push({ id: `c${++id}`, row, column: 2, content: { kind: 'text', value: b } });
    if (c) cells.push({ id: `c${++id}`, row, column: 3, content: { kind: 'text', value: c } });
    if (d) cells.push({ id: `c${++id}`, row, column: 4, content: { kind: 'text', value: d } });
    cells.push({ id: `c${++id}`, row, column: 5, content: { kind: 'number', value: val } });
  });

  const chart: ChartDocument = {
    id: 'ch1',
    name: 'Chart 1',
    chartType,
    placement: { sheetId: 's1', row: 4, column: 6, offsetX: 0, offsetY: 0, width: 520, height: 320 },
    source: { kind: 'range', formula: '=Sheet1!$B$4:$E$14' },
    seriesBy: 'columns',
    series: [{ id: 'ser1', valuesRef: '=Sheet1!$E$4:$E$14', categoriesRef: '=Sheet1!$B$4:$D$14' }],
    elements: {
      ...defaultChartElements(chartType),
      title: { show: true, text: chartType === 'sunburst' ? 'Sunburst' : 'Treemap' },
    },
    hiddenEmptyMode: 'gaps',
    showHiddenCells: false,
    styleId: 1,
    paletteId: 'colorful-1',
  };

  const doc: WorkbookDocument = ownDto({
    id: 'hierarchy-test',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [{ ...emptySheet('s1', 'Sheet1'), cells }],
    names: [],
    charts: [chart],
  });

  return { doc, chart };
}

describe('hierarchical sunburst and treemap charts', () => {
  it('resets deeper carry-forward labels when a parent level changes', () => {
    const { doc, chart } = sampleHierarchyWorkbook('sunburst');
    const resolved = resolveChartData(doc, chart);
    expect(resolved.categoryLevels).toBeDefined();
    expect(resolved.categoryLevels!.length).toBe(3);
    // categoryLevels is innermost-first: [0]=leaf (D col), [1]=middle (C col), [2]=top (B col)
    expect(resolved.categoryLevels![2]![7]).toBe('Worst');
    expect(resolved.categoryLevels![1]![7]).toBe('Third');
    expect(resolved.categoryLevels![0]![7]).toBe('E');
    // Row 9 (index 8) is Worst / Fourth / blank
    expect(resolved.categoryLevels![2]![8]).toBe('Worst');
    expect(resolved.categoryLevels![1]![8]).toBe('Fourth');
    expect(resolved.categoryLevels![0]![8]).toBe('');
  });

  it('lays out sunburst as concentric hierarchy rings colored by top-level branch', () => {
    const { doc, chart } = sampleHierarchyWorkbook('sunburst');
    const resolved = resolveChartData(doc, chart);
    const layout = computeChartLayout(resolved, chart, 520, 320);

    expect(layout.isEmpty).toBe(false);
    // 2 roots (Best, Worst) + 6 level-1 (First..Sixth) + 9 level-2 leaves (A,B,C,D,E,C,D,E,F) = 17
    expect(layout.slices).toHaveLength(17);

    const uniqueColors = new Set(layout.slices.map(s => s.fill));
    expect(uniqueColors.size).toBe(2);

    const bestSlice = layout.slices.find(s => s.category === 'Best')!;
    const worstSlice = layout.slices.find(s => s.category === 'Worst')!;
    expect(bestSlice.fill).not.toBe(worstSlice.fill);

    // Distinct radial positions (inner, middle, outer rings)
    const cx = bestSlice.centerX;
    const cy = bestSlice.centerY;
    const dist = (s: typeof bestSlice) => Math.round(Math.hypot(s.labelX - cx, s.labelY - cy));
    const fourthSlice = layout.slices.find(s => s.category === 'Fourth')!;
    const fSlice = layout.slices.find(s => s.category === 'F')!;
    expect(dist(bestSlice)).toBeLessThan(dist(fourthSlice));
    expect(dist(fourthSlice)).toBeLessThan(dist(fSlice));
    expect(layout.slices.some(s => s.showSliceLabel)).toBe(true);

    // Exact Excel 16.0 COM clockwise sibling order from 12 o'clock (desc value, tie-break higher index)
    const firstIdx = layout.slices.findIndex(s => s.category === 'First');
    const firstChildren = layout.slices.slice(firstIdx + 1, firstIdx + 6).map(s => s.category);
    expect(firstChildren).toEqual(['E', 'B', 'D', 'A', 'C']);
    const secondIdx = layout.slices.findIndex(s => s.category === 'Second');
    const secondChildren = layout.slices.slice(secondIdx + 1, secondIdx + 3).map(s => s.category);
    expect(secondChildren).toEqual(['D', 'C']);
    const worstIdx = layout.slices.findIndex(s => s.category === 'Worst');
    const worstLevel1 = layout.slices.slice(worstIdx + 1).filter(s => ['Sixth', 'Fifth', 'Third', 'Fourth'].includes(s.category)).map(s => s.category);
    expect(worstLevel1).toEqual(['Sixth', 'Fifth', 'Third', 'Fourth']);
  });

  it('lays out treemap hierarchically with branch group headers and 2 branch colors', () => {
    const { doc, chart } = sampleHierarchyWorkbook('treemap');
    const resolved = resolveChartData(doc, chart);
    const layout = computeChartLayout(resolved, chart, 520, 320);

    expect(layout.isEmpty).toBe(false);
    const rects = layout.treemapRects ?? [];
    const headers = rects.filter(r => r.isGroupHeader);
    const leaves = rects.filter(r => !r.isGroupHeader);

    expect(headers.map(h => h.label).sort()).toEqual(['Best', 'Worst']);
    expect(headers.every(h => h.fill === 'none' && h.stroke === 'none')).toBe(true);
    expect(leaves).toHaveLength(11);
    // Leaves occupy full branch height (no carved-out header strip)
    const bestHeader = headers.find(h => h.label === 'Best')!;
    expect(leaves.some(l => l.y === bestHeader.y && l.x === bestHeader.x)).toBe(true);
    expect(new Set(leaves.map(l => l.fill)).size).toBe(2);
    expect(leaves.map(l => l.label)).toContain('Fourth');
    expect(leaves.map(l => l.label)).toContain('Fifth');
    expect(leaves.map(l => l.label)).toContain('F');
    // Exact Bruls-Huizing-van Wijk topology matching Excel 16.0 COM: B & E share top row of Best -> First
    const bRect = leaves.find(l => l.label === 'B')!;
    const eRect = leaves.find(l => l.label === 'E' && l.x < bestHeader.x + bestHeader.width)!;
    const aRect = leaves.find(l => l.label === 'A')!;
    expect(Math.round(bRect.y)).toBe(Math.round(eRect.y));
    expect(Math.round(bRect.height)).toBe(Math.round(eRect.height));
    expect(aRect.y).toBeGreaterThan(bRect.y);
    expect(Math.round(aRect.x)).toBe(Math.round(bRect.x));
  });

  it('extracts cx:title from cx:txPr and cx:dataLabels visibility on chartEx import', async () => {
    const { doc } = sampleHierarchyWorkbook('sunburst');
    const exported = await writeXlsx(doc);
    const parts = await readProbeParts(exported.blob);
    const encoder = new TextEncoder();
    const chartExKey = [...parts.keys()].find(k => /chartex\d*\.xml$/i.test(k));
    expect(chartExKey).toBeDefined();

    const rawXml = new TextDecoder().decode(parts.get(chartExKey!)!);
    const libreOfficeXml = rawXml
      .replace(
        /<cx:title[^>]*>[\s\S]*?<\/cx:title>/i,
        '<cx:title pos="t" align="ctr" overlay="0"><cx:txPr><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Sunburst</a:t></a:r></a:p></cx:txPr></cx:title>',
      )
      .replace(
        /<cx:dataId val="0"\/>/i,
        '<cx:dataLabels pos="ctr"><cx:visibility seriesName="0" categoryName="1" value="0"/></cx:dataLabels><cx:dataId val="0"/>',
      );
    const modifiedParts = new Map(parts);
    modifiedParts.set(chartExKey!, encoder.encode(libreOfficeXml));
    const rezipped = await writeProbeParts(modifiedParts);

    const imported = await importXlsx(rezipped);
    const importedChart = imported.document.charts?.[0];
    expect(importedChart).toBeDefined();
    expect(importedChart?.elements.title?.text).toBe('Sunburst');
    expect(importedChart?.elements.dataLabels).toEqual({
      show: true,
      position: 'center',
      showSeriesName: false,
      showCategoryName: true,
      showValue: false,
    });
  });

  it('exports Excel-valid chartEx hierarchy parts with size dim, no axes, and style/color parts', async () => {
    const { doc } = sampleHierarchyWorkbook('sunburst');
    const exported = await writeXlsx(doc);
    const parts = await readProbeParts(exported.blob);
    const chartExKey = [...parts.keys()].find(k => /chartex\d*\.xml$/i.test(k));
    expect(chartExKey).toBeDefined();
    const chartExXml = new TextDecoder().decode(parts.get(chartExKey!)!);
    expect(chartExXml).toContain('<cx:numDim type="size">');
    expect(chartExXml).toContain('<cx:parentLabelLayout val="overlapping"/>');
    expect(chartExXml).not.toContain('<cx:axis');
    expect(chartExXml).not.toContain('<cx:axisId');

    const num = /(\d+)\.xml$/i.exec(chartExKey!)?.[1] ?? '1';
    expect(parts.has(`xl/charts/style${num}.xml`)).toBe(true);
    expect(parts.has(`xl/charts/colors${num}.xml`)).toBe(true);
    expect(parts.has(`xl/charts/_rels/chartEx${num}.xml.rels`)).toBe(true);
    const styleXml = new TextDecoder().decode(parts.get(`xl/charts/style${num}.xml`)!);
    expect(styleXml).toContain('<a:schemeClr val="phClr"/>');
    expect(styleXml).toContain('<a:schemeClr val="lt1"/>');
  });
});
