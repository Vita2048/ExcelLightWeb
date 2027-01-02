import { describe, expect, it } from 'vitest';
import { defaultChartElements, is3DChartType, type ChartDocument, type ChartType } from '../../src/core/chart';
import { emptySheet, ownDto, type WorkbookDocument } from '../../src/core/workbook';
import { resolveChartData } from '../../src/charts/chart-data';
import { computeChartLayout } from '../../src/charts/layout/advanced-layout';
import { createProjector3D, resolveView3D, shadeHexColor } from '../../src/charts/layout/projection-3d';

function make3DWorkbook(chartType: ChartType): { doc: WorkbookDocument; chart: ChartDocument } {
  const chart: ChartDocument = {
    id: 'ch3d',
    name: 'Chart 1',
    chartType,
    placement: { sheetId: 's1', row: 1, column: 5, offsetX: 0, offsetY: 0, width: 520, height: 320 },
    source: { kind: 'range', formula: '=Sheet1!$A$1:$C$4' },
    seriesBy: 'columns',
    series: [
      { id: 'ser1', name: 'East', valuesRef: '=Sheet1!$B$2:$B$4', categoriesRef: '=Sheet1!$A$2:$A$4' },
      { id: 'ser2', name: 'West', valuesRef: '=Sheet1!$C$2:$C$4', categoriesRef: '=Sheet1!$A$2:$A$4' },
    ],
    elements: {
      ...defaultChartElements(chartType),
      title: { show: true, text: chartType },
    },
    hiddenEmptyMode: 'gaps',
    showHiddenCells: false,
    styleId: 1,
    paletteId: 'colorful-1',
  };

  const doc: WorkbookDocument = ownDto({
    id: 'wb-3d',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [
      {
        ...emptySheet('s1', 'Sheet1'),
        cells: [
          { id: 'a1', row: 1, column: 1, content: { kind: 'text', value: 'Q' } },
          { id: 'b1', row: 1, column: 2, content: { kind: 'text', value: 'East' } },
          { id: 'c1', row: 1, column: 3, content: { kind: 'text', value: 'West' } },
          { id: 'a2', row: 2, column: 1, content: { kind: 'text', value: 'Q1' } },
          { id: 'b2', row: 2, column: 2, content: { kind: 'number', value: 10 } },
          { id: 'c2', row: 2, column: 3, content: { kind: 'number', value: 15 } },
          { id: 'a3', row: 3, column: 1, content: { kind: 'text', value: 'Q2' } },
          { id: 'b3', row: 3, column: 2, content: { kind: 'number', value: 25 } },
          { id: 'c3', row: 3, column: 3, content: { kind: 'number', value: 18 } },
          { id: 'a4', row: 4, column: 1, content: { kind: 'text', value: 'Q3' } },
          { id: 'b4', row: 4, column: 2, content: { kind: 'number', value: 20 } },
          { id: 'c4', row: 4, column: 3, content: { kind: 'number', value: 28 } },
        ],
      },
    ],
    names: [],
    charts: [chart],
  });
  return { doc, chart };
}

describe('3D SVG projection engine', () => {
  it('resolves default view3D parameters and shades hex colors cleanly', () => {
    expect(resolveView3D('pie3D').rotX).toBe(30);
    expect(resolveView3D('column3D').rAngAx).toBe(true);
    expect(resolveView3D('area3D', { rotX: 25, rotY: 40, depthPercent: 150 })).toMatchObject({
      rotX: 25,
      rotY: 40,
      depthPercent: 150,
    });
    expect(shadeHexColor('#808080', 0.5)).toBe('#404040');
    expect(shadeHexColor('#808080', 1.5)).toBe('#c0c0c0');

    const proj = createProjector3D({ x: 40, y: 20, width: 400, height: 240 }, resolveView3D('column3D'));
    const front = proj({ x: 0, y: 0, z: 0 });
    const back = proj({ x: 0, y: 0, z: 1 });
    expect(back.x).toBeGreaterThan(front.x);
    expect(back.y).toBeLessThan(front.y);
    expect(back.depth).toBeGreaterThan(front.depth);
  });

  it('classifies all 15 3D chart types via is3DChartType', () => {
    const expected3D: ChartType[] = [
      'pie3D',
      'column3D',
      'column3DStandard',
      'stackedColumn3D',
      'stackedColumn100_3D',
      'bar3D',
      'bar3DStandard',
      'stackedBar3D',
      'stackedBar100_3D',
      'line3D',
      'area3D',
      'stackedArea3D',
      'stackedArea100_3D',
      'surface3D',
      'wireframeSurface3D',
    ];
    for (const t of expected3D) expect(is3DChartType(t)).toBe(true);
    expect(is3DChartType('clusteredColumn')).toBe(false);
    expect(is3DChartType('pie')).toBe(false);
  });

  it('computes extruded 3D pie polygons sorted back-to-front with elevation and outside labels', () => {
    const { doc, chart } = make3DWorkbook('pie3D');
    const chartWithLabels: ChartDocument = {
      ...chart,
      elements: {
        ...chart.elements,
        dataLabels: { show: true, showCategoryName: true, showPercentage: true, showValue: false },
      },
    };
    const resolved = resolveChartData(doc, chartWithLabels);
    const layout = computeChartLayout(resolved, chartWithLabels, 520, 320);

    expect(layout.isEmpty).toBe(false);
    const polys = layout.polygons3D ?? [];
    expect(polys.length).toBeGreaterThan(3);
    for (let i = 1; i < polys.length; i++) {
      expect(polys[i]!.depth).toBeLessThanOrEqual(polys[i - 1]!.depth);
    }
    expect(layout.zAxis).toBeUndefined();
    expect(layout.calloutConnectors.length).toBeGreaterThan(0);
    const labeled = polys.filter(p => p.label);
    expect(labeled.length).toBeGreaterThan(0);
    for (const p of labeled) {
      expect(['start', 'end']).toContain(p.label!.anchor);
      expect(p.label!.y).toBeGreaterThanOrEqual(layout.plotArea.y);
      expect(p.label!.y).toBeLessThanOrEqual(layout.plotArea.y + layout.plotArea.height);
    }
  });

  it.each<ChartType>([
    'column3D',
    'stackedColumn3D',
    'bar3D',
    'stackedBar3D',
  ])('computes shallow-depth %s without Z-axis ticks', chartType => {
    const { doc, chart } = make3DWorkbook(chartType);
    const resolved = resolveChartData(doc, chart);
    const layout = computeChartLayout(resolved, chart, 520, 320);

    expect(layout.isEmpty).toBe(false);
    const polys = layout.polygons3D ?? [];
    expect(polys.length).toBeGreaterThan(3);
    for (let i = 1; i < polys.length; i++) {
      expect(polys[i]!.depth).toBeLessThanOrEqual(polys[i - 1]!.depth);
    }
    expect(layout.xAxis?.ticks.length).toBeGreaterThan(0);
    expect(layout.yAxis?.ticks.length).toBeGreaterThan(0);
    expect(layout.zAxis).toBeUndefined();
  });

  it('places clustered 3D column series side-by-side along X within each category', () => {
    const { doc, chart } = make3DWorkbook('column3D');
    const resolved = resolveChartData(doc, chart);
    const layout = computeChartLayout(resolved, chart, 520, 320);
    const polys = (layout.polygons3D ?? []).filter(p => p.categoryIndex === 0 && p.seriesIndex !== undefined);
    const xOf = (p: typeof polys[number]) => Number(/M ([\d.]+)/.exec(p.path)?.[1] ?? '0');
    const s0MinX = Math.min(...polys.filter(p => p.seriesIndex === 0).map(xOf));
    const s1MinX = Math.min(...polys.filter(p => p.seriesIndex === 1).map(xOf));
    expect(s1MinX).toBeGreaterThan(s0MinX + 5);
  });

  it.each<ChartType>([
    'column3DStandard',
    'bar3DStandard',
    'line3D',
    'area3D',
    'stackedArea3D',
    'surface3D',
    'wireframeSurface3D',
  ])('computes %s geometry with 3D walls, painter sort, and Z-axis ticks', chartType => {
    const { doc, chart } = make3DWorkbook(chartType);
    const resolved = resolveChartData(doc, chart);
    const layout = computeChartLayout(resolved, chart, 520, 320);

    expect(layout.isEmpty).toBe(false);
    const polys = layout.polygons3D ?? [];
    // 3 walls + data polygons
    expect(polys.length).toBeGreaterThan(3);
    for (let i = 1; i < polys.length; i++) {
      expect(polys[i]!.depth).toBeLessThanOrEqual(polys[i - 1]!.depth);
    }
    expect(layout.xAxis?.ticks.length).toBeGreaterThan(0);
    expect(layout.yAxis?.ticks.length).toBeGreaterThan(0);
    expect(layout.zAxis?.ticks.map(t => t.label)).toEqual(['East', 'West']);
    if (chartType === 'wireframeSurface3D') {
      expect(polys.slice(3).every(p => p.fill === 'none')).toBe(true);
    }
  });
});
