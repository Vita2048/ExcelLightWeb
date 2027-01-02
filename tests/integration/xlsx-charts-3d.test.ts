import { describe, expect, it } from 'vitest';
import { defaultChartElements, type ChartDocument, type ChartType } from '../../src/core/chart';
import { emptySheet, ownDto, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

function workbookWith3DChart(chartType: ChartType): WorkbookDocument {
  const chart: ChartDocument = {
    id: 'ch3d',
    name: 'Chart 1',
    chartType,
    placement: { sheetId: 's1', row: 1, column: 5, offsetX: 0, offsetY: 0, width: 520, height: 320 },
    source: { kind: 'range', formula: '=Sheet1!$A$1:$C$3' },
    seriesBy: 'columns',
    series: [
      { id: 'ser1', name: 'East', valuesRef: '=Sheet1!$B$2:$B$3', categoriesRef: '=Sheet1!$A$2:$A$3' },
      { id: 'ser2', name: 'West', valuesRef: '=Sheet1!$C$2:$C$3', categoriesRef: '=Sheet1!$A$2:$A$3' },
    ],
    elements: {
      ...defaultChartElements(chartType),
      title: { show: true, text: `My ${chartType}` },
    },
    hiddenEmptyMode: 'gaps',
    showHiddenCells: false,
    styleId: 1,
    paletteId: 'colorful-1',
    view3D: { rotX: 25, rotY: 35, perspective: 40, depthPercent: 150, hPercent: 120, rAngAx: true },
  };

  return ownDto({
    id: `wb-${chartType}`,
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
          { id: 'b2', row: 2, column: 2, content: { kind: 'number', value: 12 } },
          { id: 'c2', row: 2, column: 3, content: { kind: 'number', value: 18 } },
          { id: 'a3', row: 3, column: 1, content: { kind: 'text', value: 'Q2' } },
          { id: 'b3', row: 3, column: 2, content: { kind: 'number', value: 24 } },
          { id: 'c3', row: 3, column: 3, content: { kind: 'number', value: 21 } },
        ],
      },
    ],
    names: [],
    charts: [chart],
  });
}

describe('OOXML 3D chart round-trip', () => {
  it.each<ChartType>([
    'pie3D',
    'column3D',
    'column3DStandard',
    'stackedColumn3D',
    'bar3D',
    'bar3DStandard',
    'stackedBar100_3D',
    'line3D',
    'area3D',
    'stackedArea3D',
    'surface3D',
    'wireframeSurface3D',
  ])('round-trips %s with view3D settings and series axis', async chartType => {
    const doc = workbookWith3DChart(chartType);
    const exported = await writeXlsx(doc);
    const imported = await importXlsx(exported.blob);

    expect(imported.document.charts).toHaveLength(1);
    const ch = imported.document.charts![0]!;
    expect(ch.chartType).toBe(chartType);
    expect(ch.elements.title?.text).toBe(`My ${chartType}`);
    expect(ch.view3D).toEqual({
      rotX: 25,
      rotY: 35,
      perspective: 40,
      depthPercent: 150,
      hPercent: 120,
      rAngAx: true,
    });
    if (
      chartType === 'column3DStandard' || chartType === 'bar3DStandard' ||
      chartType === 'line3D' || chartType === 'area3D' || chartType === 'stackedArea3D' ||
      chartType === 'surface3D' || chartType === 'wireframeSurface3D'
    ) {
      expect(ch.elements.axes?.series?.show).toBe(true);
    }
    expect(imported.report.issues.some(i => i.code === 'charts')).toBe(false);
  });

  it('continues to report unsupported doughnut3DChart cleanly', async () => {
    const doc = workbookWith3DChart('area3D');
    const exported = await writeXlsx(doc);
    const parts = await readProbeParts(exported.blob);
    const chartKey = [...parts.keys()].find(k => /xl\/charts\/chart\d+\.xml$/i.test(k));
    expect(chartKey).toBeDefined();

    const rawXml = new TextDecoder().decode(parts.get(chartKey!)!);
    const patched = rawXml.replaceAll('area3DChart', 'doughnut3DChart');
    const nextParts = new Map(parts);
    nextParts.set(chartKey!, new TextEncoder().encode(patched));
    const blob = await writeProbeParts(nextParts);

    const imported = await importXlsx(blob);
    expect(imported.document.charts ?? []).toHaveLength(0);
    expect(imported.report.issues.some(i => i.code === 'charts')).toBe(true);
  });

  it('defaults an empty c:title element without c:tx to Chart Title', async () => {
    const doc = workbookWith3DChart('area3D');
    const exported = await writeXlsx(doc);
    const parts = await readProbeParts(exported.blob);
    const chartKey = [...parts.keys()].find(k => /xl\/charts\/chart\d+\.xml$/i.test(k));
    expect(chartKey).toBeDefined();

    const rawXml = new TextDecoder().decode(parts.get(chartKey!)!);
    const patched = rawXml.replace(
      /<c:title>[\s\S]*?<\/c:title>/i,
      '<c:title><c:overlay val="0"/></c:title>',
    );
    const nextParts = new Map(parts);
    nextParts.set(chartKey!, new TextEncoder().encode(patched));
    const blob = await writeProbeParts(nextParts);

    const imported = await importXlsx(blob);
    expect(imported.document.charts?.[0]?.elements.title).toEqual({ show: true, text: 'Chart Title' });
  });

  it.each<ChartType>(['pie3D', 'column3D', 'column3DStandard', 'area3D', 'surface3D', 'wireframeSurface3D'])('round-trips %s with view3D and axes.series through native .exlt save/load', async chartType => {
    const exported = await writeXlsx(workbookWith3DChart(chartType));
    const imported = await importXlsx(exported.blob);
    const saved = await saveNativePackage(imported.document, { verify: true });
    const loaded = await loadNativePackage(saved);

    expect(loaded.charts).toHaveLength(1);
    const ch = loaded.charts![0]!;
    expect(ch.chartType).toBe(chartType);
    expect(ch.view3D).toEqual({
      rotX: 25,
      rotY: 35,
      perspective: 40,
      depthPercent: 150,
      hPercent: 120,
      rAngAx: true,
    });
    if (chartType === 'column3DStandard' || chartType === 'area3D' || chartType === 'surface3D' || chartType === 'wireframeSurface3D') {
      expect(ch.elements.axes?.series?.show).toBe(true);
    }
  });
});
