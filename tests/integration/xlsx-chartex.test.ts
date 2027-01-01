import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { defaultChartElements, type ChartType } from '../../src/core/chart';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts } from '../../src/persistence/bounded-zip';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';
import { chartExContentType } from '../../src/persistence/xlsx/xlsx-charts';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

async function partsOf(blob: Blob): Promise<ReadonlyMap<string, string>> {
  const raw = await readProbeParts(blob);
  return new Map([...raw].map(([name, bytes]) => [name, new TextDecoder().decode(bytes)]));
}

const chartExTypes: readonly ChartType[] = [
  'pareto',
  'histogram',
  'boxWhisker',
  'waterfall',
  'funnel',
  'treemap',
  'sunburst',
];

describe('OOXML chartEx (Office 2016+ extended charts) round-trip', () => {
  it.each(chartExTypes)('round-trips %s via xl/charts/chartEx1.xml with zero chart/drawing/name warnings', async chartType => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Category' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Value' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'A' } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 40 } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'B' } },
          { id: makeId(), row: 3, column: 2, content: { kind: 'number', value: 25 } },
          { id: makeId(), row: 4, column: 1, content: { kind: 'text', value: 'C' } },
          { id: makeId(), row: 4, column: 2, content: { kind: 'number', value: 15 } },
        ],
      }],
      charts: [{
        id: makeId(),
        name: 'Chart 1',
        chartType,
        placement: { sheetId, row: 1, column: 4, offsetX: 0, offsetY: 0, width: 420, height: 260, mode: 'moveAndSize' },
        source: { kind: 'range', formula: '=Sheet1!$A$2:$B$4' },
        seriesBy: 'columns',
        series: [{
          id: makeId(),
          name: 'Value',
          categoriesRef: '=Sheet1!$A$2:$A$4',
          valuesRef: '=Sheet1!$B$2:$B$4',
        }],
        elements: {
          ...defaultChartElements(chartType),
          title: { show: true, text: `My ${chartType}` },
        },
        hiddenEmptyMode: 'gaps',
        showHiddenCells: false,
        styleId: 1,
        paletteId: 'colorful-1',
      }],
    };

    const { blob, report: exportReport } = await writeXlsx(doc);
    expect(exportReport.has('charts')).toBe(false);
    const parts = await partsOf(blob);

    expect(parts.get('[Content_Types].xml')).toContain(`ContentType="${chartExContentType}"`);
    const chartExXml = parts.get('xl/charts/chartEx1.xml') ?? '';
    expect(chartExXml).toContain('<cx:chartSpace');
    if (chartType === 'pareto') {
      expect(chartExXml).toContain('layoutId="paretoLine"');
    }

    const imported = await importXlsx(blob);
    expect(imported.report.has('defined-names')).toBe(false);
    expect(imported.report.has('charts')).toBe(false);
    expect(imported.report.has('drawings')).toBe(false);

    const chart = imported.document.charts?.[0];
    expect(chart).toBeDefined();
    expect(chart!.chartType).toBe(chartType);
    expect(chart!.elements.title?.text).toBe(`My ${chartType}`);
    expect(chart!.series[0]!.valuesRef).toBe('=Sheet1!$B$2:$B$4');
    expect(chart!.series[0]!.categoriesRef).toBe('=Sheet1!$A$2:$A$4');
  });

  it('imports lo_chart2_qa_extras_data_xlsx_paretoline-test.xlsx with zero defined-names, charts, or drawings warnings', async () => {
    const fixturePath = 'C:/Temp/Excel tests/Grok/fixtures_libreoffice/lo_chart2_qa_extras_data_xlsx_paretoline-test.xlsx';
    let bytes: Buffer;
    try {
      bytes = await readFile(fixturePath);
    } catch {
      return; // Skip if external local fixture is absent in CI.
    }
    const imported = await importXlsx(new Blob([new Uint8Array(bytes)]));
    expect(imported.report.has('defined-names')).toBe(false);
    expect(imported.report.has('charts')).toBe(false);
    expect(imported.report.has('drawings')).toBe(false);
    expect(imported.document.names.some(n => n.name.startsWith('_xlchart.'))).toBe(false);

    const chart = imported.document.charts?.[0];
    expect(chart).toBeDefined();
    expect(chart!.chartType).toBe('pareto');
    expect(chart!.elements.title?.text).toBe('ParetoLine');
    expect(chart!.series[0]!.valuesRef).toBe('=Sheet1!$C$4:$C$13');
  });
});
