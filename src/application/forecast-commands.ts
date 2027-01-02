/**
 * Pure session command for `Data → Forecast → Forecast Sheet`.
 *
 * Zero React/DOM imports (compiled under `tsconfig.model.json`).
 */
import { defaultChartElements, type ChartSeries } from '../core/chart';
import { PROTECTED_WORKBOOK_MESSAGE } from '../core/protection';
import {
  cellKey,
  documentLimits,
  emptySheet,
  type AxisDimension,
  type CellContent,
  type CellDocument,
  type CellStyle,
  type DocumentId,
  type IdFactory,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { ordinalNameKey, requireDocument } from '../core/workbook-validation';
import { planForecastSheet, type ForecastSheetOptions } from '../calculation/forecast-sheet';
import { createChart } from './chart-commands';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

function uniqueSheetName(doc: WorkbookDocument, base: string): string {
  const taken = new Set(doc.sheets.map(s => ordinalNameKey(s.name)));
  if (!taken.has(ordinalNameKey(base))) return base;
  for (let n = 2; n < 10_000; n++) {
    const candidate = `${base} ${n}`;
    if (!taken.has(ordinalNameKey(candidate))) return candidate;
  }
  return base;
}

const STAT_ROWS: readonly (readonly [string, number])[] = [
  ['Alpha', 1],
  ['Beta', 2],
  ['Gamma', 3],
  ['MASE', 4],
  ['SMAPE', 5],
  ['MAE', 6],
  ['RMSE', 7],
  ['Step size', 8],
];

export function createForecastSheet(
  basis: WorkbookSnapshot,
  sourceSheetId: DocumentId,
  options: ForecastSheetOptions,
  makeId: IdFactory,
): { readonly command: StructureCommand; readonly sheetId: DocumentId; readonly chartId: DocumentId } {
  const doc = basis.document;
  requireDocument(!doc.protection?.lockStructure, PROTECTED_WORKBOOK_MESSAGE);
  requireDocument(doc.sheets.length < documentLimits.sheets, `A workbook may contain at most ${documentLimits.sheets} worksheets.`);
  const sourceIndex = doc.sheets.findIndex(s => s.id === sourceSheetId);
  requireDocument(sourceIndex >= 0, 'Worksheet not found.');

  const plan = planForecastSheet(doc, sourceSheetId, options);
  const newSheetId = makeId();
  const sheetName = uniqueSheetName(doc, 'Forecast Sheet');

  const cells: CellDocument[] = [];
  const put = (row: number, column: number, content: CellContent, style?: CellStyle) => {
    cells.push({
      id: makeId(),
      row,
      column,
      content,
      ...(style && Object.keys(style).length > 0 ? { style } : {}),
    });
  };

  const boldHeader: CellStyle = { bold: true };
  const tStyle: CellStyle | undefined = plan.timelineNumberFormat ? { numberFormat: plan.timelineNumberFormat } : undefined;
  const vStyle: CellStyle | undefined = plan.valuesNumberFormat ? { numberFormat: plan.valuesNumberFormat } : undefined;

  // Header row
  put(1, 1, { kind: 'text', value: plan.timelineHeader }, boldHeader);
  put(1, 2, { kind: 'text', value: plan.valuesHeader }, boldHeader);
  put(1, 3, { kind: 'text', value: 'Forecast' }, boldHeader);
  if (options.confidenceInterval) {
    put(1, 4, { kind: 'text', value: 'Lower Confidence Bound' }, boldHeader);
    put(1, 5, { kind: 'text', value: 'Upper Confidence Bound' }, boldHeader);
  }

  // Historical rows
  const histStartRow = 2;
  for (let i = 0; i < plan.historicalPoints.length; i++) {
    const r = histStartRow + i;
    const pt = plan.historicalPoints[i]!;
    put(r, 1, { kind: 'number', value: pt.serial }, tStyle);
    put(r, 2, { kind: 'number', value: pt.value }, vStyle);
  }
  const histEndRow = histStartRow + plan.historicalPoints.length - 1;

  // Anchor row connects historical line seamlessly to Forecast / Confidence Bounds
  put(histEndRow, 3, { kind: 'formula', source: `=B${histEndRow}` }, vStyle);
  if (options.confidenceInterval) {
    put(histEndRow, 4, { kind: 'formula', source: `=B${histEndRow}` }, vStyle);
    put(histEndRow, 5, { kind: 'formula', source: `=B${histEndRow}` }, vStyle);
  }

  const seasonArg = options.seasonalityMode === 'auto' ? 1 : Math.trunc(options.seasonalityValue);
  const vRef = `$B$${histStartRow}:$B$${histEndRow}`;
  const tRef = `$A$${histStartRow}:$A$${histEndRow}`;

  // Future forecast rows using live FORECAST.ETS / FORECAST.ETS.CONFINT formulas
  for (let i = 0; i < plan.futureSerials.length; i++) {
    const r = histEndRow + 1 + i;
    const serial = plan.futureSerials[i]!;
    put(r, 1, { kind: 'number', value: serial }, tStyle);
    put(
      r,
      3,
      {
        kind: 'formula',
        source: `=FORECAST.ETS(A${r},${vRef},${tRef},${seasonArg},${options.fillMissing},${options.aggregation})`,
      },
      vStyle,
    );
    if (options.confidenceInterval) {
      const conf = `FORECAST.ETS.CONFINT(A${r},${vRef},${tRef},${options.confidenceLevel},${seasonArg},${options.fillMissing},${options.aggregation})`;
      put(r, 4, { kind: 'formula', source: `=C${r}-${conf}` }, vStyle);
      put(r, 5, { kind: 'formula', source: `=C${r}+${conf}` }, vStyle);
    }
  }
  const lastRow = histEndRow + plan.futureSerials.length;

  // Optional forecast statistics table (G1:H9)
  if (options.includeStats) {
    put(1, 7, { kind: 'text', value: 'Statistic' }, boldHeader);
    put(1, 8, { kind: 'text', value: 'Value' }, boldHeader);
    for (let i = 0; i < STAT_ROWS.length; i++) {
      const [label, code] = STAT_ROWS[i]!;
      const r = 2 + i;
      put(r, 7, { kind: 'text', value: label });
      put(r, 8, {
        kind: 'formula',
        source: `=FORECAST.ETS.STAT(${vRef},${tRef},${code},${seasonArg},${options.fillMissing},${options.aggregation})`,
      });
    }
  }

  const columns: AxisDimension[] = [
    { index: 1, size: 112 },
    { index: 2, size: 100 },
    { index: 3, size: 100 },
  ];
  if (options.confidenceInterval) {
    columns.push({ index: 4, size: 155 }, { index: 5, size: 155 });
  }
  if (options.includeStats) {
    columns.push({ index: 7, size: 100 }, { index: 8, size: 100 });
  }

  const forecastSheet: SheetDocument = {
    ...emptySheet(newSheetId, sheetName),
    cells: cells.sort((a, b) => cellKey(a) - cellKey(b)),
    columns,
  };
  const sheets = [...doc.sheets];
  sheets.splice(sourceIndex, 0, forecastSheet);
  const withSheetDoc: WorkbookDocument = { ...doc, sheets };

  const chartType = options.chartKind === 'column' ? 'clusteredColumn' : 'line';
  const lastColLetter = options.confidenceInterval ? 'E' : 'C';
  const quotedSheet = `'${sheetName.replace(/'/gu, "''")}'`;
  const categoriesRef = `${quotedSheet}!$A$2:$A$${lastRow}`;
  const chartSeries: ChartSeries[] = [
    {
      id: makeId(),
      nameRef: `${quotedSheet}!$B$1`,
      categoriesRef,
      valuesRef: `${quotedSheet}!$B$2:$B$${lastRow}`,
      fillRgb: '#4F81BD',
      borderRgb: '#4F81BD',
      lineWidth: 2.25,
    },
    {
      id: makeId(),
      nameRef: `${quotedSheet}!$C$1`,
      categoriesRef,
      valuesRef: `${quotedSheet}!$C$2:$C$${lastRow}`,
      fillRgb: '#E06C53',
      borderRgb: '#E06C53',
      lineWidth: 2.25,
    },
  ];
  if (options.confidenceInterval) {
    chartSeries.push(
      {
        id: makeId(),
        nameRef: `${quotedSheet}!$D$1`,
        categoriesRef,
        valuesRef: `${quotedSheet}!$D$2:$D$${lastRow}`,
        fillRgb: '#E8B84B',
        borderRgb: '#E8B84B',
        lineWidth: 1.25,
      },
      {
        id: makeId(),
        nameRef: `${quotedSheet}!$E$1`,
        categoriesRef,
        valuesRef: `${quotedSheet}!$E$2:$E$${lastRow}`,
        fillRgb: '#6EC4A7',
        borderRgb: '#6EC4A7',
        lineWidth: 1.25,
      },
    );
  }
  const chartCmd = createChart(
    { ...basis, document: withSheetDoc },
    {
      chartType,
      source: {
        kind: 'range',
        formula: `${quotedSheet}!$A$1:$${lastColLetter}$${lastRow}`,
      },
      placement: {
        sheetId: newSheetId,
        row: 2,
        column: options.includeStats ? 10 : 7,
        width: 520,
        height: 320,
      },
      seriesBy: 'columns',
      series: chartSeries,
      hiddenEmptyMode: 'gaps',
      elements: {
        ...defaultChartElements(chartType),
        title: { show: true, text: 'Forecast' },
        legend: { show: true, position: 'bottom' },
      },
    },
    makeId,
  );
  const chartId = chartCmd.document.charts![chartCmd.document.charts!.length - 1]!.id;

  return {
    command: {
      kind: 'structure',
      label: 'Create Forecast Worksheet',
      document: chartCmd.document,
    },
    sheetId: newSheetId,
    chartId,
  };
}
