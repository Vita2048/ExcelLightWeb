/**
 * Pure Forecast Sheet planner (`Data → Forecast → Forecast Sheet`).
 *
 * Reuses `prepareForecastTimeline` and the exported `FORECAST.ETS*` helpers
 * from `stats-longtail.ts` so preview values match worksheet formulas exactly.
 * Zero React/DOM imports (compiled under `tsconfig.model.json`).
 */
import {
  DocumentError,
  findCell,
  resolvedCellStyle,
  type CellDocument,
  type CellExtent,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { isError } from './formula-values';
import {
  detectSeasonality,
  prepareForecastTimeline,
  timelineSlotSerial,
  timelineTargetToSteps,
  type ForecastTimeline,
  type TimelineEntry,
} from './forecast-timeline';
import { etsConfidenceRadius, fitEtsSeries, forecastAt } from './functions/stats-longtail';

export type ForecastChartKind = 'line' | 'column';
export type ForecastAggregationCode = 1 | 2 | 3 | 4 | 5 | 6 | 7;
export type ForecastMissingFill = 0 | 1;

export interface ForecastSheetOptions {
  readonly timelineRange: CellExtent;
  readonly valuesRange: CellExtent;
  readonly forecastStart?: number | undefined;
  readonly forecastEnd?: number | undefined;
  readonly confidenceInterval: boolean;
  readonly confidenceLevel: number;
  readonly seasonalityMode: 'auto' | 'manual';
  readonly seasonalityValue: number;
  readonly includeStats: boolean;
  readonly fillMissing: ForecastMissingFill;
  readonly aggregation: ForecastAggregationCode;
  readonly chartKind: ForecastChartKind;
}

export interface ForecastPreviewPoint {
  readonly serial: number;
  readonly actual?: number;
  readonly forecast?: number;
  readonly lower?: number;
  readonly upper?: number;
}

export interface ForecastSheetStats {
  readonly alpha: number;
  readonly beta: number;
  readonly gamma: number;
  readonly mase: number;
  readonly smape: number;
  readonly mae: number;
  readonly rmse: number;
  readonly step: number;
}

export interface ForecastSheetPlan {
  readonly timelineHeader: string;
  readonly valuesHeader: string;
  readonly timelineNumberFormat?: string | undefined;
  readonly valuesNumberFormat?: string | undefined;
  readonly historicalPoints: readonly { readonly serial: number; readonly value: number }[];
  readonly forecastStartSerial: number;
  readonly forecastEndSerial: number;
  readonly futureSerials: readonly number[];
  readonly previewPoints: readonly ForecastPreviewPoint[];
  readonly detectedSeasonality: number;
  readonly effectiveSeasonality: number;
  readonly timeline: ForecastTimeline;
  readonly stats: ForecastSheetStats;
}

function cellNumericValue(cell: CellDocument | undefined): number | null {
  if (!cell) return null;
  if (cell.content.kind === 'number') return Number.isFinite(cell.content.value) ? cell.content.value : null;
  if (cell.content.kind === 'boolean') return cell.content.value ? 1 : 0;
  if (cell.content.kind === 'formula' && cell.cache) {
    if (cell.cache.kind === 'number') return Number.isFinite(cell.cache.value) ? cell.cache.value : null;
    if (cell.cache.kind === 'boolean') return cell.cache.value ? 1 : 0;
  }
  return null;
}

function cellTextValue(cell: CellDocument | undefined): string | null {
  if (!cell) return null;
  if (cell.content.kind === 'text') return cell.content.value;
  if (cell.content.kind === 'formula' && cell.cache?.kind === 'text') return cell.cache.value;
  return null;
}

function extentCoords(extent: CellExtent): readonly { readonly row: number; readonly column: number }[] {
  const coords: { row: number; column: number }[] = [];
  for (let r = extent.row; r < extent.row + extent.rows; r++) {
    for (let c = extent.column; c < extent.column + extent.columns; c++) {
      coords.push({ row: r, column: c });
    }
  }
  return coords;
}

function isPopulatedCell(cell: CellDocument | undefined): boolean {
  if (!cell) return false;
  if (cell.content.kind === 'blank') return false;
  if (cell.content.kind === 'text') return cell.content.value.trim().length > 0;
  return true;
}

export function detectForecastSelection(
  sheet: SheetDocument,
  selection: CellExtent,
): { readonly timelineRange: CellExtent; readonly valuesRange: CellExtent } | null {
  if (selection.columns === 2 && selection.rows >= 3) {
    return {
      timelineRange: { row: selection.row, column: selection.column, rows: selection.rows, columns: 1 },
      valuesRange: { row: selection.row, column: selection.column + 1, rows: selection.rows, columns: 1 },
    };
  }
  if (selection.rows === 2 && selection.columns >= 3) {
    return {
      timelineRange: { row: selection.row, column: selection.column, rows: 1, columns: selection.columns },
      valuesRange: { row: selection.row + 1, column: selection.column, rows: 1, columns: selection.columns },
    };
  }
  if (selection.columns > 2 && selection.rows >= 3) {
    const numericCols: number[] = [];
    for (let c = selection.column; c < selection.column + selection.columns; c++) {
      let count = 0;
      for (let r = selection.row; r < selection.row + selection.rows; r++) {
        if (cellNumericValue(findCell(sheet, { row: r, column: c })) !== null) count++;
      }
      if (count >= 3) numericCols.push(c);
      if (numericCols.length === 2) {
        return {
          timelineRange: { row: selection.row, column: numericCols[0]!, rows: selection.rows, columns: 1 },
          valuesRange: { row: selection.row, column: numericCols[1]!, rows: selection.rows, columns: 1 },
        };
      }
    }
    const numericRows: number[] = [];
    for (let r = selection.row; r < selection.row + selection.rows; r++) {
      let count = 0;
      for (let c = selection.column; c < selection.column + selection.columns; c++) {
        if (cellNumericValue(findCell(sheet, { row: r, column: c })) !== null) count++;
      }
      if (count >= 3) numericRows.push(r);
      if (numericRows.length === 2) {
        return {
          timelineRange: { row: numericRows[0]!, column: selection.column, rows: 1, columns: selection.columns },
          valuesRange: { row: numericRows[1]!, column: selection.column, rows: 1, columns: selection.columns },
        };
      }
    }
  }
  if (selection.rows === 1 && selection.columns === 1) {
    const { row, column } = selection;
    if (!isPopulatedCell(findCell(sheet, { row, column }))) return null;
    // Try expanding a 2-column vertical block containing (row, column).
    let leftCol = column;
    if (!isPopulatedCell(findCell(sheet, { row, column: column + 1 })) && isPopulatedCell(findCell(sheet, { row, column: column - 1 }))) {
      leftCol = column - 1;
    }
    if (isPopulatedCell(findCell(sheet, { row, column: leftCol })) && isPopulatedCell(findCell(sheet, { row, column: leftCol + 1 }))) {
      let top = row;
      while (top > 1 && (isPopulatedCell(findCell(sheet, { row: top - 1, column: leftCol })) || isPopulatedCell(findCell(sheet, { row: top - 1, column: leftCol + 1 })))) {
        top--;
      }
      let bottom = row;
      while (isPopulatedCell(findCell(sheet, { row: bottom + 1, column: leftCol })) || isPopulatedCell(findCell(sheet, { row: bottom + 1, column: leftCol + 1 }))) {
        bottom++;
      }
      if (bottom - top + 1 >= 3) {
        return {
          timelineRange: { row: top, column: leftCol, rows: bottom - top + 1, columns: 1 },
          valuesRange: { row: top, column: leftCol + 1, rows: bottom - top + 1, columns: 1 },
        };
      }
    }
  }
  return null;
}

export function planForecastSheet(
  document: WorkbookDocument,
  sheetId: DocumentId,
  options: ForecastSheetOptions,
): ForecastSheetPlan {
  const sheet = document.sheets.find(s => s.id === sheetId);
  if (!sheet) throw new DocumentError('Worksheet not found.');

  const tExt = options.timelineRange;
  const vExt = options.valuesRange;
  if (Math.min(tExt.rows, tExt.columns) !== 1 || Math.min(vExt.rows, vExt.columns) !== 1) {
    throw new DocumentError('Timeline Range and Values Range must each be a single row or column.');
  }
  const tCoordsAll = extentCoords(tExt);
  const vCoordsAll = extentCoords(vExt);
  if (tCoordsAll.length !== vCoordsAll.length) {
    throw new DocumentError('Timeline Range and Values Range must have the same number of cells.');
  }
  if (tCoordsAll.length < 2) {
    throw new DocumentError('Timeline Range and Values Range must contain at least 3 data points.');
  }

  let startIdx = 0;
  let timelineHeader = 'Timeline';
  let valuesHeader = 'Values';
  const firstT = findCell(sheet, tCoordsAll[0]!);
  const firstV = findCell(sheet, vCoordsAll[0]!);
  const firstTText = cellTextValue(firstT);
  const firstVText = cellTextValue(firstV);
  if (cellNumericValue(firstT) === null && (firstTText !== null || firstVText !== null)) {
    startIdx = 1;
    if (firstTText?.trim()) timelineHeader = firstTText.trim();
    if (firstVText?.trim()) valuesHeader = firstVText.trim();
  }

  const tCoords = tCoordsAll.slice(startIdx);
  const vCoords = vCoordsAll.slice(startIdx);
  if (tCoords.length < 3) {
    throw new DocumentError('Forecast Sheet requires at least 3 numeric data points.');
  }

  const timelineNumberFormat = resolvedCellStyle(sheet, tCoords[0]!, findCell(sheet, tCoords[0]!))?.numberFormat;
  const valuesNumberFormat = resolvedCellStyle(sheet, vCoords[0]!, findCell(sheet, vCoords[0]!))?.numberFormat;

  const entries: TimelineEntry[] = [];
  const historicalPoints: { serial: number; value: number }[] = [];
  for (let i = 0; i < tCoords.length; i++) {
    const tCell = findCell(sheet, tCoords[i]!);
    const vCell = findCell(sheet, vCoords[i]!);
    const tNum = cellNumericValue(tCell);
    if (tNum === null) {
      throw new DocumentError('The timeline range must contain numeric dates or numbers.');
    }
    const vNum = cellNumericValue(vCell);
    const nonEmpty = isPopulatedCell(vCell);
    entries.push({ time: tNum, value: vNum, nonEmpty });
    if (vNum !== null) {
      historicalPoints.push({ serial: tNum, value: vNum });
    }
  }

  if (options.confidenceInterval && (!Number.isFinite(options.confidenceLevel) || options.confidenceLevel <= 0 || options.confidenceLevel >= 1)) {
    throw new DocumentError('Confidence Interval must be greater than 0% and less than 100%.');
  }
  const seasonalityArg = options.seasonalityMode === 'auto' ? 1 : Math.trunc(options.seasonalityValue);
  if (options.seasonalityMode === 'manual' && (!Number.isInteger(options.seasonalityValue) || seasonalityArg < 0 || seasonalityArg > 8760)) {
    throw new DocumentError('Seasonality must be a whole number between 0 and 8760.');
  }

  const prepared = prepareForecastTimeline(entries, options.fillMissing, options.aggregation, document.dateSystem);
  if (isError(prepared)) {
    throw new DocumentError('The timeline range must have a consistent step between its data points.');
  }
  const { y, timeline } = prepared;
  if (y.length < 3) {
    throw new DocumentError('Forecast Sheet requires at least 3 data points.');
  }

  const detectedSeasonality = detectSeasonality(y);
  const lastHistSerial = timelineSlotSerial(timeline, timeline.count - 1);
  const forecastStartSerial = options.forecastStart !== undefined && Number.isFinite(options.forecastStart)
    ? options.forecastStart
    : lastHistSerial;

  const defaultHorizon = detectedSeasonality > 1
    ? Math.max(2 * detectedSeasonality, Math.ceil((timeline.count * 0.25) / detectedSeasonality) * detectedSeasonality)
    : Math.max(3, Math.round(timeline.count * 0.25));
  const forecastEndSerial = options.forecastEnd !== undefined && Number.isFinite(options.forecastEnd)
    ? options.forecastEnd
    : timelineSlotSerial(timeline, timeline.count - 1 + defaultHorizon);

  if (forecastEndSerial <= forecastStartSerial) {
    throw new DocumentError('Forecast End must be after Forecast Start.');
  }

  const startStepRaw = timelineTargetToSteps(timeline, forecastStartSerial);
  const endStepRaw = timelineTargetToSteps(timeline, forecastEndSerial);
  if (isError(startStepRaw) || isError(endStepRaw)) {
    throw new DocumentError('Forecast Start and Forecast End must fall within the valid timeline range.');
  }
  const startSlot = timeline.count - 1 + Math.round(startStepRaw);
  const endSlot = timeline.count - 1 + Math.round(endStepRaw);
  const futureCount = endSlot - (timeline.count - 1);
  if (futureCount < 1) {
    throw new DocumentError('Forecast End must be after the end of the timeline.');
  }
  if (futureCount > 5000) {
    throw new DocumentError('Forecast horizon cannot exceed 5,000 periods.');
  }

  const model = options.seasonalityMode === 'auto'
    ? fitEtsSeries(y, timeline, 1)
    : fitEtsSeries(y, timeline, seasonalityArg);
  if (isError(model)) {
    throw new DocumentError(
      options.seasonalityMode === 'auto'
        ? 'Unable to fit a forecast model to the selected data.'
        : 'Unable to fit a forecast model with the specified seasonality.',
    );
  }
  const effectiveSeasonality = model.period > 1 ? model.period : 0;

  const futureSerials: number[] = [];
  for (let slot = timeline.count; slot <= endSlot; slot++) {
    futureSerials.push(timelineSlotSerial(timeline, slot));
  }

  const previewPoints: ForecastPreviewPoint[] = [];
  const lastActual = historicalPoints[historicalPoints.length - 1]?.value;
  for (let i = 0; i < historicalPoints.length; i++) {
    const pt = historicalPoints[i]!;
    const isAnchor = i === historicalPoints.length - 1 && startSlot >= timeline.count - 1;
    previewPoints.push(
      isAnchor && lastActual !== undefined
        ? {
            serial: pt.serial,
            actual: pt.value,
            forecast: lastActual,
            ...(options.confidenceInterval ? { lower: lastActual, upper: lastActual } : {}),
          }
        : { serial: pt.serial, actual: pt.value },
    );
  }

  for (let i = 0; i < futureSerials.length; i++) {
    const serial = futureSerials[i]!;
    const steps = i + 1;
    const fc = forecastAt(model, steps);
    if (options.confidenceInterval) {
      const radius = etsConfidenceRadius(model, steps, options.confidenceLevel);
      const r = isError(radius) ? 0 : radius;
      previewPoints.push({
        serial,
        forecast: fc,
        lower: fc - r,
        upper: fc + r,
      });
    } else {
      previewPoints.push({ serial, forecast: fc });
    }
  }

  return {
    timelineHeader,
    valuesHeader,
    timelineNumberFormat,
    valuesNumberFormat,
    historicalPoints,
    forecastStartSerial,
    forecastEndSerial,
    futureSerials,
    previewPoints,
    detectedSeasonality,
    effectiveSeasonality,
    timeline,
    stats: {
      alpha: model.alpha,
      beta: model.beta,
      gamma: model.gamma,
      mase: model.mase,
      smape: model.smape,
      mae: model.mae,
      rmse: model.rmse,
      step: timeline.step,
    },
  };
}
