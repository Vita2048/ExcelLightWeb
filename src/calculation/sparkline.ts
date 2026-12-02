import { formatCellValue } from '../core/formats/cell-format';
import {
  parseFormula, referenceBox, sameSheet,
} from '../core/formula-references';
import { maskRows, RowMask } from '../core/row-mask';
import {
  normalizeSparklineFormula,
  type SparklineEmptyCellMode,
  type SparklineGroup,
  type SparklineItem,
} from '../core/sparkline';
import {
  cellKey, findCell, resolvedCellStyle,
  type CellDocument, type Coordinate, type DocumentId, type SheetDocument, type WorkbookDocument,
} from '../core/workbook';
import { lastRow } from '../core/workbook-names';
import { ordinalNameKey } from '../core/workbook-validation';

export interface EvaluatedSparklinePoint {
  readonly index: number;
  readonly value: number | null;
  readonly isBlank: boolean;
  readonly isFirst: boolean;
  readonly isLast: boolean;
  readonly isHigh: boolean;
  readonly isLow: boolean;
  readonly isNegative: boolean;
  readonly dateSerial?: number;
}

export interface EvaluatedSparkline {
  readonly group: SparklineGroup;
  readonly item: SparklineItem;
  readonly points: readonly EvaluatedSparklinePoint[];
  readonly minValue: number;
  readonly maxValue: number;
  readonly hasDateAxis: boolean;
  readonly minDate?: number;
  readonly maxDate?: number;
}

export interface SheetSparklineResult {
  readonly items: ReadonlyMap<number, EvaluatedSparkline>;
  get(row: number, column: number): EvaluatedSparkline | undefined;
}

const emptyResult: SheetSparklineResult = {
  items: new Map(),
  get: () => undefined,
};

const resultCache = new WeakMap<WorkbookDocument, WeakMap<SheetDocument, SheetSparklineResult>>();

interface ResolvedRange {
  readonly sheet: SheetDocument;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

interface SheetVisibility {
  readonly hiddenRows: ReadonlySet<number>;
  readonly hiddenCols: ReadonlySet<number>;
  readonly filterMask: RowMask;
}

function sheetFilterMask(sheet: SheetDocument): RowMask {
  const filter = sheet.filter;
  if (!filter || filter.criteria.length === 0) return RowMask.none();
  const from = filter.row + 1;
  const to = lastRow(filter);
  if (from > to) return RowMask.none();
  const columns = new Set(filter.criteria.map(c => c.column));
  const rules = filter.criteria.map(c => ({ column: c.column, allowed: new Set(c.allowed) }));
  const cells = [];
  for (const cell of sheet.cells) {
    if (cell.row < from || cell.row > to || !columns.has(cell.column)) continue;
    const key = formatCellValue(cell, resolvedCellStyle(sheet, cell, cell)?.numberFormat).text;
    cells.push({ row: cell.row, column: cell.column, key });
  }
  return maskRows(from, to, rules, '', cells);
}

function getSheetVisibility(
  cache: Map<DocumentId, SheetVisibility>,
  sheet: SheetDocument,
): SheetVisibility {
  let entry = cache.get(sheet.id);
  if (entry) return entry;
  entry = {
    hiddenRows: new Set(sheet.rows.filter(r => r.hidden).map(r => r.index)),
    hiddenCols: new Set(sheet.columns.filter(c => c.hidden).map(c => c.index)),
    filterMask: sheetFilterMask(sheet),
  };
  cache.set(sheet.id, entry);
  return entry;
}

function resolveSparklineRange(
  document: WorkbookDocument,
  fallbackSheet: SheetDocument,
  formula: string,
): ResolvedRange | undefined {
  const body = normalizeSparklineFormula(formula);
  if (!body || body === '#REF!') return undefined;
  let parsed: ReturnType<typeof parseFormula>;
  try {
    parsed = parseFormula(`=${body}`);
  } catch {
    return undefined;
  }
  const expr = parsed.expression;
  if (expr.kind === 'reference') {
    const ref = expr.reference;
    if (ref.endSheet !== undefined) return undefined;
    const targetSheet = ref.sheet !== undefined
      ? document.sheets.find(s => sameSheet(s.name, ref.sheet!))
      : fallbackSheet;
    if (!targetSheet) return undefined;
    const box = referenceBox(ref);
    return {
      sheet: targetSheet,
      top: box.top,
      left: box.left,
      bottom: box.bottom,
      right: box.right,
    };
  }
  if (expr.kind === 'name') {
    const key = ordinalNameKey(expr.name);
    const entry = document.names.find(n => !n.area.invalid && ordinalNameKey(n.name) === key);
    if (!entry) return undefined;
    const targetSheet = document.sheets.find(s => s.id === entry.area.sheetId);
    if (!targetSheet) return undefined;
    return {
      sheet: targetSheet,
      top: entry.area.row,
      left: entry.area.column,
      bottom: entry.area.row + entry.area.rows - 1,
      right: entry.area.column + entry.area.columns - 1,
    };
  }
  return undefined;
}

function clampHugeRange(range: ResolvedRange): ResolvedRange | undefined {
  const rows = range.bottom - range.top + 1;
  const cols = range.right - range.left + 1;
  if (rows * cols <= 10_000) return range;
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of range.sheet.cells) {
    if (cell.row >= range.top && cell.row <= range.bottom &&
        cell.column >= range.left && cell.column <= range.right) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.column > maxCol) maxCol = cell.column;
    }
  }
  if (maxRow === 0 || maxCol === 0) return undefined;
  return {
    sheet: range.sheet,
    top: range.top,
    left: range.left,
    bottom: maxRow,
    right: maxCol,
  };
}

function enumerateVisibleCoordinates(
  range: ResolvedRange,
  visCache: Map<DocumentId, SheetVisibility>,
  displayHidden: boolean,
): readonly Coordinate[] {
  const bounded = clampHugeRange(range);
  if (!bounded) return [];
  const vis = displayHidden ? undefined : getSheetVisibility(visCache, bounded.sheet);
  const coords: Coordinate[] = [];
  for (let r = bounded.top; r <= bounded.bottom; r++) {
    if (vis && (vis.hiddenRows.has(r) || vis.filterMask.has(r))) continue;
    for (let c = bounded.left; c <= bounded.right; c++) {
      if (vis && vis.hiddenCols.has(c)) continue;
      coords.push({ row: r, column: c });
    }
  }
  return coords;
}

function extractNumericOrBlank(
  cell: CellDocument | undefined,
): { readonly value: number | null; readonly isBlank: boolean } {
  if (!cell) return { value: null, isBlank: true };
  const content = cell.content;
  if (content.kind === 'number') {
    return Number.isFinite(content.value)
      ? { value: content.value, isBlank: false }
      : { value: null, isBlank: false };
  }
  if (content.kind === 'blank') {
    if ((cell.spillKind === 'formula' || cell.spillKind === 'pivot') && cell.cache) {
      if (cell.cache.kind === 'number' && Number.isFinite(cell.cache.value)) {
        return { value: cell.cache.value, isBlank: false };
      }
      return { value: null, isBlank: false };
    }
    return { value: null, isBlank: true };
  }
  if (content.kind === 'formula' || content.kind === 'python') {
    const cache = cell.cache ?? (content.kind === 'python' ? content.block?.lastValue : undefined);
    if (cache && cache.kind === 'number' && Number.isFinite(cache.value)) {
      return { value: cache.value, isBlank: false };
    }
    return { value: null, isBlank: false };
  }
  return { value: null, isBlank: false };
}

interface RawPointResult {
  readonly points: readonly EvaluatedSparklinePoint[];
  readonly hasNumeric: boolean;
  readonly autoMin: number;
  readonly autoMax: number;
  readonly hasDateAxis: boolean;
  readonly minDate?: number;
  readonly maxDate?: number;
}

function evaluateSingleItem(
  document: WorkbookDocument,
  sheet: SheetDocument,
  group: SparklineGroup,
  item: SparklineItem,
  visCache: Map<DocumentId, SheetVisibility>,
): RawPointResult {
  const displayHidden = group.displayHidden === true;
  const emptyMode: SparklineEmptyCellMode = group.displayEmptyCellsAs ?? 'gap';
  const dataRange = resolveSparklineRange(document, sheet, item.formula);
  if (!dataRange) {
    return { points: [], hasNumeric: false, autoMin: 0, autoMax: 1, hasDateAxis: false };
  }
  const coords = enumerateVisibleCoordinates(dataRange, visCache, displayHidden);
  if (coords.length === 0) {
    return { points: [], hasNumeric: false, autoMin: 0, autoMax: 1, hasDateAxis: false };
  }

  let dateCoords: readonly Coordinate[] | undefined;
  let dateSheet: SheetDocument | undefined;
  if (group.dateAxis && group.dateAxisRange) {
    const resolvedDate = resolveSparklineRange(document, sheet, group.dateAxisRange);
    if (resolvedDate) {
      dateSheet = resolvedDate.sheet;
      dateCoords = enumerateVisibleCoordinates(resolvedDate, visCache, displayHidden);
    }
  }

  const sourceValues: (number | null)[] = [];
  const plottedValues: (number | null)[] = [];
  const rawBlanks: boolean[] = [];
  const dateSerials: (number | undefined)[] = [];
  let hasDateAxis = false;
  let minDate = Number.POSITIVE_INFINITY;
  let maxDate = Number.NEGATIVE_INFINITY;

  for (let i = 0; i < coords.length; i++) {
    const coord = coords[i]!;
    const cell = findCell(dataRange.sheet, coord);
    const extracted = extractNumericOrBlank(cell);
    let sourceValue = extracted.value;
    if (extracted.isBlank && emptyMode === 'zero') {
      sourceValue = 0;
    }
    const plottedValue = group.type === 'stacked' && sourceValue !== null
      ? (sourceValue > 0 ? 1 : sourceValue < 0 ? -1 : 0)
      : sourceValue;
    sourceValues.push(sourceValue);
    plottedValues.push(plottedValue);
    rawBlanks.push(extracted.isBlank);

    let dateSerial: number | undefined;
    if (dateCoords && dateSheet && i < dateCoords.length) {
      const dateCell = findCell(dateSheet, dateCoords[i]!);
      const dateExtracted = extractNumericOrBlank(dateCell);
      if (dateExtracted.value !== null && Number.isFinite(dateExtracted.value)) {
        dateSerial = dateExtracted.value;
        hasDateAxis = true;
        if (dateSerial < minDate) minDate = dateSerial;
        if (dateSerial > maxDate) maxDate = dateSerial;
      }
    }
    dateSerials.push(dateSerial);
  }

  let firstIdx = -1;
  let lastIdx = -1;
  let dataMin = Number.POSITIVE_INFINITY;
  let dataMax = Number.NEGATIVE_INFINITY;
  for (let i = 0; i < sourceValues.length; i++) {
    const v = sourceValues[i]!;
    if (v === null) continue;
    if (firstIdx < 0) firstIdx = i;
    lastIdx = i;
    if (v < dataMin) dataMin = v;
    if (v > dataMax) dataMax = v;
  }

  const hasNumeric = firstIdx >= 0;
  const points: EvaluatedSparklinePoint[] = plottedValues.map((value, i) => {
    const src = sourceValues[i]!;
    return {
      index: i,
      value,
      isBlank: rawBlanks[i]!,
      isFirst: i === firstIdx,
      isLast: i === lastIdx,
      isHigh: hasNumeric && src !== null && src === dataMax,
      isLow: hasNumeric && src !== null && src === dataMin,
      isNegative: src !== null && src < 0,
      ...(dateSerials[i] !== undefined ? { dateSerial: dateSerials[i] } : {}),
    };
  });

  let autoMin = 0;
  let autoMax = 1;
  if (group.type === 'stacked') {
    autoMin = -1;
    autoMax = 1;
  } else if (hasNumeric) {
    if (group.type === 'column') {
      autoMin = dataMax > 0 ? Math.min(0, dataMin) : dataMin;
      autoMax = dataMin < 0 ? Math.max(0, dataMax) : dataMax;
      if (autoMin === autoMax) {
        if (autoMin === 0) {
          autoMax = 1;
        } else {
          autoMin = Math.min(0, autoMin);
          autoMax = Math.max(0, autoMax);
        }
      }
    } else {
      autoMin = dataMin;
      autoMax = dataMax;
      if (autoMin === autoMax) {
        autoMin -= 1;
        autoMax += 1;
      }
    }
  }

  return {
    points,
    hasNumeric,
    autoMin,
    autoMax,
    hasDateAxis,
    ...(hasDateAxis ? { minDate, maxDate } : {}),
  };
}

/** Evaluates all sparkline groups on a worksheet, memoized per `(document, sheet)` snapshot. */
export function evaluateSheetSparklines(
  document: WorkbookDocument,
  sheet: SheetDocument,
): SheetSparklineResult {
  const groups = sheet.sparklineGroups;
  if (!groups || groups.length === 0) return emptyResult;

  let bySheet = resultCache.get(document);
  const cached = bySheet?.get(sheet);
  if (cached) return cached;

  const visCache = new Map<DocumentId, SheetVisibility>();
  const items = new Map<number, EvaluatedSparkline>();

  for (const group of groups) {
    const rawItems = group.sparklines.map(item => ({
      item,
      raw: evaluateSingleItem(document, sheet, group, item, visCache),
    }));

    let groupAutoMin = Number.POSITIVE_INFINITY;
    let groupAutoMax = Number.NEGATIVE_INFINITY;
    let anyNumeric = false;
    for (const { raw } of rawItems) {
      if (!raw.hasNumeric) continue;
      anyNumeric = true;
      if (raw.autoMin < groupAutoMin) groupAutoMin = raw.autoMin;
      if (raw.autoMax > groupAutoMax) groupAutoMax = raw.autoMax;
    }
    if (!anyNumeric) {
      groupAutoMin = group.type === 'stacked' ? -1 : 0;
      groupAutoMax = 1;
    }

    for (const { item, raw } of rawItems) {
      let minValue: number;
      let maxValue: number;
      if (group.type === 'stacked') {
        minValue = -1;
        maxValue = 1;
      } else {
        minValue = group.minAxisType === 'custom' && group.manualMin !== undefined
          ? group.manualMin
          : group.minAxisType === 'group'
            ? groupAutoMin
            : raw.autoMin;
        maxValue = group.maxAxisType === 'custom' && group.manualMax !== undefined
          ? group.manualMax
          : group.maxAxisType === 'group'
            ? groupAutoMax
            : raw.autoMax;
        if (minValue >= maxValue) {
          maxValue = minValue + 1;
        }
      }

      const evaluated: EvaluatedSparkline = {
        group,
        item,
        points: raw.points,
        minValue,
        maxValue,
        hasDateAxis: raw.hasDateAxis,
        ...(raw.minDate !== undefined ? { minDate: raw.minDate } : {}),
        ...(raw.maxDate !== undefined ? { maxDate: raw.maxDate } : {}),
      };
      items.set(cellKey(item.location), evaluated);
    }
  }

  const result: SheetSparklineResult = {
    items,
    get: (row, column) => items.get(cellKey({ row, column })),
  };

  if (!bySheet) {
    bySheet = new WeakMap();
    resultCache.set(document, bySheet);
  }
  bySheet.set(sheet, result);
  return result;
}
