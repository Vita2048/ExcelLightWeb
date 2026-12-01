import {
  iconSetCount,
  type CellIsConditionalFormatRule,
  type CfvoThreshold,
  type ConditionalFormatRule,
  type DataBarAxisPosition,
  type DataBarConditionalFormatRule,
  type DataBarDirection,
  type DataBarFillType,
  type DateTimePeriod,
  type IconSetConditionalFormatRule,
  type IconSetName,
  type TextConditionalFormatRule,
} from '../core/conditional-format';
import { copyReferences } from '../core/formula-references';
import {
  cellKey, documentLimits,
  type CellCache, type CellDocument, type CellExtent, type CellStyle, type DocumentId, type SheetDocument, type WorkbookDocument,
} from '../core/workbook';
import { dateToSerial, parseDateText, todaySerial } from './formula-dates';
import { evaluateFormulaAt, indexNativeInputs, type NativeInputs } from './native-calculator';

export interface ConditionalFormatEvalOptions {
  readonly clock?: () => Date;
  readonly locale?: string;
  readonly random?: () => number;
  readonly viewport?: CellExtent;
}

export interface EvaluatedDataBar {
  /** Normalized bar length in [0, 1] from the axis toward the cell edge. */
  readonly fillRatio: number;
  readonly negative: boolean;
  /** Axis position in [0, 1] across the cell width (0 = left, 1 = right, 0.5 = center). */
  readonly axisRatio: number;
  readonly color: string;
  readonly borderColor?: string;
  readonly axisColor?: string;
  readonly fillType: DataBarFillType;
  readonly direction: DataBarDirection;
  readonly showValue: boolean;
}

export interface EvaluatedIcon {
  readonly iconSet: IconSetName;
  /** 0-based icon index in ascending order (0 = lowest tier, count-1 = highest tier; flipped when reversed). */
  readonly index: number;
  readonly showIconOnly: boolean;
}

export interface EvaluatedCellConditionalFormat {
  readonly dxf?: CellStyle;
  readonly colorScaleFillRgb?: string;
  readonly dataBar?: EvaluatedDataBar;
  readonly icon?: EvaluatedIcon;
  readonly matchedRuleIds: readonly DocumentId[];
}

export interface SheetConditionalFormatResult {
  readonly cells: ReadonlyMap<number, EvaluatedCellConditionalFormat>;
  get(row: number, column: number): EvaluatedCellConditionalFormat | undefined;
}

const emptyResult: SheetConditionalFormatResult = {
  cells: new Map(),
  get: () => undefined,
};

type ResolvedScalar = CellCache | { readonly kind: 'blank' };
const blankScalar: ResolvedScalar = { kind: 'blank' };

function resolveCellScalar(cell: CellDocument | undefined): ResolvedScalar {
  if (!cell) return blankScalar;
  const content = cell.content;
  if (content.kind === 'blank') {
    if ((cell.spillKind === 'formula' || cell.spillKind === 'pivot') && cell.cache) {
      return cell.cache;
    }
    return blankScalar;
  }
  if (content.kind === 'number' || content.kind === 'text' || content.kind === 'boolean') {
    return content;
  }
  if (content.kind === 'formula') {
    return cell.cache ?? blankScalar;
  }
  if (content.kind === 'python') {
    return content.block?.hasResult && content.block.lastValue ? content.block.lastValue : blankScalar;
  }
  return blankScalar;
}

function isBlankScalar(value: ResolvedScalar): boolean {
  return value.kind === 'blank' || (value.kind === 'text' && value.value.trim().length === 0);
}

function scalarTextForTextRule(value: ResolvedScalar): string | undefined {
  if (value.kind === 'blank') return '';
  if (value.kind === 'error') return undefined;
  if (value.kind === 'text') return value.value;
  if (value.kind === 'number') return String(value.value);
  return value.value ? 'TRUE' : 'FALSE';
}

function scalarDuplicateKey(value: ResolvedScalar): string | undefined {
  if (value.kind === 'blank') return undefined;
  if (value.kind === 'text') {
    return value.value.length === 0 ? undefined : `T:${value.value.toLowerCase()}`;
  }
  if (value.kind === 'number') return `N:${value.value === 0 ? 0 : value.value}`;
  if (value.kind === 'boolean') return `B:${value.value ? 1 : 0}`;
  return `E:${value.value}`;
}

function intersectArea(a: CellExtent, b: CellExtent): CellExtent | undefined {
  const top = Math.max(a.row, b.row);
  const left = Math.max(a.column, b.column);
  const bottom = Math.min(a.row + a.rows - 1, b.row + b.rows - 1);
  const right = Math.min(a.column + a.columns - 1, b.column + b.columns - 1);
  if (top > bottom || left > right) return undefined;
  return { row: top, column: left, rows: bottom - top + 1, columns: right - left + 1 };
}

function coordinateInAreas(row: number, column: number, areas: readonly CellExtent[]): boolean {
  for (const area of areas) {
    if (row >= area.row && row < area.row + area.rows &&
        column >= area.column && column < area.column + area.columns) {
      return true;
    }
  }
  return false;
}

function populatedCellsInAreas(sheet: SheetDocument, areas: readonly CellExtent[]): CellDocument[] {
  const seen = new Set<number>();
  const matched: CellDocument[] = [];
  for (const cell of sheet.cells) {
    if (!coordinateInAreas(cell.row, cell.column, areas)) continue;
    const key = cellKey(cell);
    if (seen.has(key)) continue;
    seen.add(key);
    matched.push(cell);
  }
  return matched;
}

function sortedNumbersInAreas(
  sheet: SheetDocument,
  areas: readonly CellExtent[],
  cellMap: ReadonlyMap<number, CellDocument>,
): { readonly sorted: readonly number[]; readonly byKey: ReadonlyMap<number, number> } {
  const values: number[] = [];
  const byKey = new Map<number, number>();
  for (const cell of populatedCellsInAreas(sheet, areas)) {
    const resolved = resolveCellScalar(cell);
    if (resolved.kind === 'number' && Number.isFinite(resolved.value)) {
      const key = cellKey(cell);
      byKey.set(key, resolved.value);
      values.push(resolved.value);
    }
  }
  // Unused parameter check avoided; cellMap is kept for potential future callers
  void cellMap;
  values.sort((a, b) => a - b);
  return { sorted: values, byKey };
}

function percentileInc(sorted: readonly number[], p: number): number | undefined {
  if (sorted.length === 0) return undefined;
  if (sorted.length === 1) return sorted[0]!;
  const clamped = Math.max(0, Math.min(1, p));
  const idx = clamped * (sorted.length - 1);
  const lo = Math.floor(idx);
  const hi = Math.ceil(idx);
  const frac = idx - lo;
  return sorted[lo]! + (sorted[hi]! - sorted[lo]!) * frac;
}

function resolveCfvoValue(
  threshold: CfvoThreshold,
  sorted: readonly number[],
  anchor: { readonly row: number; readonly column: number },
  evalFormula: (formula: string, row: number, column: number) => CellCache,
  isDataBarBoundary: 'min' | 'max' | null,
): number | undefined {
  switch (threshold.type) {
    case 'min':
      return sorted.length ? sorted[0]! : 0;
    case 'max':
      return sorted.length ? sorted[sorted.length - 1]! : 0;
    case 'autoMin': {
      if (sorted.length === 0) return 0;
      const lowest = sorted[0]!;
      return isDataBarBoundary === 'min' ? Math.min(0, lowest) : lowest;
    }
    case 'autoMax': {
      if (sorted.length === 0) return 0;
      const highest = sorted[sorted.length - 1]!;
      return isDataBarBoundary === 'max' ? Math.max(0, highest) : highest;
    }
    case 'num': {
      const n = Number(threshold.value);
      return Number.isFinite(n) ? n : undefined;
    }
    case 'percent': {
      if (sorted.length === 0) return undefined;
      const p = Number(threshold.value);
      if (!Number.isFinite(p)) return undefined;
      const minVal = sorted[0]!;
      const maxVal = sorted[sorted.length - 1]!;
      return minVal + (maxVal - minVal) * (p / 100);
    }
    case 'percentile': {
      if (sorted.length === 0) return undefined;
      const p = Number(threshold.value);
      if (!Number.isFinite(p)) return undefined;
      return percentileInc(sorted, p / 100);
    }
    case 'formula': {
      if (!threshold.value) return undefined;
      const cache = evalFormula(threshold.value, anchor.row, anchor.column);
      return cache.kind === 'number' && Number.isFinite(cache.value) ? cache.value : undefined;
    }
  }
}

function parseRgbHex(hex: string): readonly [number, number, number] {
  return [
    Number.parseInt(hex.slice(0, 2), 16),
    Number.parseInt(hex.slice(2, 4), 16),
    Number.parseInt(hex.slice(4, 6), 16),
  ];
}

function formatRgbHex(r: number, g: number, b: number): string {
  const toHex = (n: number) => Math.max(0, Math.min(255, Math.round(n))).toString(16).toUpperCase().padStart(2, '0');
  return toHex(r) + toHex(g) + toHex(b);
}

function interpolateHex(c1: string, c2: string, t: number): string {
  const [r1, g1, b1] = parseRgbHex(c1);
  const [r2, g2, b2] = parseRgbHex(c2);
  const clamped = Math.max(0, Math.min(1, t));
  return formatRgbHex(r1 + (r2 - r1) * clamped, g1 + (g2 - g1) * clamped, b1 + (b2 - b1) * clamped);
}

function clamp01(value: number): number {
  return Math.max(0, Math.min(1, value));
}

function datePeriodBounds(period: DateTimePeriod, clock?: () => Date): readonly [number, number] {
  const date = clock?.() ?? new Date();
  const today = todaySerial(date);
  const year = date.getFullYear();
  const month = date.getMonth();
  const dayOfWeek = date.getDay(); // 0 = Sun .. 6 = Sat
  const daysInMonth = (y: number, m: number) => new Date(y, m + 1, 0).getDate();

  switch (period) {
    case 'today':
      return [today, today];
    case 'yesterday':
      return [today - 1, today - 1];
    case 'tomorrow':
      return [today + 1, today + 1];
    case 'last7Days':
      return [today - 6, today];
    case 'thisWeek':
      return [today - dayOfWeek, today - dayOfWeek + 6];
    case 'lastWeek':
      return [today - dayOfWeek - 7, today - dayOfWeek - 1];
    case 'nextWeek':
      return [today - dayOfWeek + 7, today - dayOfWeek + 13];
    case 'thisMonth':
      return [dateToSerial(year, month + 1, 1), dateToSerial(year, month + 1, daysInMonth(year, month))];
    case 'lastMonth': {
      const ly = month === 0 ? year - 1 : year;
      const lm = month === 0 ? 11 : month - 1;
      return [dateToSerial(ly, lm + 1, 1), dateToSerial(ly, lm + 1, daysInMonth(ly, lm))];
    }
    case 'nextMonth': {
      const ny = month === 11 ? year + 1 : year;
      const nm = month === 11 ? 0 : month + 1;
      return [dateToSerial(ny, nm + 1, 1), dateToSerial(ny, nm + 1, daysInMonth(ny, nm))];
    }
  }
}

function tryParseFormattedNumber(trimmed: string): number | undefined {
  if (!trimmed) return undefined;
  let body = trimmed;
  let negative = false;
  let hasSign = false;
  if (body.startsWith('(') && body.endsWith(')')) {
    negative = true;
    hasSign = true;
    body = body.slice(1, -1).trim();
  }
  const consumeSign = () => {
    if (hasSign) return;
    if (body.startsWith('-')) {
      negative = true;
      hasSign = true;
      body = body.slice(1).trim();
    } else if (body.startsWith('+')) {
      hasSign = true;
      body = body.slice(1).trim();
    }
  };
  consumeSign();
  if (/^[$€£¥]/u.test(body)) {
    body = body.slice(1).trim();
    consumeSign();
  }
  let isPercent = false;
  if (body.endsWith('%')) {
    isPercent = true;
    body = body.slice(0, -1).trim();
  }
  let normalized: string | undefined;
  if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/u.test(body)) {
    normalized = body.replaceAll(',', '');
  } else if (/^\d{1,3}(?:[\s\u00A0\u202F]\d{3})+(?:\.\d+)?$/u.test(body)) {
    normalized = body.replace(/[\s\u00A0\u202F]/gu, '');
  } else if (/^(?:\d+(?:\.\d+)?|\.\d+)$/u.test(body)) {
    normalized = body;
  }
  if (!normalized) return undefined;
  const parsed = Number(normalized);
  if (!Number.isFinite(parsed)) return undefined;
  const signed = negative ? -parsed : parsed;
  return isPercent ? signed / 100 : signed;
}

function parseLiteralOperand(raw: string): CellCache {
  const trimmed = raw.trim();
  if (/^"(?:[^"]|"")*"$/u.test(trimmed)) {
    return { kind: 'text', value: trimmed.slice(1, -1).replaceAll('""', '"') };
  }
  const upper = trimmed.toUpperCase();
  if (upper === 'TRUE') return { kind: 'boolean', value: true };
  if (upper === 'FALSE') return { kind: 'boolean', value: false };
  if (trimmed.length > 0) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) return { kind: 'number', value: num };
    const formattedNum = tryParseFormattedNumber(trimmed);
    if (formattedNum !== undefined) return { kind: 'number', value: formattedNum };
    if (/^\d{4}-\d{1,2}-\d{1,2}$/u.test(trimmed)) {
      const serial = parseDateText(trimmed, 'en-US');
      if (!Number.isNaN(serial)) return { kind: 'number', value: serial };
    }
  }
  return { kind: 'text', value: raw };
}

function resolveCellIsOperand(
  raw: string,
  row: number,
  column: number,
  anchor: { readonly row: number; readonly column: number },
  evalFormula: (formula: string, row: number, column: number) => CellCache,
): CellCache {
  if (!raw.startsWith('=')) return parseLiteralOperand(raw);
  try {
    const shifted = copyReferences(raw, row - anchor.row, column - anchor.column);
    return evalFormula(shifted, row, column);
  } catch {
    return { kind: 'error', value: '#VALUE!' };
  }
}

function compareSameKind(a: CellCache, b: CellCache): number | undefined {
  if (a.kind === 'error' || b.kind === 'error' || a.kind !== b.kind) return undefined;
  if (a.kind === 'number' && b.kind === 'number') {
    const diff = a.value - b.value;
    if (Math.abs(diff) <= 1e-12 * Math.max(1, Math.abs(a.value), Math.abs(b.value))) return 0;
    return diff < 0 ? -1 : 1;
  }
  if (a.kind === 'text' && b.kind === 'text') {
    const left = a.value.toLowerCase();
    const right = b.value.toLowerCase();
    return left === right ? 0 : left < right ? -1 : 1;
  }
  if (a.kind === 'boolean' && b.kind === 'boolean') {
    return a.value === b.value ? 0 : a.value ? 1 : -1;
  }
  return undefined;
}

function matchesCellIs(
  value: ResolvedScalar,
  rule: CellIsConditionalFormatRule,
  row: number,
  column: number,
  anchor: { readonly row: number; readonly column: number },
  evalFormula: (formula: string, row: number, column: number) => CellCache,
): boolean {
  if (value.kind === 'error') return false;
  const op1 = resolveCellIsOperand(rule.formula1, row, column, anchor, evalFormula);
  if (op1.kind === 'error') return false;
  if (value.kind === 'blank') {
    if (op1.kind === 'text' && op1.value === '') {
      if (rule.operator === 'equal') return true;
      if (rule.operator === 'notEqual') return false;
    }
    return false;
  }
  if (rule.operator === 'between' || rule.operator === 'notBetween') {
    if (rule.formula2 === undefined) return false;
    const op2 = resolveCellIsOperand(rule.formula2, row, column, anchor, evalFormula);
    if (op2.kind === 'error') return false;
    const c1 = compareSameKind(value, op1);
    const c2 = compareSameKind(value, op2);
    if (c1 === undefined || c2 === undefined) return false;
    const orderBounds = compareSameKind(op1, op2) ?? 0;
    const inRange = orderBounds <= 0 ? (c1 >= 0 && c2 <= 0) : (c2 >= 0 && c1 <= 0);
    return rule.operator === 'between' ? inRange : !inRange;
  }
  const cmp = compareSameKind(value, op1);
  if (cmp === undefined) return false;
  switch (rule.operator) {
    case 'equal': return cmp === 0;
    case 'notEqual': return cmp !== 0;
    case 'greaterThan': return cmp > 0;
    case 'greaterThanOrEqual': return cmp >= 0;
    case 'lessThan': return cmp < 0;
    case 'lessThanOrEqual': return cmp <= 0;
  }
}

function matchesTextRule(value: ResolvedScalar, rule: TextConditionalFormatRule): boolean {
  switch (rule.operator) {
    case 'containsBlanks':
      return isBlankScalar(value);
    case 'notContainsBlanks':
      return !isBlankScalar(value);
    case 'containsErrors':
      return value.kind === 'error';
    case 'notContainsErrors':
      return value.kind !== 'error';
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith': {
      const needle = (rule.text ?? '').toLowerCase();
      if (needle.length === 0) return false;
      const text = scalarTextForTextRule(value);
      if (text === undefined) return false;
      const hay = text.toLowerCase();
      if (rule.operator === 'containsText') return hay.includes(needle);
      if (rule.operator === 'notContainsText') return !hay.includes(needle);
      if (rule.operator === 'beginsWith') return hay.startsWith(needle);
      return hay.endsWith(needle);
    }
  }
}

function mergeDxf(higher: CellStyle | undefined, lower: CellStyle): CellStyle {
  if (!higher) return lower;
  let mergedBorderDetails = higher.borderDetails;
  if (lower.borderDetails) {
    if (!higher.borderDetails) {
      mergedBorderDetails = lower.borderDetails;
    } else {
      mergedBorderDetails = {
        ...lower.borderDetails,
        ...higher.borderDetails,
      };
    }
  }
  return {
    ...lower,
    ...higher,
    ...(mergedBorderDetails ? { borderDetails: mergedBorderDetails } : {}),
  };
}

function ruleCanMatchBlank(rule: ConditionalFormatRule): boolean {
  switch (rule.kind) {
    case 'formula':
    case 'cellIs':
      return true;
    case 'text':
      return rule.operator === 'containsBlanks' ||
        rule.operator === 'notContainsText' ||
        rule.operator === 'notContainsErrors';
    default:
      return false;
  }
}

interface MutableCellOutcome {
  dxf?: CellStyle;
  colorScaleFillRgb?: string;
  dataBar?: EvaluatedDataBar;
  icon?: EvaluatedIcon;
  matchedRuleIds: DocumentId[];
  stopped: boolean;
}

function evaluateDataBarValue(
  value: number,
  rule: DataBarConditionalFormatRule,
  minBound: number,
  maxBound: number,
): EvaluatedDataBar {
  const axisPos: DataBarAxisPosition = rule.axisPosition ?? 'automatic';
  const fillType: DataBarFillType = rule.fillType ?? 'gradient';
  const direction: DataBarDirection = rule.direction ?? 'context';
  const showValue = rule.showValue !== false;

  let axisRatio = 0;
  let negative = false;
  let fillRatio = 0;

  if (axisPos === 'none') {
    const span = maxBound - minBound;
    fillRatio = span <= 0 ? 0 : clamp01((value - minBound) / span);
  } else if (axisPos === 'midpoint') {
    axisRatio = 0.5;
    negative = value < 0;
    const maxAbs = Math.max(Math.abs(minBound), Math.abs(maxBound));
    fillRatio = maxAbs === 0 ? 0 : clamp01(Math.abs(value) / maxAbs);
  } else {
    if (minBound >= 0) {
      axisRatio = 0;
      negative = false;
      const span = maxBound - minBound;
      fillRatio = span <= 0 ? 0 : clamp01((value - minBound) / span);
    } else if (maxBound <= 0) {
      axisRatio = 1;
      negative = value < 0;
      const span = maxBound - minBound;
      fillRatio = span <= 0 ? 0 : clamp01((maxBound - value) / span);
    } else {
      const span = maxBound - minBound;
      axisRatio = -minBound / span;
      if (value >= 0) {
        negative = false;
        fillRatio = maxBound <= 0 ? 0 : clamp01(value / maxBound);
      } else {
        negative = true;
        fillRatio = minBound >= 0 ? 0 : clamp01(Math.abs(value) / Math.abs(minBound));
      }
    }
  }

  return {
    fillRatio,
    negative,
    axisRatio,
    color: negative ? (rule.negativeColor ?? 'FF0000') : rule.color,
    ...(negative
      ? (rule.negativeBorderColor ?? rule.borderColor ? { borderColor: rule.negativeBorderColor ?? rule.borderColor } : {})
      : (rule.borderColor ? { borderColor: rule.borderColor } : {})),
    ...(rule.axisColor ? { axisColor: rule.axisColor } : {}),
    fillType,
    direction,
    showValue,
  };
}

function evaluateIconValue(
  value: number,
  rule: IconSetConditionalFormatRule,
  resolvedThresholds: readonly (number | undefined)[],
): EvaluatedIcon | undefined {
  const count = iconSetCount(rule.iconSet);
  let idx = 0;
  for (let i = count - 2; i >= 0; i--) {
    const tVal = resolvedThresholds[i];
    if (tVal === undefined) return undefined;
    const gte = rule.thresholds[i]!.gte !== false;
    if (gte ? value >= tVal : value > tVal) {
      idx = i + 1;
      break;
    }
  }
  if (rule.reverse) {
    idx = (count - 1) - idx;
  }
  return {
    iconSet: rule.iconSet,
    index: idx,
    showIconOnly: rule.showIconOnly === true,
  };
}

export function evaluateSheetConditionalFormats(
  document: WorkbookDocument,
  sheetId: DocumentId,
  options: ConditionalFormatEvalOptions = {},
): SheetConditionalFormatResult {
  const sheet = document.sheets.find(s => s.id === sheetId);
  if (!sheet?.conditionalFormats?.length) return emptyResult;

  const sortedRules = [...sheet.conditionalFormats]
    .map((rule, index) => ({ rule, index }))
    .sort((a, b) => a.rule.priority - b.rule.priority || a.index - b.index)
    .map(item => item.rule);

  const cellMap = new Map<number, CellDocument>(sheet.cells.map(c => [cellKey(c), c]));

  let cachedInputs: NativeInputs | undefined;
  const getInputs = () => {
    if (!cachedInputs) cachedInputs = indexNativeInputs(document);
    return cachedInputs;
  };
  const evalFormula = (source: string, row: number, column: number): CellCache =>
    evaluateFormulaAt(document, { sheetId, row, column }, source, {
      ...(options.clock ? { clock: options.clock } : {}),
      ...(options.locale ? { locale: options.locale } : {}),
      ...(options.random ? { random: options.random } : {}),
    }, getInputs());

  const outcomes = new Map<number, MutableCellOutcome>();
  const getOutcome = (key: number): MutableCellOutcome => {
    let outcome = outcomes.get(key);
    if (!outcome) {
      outcome = { matchedRuleIds: [], stopped: false };
      outcomes.set(key, outcome);
    }
    return outcome;
  };

  for (const rule of sortedRules) {
    if (rule.appliesTo.length === 0) continue;
    const anchor = { row: rule.appliesTo[0]!.row, column: rule.appliesTo[0]!.column };

    // Determine target coordinates for evaluation (bounded by viewport when supplied).
    const evalAreas = options.viewport
      ? rule.appliesTo.flatMap(area => {
        const hit = intersectArea(area, options.viewport!);
        return hit ? [hit] : [];
      })
      : rule.appliesTo;
    if (evalAreas.length === 0) continue;

    // Precompute aggregate stats over full `rule.appliesTo` (not just viewport).
    let dupCounts: Map<string, number> | undefined;
    let topBottomBoundary: { readonly threshold: number; readonly bottom: boolean } | undefined;
    let avgBoundary: { readonly mean: number; readonly threshold: number; readonly above: boolean; readonly equalAverage: boolean } | undefined;
    let dateBounds: readonly [number, number] | undefined;
    let scaleStops: readonly { readonly value: number; readonly color: string }[] | undefined;
    let dataBarBounds: { readonly min: number; readonly max: number } | undefined;
    let iconThresholds: readonly (number | undefined)[] | undefined;

    if (rule.kind === 'duplicateUnique') {
      dupCounts = new Map<string, number>();
      for (const cell of populatedCellsInAreas(sheet, rule.appliesTo)) {
        const key = scalarDuplicateKey(resolveCellScalar(cell));
        if (key !== undefined) dupCounts.set(key, (dupCounts.get(key) ?? 0) + 1);
      }
    } else if (rule.kind === 'topBottom') {
      const { sorted } = sortedNumbersInAreas(sheet, rule.appliesTo, cellMap);
      if (sorted.length === 0) continue;
      const k = rule.percent
        ? Math.max(1, Math.min(sorted.length, Math.floor((sorted.length * rule.rank) / 100)))
        : Math.min(sorted.length, rule.rank);
      const threshold = rule.bottom ? sorted[k - 1]! : sorted[sorted.length - k]!;
      topBottomBoundary = { threshold, bottom: rule.bottom };
    } else if (rule.kind === 'aboveAverage') {
      const { sorted } = sortedNumbersInAreas(sheet, rule.appliesTo, cellMap);
      if (sorted.length === 0) continue;
      const n = sorted.length;
      const mean = sorted.reduce((acc, v) => acc + v, 0) / n;
      const devCount = rule.stdDev ?? 0;
      const variance = devCount > 0 ? sorted.reduce((acc, v) => acc + (v - mean) ** 2, 0) / n : 0;
      const sd = Math.sqrt(variance);
      const threshold = rule.above ? mean + devCount * sd : mean - devCount * sd;
      avgBoundary = { mean, threshold, above: rule.above, equalAverage: rule.equalAverage === true };
    } else if (rule.kind === 'dateOccurring') {
      dateBounds = datePeriodBounds(rule.timePeriod, options.clock);
    } else if (rule.kind === 'colorScale') {
      const { sorted } = sortedNumbersInAreas(sheet, rule.appliesTo, cellMap);
      if (sorted.length === 0) continue;
      const resolved: { value: number; color: string }[] = [];
      let valid = true;
      for (const stop of rule.stops) {
        const val = resolveCfvoValue(stop, sorted, anchor, evalFormula, null);
        if (val === undefined) {
          valid = false;
          break;
        }
        resolved.push({ value: val, color: stop.color });
      }
      if (!valid) continue;
      scaleStops = resolved;
    } else if (rule.kind === 'dataBar') {
      const { sorted } = sortedNumbersInAreas(sheet, rule.appliesTo, cellMap);
      if (sorted.length === 0) continue;
      const minVal = resolveCfvoValue(rule.min, sorted, anchor, evalFormula, 'min');
      const maxVal = resolveCfvoValue(rule.max, sorted, anchor, evalFormula, 'max');
      if (minVal === undefined || maxVal === undefined) continue;
      dataBarBounds = { min: minVal, max: maxVal };
    } else if (rule.kind === 'iconSet') {
      const { sorted } = sortedNumbersInAreas(sheet, rule.appliesTo, cellMap);
      if (sorted.length === 0) continue;
      iconThresholds = rule.thresholds.map(t =>
        resolveCfvoValue({ type: t.type, value: t.value }, sorted, anchor, evalFormula, null),
      );
      if (iconThresholds.some(v => v === undefined)) continue;
    }

    const recordMatch = (
      key: number,
      effect: {
        readonly dxf?: CellStyle;
        readonly colorScaleFillRgb?: string;
        readonly dataBar?: EvaluatedDataBar;
        readonly icon?: EvaluatedIcon;
      },
    ) => {
      const outcome = getOutcome(key);
      if (outcome.stopped) return;
      if (effect.dxf) outcome.dxf = mergeDxf(outcome.dxf, effect.dxf);
      if (effect.colorScaleFillRgb !== undefined && outcome.colorScaleFillRgb === undefined) {
        outcome.colorScaleFillRgb = effect.colorScaleFillRgb;
      }
      if (effect.dataBar && !outcome.dataBar) outcome.dataBar = effect.dataBar;
      if (effect.icon && !outcome.icon) outcome.icon = effect.icon;
      outcome.matchedRuleIds.push(rule.id);
      if (rule.stopIfTrue) outcome.stopped = true;
    };

    const evalCellAt = (row: number, column: number, cell: CellDocument | undefined) => {
      const key = cellKey({ row, column });
      if (outcomes.get(key)?.stopped) return;
      const value = resolveCellScalar(cell);

      switch (rule.kind) {
        case 'cellIs': {
          if (matchesCellIs(value, rule, row, column, anchor, evalFormula)) {
            recordMatch(key, { dxf: rule.dxf });
          }
          break;
        }
        case 'text': {
          if (matchesTextRule(value, rule)) {
            recordMatch(key, { dxf: rule.dxf });
          }
          break;
        }
        case 'dateOccurring': {
          if (value.kind === 'number' && Number.isFinite(value.value) && dateBounds) {
            const serialDay = Math.floor(value.value);
            if (serialDay >= dateBounds[0] && serialDay <= dateBounds[1]) {
              recordMatch(key, { dxf: rule.dxf });
            }
          }
          break;
        }
        case 'duplicateUnique': {
          const dupKey = scalarDuplicateKey(value);
          if (dupKey !== undefined && dupCounts) {
            const count = dupCounts.get(dupKey) ?? 0;
            const matched = rule.mode === 'duplicate' ? count > 1 : count === 1;
            if (matched) recordMatch(key, { dxf: rule.dxf });
          }
          break;
        }
        case 'topBottom': {
          if (value.kind === 'number' && Number.isFinite(value.value) && topBottomBoundary) {
            const matched = topBottomBoundary.bottom
              ? value.value <= topBottomBoundary.threshold
              : value.value >= topBottomBoundary.threshold;
            if (matched) recordMatch(key, { dxf: rule.dxf });
          }
          break;
        }
        case 'aboveAverage': {
          if (value.kind === 'number' && Number.isFinite(value.value) && avgBoundary) {
            const { threshold, above, equalAverage } = avgBoundary;
            const matched = above
              ? (equalAverage ? value.value >= threshold : value.value > threshold)
              : (equalAverage ? value.value <= threshold : value.value < threshold);
            if (matched) recordMatch(key, { dxf: rule.dxf });
          }
          break;
        }
        case 'formula': {
          let shifted = rule.formula;
          try {
            shifted = copyReferences(rule.formula, row - anchor.row, column - anchor.column);
          } catch {
            break;
          }
          const result = evalFormula(shifted, row, column);
          const truthy = result.kind === 'boolean'
            ? result.value
            : result.kind === 'number' && result.value !== 0;
          if (truthy) recordMatch(key, { dxf: rule.dxf });
          break;
        }
        case 'colorScale': {
          if (value.kind === 'number' && Number.isFinite(value.value) && scaleStops) {
            let color: string;
            const s0 = scaleStops[0]!;
            const s1 = scaleStops[1]!;
            if (scaleStops.length === 2) {
              if (value.value <= s0.value || s1.value <= s0.value) color = s0.color;
              else if (value.value >= s1.value) color = s1.color;
              else color = interpolateHex(s0.color, s1.color, (value.value - s0.value) / (s1.value - s0.value));
            } else {
              const s2 = scaleStops[2]!;
              if (value.value <= s0.value) color = s0.color;
              else if (value.value >= s2.value) color = s2.color;
              else if (value.value <= s1.value) {
                color = s1.value <= s0.value
                  ? s0.color
                  : interpolateHex(s0.color, s1.color, (value.value - s0.value) / (s1.value - s0.value));
              } else {
                color = s2.value <= s1.value
                  ? s2.color
                  : interpolateHex(s1.color, s2.color, (value.value - s1.value) / (s2.value - s1.value));
              }
            }
            recordMatch(key, { colorScaleFillRgb: color });
          }
          break;
        }
        case 'dataBar': {
          if (value.kind === 'number' && Number.isFinite(value.value) && dataBarBounds) {
            recordMatch(key, {
              dataBar: evaluateDataBarValue(value.value, rule, dataBarBounds.min, dataBarBounds.max),
            });
          }
          break;
        }
        case 'iconSet': {
          if (value.kind === 'number' && Number.isFinite(value.value) && iconThresholds) {
            const icon = evaluateIconValue(value.value, rule, iconThresholds);
            if (icon) recordMatch(key, { icon });
          }
          break;
        }
      }
    };

    if (!ruleCanMatchBlank(rule)) {
      const seen = new Set<number>();
      for (const area of evalAreas) {
        const bottom = area.row + area.rows - 1;
        const right = area.column + area.columns - 1;
        for (const cell of sheet.cells) {
          if (cell.row < area.row || cell.row > bottom || cell.column < area.column || cell.column > right) continue;
          const key = cellKey(cell);
          if (seen.has(key)) continue;
          seen.add(key);
          evalCellAt(cell.row, cell.column, cell);
        }
      }
    } else {
      const seen = new Set<number>();
      let visited = 0;
      const totalCells = evalAreas.reduce((sum, a) => sum + a.rows * a.columns, 0);
      if (totalCells <= documentLimits.cells) {
        for (const area of evalAreas) {
          const bottom = area.row + area.rows - 1;
          const right = area.column + area.columns - 1;
          for (let r = area.row; r <= bottom; r++) {
            for (let c = area.column; c <= right; c++) {
              const key = cellKey({ row: r, column: c });
              if (seen.has(key)) continue;
              seen.add(key);
              visited++;
              if (visited > documentLimits.cells) break;
              evalCellAt(r, c, cellMap.get(key));
            }
            if (visited > documentLimits.cells) break;
          }
          if (visited > documentLimits.cells) break;
        }
      } else {
        // Unbounded whole-sheet/whole-column evaluation without viewport: evaluate populated cells.
        for (const area of evalAreas) {
          const bottom = area.row + area.rows - 1;
          const right = area.column + area.columns - 1;
          for (const cell of sheet.cells) {
            if (cell.row < area.row || cell.row > bottom || cell.column < area.column || cell.column > right) continue;
            const key = cellKey(cell);
            if (seen.has(key)) continue;
            seen.add(key);
            evalCellAt(cell.row, cell.column, cell);
          }
        }
      }
    }
  }

  const cells = new Map<number, EvaluatedCellConditionalFormat>();
  for (const [key, outcome] of outcomes) {
    if (outcome.matchedRuleIds.length === 0) continue;
    cells.set(key, {
      ...(outcome.dxf ? { dxf: outcome.dxf } : {}),
      ...(outcome.colorScaleFillRgb !== undefined ? { colorScaleFillRgb: outcome.colorScaleFillRgb } : {}),
      ...(outcome.dataBar ? { dataBar: outcome.dataBar } : {}),
      ...(outcome.icon ? { icon: outcome.icon } : {}),
      matchedRuleIds: outcome.matchedRuleIds,
    });
  }

  return {
    cells,
    get(row: number, column: number) {
      return cells.get(cellKey({ row, column }));
    },
  };
}
