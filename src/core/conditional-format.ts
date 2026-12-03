import type { AxisEdit } from './axis-edit';
import { axisLimit, shiftBox, shiftIndex } from './axis-edit';
import {
  rewriteSheetReferences, shiftReferences, type ReferenceBox,
} from './formula-references';
import {
  documentLimits,
  type CellExtent, type CellStyle, type DocumentId, type IdFactory, type SheetDocument,
} from './workbook';

export const conditionalFormatLimits = Object.freeze({
  rulesPerSheet: 2000,
  areasPerRule: 1000,
});

export const cellIsOperators = Object.freeze([
  'equal',
  'notEqual',
  'greaterThan',
  'greaterThanOrEqual',
  'lessThan',
  'lessThanOrEqual',
  'between',
  'notBetween',
] as const);
export type CellIsOperator = typeof cellIsOperators[number];

export const textRuleOperators = Object.freeze([
  'containsText',
  'notContainsText',
  'beginsWith',
  'endsWith',
  'containsBlanks',
  'notContainsBlanks',
  'containsErrors',
  'notContainsErrors',
] as const);
export type TextRuleOperator = typeof textRuleOperators[number];

export const dateTimePeriods = Object.freeze([
  'today',
  'yesterday',
  'tomorrow',
  'last7Days',
  'thisWeek',
  'lastWeek',
  'nextWeek',
  'thisMonth',
  'lastMonth',
  'nextMonth',
] as const);
export type DateTimePeriod = typeof dateTimePeriods[number];

export const cfvoTypes = Object.freeze([
  'min',
  'max',
  'autoMin',
  'autoMax',
  'num',
  'percent',
  'percentile',
  'formula',
] as const);
export type CfvoType = typeof cfvoTypes[number];

export interface CfvoThreshold {
  readonly type: CfvoType;
  readonly value?: string;
}

export interface ColorScaleStop extends CfvoThreshold {
  readonly color: string;
}

export const iconSetNames = Object.freeze([
  // 3-icon sets
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3TrafficLights1',
  '3TrafficLights2',
  '3Signs',
  '3Symbols',
  '3Symbols2',
  '3Stars',
  '3Triangles',
  // 4-icon sets
  '4Arrows',
  '4ArrowsGray',
  '4RedToBlack',
  '4Rating',
  '4TrafficLights',
  // 5-icon sets
  '5Arrows',
  '5ArrowsGray',
  '5Rating',
  '5Quarters',
  '5Boxes',
] as const);
export type IconSetName = typeof iconSetNames[number];

export interface IconSetThreshold {
  readonly type: 'num' | 'percent' | 'percentile' | 'formula';
  readonly value: string;
  readonly gte?: boolean;
}

export const dataBarFillTypes = Object.freeze(['solid', 'gradient'] as const);
export type DataBarFillType = typeof dataBarFillTypes[number];

export const dataBarAxisPositions = Object.freeze(['automatic', 'midpoint', 'none'] as const);
export type DataBarAxisPosition = typeof dataBarAxisPositions[number];

export const dataBarDirections = Object.freeze(['context', 'leftToRight', 'rightToLeft'] as const);
export type DataBarDirection = typeof dataBarDirections[number];

export interface ConditionalFormatRuleBase {
  readonly id: DocumentId;
  readonly priority: number;
  readonly stopIfTrue?: boolean;
  readonly appliesTo: readonly CellExtent[];
}

export interface CellIsConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'cellIs';
  readonly operator: CellIsOperator;
  readonly formula1: string;
  readonly formula2?: string;
  readonly dxf: CellStyle;
}

export interface TextConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'text';
  readonly operator: TextRuleOperator;
  readonly text?: string;
  readonly dxf: CellStyle;
}

export interface DateOccurringConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'dateOccurring';
  readonly timePeriod: DateTimePeriod;
  readonly dxf: CellStyle;
}

export interface DuplicateUniqueConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'duplicateUnique';
  readonly mode: 'duplicate' | 'unique';
  readonly dxf: CellStyle;
}

export interface TopBottomConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'topBottom';
  readonly rank: number;
  readonly bottom: boolean;
  readonly percent: boolean;
  readonly dxf: CellStyle;
}

export interface AboveAverageConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'aboveAverage';
  readonly above: boolean;
  readonly equalAverage?: boolean;
  readonly stdDev?: number;
  readonly dxf: CellStyle;
}

export interface FormulaConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'formula';
  readonly formula: string;
  readonly dxf: CellStyle;
}

export interface ColorScaleConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'colorScale';
  readonly stops:
    | readonly [ColorScaleStop, ColorScaleStop]
    | readonly [ColorScaleStop, ColorScaleStop, ColorScaleStop];
}

export interface DataBarConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'dataBar';
  readonly min: CfvoThreshold;
  readonly max: CfvoThreshold;
  readonly color: string;
  readonly fillType?: DataBarFillType;
  readonly borderColor?: string;
  readonly negativeColor?: string;
  readonly negativeBorderColor?: string;
  readonly axisPosition?: DataBarAxisPosition;
  readonly axisColor?: string;
  readonly direction?: DataBarDirection;
  readonly showValue?: boolean;
}

export interface IconSetConditionalFormatRule extends ConditionalFormatRuleBase {
  readonly kind: 'iconSet';
  readonly iconSet: IconSetName;
  readonly thresholds: readonly IconSetThreshold[];
  readonly reverse?: boolean;
  readonly showIconOnly?: boolean;
}

export type ConditionalFormatRule =
  | CellIsConditionalFormatRule
  | TextConditionalFormatRule
  | DateOccurringConditionalFormatRule
  | DuplicateUniqueConditionalFormatRule
  | TopBottomConditionalFormatRule
  | AboveAverageConditionalFormatRule
  | FormulaConditionalFormatRule
  | ColorScaleConditionalFormatRule
  | DataBarConditionalFormatRule
  | IconSetConditionalFormatRule;

export function iconSetCount(name: IconSetName): 3 | 4 | 5 {
  if (name.startsWith('5')) return 5;
  if (name.startsWith('4')) return 4;
  return 3;
}

export function defaultIconSetThresholds(name: IconSetName): readonly IconSetThreshold[] {
  const count = iconSetCount(name);
  if (count === 3) {
    return [
      { type: 'percent', value: '33', gte: true },
      { type: 'percent', value: '67', gte: true },
    ];
  }
  if (count === 4) {
    return [
      { type: 'percent', value: '25', gte: true },
      { type: 'percent', value: '50', gte: true },
      { type: 'percent', value: '75', gte: true },
    ];
  }
  return [
    { type: 'percent', value: '20', gte: true },
    { type: 'percent', value: '40', gte: true },
    { type: 'percent', value: '60', gte: true },
    { type: 'percent', value: '80', gte: true },
  ];
}

/**
 * Strips default false boolean flags and zero numeric offsets from a dxf style
 * so round-tripping through `.exlt` v1 `serializeStyle` / `readStyle` is exact.
 */
export function normalizeDxfStyle(style: CellStyle): CellStyle {
  const {
    bold, italic, underline, wrap, doubleUnderline, strikethrough, shrinkToFit, justifyLastLine,
    textRotation, indent, ...rest
  } = style;
  return {
    ...rest,
    ...(bold ? { bold: true } : {}),
    ...(italic ? { italic: true } : {}),
    ...(underline ? { underline: true } : {}),
    ...(wrap ? { wrap: true } : {}),
    ...(doubleUnderline ? { doubleUnderline: true } : {}),
    ...(strikethrough ? { strikethrough: true } : {}),
    ...(shrinkToFit ? { shrinkToFit: true } : {}),
    ...(justifyLastLine ? { justifyLastLine: true } : {}),
    ...(textRotation !== undefined && textRotation !== 0 ? { textRotation } : {}),
    ...(indent !== undefined && indent !== 0 ? { indent } : {}),
  };
}

export function normalizeRulePriorities(rules: readonly ConditionalFormatRule[]): readonly ConditionalFormatRule[] {
  if (rules.length === 0) return [];
  const indexed = rules.map((rule, index) => ({ rule, index }));
  indexed.sort((a, b) => a.rule.priority - b.rule.priority || a.index - b.index);
  return indexed.map(({ rule }, i) => (rule.priority === i + 1 ? rule : { ...rule, priority: i + 1 }));
}

export function extentToBox(area: CellExtent): ReferenceBox {
  return {
    top: area.row,
    left: area.column,
    bottom: area.row + area.rows - 1,
    right: area.column + area.columns - 1,
  };
}

export function boxToExtent(box: ReferenceBox): CellExtent {
  return {
    row: box.top,
    column: box.left,
    rows: box.bottom - box.top + 1,
    columns: box.right - box.left + 1,
  };
}

export function intersectExtent(a: CellExtent, b: CellExtent): CellExtent | undefined {
  const top = Math.max(a.row, b.row);
  const left = Math.max(a.column, b.column);
  const bottom = Math.min(a.row + a.rows - 1, b.row + b.rows - 1);
  const right = Math.min(a.column + a.columns - 1, b.column + b.columns - 1);
  if (top > bottom || left > right) return undefined;
  return { row: top, column: left, rows: bottom - top + 1, columns: right - left + 1 };
}

/** Splits `target \ cutout` into up to 4 non-overlapping rectangles. */
export function subtractExtent(target: CellExtent, cutout: CellExtent): CellExtent[] {
  const hit = intersectExtent(target, cutout);
  if (!hit) return [target];
  const tBottom = target.row + target.rows - 1;
  const tRight = target.column + target.columns - 1;
  const hBottom = hit.row + hit.rows - 1;
  const hRight = hit.column + hit.columns - 1;
  const parts: CellExtent[] = [];
  if (target.row < hit.row) {
    parts.push({ row: target.row, column: target.column, rows: hit.row - target.row, columns: target.columns });
  }
  if (hBottom < tBottom) {
    parts.push({ row: hBottom + 1, column: target.column, rows: tBottom - hBottom, columns: target.columns });
  }
  if (target.column < hit.column) {
    parts.push({ row: hit.row, column: target.column, rows: hit.rows, columns: hit.column - target.column });
  }
  if (hRight < tRight) {
    parts.push({ row: hit.row, column: hRight + 1, rows: hit.rows, columns: tRight - hRight });
  }
  return parts;
}

export function subtractExtents(areas: readonly CellExtent[], cutouts: readonly CellExtent[]): CellExtent[] {
  let current: CellExtent[] = [...areas];
  for (const cutout of cutouts) {
    if (current.length === 0) break;
    current = current.flatMap(area => subtractExtent(area, cutout));
  }
  return current;
}

function safeRewriteFormula(source: string, rewrite: (source: string) => string): string {
  try {
    return rewrite(source);
  } catch {
    return source;
  }
}

function rewriteCfvoThreshold<T extends CfvoThreshold>(
  threshold: T,
  rewrite: (source: string) => string,
): T {
  if (threshold.type !== 'formula' || threshold.value === undefined) return threshold;
  const raw = threshold.value;
  const formula = raw.startsWith('=') ? raw : '=' + raw;
  const rewritten = safeRewriteFormula(formula, rewrite);
  if (rewritten === formula) return threshold;
  const nextValue = raw.startsWith('=') ? rewritten : (rewritten.startsWith('=') ? rewritten.slice(1) : rewritten);
  return { ...threshold, value: nextValue };
}

export function rewriteConditionalFormatFormulas(
  rule: ConditionalFormatRule,
  rewrite: (source: string) => string,
): ConditionalFormatRule {
  switch (rule.kind) {
    case 'formula': {
      const formula = safeRewriteFormula(rule.formula, rewrite);
      return formula === rule.formula ? rule : { ...rule, formula };
    }
    case 'cellIs': {
      const f1 = rule.formula1.startsWith('=') ? safeRewriteFormula(rule.formula1, rewrite) : rule.formula1;
      const f2 = rule.formula2?.startsWith('=') ? safeRewriteFormula(rule.formula2, rewrite) : rule.formula2;
      if (f1 === rule.formula1 && f2 === rule.formula2) return rule;
      return { ...rule, formula1: f1, ...(f2 !== undefined ? { formula2: f2 } : {}) };
    }
    case 'colorScale': {
      let changed = false;
      const stops = rule.stops.map(stop => {
        const next = rewriteCfvoThreshold(stop, rewrite);
        if (next !== stop) changed = true;
        return next;
      });
      return changed ? { ...rule, stops: stops as unknown as typeof rule.stops } : rule;
    }
    case 'dataBar': {
      const min = rewriteCfvoThreshold(rule.min, rewrite);
      const max = rewriteCfvoThreshold(rule.max, rewrite);
      return min === rule.min && max === rule.max ? rule : { ...rule, min, max };
    }
    case 'iconSet': {
      let changed = false;
      const thresholds = rule.thresholds.map(t => {
        if (t.type !== 'formula') return t;
        const raw = t.value;
        const formula = raw.startsWith('=') ? raw : '=' + raw;
        const rewritten = safeRewriteFormula(formula, rewrite);
        if (rewritten === formula) return t;
        changed = true;
        const nextValue = raw.startsWith('=') ? rewritten : (rewritten.startsWith('=') ? rewritten.slice(1) : rewritten);
        return { ...t, value: nextValue };
      });
      return changed ? { ...rule, thresholds } : rule;
    }
    default:
      return rule;
  }
}

export function shiftExtentWithClamp(edit: AxisEdit, area: CellExtent): readonly CellExtent[] {
  const b = extentToBox(area);
  const shifted = shiftBox(edit, b);
  if (shifted !== undefined) {
    return shifted.map(boxToExtent);
  }
  // Insertion overflowed the outer boundary (e.g., whole-column/row CF rules).
  // Clamp the shifted end to sheet limits while preserving non-overlapping lane pieces.
  const limit = axisLimit(edit.axis);
  const vertical = edit.axis === 'row';
  const [first, last, laneFirst, laneLast] = vertical
    ? [b.top, b.bottom, b.left, b.right]
    : [b.left, b.right, b.top, b.bottom];
  const overlapFirst = Math.max(laneFirst, edit.lane?.[0] ?? laneFirst);
  const overlapLast = Math.min(laneLast, edit.lane?.[1] ?? laneLast);
  const parts: CellExtent[] = [];
  const push = (a: number, cLast: number, lFirst: number, lLast: number) => {
    parts.push(boxToExtent(
      vertical ? { top: a, bottom: cLast, left: lFirst, right: lLast } : { top: lFirst, bottom: lLast, left: a, right: cLast },
    ));
  };
  if (laneFirst < overlapFirst) push(first, last, laneFirst, overlapFirst - 1);
  if (overlapLast < laneLast) push(first, last, overlapLast + 1, laneLast);
  const shiftedFirst = shiftIndex(edit, first);
  if (shiftedFirst !== undefined) {
    push(shiftedFirst, Math.min(limit, last + edit.count), overlapFirst, overlapLast);
  }
  return parts;
}

export function shiftConditionalFormats(
  rules: readonly ConditionalFormatRule[] | undefined,
  ruleSheetName: string,
  editedSheetName: string,
  isSameSheet: boolean,
  edit: AxisEdit,
  sheetOrder?: readonly string[],
): readonly ConditionalFormatRule[] | undefined {
  if (!rules || rules.length === 0) return rules;
  let changed = false;
  let dropped = false;
  const nextRules: ConditionalFormatRule[] = [];
  for (const rule of rules) {
    let appliesTo = rule.appliesTo;
    if (isSameSheet) {
      const shiftedAreas = rule.appliesTo.flatMap(area => shiftExtentWithClamp(edit, area));
      if (shiftedAreas.length === 0) {
        changed = true;
        dropped = true;
        continue;
      }
      if (shiftedAreas.length !== rule.appliesTo.length ||
          shiftedAreas.some((area, idx) => {
            const prev = rule.appliesTo[idx]!;
            return area.row !== prev.row || area.column !== prev.column || area.rows !== prev.rows || area.columns !== prev.columns;
          })) {
        appliesTo = shiftedAreas.slice(0, conditionalFormatLimits.areasPerRule);
        changed = true;
      }
    }
    const rewritten = rewriteConditionalFormatFormulas(
      rule,
      source => shiftReferences(source, ruleSheetName, editedSheetName, edit, sheetOrder),
    );
    if (rewritten !== rule) changed = true;
    nextRules.push(appliesTo === rule.appliesTo ? rewritten : { ...rewritten, appliesTo });
  }
  if (!changed) return rules;
  return dropped ? normalizeRulePriorities(nextRules) : nextRules;
}

export function rewriteConditionalFormatsForSheetChange(
  rules: readonly ConditionalFormatRule[] | undefined,
  targetSheetName: string,
  replacementSheetName?: string,
  sheetOrder?: readonly string[],
): readonly ConditionalFormatRule[] | undefined {
  if (!rules || rules.length === 0) return rules;
  let changed = false;
  const next = rules.map(rule => {
    const rewritten = rewriteConditionalFormatFormulas(
      rule,
      source => rewriteSheetReferences(source, targetSheetName, replacementSheetName, sheetOrder),
    );
    if (rewritten !== rule) changed = true;
    return rewritten;
  });
  return changed ? next : rules;
}

export function cloneConditionalFormatsForSheetCopy(
  rules: readonly ConditionalFormatRule[] | undefined,
  sourceSheetName: string,
  copySheetName: string,
  makeId: IdFactory,
): readonly ConditionalFormatRule[] | undefined {
  if (!rules || rules.length === 0) return undefined;
  return rules.map(rule => {
    const rewritten = rewriteConditionalFormatFormulas(
      rule,
      source => rewriteSheetReferences(source, sourceSheetName, copySheetName),
    );
    return { ...rewritten, id: makeId() };
  });
}

export function withConditionalFormats(
  sheet: SheetDocument,
  rules: readonly ConditionalFormatRule[] | undefined,
): SheetDocument {
  if (rules === sheet.conditionalFormats) return sheet;
  const { conditionalFormats: _prev, ...rest } = sheet;
  return rules && rules.length > 0 ? { ...rest, conditionalFormats: rules } : rest;
}

export function clampRowRange(value: number): number {
  return Math.max(1, Math.min(documentLimits.rows, value));
}

export function remapExtentsForSort(
  areas: readonly CellExtent[],
  firstRow: number,
  lastSortRow: number,
  firstCol: number,
  lastSortCol: number,
  rowMap: ReadonlyMap<number, number>,
  maxAreas: number,
): readonly CellExtent[] | undefined {
  let areaChanged = false;
  const nextAreas: CellExtent[] = [];
  for (const area of areas) {
    const areaLastRow = area.row + area.rows - 1;
    const areaLastCol = area.column + area.columns - 1;
    if (areaLastRow < firstRow || area.row > lastSortRow || areaLastCol < firstCol || area.column > lastSortCol ||
        (area.row <= firstRow && areaLastRow >= lastSortRow)) {
      nextAreas.push(area);
      continue;
    }
    areaChanged = true;
    const midLeft = Math.max(area.column, firstCol);
    const midRight = Math.min(areaLastCol, lastSortCol);
    if (area.column < midLeft) {
      nextAreas.push({ row: area.row, column: area.column, rows: area.rows, columns: midLeft - area.column });
    }
    if (midRight < areaLastCol) {
      nextAreas.push({ row: area.row, column: midRight + 1, rows: area.rows, columns: areaLastCol - midRight });
    }
    const midCols = midRight - midLeft + 1;
    if (area.row < firstRow) {
      nextAreas.push({ row: area.row, column: midLeft, rows: firstRow - area.row, columns: midCols });
    }
    if (areaLastRow > lastSortRow) {
      nextAreas.push({ row: lastSortRow + 1, column: midLeft, rows: areaLastRow - lastSortRow, columns: midCols });
    }
    const mappedRows: number[] = [];
    const hitStart = Math.max(firstRow, area.row);
    const hitEnd = Math.min(lastSortRow, areaLastRow);
    for (let r = hitStart; r <= hitEnd; r++) {
      mappedRows.push(rowMap.get(r)!);
    }
    mappedRows.sort((a, b) => a - b);
    let runStart = mappedRows[0]!;
    let runEnd = runStart;
    for (let i = 1; i < mappedRows.length; i++) {
      const r = mappedRows[i]!;
      if (r === runEnd + 1) {
        runEnd = r;
      } else {
        nextAreas.push({ row: runStart, column: midLeft, rows: runEnd - runStart + 1, columns: midCols });
        runStart = r;
        runEnd = r;
      }
    }
    nextAreas.push({ row: runStart, column: midLeft, rows: runEnd - runStart + 1, columns: midCols });
  }
  return areaChanged ? nextAreas.slice(0, maxAreas) : undefined;
}

export function remapExtentsForRemovedRows(
  areas: readonly CellExtent[],
  firstRow: number,
  lastWorkRow: number,
  firstCol: number,
  lastWorkCol: number,
  rowMap: ReadonlyMap<number, number>,
  maxAreas: number,
): readonly CellExtent[] | undefined {
  let areaChanged = false;
  const nextAreas: CellExtent[] = [];
  for (const area of areas) {
    const areaLastRow = area.row + area.rows - 1;
    const areaLastCol = area.column + area.columns - 1;
    if (areaLastRow < firstRow || area.row > lastWorkRow || areaLastCol < firstCol || area.column > lastWorkCol ||
        (area.row < firstRow && areaLastRow > lastWorkRow)) {
      nextAreas.push(area);
      continue;
    }
    areaChanged = true;
    const midLeft = Math.max(area.column, firstCol);
    const midRight = Math.min(areaLastCol, lastWorkCol);
    if (area.column < midLeft) {
      nextAreas.push({ row: area.row, column: area.column, rows: area.rows, columns: midLeft - area.column });
    }
    if (midRight < areaLastCol) {
      nextAreas.push({ row: area.row, column: midRight + 1, rows: area.rows, columns: areaLastCol - midRight });
    }
    const midCols = midRight - midLeft + 1;
    const segments: [number, number][] = [];
    if (area.row < firstRow) segments.push([area.row, firstRow - 1]);
    const hitStart = Math.max(firstRow, area.row);
    const hitEnd = Math.min(lastWorkRow, areaLastRow);
    for (let r = hitStart; r <= hitEnd; r++) {
      const dest = rowMap.get(r);
      if (dest === undefined) continue;
      const last = segments[segments.length - 1];
      if (last && last[1] + 1 === dest) last[1] = dest;
      else segments.push([dest, dest]);
    }
    if (areaLastRow > lastWorkRow) {
      const last = segments[segments.length - 1];
      if (last && last[1] + 1 === lastWorkRow + 1) last[1] = areaLastRow;
      else segments.push([lastWorkRow + 1, areaLastRow]);
    }
    for (const [segStart, segEnd] of segments) {
      nextAreas.push({ row: segStart, column: midLeft, rows: segEnd - segStart + 1, columns: midCols });
    }
  }
  return areaChanged ? nextAreas.slice(0, maxAreas) : undefined;
}
