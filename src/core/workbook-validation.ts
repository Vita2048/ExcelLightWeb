import { isValidChartType, type ChartSeries } from './chart';
import { expandChangingCells, scenarioLimits } from './what-if';
import { isValidPivotStyle, pivotStyleElementKeys } from './pivot-style';
import { isCustomSlicerStyle, isValidSlicerStyle, slicerStyleElementKeys } from './slicer';
import {
  isCustomTimelineStyle,
  isValidTimelineStyle,
  timelineLevels,
  timelineStyleElementKeys,
} from './timeline';
import { isValidTableStyle, tableStyleElementKeys } from './table-style';
import {
  isThemeColorSlot,
  isThemeEffectPreset,
  themeColorSlots,
  type WorkbookTheme,
} from './theme';
import {
  commentLimits,
  isValidCommentGeometry,
  type CellComment,
} from './comment';
import {
  cellIsOperators, cfvoTypes, conditionalFormatLimits, dataBarAxisPositions, dataBarDirections, dataBarFillTypes,
  dateTimePeriods, iconSetCount, iconSetNames, textRuleOperators,
  type CfvoThreshold, type ConditionalFormatRule,
} from './conditional-format';
import {
  dataValidationErrorStyles, dataValidationImeModes, dataValidationLimits, dataValidationOperators, dataValidationTypes,
  type DataValidationRule,
} from './data-validation';
import {
  drawing3dLimits,
  isValidDrawing3dBevelPreset,
  isValidDrawing3dLightDirection,
  isValidDrawing3dLightRig,
  isValidDrawing3dMaterial,
} from './drawing-3d';
import {
  isValidDrawingLineDash, isValidMediaMimeType, mediaLimits,
  type DrawingBorderStyle, type DrawingHyperlink,
} from './drawing';
import {
  isValidConnectorArrowHead, isValidConnectorRouting, isValidShapePreset,
} from './shape-geometry';
import {
  pageSetupLimits,
  paperSizeCodes,
  type HeaderFooterSection,
  type PageHeaderFooter,
  type PaperSizeCode,
  type SheetPageSetup,
} from './page-setup';
import {
  hyperlinkLimits,
  isValidHyperlinkTarget,
  type CellHyperlink,
} from './hyperlink';
import {
  inkLimits,
  isValidInkEffect,
  isValidInkTool,
  type InkStroke,
} from './ink';
import {
  protectionLimits,
  sheetPermissionKeys,
  type ProtectedRange,
  type ProtectionPassword,
  type SheetProtection,
  type WorkbookProtection,
} from './protection';
import {
  cellRunStyleKeys,
  richTextLimits,
  type CellRunStyle,
  type CellTextRun,
} from './rich-text';
import {
  pivotAggregations, pivotReportLayouts, pivotShowValuesAsModes, pivotSubtotalPositions,
} from './pivot';
import {
  sparklineAxisScaleTypes, sparklineColorKeys, sparklineEmptyCellModes, sparklineLimits, sparklineTypes,
  type SparklineGroup,
} from './sparkline';
import { borderStyles, borderEdges } from './formats/borders';
import { fillPatterns, fillShadings, isFontFamily } from './formats/appearance';
import {
  cellKey, documentLimits as limits, DocumentError, formulaErrors, inRange, isCoordinate, worksheetViewport,
  type AxisDimension, type CellCache, type CellContent, type CellDocument, type CellExtent, type CellReference,
  type CellStyle, type Coordinate, type DocumentId, type FigurePlacement, type PythonFigure, type SheetDocument, type WorkbookDocument,
} from './workbook';
import { isValidWorkbookIdentifier } from './workbook-names';

const pythonBindingReference = /^=(?:(?:'(?:[^']|'')+'|[^!']+)!)?\$?[A-Za-z]+\$?[0-9]+(?::\$?[A-Za-z]+\$?[0-9]+)?$/u;

export function requireDocument(condition: unknown, message: string): asserts condition {
  if (!condition) throw new DocumentError(message);
}

export function validateId(id: DocumentId): void {
  requireDocument(typeof id === 'string' && id.trim().length > 0 && id.length <= 128 &&
    !/[\u0000-\u001f]/u.test(id) && id !== '00000000-0000-0000-0000-000000000000', 'Invalid document identity.');
}

export function validateTarget(target: CellReference, sheetIds: ReadonlySet<DocumentId>): void {
  requireDocument(!target.invalid && isCoordinate(target) && sheetIds.has(target.sheetId),
    'Cell reference is invalid or outside workbook limits.');
}

function validText(value: string, limit: number = limits.textLength): boolean {
  return typeof value === 'string' && value.length <= limit && !value.includes('\0');
}

export function ordinalNameKey(value: string): string {
  let key = '';
  for (const char of value) {
    const upper = char.toUpperCase();
    // Desktop ordinal comparisons use one-to-one case mappings and keep
    // the ASCII and non-ASCII ranges distinct.
    key += upper.length === char.length && (char <= '\x7f' || upper > '\x7f') ? upper : char;
  }
  return key;
}

// Count UTF-8 bytes without depending on a host encoder.
function utf8Length(source: string): number {
  let bytes = 0;
  for (const char of source) {
    const point = char.codePointAt(0)!;
    bytes += point <= 0x7f ? 1 : point <= 0x7ff ? 2 : point <= 0xffff ? 3 : 4;
  }
  return bytes;
}

export function validateCellValue(value: CellContent | CellCache, cache = false): void {
  requireDocument(value && typeof value === 'object', 'Cell value is missing.');
  if (cache) {
    const keys = Object.keys(value);
    const hasSerializedText = Object.hasOwn(value, 'serializedText');
    const serializedText = (value as { readonly serializedText?: unknown }).serializedText;
    requireDocument(Object.hasOwn(value, 'kind') && Object.hasOwn(value, 'value') &&
      keys.every(key => key === 'kind' || key === 'value' || key === 'serializedText') &&
      (!hasSerializedText || value.kind === 'number' && typeof serializedText === 'string' &&
        serializedText.length <= limits.textLength &&
        /^[\t\n\v\f\r ]*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?[\t\n\v\f\r ]*$/u.test(serializedText) &&
        Number(serializedText) === (value as { readonly value: number }).value),
    'Calculation cache must contain a kind and scalar value.');
  }
  switch (value.kind) {
    case 'number':
      return requireDocument(Number.isFinite(value.value), 'Numeric values must be finite.');
    case 'boolean':
      return requireDocument(typeof value.value === 'boolean', 'Invalid Boolean value.');
    case 'text':
      return requireDocument(validText(value.value), 'Cell text is missing, too long, or contains a NUL.');
    case 'error':
      return requireDocument(cache && formulaErrors.includes(value.value), 'Invalid calculation error.');
    case 'blank':
      return requireDocument(!cache, 'Invalid calculation cache.');
    case 'formula':
      requireDocument(!cache && validText(value.source, limits.formulaLength) &&
        value.source.length >= 2 && value.source.startsWith('='), 'A formula must start with = and have valid source text.');
      if (value.arrayExtent !== undefined) {
        const ext = value.arrayExtent;
        requireDocument(
          typeof ext === 'object' && ext !== null && !Array.isArray(ext) &&
          Object.keys(ext).every(k => k === 'rows' || k === 'columns') &&
          inRange(ext.rows, 1, limits.rows) &&
          inRange(ext.columns, 1, limits.columns) &&
          ext.rows * ext.columns <= 100_000,
          'Invalid CSE array formula extent.',
        );
      }
      return;
    case 'python': {
      validateId(value.blockId);
      requireDocument(!cache && validText(value.source, limits.pythonSourceBytes) &&
        utf8Length(value.source) <= limits.pythonSourceBytes, 'Invalid Python source (limit 1 MiB).');
      if (value.block) {
        requireDocument(value.block.id === value.blockId, 'Python block id must match.');
        requireDocument(value.block.source === value.source, 'Invalid Python id/source (limit 1 MiB).');
        requireDocument(Array.isArray(value.block.bindings) && value.block.bindings.length <= 100, 'Invalid or duplicate Python bindings.');
        const bindingNames = new Set<string>();
        for (const b of value.block.bindings) {
          requireDocument(b && typeof b.name === 'string' && /^[A-Za-z_][A-Za-z_0-9]{0,63}$/.test(b.name), 'Bindings need a unique name and one A1 cell/range reference.');
          requireDocument(!bindingNames.has(b.name), 'Invalid or duplicate Python bindings.');
          bindingNames.add(b.name);
          requireDocument(typeof b.reference === 'string' && b.reference.length <= 512 &&
            (b.reference === '=#REF!' || pythonBindingReference.test(b.reference)),
          'Bindings need a unique name and one A1 cell/range reference.');
        }
        if (value.block.status !== undefined) {
          requireDocument(['never', 'succeeded', 'failed', 'cancelled', 'timedOut', 'workerExited'].includes(value.block.status), 'Invalid Python status.');
        }
        if (value.block.error != null) {
          requireDocument(typeof value.block.error === 'string' && value.block.error.length <= 32767, 'Python metadata exceeds limits.');
        }
        if (value.block.inputFingerprint != null) {
          requireDocument(typeof value.block.inputFingerprint === 'string' && value.block.inputFingerprint.length <= 128, 'Python metadata exceeds limits.');
        }
        if (value.block.runtimeFingerprint != null) {
          requireDocument(typeof value.block.runtimeFingerprint === 'string' && value.block.runtimeFingerprint.length <= 128, 'Python metadata exceeds limits.');
        }
        if (value.block.lastValue != null) {
          validateCellValue(value.block.lastValue, true);
          requireDocument(value.block.hasResult, 'Python value requires result metadata.');
        }
        if (value.block.lastFigure != null) {
          requireDocument(value.block.hasResult && value.block.lastTable == null && value.block.lastValue == null, 'Invalid figure result metadata.');
          validateFigure(value.block.lastFigure);
        }
        if (value.block.lastTable != null) {
          const t = value.block.lastTable;
          requireDocument(inRange(t.rows, 1, limits.rows) && inRange(t.columns, 1, limits.columns) && t.rows * t.columns <= 100000, 'Invalid table shape/notices (limit 100,000 cells).');
          requireDocument(Array.isArray(t.cells) && t.cells.length === t.rows * t.columns, 'Invalid table shape/notices (limit 100,000 cells).');
          for (const cache of t.cells) {
            if (cache === null) continue;
            requireDocument(cache.kind !== 'error', 'Unsupported table value.');
            validateCellValue(cache, true);
          }
          requireDocument(Array.isArray(t.notices) && t.notices.length <= 100 && t.notices.every(n => typeof n === 'string' && n.length <= 32767), 'Invalid table shape/notices (limit 100,000 cells).');
          requireDocument(value.block.hasResult, 'Invalid Python table result metadata.');
          requireDocument(equalCache(t.cells[0] ?? null, value.block.lastValue ?? null), 'Python table anchor differs from its cached first value.');
        }
        if (value.block.spillActive) {
          requireDocument(value.block.lastTable != null, 'Invalid Python table result metadata.');
        }
        if (value.block.placements) {
          requireDocument(Array.isArray(value.block.placements) && value.block.placements.length <= 32, 'Invalid figure placements.');
        }
      }
      return;
    }
    default:
      throw new DocumentError('Unsupported cell value.');
  }
}

function equalCache(a: CellCache | null, b: CellCache | null): boolean {
  if (a === null && b === null) return true;
  if (a === null || b === null) return false;
  return a.kind === b.kind && (a as { value: unknown }).value === (b as { value: unknown }).value &&
    (a.kind !== 'number' || b.kind !== 'number' || a.serializedText === b.serializedText);
}

function validateFigure(fig: PythonFigure): void {
  requireDocument(fig && typeof fig.pngBase64 === 'string' && Number.isInteger(fig.width) && Number.isInteger(fig.height), 'Invalid figure.');
  requireDocument(fig.width >= 1 && fig.width <= 8192 && fig.height >= 1 && fig.height <= 8192 && fig.width * fig.height <= 16_000_000,
    'Figure exceeds 16 million pixels / 8192 pixels per side.');
  requireDocument(fig.pngBase64.length <= 22_369_624, 'Figure PNG exceeds 16 MiB.');
}



function validColor(value: string | undefined): boolean {
  return value === undefined || typeof value === 'string' && /^[0-9A-F]{6}$/u.test(value);
}

function validateStyle(style: CellStyle): void {
  requireDocument(style && typeof style === 'object' && !Array.isArray(style), 'Invalid cell style.');
  requireDocument(!style.doubleUnderline || style.underline, 'Double underline requires underline.');
  requireDocument(style.script === undefined || ['superscript', 'subscript'].includes(style.script), 'Invalid font script.');
  requireDocument(style.underlineKind === undefined || style.underline &&
    ['singleAccounting', 'doubleAccounting'].includes(style.underlineKind), 'Invalid underline style.');
  requireDocument(style.fontFamily === undefined || typeof style.fontFamily === 'string' && isFontFamily(style.fontFamily), 'Invalid font family.');
  requireDocument(style.fontSize === undefined || Number.isFinite(style.fontSize) &&
    style.fontSize >= 6 && style.fontSize <= 72, 'Font size must be 6 to 72 points.');
  requireDocument(style.alignment === undefined || ['left', 'center', 'right', 'fill', 'justify',
    'centerContinuous', 'distributed'].includes(style.alignment), 'Invalid horizontal alignment.');
  requireDocument(style.verticalAlignment === undefined ||
    ['top', 'center', 'bottom', 'justify', 'distributed'].includes(style.verticalAlignment), 'Invalid vertical alignment.');
  requireDocument(style.textRotation === undefined || style.textRotation === 255 ||
    inRange(style.textRotation, -90, 90), 'Invalid text rotation.');
  requireDocument(style.indent === undefined || inRange(style.indent, 0, 250), 'Invalid indent.');
  requireDocument(style.readingOrder === undefined || ['ltr', 'rtl'].includes(style.readingOrder), 'Invalid text direction.');
  requireDocument(style.locked === undefined || typeof style.locked === 'boolean', 'Invalid cell locked flag.');
  requireDocument(style.hidden === undefined || typeof style.hidden === 'boolean', 'Invalid cell hidden flag.');
  requireDocument(style.quotePrefix === undefined || typeof style.quotePrefix === 'boolean', 'Invalid cell quote prefix flag.');
  requireDocument(style.borders === undefined ||
    /^[trbl]{0,4}$/u.test(style.borders) && new Set(style.borders).size === style.borders.length, 'Invalid borders.');
  requireDocument(style.numberFormat === undefined || validText(style.numberFormat, limits.numberFormatLength) &&
    style.numberFormat.length > 0 && !/[\u0000-\u001f]/u.test(style.numberFormat), 'Invalid number format.');
  requireDocument(validColor(style.textRgb) && validColor(style.fillRgb), 'Colors must be six uppercase hex digits.');
  if (style.fillDetails !== undefined) {
    const fill = style.fillDetails;
    requireDocument(fill && typeof fill.pattern === 'string' && Object.hasOwn(fillPatterns, fill.pattern) && inRange(fill.variant ?? 0, 0, 3) &&
      validColor(fill.patternRgb) && validColor(fill.gradientRgb), 'Invalid fill effect.');
    requireDocument(fill.shading === undefined || fill.pattern === 'none' && fill.gradientRgb &&
      typeof fill.shading === 'string' && Object.hasOwn(fillShadings, fill.shading), 'Invalid gradient.');
  }
  if (style.borderDetails !== undefined) {
    requireDocument(style.borderDetails && typeof style.borderDetails === 'object', 'Invalid border detail.');
    const { diagonalUp, diagonalDown } = style.borderDetails;
    for (const [side, edge] of Object.entries(style.borderDetails)) {
      requireDocument(borderEdges.some(key => key === side) && edge && typeof edge.style === 'string' &&
        edge.style !== 'none' && Object.hasOwn(borderStyles, edge.style) && validColor(edge.rgb),
        'Invalid border detail.');
    }
    requireDocument(!diagonalUp || !diagonalDown ||
      diagonalUp.style === diagonalDown.style && diagonalUp.rgb === diagonalDown.rgb, 'Diagonal borders share a style and color.');
  }
}

export function validateExtent(extent: CellExtent): void {
  requireDocument(extent && isCoordinate(extent) &&
    inRange(extent.rows, 1, limits.rows - extent.row + 1) &&
    inRange(extent.columns, 1, limits.columns - extent.column + 1), 'Range is outside the sheet.');
}

/** 1 is the merge anchor, 2 is a covered cell, 0 is outside every merge. */
function mergeRole(merges: readonly CellExtent[], cell: Coordinate): 0 | 1 | 2 {
  for (const merge of merges) {
    if (cell.row < merge.row || cell.row >= merge.row + merge.rows ||
        cell.column < merge.column || cell.column >= merge.column + merge.columns) continue;
    return cell.row === merge.row && cell.column === merge.column ? 1 : 2;
  }
  return 0;
}

export function overlaps(a: CellExtent, b: CellExtent): boolean {
  return a.row < b.row + b.rows && b.row < a.row + a.rows &&
    a.column < b.column + b.columns && b.column < a.column + a.columns;
}

function validateDimensions(dimensions: readonly AxisDimension[], max: number): void {
  requireDocument(Array.isArray(dimensions), 'Sheet dimensions are missing.');
  const indexes = new Set<number>();
  for (const dimension of dimensions) {
    requireDocument(dimension && inRange(dimension.index, 1, max) && !indexes.has(dimension.index) &&
      (dimension.size === undefined || Number.isFinite(dimension.size) && dimension.size >= 4 && dimension.size <= 4096) &&
      (dimension.hidden === undefined || typeof dimension.hidden === 'boolean') &&
      (dimension.outlineLevel === undefined || inRange(dimension.outlineLevel, 1, 7)) &&
      (dimension.collapsed === undefined || typeof dimension.collapsed === 'boolean'), 'Invalid or duplicate dimension.');
    if (dimension.style !== undefined) validateStyle(dimension.style);
    indexes.add(dimension.index);
  }
}

import type { FilterClause, FilterComparisonOp, FilterCondition, SortLevel, SortOn } from './workbook';

const filterComparisonOps: ReadonlySet<FilterComparisonOp> = new Set([
  'eq', 'neq', 'gt', 'gte', 'lt', 'lte', 'beginsWith', 'endsWith', 'contains', 'notContains',
]);
const sortOnModes: ReadonlySet<SortOn> = new Set(['values', 'cellColor', 'fontColor', 'icon']);

function validateSortLevel(level: SortLevel, minCol: number, maxCol: number): void {
  requireDocument(level && typeof level === 'object' && inRange(level.column, minCol, maxCol) &&
    sortOnModes.has(level.on) && typeof level.ascending === 'boolean', 'Invalid sort level.');
  if (level.color !== undefined) {
    requireDocument(typeof level.color === 'string' && isFilterRgb(level.color), 'Invalid sort color.');
  }
  if (level.icon !== undefined) {
    requireDocument(typeof level.icon === 'string' && validText(level.icon, 64), 'Invalid sort icon.');
  }
  if (level.customList !== undefined) {
    requireDocument(Array.isArray(level.customList) && level.customList.length <= 256 &&
      level.customList.every(item => validText(item, 256)), 'Invalid custom sort list.');
  }
}

function isFilterRgb(rgb: string): boolean {
  return rgb === '' || /^[0-9A-F]{6}$/u.test(rgb);
}

function validateFilterClause(clause: FilterClause): void {
  requireDocument(clause && typeof clause === 'object' && filterComparisonOps.has(clause.op), 'Invalid filter operator.');
  if (typeof clause.value === 'number') {
    requireDocument(Number.isFinite(clause.value), 'Invalid numeric filter value.');
  } else {
    requireDocument(validText(clause.value), 'Invalid text filter value.');
  }
}

function validateFilterCondition(condition: FilterCondition): void {
  requireDocument(condition && typeof condition === 'object', 'Invalid filter condition.');
  switch (condition.kind) {
    case 'custom':
      requireDocument(condition.logic === 'and' || condition.logic === 'or', 'Invalid filter logic.');
      validateFilterClause(condition.first);
      if (condition.second !== undefined) validateFilterClause(condition.second);
      break;
    case 'top10':
      requireDocument(typeof condition.top === 'boolean' && typeof condition.percent === 'boolean' &&
        Number.isInteger(condition.count) && condition.count >= 1 && condition.count <= 500, 'Invalid Top 10 filter condition.');
      break;
    case 'average':
      requireDocument(typeof condition.above === 'boolean', 'Invalid average filter condition.');
      break;
    case 'color':
      requireDocument((condition.target === 'fill' || condition.target === 'font') &&
        typeof condition.rgb === 'string' && isFilterRgb(condition.rgb), 'Invalid color filter condition.');
      break;
    default:
      throw new DocumentError('Unsupported filter condition.');
  }
}

function validateFilter(filter: SheetDocument['filter']): void {
  if (filter === undefined) return;
  validateExtent(filter);
  const max = filter.column + filter.columns - 1;
  requireDocument(Array.isArray(filter.criteria) && filter.criteria.length <= filter.columns, 'Invalid filter criteria.');
  requireDocument(filter.sort === undefined || filter.sort && inRange(filter.sort.column, filter.column, max) &&
    typeof filter.sort.ascending === 'boolean', 'Invalid filter sort.');
  if (filter.sortLevels !== undefined) {
    requireDocument(Array.isArray(filter.sortLevels) && filter.sortLevels.length >= 1 && filter.sortLevels.length <= 64,
      'Invalid filter sort levels.');
    for (const level of filter.sortLevels) validateSortLevel(level, filter.column, max);
  }
  const columns = new Set<number>();
  for (const criterion of filter.criteria) {
    requireDocument(criterion && inRange(criterion.column, filter.column, max) && !columns.has(criterion.column),
      'Invalid or duplicate filter column.');
    columns.add(criterion.column);
    requireDocument(criterion.allowed !== undefined || criterion.condition !== undefined,
      'Filter criterion requires allowed values or a condition.');
    if (criterion.allowed !== undefined) {
      requireDocument(Array.isArray(criterion.allowed) && criterion.allowed.length <= limits.rows &&
        criterion.allowed.every((value: string) => validText(value)) &&
        new Set(criterion.allowed).size === criterion.allowed.length, 'Invalid or duplicate filter value.');
    }
    if (criterion.condition !== undefined) {
      validateFilterCondition(criterion.condition);
    }
  }
}

function validateSortState(sortState: SheetDocument['sortState']): void {
  if (sortState === undefined) return;
  requireDocument(typeof sortState === 'object' && sortState !== null, 'Invalid sort state.');
  validateExtent(sortState.range);
  requireDocument(typeof sortState.header === 'boolean' && typeof sortState.caseSensitive === 'boolean',
    'Invalid sort state flags.');
  requireDocument(Array.isArray(sortState.levels) && sortState.levels.length >= 1 && sortState.levels.length <= 64,
    'Invalid sort state levels.');
  const max = sortState.range.column + sortState.range.columns - 1;
  for (const level of sortState.levels) validateSortLevel(level, sortState.range.column, max);
}

function validateCfvoThreshold(threshold: CfvoThreshold): void {
  requireDocument(threshold && typeof threshold === 'object' && cfvoTypes.includes(threshold.type), 'Invalid conditional format threshold.');
  const needsValue = threshold.type === 'num' || threshold.type === 'percent' ||
    threshold.type === 'percentile' || threshold.type === 'formula';
  if (needsValue) {
    requireDocument(typeof threshold.value === 'string' && threshold.value.length > 0 &&
      validText(threshold.value, limits.formulaLength), 'Conditional format threshold requires a value.');
  } else {
    requireDocument(threshold.value === undefined || validText(threshold.value, limits.formulaLength),
      'Invalid conditional format threshold value.');
  }
}

function validateConditionalFormats(
  rules: readonly ConditionalFormatRule[] | undefined,
  addId: (id: DocumentId) => void,
): void {
  if (rules === undefined) return;
  requireDocument(Array.isArray(rules) && rules.length <= conditionalFormatLimits.rulesPerSheet,
    `A worksheet may contain at most ${conditionalFormatLimits.rulesPerSheet} conditional format rules.`);
  for (const rule of rules) {
    requireDocument(rule && typeof rule === 'object', 'Invalid conditional format rule.');
    addId(rule.id);
    requireDocument(Number.isInteger(rule.priority) && rule.priority >= 1, 'Conditional format priority must be a positive integer.');
    requireDocument(rule.stopIfTrue === undefined || typeof rule.stopIfTrue === 'boolean', 'Invalid conditional format stopIfTrue flag.');
    requireDocument(Array.isArray(rule.appliesTo) && rule.appliesTo.length >= 1 &&
      rule.appliesTo.length <= conditionalFormatLimits.areasPerRule, 'Conditional format rule requires at least one target range.');
    for (const area of rule.appliesTo) validateExtent(area);

    switch (rule.kind) {
      case 'cellIs': {
        requireDocument(cellIsOperators.includes(rule.operator), 'Invalid cellIs operator.');
        requireDocument(typeof rule.formula1 === 'string' && rule.formula1.length > 0 &&
          validText(rule.formula1, limits.formulaLength), 'Invalid cellIs formula1.');
        if (rule.operator === 'between' || rule.operator === 'notBetween') {
          requireDocument(typeof rule.formula2 === 'string' && rule.formula2.length > 0 &&
            validText(rule.formula2, limits.formulaLength), 'Invalid cellIs formula2.');
        } else {
          requireDocument(rule.formula2 === undefined || validText(rule.formula2, limits.formulaLength),
            'Invalid cellIs formula2.');
        }
        validateStyle(rule.dxf);
        break;
      }
      case 'text': {
        requireDocument(textRuleOperators.includes(rule.operator), 'Invalid text rule operator.');
        if (rule.operator === 'containsText' || rule.operator === 'notContainsText' ||
            rule.operator === 'beginsWith' || rule.operator === 'endsWith') {
          requireDocument(typeof rule.text === 'string' && rule.text.length > 0 && validText(rule.text),
            'Text conditional format rule requires search text.');
        } else {
          requireDocument(rule.text === undefined || validText(rule.text), 'Invalid conditional format text.');
        }
        validateStyle(rule.dxf);
        break;
      }
      case 'dateOccurring':
        requireDocument(dateTimePeriods.includes(rule.timePeriod), 'Invalid dateOccurring period.');
        validateStyle(rule.dxf);
        break;
      case 'duplicateUnique':
        requireDocument(rule.mode === 'duplicate' || rule.mode === 'unique', 'Invalid duplicateUnique mode.');
        validateStyle(rule.dxf);
        break;
      case 'topBottom':
        requireDocument(Number.isInteger(rule.rank) && rule.rank >= 1 && (!rule.percent || rule.rank <= 100),
          'Invalid topBottom rank.');
        requireDocument(typeof rule.bottom === 'boolean' && typeof rule.percent === 'boolean',
          'Invalid topBottom flags.');
        validateStyle(rule.dxf);
        break;
      case 'aboveAverage':
        requireDocument(typeof rule.above === 'boolean', 'Invalid aboveAverage flag.');
        requireDocument(rule.equalAverage === undefined || typeof rule.equalAverage === 'boolean',
          'Invalid aboveAverage equalAverage flag.');
        requireDocument(rule.stdDev === undefined || (Number.isInteger(rule.stdDev) && rule.stdDev >= 1 && rule.stdDev <= 3),
          'Invalid aboveAverage stdDev.');
        validateStyle(rule.dxf);
        break;
      case 'formula':
        requireDocument(typeof rule.formula === 'string' && rule.formula.startsWith('=') &&
          rule.formula.length >= 2 && validText(rule.formula, limits.formulaLength),
          'Formula conditional format rule must start with =.');
        validateStyle(rule.dxf);
        break;
      case 'colorScale':
        requireDocument(Array.isArray(rule.stops) && (rule.stops.length === 2 || rule.stops.length === 3),
          'Color scale requires 2 or 3 stops.');
        for (const stop of rule.stops) {
          validateCfvoThreshold(stop);
          requireDocument(typeof stop.color === 'string' && validColor(stop.color),
            'Color scale stop requires a 6-digit uppercase hex RGB.');
        }
        break;
      case 'dataBar':
        validateCfvoThreshold(rule.min);
        validateCfvoThreshold(rule.max);
        requireDocument(typeof rule.color === 'string' && validColor(rule.color), 'Data bar requires a valid hex color.');
        requireDocument(rule.fillType === undefined || dataBarFillTypes.includes(rule.fillType), 'Invalid dataBar fillType.');
        requireDocument(validColor(rule.borderColor) && validColor(rule.negativeColor) &&
          validColor(rule.negativeBorderColor) && validColor(rule.axisColor),
          'Data bar colors must be six uppercase hex digits.');
        requireDocument(rule.axisPosition === undefined || dataBarAxisPositions.includes(rule.axisPosition),
          'Invalid dataBar axisPosition.');
        requireDocument(rule.direction === undefined || dataBarDirections.includes(rule.direction),
          'Invalid dataBar direction.');
        requireDocument(rule.showValue === undefined || typeof rule.showValue === 'boolean',
          'Invalid dataBar showValue flag.');
        break;
      case 'iconSet': {
        requireDocument(iconSetNames.includes(rule.iconSet), 'Invalid iconSet name.');
        const expectedThresholds = iconSetCount(rule.iconSet) - 1;
        requireDocument(Array.isArray(rule.thresholds) && rule.thresholds.length === expectedThresholds,
          `Icon set ${rule.iconSet} requires ${expectedThresholds} thresholds.`);
        for (const t of rule.thresholds) {
          requireDocument(t && typeof t === 'object' &&
            (t.type === 'num' || t.type === 'percent' || t.type === 'percentile' || t.type === 'formula'),
            'Invalid iconSet threshold type.');
          requireDocument(typeof t.value === 'string' && t.value.length > 0 && validText(t.value, limits.formulaLength),
            'Icon set threshold requires a value.');
          requireDocument(t.gte === undefined || typeof t.gte === 'boolean', 'Invalid iconSet threshold gte flag.');
        }
        requireDocument(rule.reverse === undefined || typeof rule.reverse === 'boolean', 'Invalid iconSet reverse flag.');
        requireDocument(rule.showIconOnly === undefined || typeof rule.showIconOnly === 'boolean',
          'Invalid iconSet showIconOnly flag.');
        break;
      }
      default:
        throw new DocumentError('Unsupported conditional format rule kind.');
    }
  }
}

function validateSparklineGroups(
  groups: readonly SparklineGroup[] | undefined,
  addId: (id: DocumentId) => void,
): void {
  if (groups === undefined) return;
  requireDocument(Array.isArray(groups) && groups.length <= sparklineLimits.groupsPerSheet,
    `A worksheet may contain at most ${sparklineLimits.groupsPerSheet} sparkline groups.`);
  const usedLocations = new Set<number>();
  for (const group of groups) {
    requireDocument(group && typeof group === 'object', 'Invalid sparkline group.');
    addId(group.id);
    requireDocument(sparklineTypes.includes(group.type), 'Invalid sparkline type.');
    requireDocument(Array.isArray(group.sparklines) && group.sparklines.length >= 1 &&
      group.sparklines.length <= sparklineLimits.itemsPerGroup,
    'Sparkline group requires at least one sparkline.');
    for (const item of group.sparklines) {
      requireDocument(item && typeof item === 'object' && item.location && isCoordinate(item.location),
        'Sparkline location is outside the worksheet.');
      const key = cellKey(item.location);
      requireDocument(!usedLocations.has(key), 'Only one sparkline may occupy each worksheet cell.');
      usedLocations.add(key);
      requireDocument(typeof item.formula === 'string' && item.formula.trim().length > 0 &&
        validText(item.formula, limits.formulaLength),
      'Sparkline requires a valid data range.');
    }
    if (group.stylePreset !== undefined) {
      requireDocument(typeof group.stylePreset === 'string' && group.stylePreset.length > 0 && validText(group.stylePreset, 64),
        'Invalid sparkline style preset.');
    }
    if (group.lineWeight !== undefined) {
      requireDocument(Number.isFinite(group.lineWeight) &&
        group.lineWeight >= sparklineLimits.minLineWeight &&
        group.lineWeight <= sparklineLimits.maxLineWeight,
      `Sparkline lineWeight must be between ${sparklineLimits.minLineWeight} and ${sparklineLimits.maxLineWeight}.`);
    }
    if (group.displayEmptyCellsAs !== undefined) {
      requireDocument(sparklineEmptyCellModes.includes(group.displayEmptyCellsAs), 'Invalid sparkline empty cell display mode.');
    }
    for (const flag of [
      group.displayHidden, group.rightToLeft, group.displayXAxis,
      group.markers, group.high, group.low, group.first, group.last, group.negative, group.dateAxis,
    ]) {
      requireDocument(flag === undefined || typeof flag === 'boolean', 'Invalid sparkline boolean flag.');
    }
    if (group.dateAxisRange !== undefined) {
      requireDocument(typeof group.dateAxisRange === 'string' && group.dateAxisRange.trim().length > 0 &&
        validText(group.dateAxisRange, limits.formulaLength),
      'Invalid sparkline dateAxisRange.');
    }
    if (group.minAxisType !== undefined) {
      requireDocument(sparklineAxisScaleTypes.includes(group.minAxisType), 'Invalid sparkline minAxisType.');
    }
    if (group.maxAxisType !== undefined) {
      requireDocument(sparklineAxisScaleTypes.includes(group.maxAxisType), 'Invalid sparkline maxAxisType.');
    }
    if (group.manualMin !== undefined) {
      requireDocument(Number.isFinite(group.manualMin), 'Sparkline manualMin must be a finite number.');
    }
    if (group.manualMax !== undefined) {
      requireDocument(Number.isFinite(group.manualMax), 'Sparkline manualMax must be a finite number.');
    }
    if (group.colors !== undefined) {
      requireDocument(group.colors && typeof group.colors === 'object' && !Array.isArray(group.colors),
        'Invalid sparkline colors.');
      for (const [k, v] of Object.entries(group.colors)) {
        requireDocument((sparklineColorKeys as readonly string[]).includes(k) &&
          (v === undefined || typeof v === 'string' && validColor(v)),
        'Sparkline colors must be six uppercase hex digits.');
      }
    }
  }
}

function validateComments(comments: readonly CellComment[] | undefined): void {
  if (comments === undefined) return;
  requireDocument(Array.isArray(comments) && comments.length <= commentLimits.commentsPerSheet,
    `A worksheet may contain at most ${commentLimits.commentsPerSheet} comments.`);
  const seen = new Set<number>();
  for (const comment of comments) {
    requireDocument(comment && typeof comment === 'object', 'Invalid cell comment.');
    requireDocument(isCoordinate(comment), 'Comment coordinate is outside workbook limits.');
    const key = cellKey(comment);
    requireDocument(!seen.has(key), 'Duplicate comment coordinate.');
    seen.add(key);
    requireDocument(validText(comment.author, commentLimits.authorLength), 'Comment author is invalid.');
    requireDocument(validText(comment.text, commentLimits.textLength), 'Comment text is invalid.');
    requireDocument(isValidCommentGeometry(comment), 'Comment geometry is invalid.');
  }
}

function validateHyperlinks(hyperlinks: readonly CellHyperlink[] | undefined): void {
  if (hyperlinks === undefined) return;
  requireDocument(Array.isArray(hyperlinks) && hyperlinks.length <= hyperlinkLimits.hyperlinksPerSheet,
    `A worksheet may contain at most ${hyperlinkLimits.hyperlinksPerSheet} hyperlinks.`);
  const seen = new Set<number>();
  for (const link of hyperlinks) {
    requireDocument(link && typeof link === 'object', 'Invalid cell hyperlink.');
    requireDocument(isCoordinate(link), 'Hyperlink coordinate is outside workbook limits.');
    const key = cellKey(link);
    requireDocument(!seen.has(key), 'Duplicate hyperlink coordinate.');
    seen.add(key);
    const hasTarget = link.target !== undefined;
    const hasLocation = link.location !== undefined;
    requireDocument(hasTarget || hasLocation, 'Hyperlink requires a target URL or internal location.');
    if (link.target !== undefined) {
      requireDocument(typeof link.target === 'string' && isValidHyperlinkTarget(link.target), 'Hyperlink target URL is invalid or uses an unsupported scheme.');
    }
    if (link.location !== undefined) {
      requireDocument(typeof link.location === 'string' && link.location.trim().length > 0 &&
        validText(link.location, hyperlinkLimits.locationLength), 'Hyperlink location is invalid.');
    }
    if (link.tooltip !== undefined) {
      requireDocument(typeof link.tooltip === 'string' && validText(link.tooltip, hyperlinkLimits.tooltipLength),
        'Hyperlink ScreenTip is invalid.');
    }
  }
}

function validateHeaderFooterSection(section: HeaderFooterSection | undefined, label: string): void {
  if (section === undefined) return;
  requireDocument(typeof section === 'object' && section !== null && !Array.isArray(section), `Invalid ${label}.`);
  const allowed = new Set(['left', 'center', 'right']);
  requireDocument(Object.keys(section).every(k => allowed.has(k)), `Invalid ${label} property.`);
  for (const key of ['left', 'center', 'right'] as const) {
    const val = section[key];
    if (val !== undefined) {
      requireDocument(typeof val === 'string' && val.length <= pageSetupLimits.maxHeaderFooterLength,
        `${label}.${key} must be a string up to ${pageSetupLimits.maxHeaderFooterLength} characters.`);
    }
  }
}

function validateHeaderFooter(hf: PageHeaderFooter | undefined): void {
  if (hf === undefined) return;
  requireDocument(typeof hf === 'object' && hf !== null && !Array.isArray(hf), 'Invalid header/footer settings.');
  const allowed = new Set([
    'differentOddEven', 'differentFirst', 'scaleWithDoc', 'alignWithMargins',
    'oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter',
  ]);
  requireDocument(Object.keys(hf).every(k => allowed.has(k)), 'Invalid header/footer property.');
  requireDocument(hf.differentOddEven === undefined || typeof hf.differentOddEven === 'boolean', 'Invalid differentOddEven.');
  requireDocument(hf.differentFirst === undefined || typeof hf.differentFirst === 'boolean', 'Invalid differentFirst.');
  requireDocument(hf.scaleWithDoc === undefined || typeof hf.scaleWithDoc === 'boolean', 'Invalid scaleWithDoc.');
  requireDocument(hf.alignWithMargins === undefined || typeof hf.alignWithMargins === 'boolean', 'Invalid alignWithMargins.');
  validateHeaderFooterSection(hf.oddHeader, 'headerFooter.oddHeader');
  validateHeaderFooterSection(hf.oddFooter, 'headerFooter.oddFooter');
  validateHeaderFooterSection(hf.evenHeader, 'headerFooter.evenHeader');
  validateHeaderFooterSection(hf.evenFooter, 'headerFooter.evenFooter');
  validateHeaderFooterSection(hf.firstHeader, 'headerFooter.firstHeader');
  validateHeaderFooterSection(hf.firstFooter, 'headerFooter.firstFooter');
}

function validateBreaks(breaks: readonly number[] | undefined, maxIndex: number, label: string): void {
  if (breaks === undefined) return;
  requireDocument(Array.isArray(breaks), `Invalid ${label}.`);
  requireDocument(breaks.length <= pageSetupLimits.maxManualBreaks, `${label} exceeds the limit of ${pageSetupLimits.maxManualBreaks}.`);
  let prev = 1;
  for (const brk of breaks) {
    requireDocument(Number.isInteger(brk) && brk > prev && brk <= maxIndex, `${label} must be strictly increasing integers between 2 and ${maxIndex}.`);
    prev = brk;
  }
}

function validateProtectionPassword(password: ProtectionPassword | undefined, label: string): void {
  if (password === undefined) return;
  requireDocument(typeof password === 'object' && password !== null && !Array.isArray(password), `Invalid ${label}.`);
  const allowed = new Set(['algorithm', 'hash', 'salt', 'spinCount']);
  requireDocument(Object.keys(password).every(k => allowed.has(k)), `Invalid ${label} property.`);
  requireDocument(
    password.algorithm === 'SHA-512' || password.algorithm === 'SHA-256' || password.algorithm === 'legacy-xor',
    `Invalid ${label} algorithm.`,
  );
  requireDocument(
    typeof password.hash === 'string' && password.hash.length > 0 && password.hash.length <= protectionLimits.maxHashLength,
    `Invalid ${label} hash.`,
  );
  if (password.algorithm === 'legacy-xor') {
    requireDocument(/^[0-9A-Fa-f]{4}$/u.test(password.hash), `Invalid legacy ${label} hash.`);
  }
  if (password.salt !== undefined) {
    requireDocument(
      typeof password.salt === 'string' && password.salt.length <= protectionLimits.maxSaltLength,
      `Invalid ${label} salt.`,
    );
  }
  if (password.spinCount !== undefined) {
    requireDocument(
      Number.isInteger(password.spinCount) && password.spinCount >= 0 && password.spinCount <= protectionLimits.maxSpinCount,
      `Invalid ${label} spinCount.`,
    );
  }
}

function validateSheetProtection(protection: SheetProtection | undefined): void {
  if (protection === undefined) return;
  requireDocument(typeof protection === 'object' && protection !== null && !Array.isArray(protection), 'Invalid sheet protection.');
  const allowed = new Set<string>(['enabled', 'password', ...sheetPermissionKeys]);
  requireDocument(Object.keys(protection).every(k => allowed.has(k)), 'Invalid sheet protection property.');
  requireDocument(protection.enabled === true, 'Sheet protection enabled must be true.');
  validateProtectionPassword(protection.password, 'sheet protection password');
  for (const key of sheetPermissionKeys) {
    requireDocument(typeof protection[key] === 'boolean', `Invalid sheet protection flag ${key}.`);
  }
}

function validateWorkbookProtection(protection: WorkbookProtection | undefined): void {
  if (protection === undefined) return;
  requireDocument(typeof protection === 'object' && protection !== null && !Array.isArray(protection), 'Invalid workbook protection.');
  const allowed = new Set(['lockStructure', 'password']);
  requireDocument(Object.keys(protection).every(k => allowed.has(k)), 'Invalid workbook protection property.');
  requireDocument(protection.lockStructure === true, 'Workbook protection lockStructure must be true.');
  validateProtectionPassword(protection.password, 'workbook protection password');
}

function validateProtectedRanges(ranges: readonly ProtectedRange[] | undefined, addId: (id: DocumentId) => void): void {
  if (ranges === undefined) return;
  requireDocument(Array.isArray(ranges), 'Invalid protected ranges.');
  requireDocument(
    ranges.length <= protectionLimits.maxProtectedRangesPerSheet,
    `A worksheet may contain at most ${protectionLimits.maxProtectedRangesPerSheet} Allow Edit Ranges.`,
  );
  const allowed = new Set(['id', 'title', 'sqref', 'password']);
  const seenTitles = new Set<string>();
  for (const range of ranges) {
    requireDocument(typeof range === 'object' && range !== null && !Array.isArray(range), 'Invalid protected range.');
    requireDocument(Object.keys(range).every(k => allowed.has(k)), 'Invalid protected range property.');
    addId(range.id);
    requireDocument(
      typeof range.title === 'string' &&
      range.title.trim().length > 0 &&
      range.title.length <= protectionLimits.maxProtectedRangeTitleLength,
      'Invalid protected range title.',
    );
    const key = ordinalNameKey(range.title.trim());
    requireDocument(!seenTitles.has(key), `Duplicate Allow Edit Range title '${range.title}'.`);
    seenTitles.add(key);
    requireDocument(Array.isArray(range.sqref) && range.sqref.length > 0, 'Allow Edit Range must specify at least one cell range.');
    requireDocument(
      range.sqref.length <= protectionLimits.maxAreasPerProtectedRange,
      `Allow Edit Range may specify at most ${protectionLimits.maxAreasPerProtectedRange} areas.`,
    );
    for (const extent of range.sqref) validateExtent(extent);
    validateProtectionPassword(range.password, 'protected range password');
  }
}

function validatePageSetup(setup: SheetPageSetup | undefined): void {
  if (setup === undefined) return;
  requireDocument(typeof setup === 'object' && setup !== null && !Array.isArray(setup), 'Invalid page setup.');
  const allowed = new Set([
    'orientation', 'viewMode', 'zoomScale', 'showRowColHeaders', 'showFormulas', 'showGridlines', 'gridlineColor',
    'paperSize', 'margins', 'scaleMode', 'printQualityDpi', 'firstPageNumber',
    'printArea', 'printTitles', 'rowBreaks', 'colBreaks', 'headerFooter', 'sheetOptions',
  ]);
  requireDocument(Object.keys(setup).every(k => allowed.has(k)), 'Invalid page setup property.');
  if (setup.printQualityDpi !== undefined) {
    requireDocument(Number.isInteger(setup.printQualityDpi) && inRange(setup.printQualityDpi, 72, 2400),
      'Print quality must be an integer between 72 and 2400 dpi.');
  }
  if (setup.firstPageNumber !== undefined) {
    requireDocument(Number.isInteger(setup.firstPageNumber) && inRange(setup.firstPageNumber, 1, 9999),
      'First page number must be an integer between 1 and 9999.');
  }
  if (setup.orientation !== undefined) {
    requireDocument(setup.orientation === 'portrait' || setup.orientation === 'landscape', 'Invalid page orientation.');
  }
  if (setup.viewMode !== undefined) {
    requireDocument(
      setup.viewMode === 'normal' || setup.viewMode === 'pageBreakPreview' || setup.viewMode === 'pageLayout',
      'Invalid sheet view mode.',
    );
  }
  if (setup.zoomScale !== undefined) {
    requireDocument(
      Number.isInteger(setup.zoomScale) && inRange(setup.zoomScale, 10, 400),
      'Sheet zoom scale must be an integer between 10 and 400.',
    );
  }
  if (setup.showRowColHeaders !== undefined) {
    requireDocument(typeof setup.showRowColHeaders === 'boolean', 'Invalid showRowColHeaders value.');
  }
  if (setup.showFormulas !== undefined) {
    requireDocument(typeof setup.showFormulas === 'boolean', 'Invalid showFormulas value.');
  }
  if (setup.showGridlines !== undefined) {
    requireDocument(typeof setup.showGridlines === 'boolean', 'Invalid showGridlines value.');
  }
  if (setup.gridlineColor !== undefined) {
    requireDocument(typeof setup.gridlineColor === 'string' && /^[0-9A-Fa-f]{6}$/u.test(setup.gridlineColor),
      'Invalid gridlineColor value.');
  }
  if (setup.paperSize !== undefined) {
    requireDocument(paperSizeCodes.has(setup.paperSize as PaperSizeCode), 'Invalid paper size.');
  }
  if (setup.margins !== undefined) {
    const m = setup.margins;
    requireDocument(typeof m === 'object' && m !== null && !Array.isArray(m), 'Invalid page margins.');
    const mAllowed = new Set(['top', 'bottom', 'left', 'right', 'header', 'footer']);
    requireDocument(Object.keys(m).every(k => mAllowed.has(k)), 'Invalid page margin property.');
    for (const key of ['top', 'bottom', 'left', 'right', 'header', 'footer'] as const) {
      const val = m[key];
      requireDocument(typeof val === 'number' && Number.isFinite(val) && val >= 0 && val <= pageSetupLimits.maxMarginInches,
        `Page margin ${key} must be between 0 and ${pageSetupLimits.maxMarginInches} inches.`);
    }
  }
  if (setup.scaleMode !== undefined) {
    const s = setup.scaleMode;
    requireDocument(typeof s === 'object' && s !== null && !Array.isArray(s), 'Invalid scale mode.');
    if (s.kind === 'percent') {
      requireDocument(Object.keys(s).every(k => k === 'kind' || k === 'percent'), 'Invalid percent scale mode.');
      requireDocument(Number.isInteger(s.percent) && s.percent >= pageSetupLimits.minScale && s.percent <= pageSetupLimits.maxScale,
        `Scale percent must be between ${pageSetupLimits.minScale} and ${pageSetupLimits.maxScale}.`);
    } else if (s.kind === 'fitTo') {
      requireDocument(Object.keys(s).every(k => k === 'kind' || k === 'width' || k === 'height'), 'Invalid fitTo scale mode.');
      requireDocument(inRange(s.width, 0, pageSetupLimits.maxFitPages) && inRange(s.height, 0, pageSetupLimits.maxFitPages),
        `Fit-to page counts must be between 0 and ${pageSetupLimits.maxFitPages}.`);
    } else {
      throw new DocumentError('Invalid scale mode kind.');
    }
  }
  if (setup.printArea !== undefined) {
    validateExtent(setup.printArea);
  }
  if (setup.printTitles !== undefined) {
    const pt = setup.printTitles;
    requireDocument(typeof pt === 'object' && pt !== null && !Array.isArray(pt), 'Invalid print titles.');
    requireDocument(Object.keys(pt).every(k => k === 'repeatRows' || k === 'repeatColumns'), 'Invalid print titles property.');
    if (pt.repeatRows !== undefined) {
      const rr = pt.repeatRows;
      requireDocument(typeof rr === 'object' && rr !== null && !Array.isArray(rr), 'Invalid repeatRows.');
      requireDocument(Object.keys(rr).every(k => k === 'start' || k === 'end'), 'Invalid repeatRows property.');
      requireDocument(inRange(rr.start, 1, limits.rows) && inRange(rr.end, rr.start, limits.rows), 'Invalid repeatRows range.');
    }
    if (pt.repeatColumns !== undefined) {
      const rc = pt.repeatColumns;
      requireDocument(typeof rc === 'object' && rc !== null && !Array.isArray(rc), 'Invalid repeatColumns.');
      requireDocument(Object.keys(rc).every(k => k === 'start' || k === 'end'), 'Invalid repeatColumns property.');
      requireDocument(inRange(rc.start, 1, limits.columns) && inRange(rc.end, rc.start, limits.columns), 'Invalid repeatColumns range.');
    }
  }
  validateBreaks(setup.rowBreaks, limits.rows, 'rowBreaks');
  validateBreaks(setup.colBreaks, limits.columns, 'colBreaks');
  validateHeaderFooter(setup.headerFooter);
  if (setup.sheetOptions !== undefined) {
    const so = setup.sheetOptions;
    requireDocument(typeof so === 'object' && so !== null && !Array.isArray(so), 'Invalid sheet print options.');
    const soAllowed = new Set([
      'printGridlines', 'printHeadings', 'centerHorizontally', 'centerVertically',
      'pageOrder', 'blackAndWhite', 'draftQuality', 'printComments', 'cellErrorsAs',
    ]);
    requireDocument(Object.keys(so).every(k => soAllowed.has(k)), 'Invalid sheet print option property.');
    for (const key of ['printGridlines', 'printHeadings', 'centerHorizontally', 'centerVertically', 'blackAndWhite', 'draftQuality'] as const) {
      requireDocument(so[key] === undefined || typeof so[key] === 'boolean', `Invalid sheetOptions.${key}.`);
    }
    requireDocument(so.printComments === undefined || ['none', 'atEnd', 'asDisplayed'].includes(so.printComments),
      'Invalid sheetOptions.printComments.');
    requireDocument(so.cellErrorsAs === undefined || ['displayed', 'blank', 'dash', 'na'].includes(so.cellErrorsAs),
      'Invalid sheetOptions.cellErrorsAs.');
    requireDocument(so.pageOrder === undefined || so.pageOrder === 'downThenOver' || so.pageOrder === 'overThenDown',
      'Invalid sheetOptions.pageOrder.');
  }
}

function validateInkStrokes(
  strokes: readonly InkStroke[] | undefined,
  addId: (id: DocumentId) => void,
): void {
  if (strokes === undefined) return;
  requireDocument(Array.isArray(strokes) && strokes.length <= inkLimits.maxStrokesPerSheet,
    `A worksheet may contain at most ${inkLimits.maxStrokesPerSheet} ink strokes.`);
  let totalPoints = 0;
  for (const stroke of strokes) {
    requireDocument(stroke && typeof stroke === 'object', 'Invalid ink stroke.');
    addId(stroke.id);
    requireDocument(isValidInkTool(stroke.tool), 'Invalid ink tool.');
    requireDocument(typeof stroke.colorRgb === 'string' && validColor(stroke.colorRgb),
      'Ink stroke color must be six uppercase hex digits.');
    if (stroke.effect !== undefined) {
      requireDocument(isValidInkEffect(stroke.effect), 'Invalid ink effect.');
    }
    requireDocument(
      typeof stroke.width === 'number' && Number.isFinite(stroke.width) &&
      stroke.width >= inkLimits.minWidth && stroke.width <= inkLimits.maxWidth,
      `Ink stroke width must be between ${inkLimits.minWidth} and ${inkLimits.maxWidth}.`,
    );
    requireDocument(
      typeof stroke.opacity === 'number' && Number.isFinite(stroke.opacity) &&
      stroke.opacity >= inkLimits.minOpacity && stroke.opacity <= inkLimits.maxOpacity,
      `Ink stroke opacity must be between ${inkLimits.minOpacity} and ${inkLimits.maxOpacity}.`,
    );
    if (stroke.dash !== undefined) {
      requireDocument(isValidDrawingLineDash(stroke.dash), 'Invalid ink line dash.');
    }
    if (stroke.name !== undefined) {
      requireDocument(typeof stroke.name === 'string' && validText(stroke.name, inkLimits.maxNameLength),
        'Invalid ink stroke name.');
    }
    if (stroke.zIndex !== undefined) {
      requireDocument(typeof stroke.zIndex === 'number' && Number.isFinite(stroke.zIndex),
        'Invalid ink stroke zIndex.');
    }
    if (stroke.rotation !== undefined) {
      requireDocument(
        typeof stroke.rotation === 'number' && Number.isFinite(stroke.rotation) && stroke.rotation >= -360 && stroke.rotation <= 360,
        'Invalid ink stroke rotation.',
      );
    }
    if (stroke.groupId !== undefined) {
      validateId(stroke.groupId);
    }
    for (const flag of [stroke.hidden, stroke.lockAspectRatio, stroke.decorative]) {
      requireDocument(flag === undefined || typeof flag === 'boolean', 'Invalid ink boolean flag.');
    }
    if (stroke.altText !== undefined) {
      requireDocument(typeof stroke.altText === 'string' && validText(stroke.altText, inkLimits.maxAltTextLength),
        'Invalid ink stroke alt text.');
    }
    requireDocument(
      Array.isArray(stroke.points) && stroke.points.length >= 1 &&
      stroke.points.length <= inkLimits.maxPointsPerStroke,
      `Ink stroke must contain between 1 and ${inkLimits.maxPointsPerStroke} points.`,
    );
    totalPoints += stroke.points.length;
    requireDocument(totalPoints <= inkLimits.maxTotalPointsPerSheet,
      `A worksheet may contain at most ${inkLimits.maxTotalPointsPerSheet} ink points.`);
    for (const point of stroke.points) {
      requireDocument(
        point && typeof point === 'object' &&
        typeof point.x === 'number' && Number.isFinite(point.x) &&
        point.x >= 0 && point.x <= inkLimits.maxCoordinate &&
        typeof point.y === 'number' && Number.isFinite(point.y) &&
        point.y >= 0 && point.y <= inkLimits.maxCoordinate,
        'Invalid ink point coordinates.',
      );
      if (point.pressure !== undefined) {
        requireDocument(
          typeof point.pressure === 'number' && Number.isFinite(point.pressure) &&
          point.pressure >= 0 && point.pressure <= 1,
          'Ink point pressure must be between 0 and 1.',
        );
      }
    }
  }
}

function validateDataValidations(
  rules: readonly DataValidationRule[] | undefined,
  addId: (id: DocumentId) => void,
): void {
  if (rules === undefined) return;
  requireDocument(Array.isArray(rules) && rules.length <= dataValidationLimits.rulesPerSheet,
    `A worksheet may contain at most ${dataValidationLimits.rulesPerSheet} data validation rules.`);
  for (const rule of rules) {
    requireDocument(rule && typeof rule === 'object', 'Invalid data validation rule.');
    addId(rule.id);
    requireDocument(Array.isArray(rule.sqref) && rule.sqref.length >= 1 &&
      rule.sqref.length <= dataValidationLimits.areasPerRule,
    'Data validation rule requires between 1 and 1000 range areas.');
    for (const area of rule.sqref) {
      validateExtent(area);
    }
    requireDocument(dataValidationTypes.includes(rule.type), 'Invalid data validation type.');
    if (rule.operator !== undefined) {
      requireDocument(dataValidationOperators.includes(rule.operator), 'Invalid data validation operator.');
    }
    if (rule.formula1 !== undefined) {
      requireDocument(typeof rule.formula1 === 'string' && validText(rule.formula1, limits.formulaLength),
        'Invalid data validation formula1.');
    }
    if (rule.formula2 !== undefined) {
      requireDocument(typeof rule.formula2 === 'string' && validText(rule.formula2, limits.formulaLength),
        'Invalid data validation formula2.');
    }
    for (const flag of [rule.allowBlank, rule.showDropDown, rule.showInputMessage, rule.showErrorMessage]) {
      requireDocument(flag === undefined || typeof flag === 'boolean', 'Invalid data validation boolean flag.');
    }
    if (rule.errorStyle !== undefined) {
      requireDocument(dataValidationErrorStyles.includes(rule.errorStyle), 'Invalid data validation error style.');
    }
    if (rule.imeMode !== undefined) {
      requireDocument(dataValidationImeModes.includes(rule.imeMode), 'Invalid data validation IME mode.');
    }
    if (rule.inputTitle !== undefined) {
      requireDocument(typeof rule.inputTitle === 'string' && validText(rule.inputTitle, dataValidationLimits.maxTitleLength),
        'Invalid data validation input title.');
    }
    if (rule.inputMessage !== undefined) {
      requireDocument(typeof rule.inputMessage === 'string' && validText(rule.inputMessage, dataValidationLimits.maxMessageLength),
        'Invalid data validation input message.');
    }
    if (rule.errorTitle !== undefined) {
      requireDocument(typeof rule.errorTitle === 'string' && validText(rule.errorTitle, dataValidationLimits.maxTitleLength),
        'Invalid data validation error title.');
    }
    if (rule.errorMessage !== undefined) {
      requireDocument(typeof rule.errorMessage === 'string' && validText(rule.errorMessage, dataValidationLimits.maxMessageLength),
        'Invalid data validation error message.');
    }
  }
}

interface ValidatedSheetSummary {
  readonly normalizedName: string;
  readonly ids: readonly DocumentId[];
  readonly blockIds: readonly DocumentId[];
  readonly cellCount: number;
  readonly formulaCount: number;
}

const validatedSheetCache = new WeakMap<SheetDocument, ValidatedSheetSummary>();

function validateSheets(
  document: WorkbookDocument,
  addId: (id: DocumentId) => void,
  addKnownId: (id: DocumentId) => void,
): void {
  const sheetNames = new Set<string>();
  const blocks = new Set<DocumentId>();
  let cells = 0;
  let formulas = 0;
  for (const sheet of document.sheets) {
    requireDocument(sheet, 'Sheet is missing.');
    if (Object.isFrozen(sheet)) {
      const cached = validatedSheetCache.get(sheet);
      if (cached) {
        requireDocument(!sheetNames.has(cached.normalizedName), 'Duplicate sheet name.');
        sheetNames.add(cached.normalizedName);
        cells += cached.cellCount;
        requireDocument(cells <= limits.cells, `A workbook may contain at most ${limits.cells.toLocaleString('en-US')} populated cells.`);
        formulas += cached.formulaCount;
        requireDocument(formulas <= limits.formulas, 'A workbook may contain at most 10,000 formulas.');
        for (const blockId of cached.blockIds) {
          requireDocument(!blocks.has(blockId), 'Duplicate Python block identity.');
          blocks.add(blockId);
        }
        for (const id of cached.ids) addKnownId(id);
        continue;
      }
    }
    const localIds: DocumentId[] = [];
    const localBlockIds: DocumentId[] = [];
    let localFormulas = 0;
    const recordId = (id: DocumentId) => {
      addId(id);
      localIds.push(id);
    };
    recordId(sheet.id);
    requireDocument(validText(sheet.name, limits.sheetNameLength) && sheet.name.trim() &&
      !/^'|'$|[\u0000-\u001f:\\/?*\[\]]/u.test(sheet.name), 'Invalid sheet name.');
    requireDocument(sheet.kind === undefined || sheet.kind === 'worksheet' || sheet.kind === 'chartsheet', 'Invalid sheet kind.');
    requireDocument(sheet.hidden === undefined || typeof sheet.hidden === 'boolean', 'Invalid sheet visibility.');
    const normalizedName = ordinalNameKey(sheet.name);
    requireDocument(!sheetNames.has(normalizedName), 'Duplicate sheet name.');
    sheetNames.add(normalizedName);
    validateDimensions(sheet.rows, limits.rows);
    validateDimensions(sheet.columns, limits.columns);
    validateFilter(sheet.filter);
    validateSortState(sheet.sortState);
    validateConditionalFormats(sheet.conditionalFormats, recordId);
    validateSparklineGroups(sheet.sparklineGroups, recordId);
    validateDataValidations(sheet.dataValidations, recordId);
    validateComments(sheet.comments);
    validateHyperlinks(sheet.hyperlinks);
    validateInkStrokes(sheet.inkStrokes, recordId);
    validatePageSetup(sheet.pageSetup);
    validateSheetProtection(sheet.protection);
    validateProtectedRanges(sheet.protectedRanges, recordId);
  if (sheet.scenarios !== undefined) {
    requireDocument(Array.isArray(sheet.scenarios), 'Sheet scenarios must be an array.');
    requireDocument(sheet.scenarios.length <= scenarioLimits.maxScenariosPerSheet, 'Too many scenarios on sheet.');
    const seenNames = new Set<string>();
    for (const sc of sheet.scenarios) {
      requireDocument(sc && typeof sc === 'object', 'Invalid scenario.');
      recordId(sc.id);
      requireDocument(typeof sc.name === 'string' && sc.name.trim().length > 0 && sc.name.length <= scenarioLimits.maxNameLength, 'Invalid scenario name.');
      const key = sc.name.trim().toUpperCase();
      requireDocument(!seenNames.has(key), 'Duplicate scenario name.');
      seenNames.add(key);
      requireDocument(Array.isArray(sc.changingCells) && sc.changingCells.length > 0, 'Scenario changingCells required.');
      expandChangingCells(sc.changingCells);
      requireDocument(Array.isArray(sc.values) && sc.values.length <= scenarioLimits.maxChangingCells, 'Invalid scenario values.');
      for (const v of sc.values) {
        requireDocument(
          v && typeof v === 'object' &&
          Number.isInteger(v.row) && v.row >= 1 && v.row <= limits.rows &&
          Number.isInteger(v.column) && v.column >= 1 && v.column <= limits.columns &&
          typeof v.value === 'string' && v.value.length <= limits.textLength,
          'Invalid scenario cell value.',
        );
        if (v.numFmtId !== undefined) {
          requireDocument(Number.isInteger(v.numFmtId) && v.numFmtId >= 0, 'Invalid scenario numFmtId.');
        }
      }
      if (sc.comment !== undefined) requireDocument(typeof sc.comment === 'string' && sc.comment.length <= scenarioLimits.maxCommentLength, 'Invalid scenario comment.');
      if (sc.user !== undefined) requireDocument(typeof sc.user === 'string' && sc.user.length <= scenarioLimits.maxNameLength, 'Invalid scenario user.');
      if (sc.locked !== undefined) requireDocument(typeof sc.locked === 'boolean', 'Invalid scenario locked flag.');
      if (sc.hidden !== undefined) requireDocument(typeof sc.hidden === 'boolean', 'Invalid scenario hidden flag.');
    }
  }
  if (sheet.scenarioCurrent !== undefined) {
    requireDocument(Number.isInteger(sheet.scenarioCurrent) && sheet.scenarioCurrent >= 0, 'Invalid scenarioCurrent.');
  }
  if (sheet.scenarioShow !== undefined) {
    requireDocument(Number.isInteger(sheet.scenarioShow) && sheet.scenarioShow >= 0, 'Invalid scenarioShow.');
  }
    if (sheet.defaultRowHeight !== undefined) {
      requireDocument(Number.isFinite(sheet.defaultRowHeight) && sheet.defaultRowHeight >= 4 && sheet.defaultRowHeight <= 4096,
        'Default row height must be between 4 and 4096.');
    }
    if (sheet.defaultColumnWidth !== undefined) {
      requireDocument(Number.isFinite(sheet.defaultColumnWidth) && sheet.defaultColumnWidth >= 4 && sheet.defaultColumnWidth <= 4096,
        'Default column width must be between 4 and 4096.');
    }
    if (sheet.tabColor !== undefined) {
      requireDocument(typeof sheet.tabColor === 'string' && /^[0-9A-F]{6}$/u.test(sheet.tabColor),
        'Sheet tab color must be a 6-digit uppercase hex RGB color.');
    }
    requireDocument(sheet.frozenPanes && inRange(sheet.frozenPanes.rows, 0, limits.rows - 1) &&
      inRange(sheet.frozenPanes.columns, 0, limits.columns - 1), 'Invalid frozen panes.');
    if (sheet.outline !== undefined) {
      requireDocument(typeof sheet.outline === 'object' && sheet.outline !== null && !Array.isArray(sheet.outline), 'Invalid outline settings.');
      const keys = Object.keys(sheet.outline);
      requireDocument(keys.every(k => k === 'summaryBelow' || k === 'summaryRight'), 'Invalid outline settings.');
      requireDocument((sheet.outline.summaryBelow === undefined || typeof sheet.outline.summaryBelow === 'boolean') &&
        (sheet.outline.summaryRight === undefined || typeof sheet.outline.summaryRight === 'boolean'), 'Invalid outline settings.');
    }
    requireDocument(Array.isArray(sheet.cells) && Array.isArray(sheet.merges), 'Sheet cells or merges are missing.');
    if (sheet.kind === 'chartsheet') {
      requireDocument(
        sheet.cells.length === 0 &&
        sheet.merges.length === 0 &&
        sheet.rows.length === 0 &&
        sheet.columns.length === 0 &&
        sheet.frozenPanes.rows === 0 &&
        sheet.frozenPanes.columns === 0,
        'Chart sheets cannot contain cells, merges, row/column dimensions, or frozen panes.',
      );
    }
    cells += sheet.cells.length;
    requireDocument(cells <= limits.cells, `A workbook may contain at most ${limits.cells.toLocaleString('en-US')} populated cells.`);

    // Overlap is pairwise. Covered cells are found from populated records, not a grid bitmap.
    for (const merge of sheet.merges) {
      validateExtent(merge);
      requireDocument(merge.rows * merge.columns >= 2, 'A merge requires at least two cells.');
    }
    for (let index = 0; index < sheet.merges.length; index++) {
      for (let other = index + 1; other < sheet.merges.length; other++) {
        requireDocument(!overlaps(sheet.merges[index]!, sheet.merges[other]!), 'Merged ranges overlap.');
      }
    }

    const addresses = new Set<number>();
    const cseBoxes: CellExtent[] = [];
    for (const cell of sheet.cells) {
      requireDocument(cell && isCoordinate(cell), 'Cell is outside the sheet.');
      const key = cellKey(cell);
      requireDocument(!addresses.has(key), 'Duplicate cell coordinate.');
      addresses.add(key);
      addId(cell.id);
      localIds.push(cell.id);
      if (cell.spillOwner !== undefined) {
        validateId(cell.spillOwner);
      }
      if (cell.spillKind !== undefined) {
        requireDocument(cell.spillKind === 'python' || cell.spillKind === 'formula' || cell.spillKind === 'pivot', 'Invalid spill kind.');
        requireDocument(cell.spillOwner !== undefined, 'Spill kind requires spill ownership.');
      }
      if (cell.spillExtent !== undefined) {
        requireDocument(cell.content.kind === 'formula' && inRange(cell.spillExtent.rows, 1, limits.rows) &&
          inRange(cell.spillExtent.columns, 1, limits.columns) && cell.spillExtent.rows * cell.spillExtent.columns <= 100_000,
          'Invalid formula spill extent.');
      }
      validateCellValue(cell.content);
      if (cell.content.kind === 'formula') {
        localFormulas++;
        requireDocument(++formulas <= limits.formulas, 'A workbook may contain at most 10,000 formulas.');
        if (cell.content.arrayExtent !== undefined) {
          const ext: CellExtent = {
            row: cell.row,
            column: cell.column,
            rows: cell.content.arrayExtent.rows,
            columns: cell.content.arrayExtent.columns,
          };
          requireDocument(
            ext.row + ext.rows - 1 <= limits.rows && ext.column + ext.columns - 1 <= limits.columns,
            'CSE array formula exceeds worksheet bounds.',
          );
          if (ext.rows * ext.columns > 1) {
            requireDocument(
              !sheet.merges.some(merge => overlaps(merge, ext)),
              'CSE array formula cannot overlap merged cells.',
            );
          }
          cseBoxes.push(ext);
        }
      }
      if (cell.content.kind === 'python') {
        requireDocument(!blocks.has(cell.content.blockId), 'Duplicate Python block identity.');
        blocks.add(cell.content.blockId);
        localBlockIds.push(cell.content.blockId);
      }
      const merged = mergeRole(sheet.merges, cell);
      requireDocument(!(merged && cell.content.kind === 'python'),
        'Cannot put this cell in a merged range.');
      requireDocument(cell.requiresExternalCalculation === undefined || cell.requiresExternalCalculation === false ||
        cell.requiresExternalCalculation === true && cell.content.kind === 'formula', 'External calculation requires a formula.');
      requireDocument(cell.content.kind !== 'blank' || cell.style !== undefined || cell.cache !== undefined || cell.spillOwner !== undefined,
        'Blank cells are omitted unless they carry a style, cache or spill ownership.');
      if (cell.style !== undefined) validateStyle(cell.style);
      if (cell.richText !== undefined) validateCellRichText(cell);
      if (cell.cache !== undefined) validateCellValue(cell.cache, true);
    }
    for (let index = 0; index < cseBoxes.length; index++) {
      for (let other = index + 1; other < cseBoxes.length; other++) {
        requireDocument(!overlaps(cseBoxes[index]!, cseBoxes[other]!), 'CSE array formulas cannot overlap.');
      }
    }
    if (Object.isFrozen(sheet)) {
      validatedSheetCache.set(sheet, {
        normalizedName,
        ids: localIds,
        blockIds: localBlockIds,
        cellCount: sheet.cells.length,
        formulaCount: localFormulas,
      });
    }
  }
}

const allowedRunStyleKeys = new Set<string>(cellRunStyleKeys);

function validateRunStyle(style: CellRunStyle): void {
  requireDocument(style && typeof style === 'object' && !Array.isArray(style), 'Invalid rich text run style.');
  for (const key of Object.keys(style)) {
    requireDocument(allowedRunStyleKeys.has(key), `Unsupported rich text style property "${key}".`);
  }
  requireDocument(!style.doubleUnderline || style.underline !== false, 'Double underline requires underline.');
  requireDocument(style.script === undefined || ['superscript', 'subscript'].includes(style.script), 'Invalid font script.');
  requireDocument(
    style.underlineKind === undefined ||
      (style.underline !== false && ['singleAccounting', 'doubleAccounting'].includes(style.underlineKind)),
    'Invalid underline style.',
  );
  requireDocument(
    style.fontFamily === undefined || (typeof style.fontFamily === 'string' && isFontFamily(style.fontFamily)),
    'Invalid font family.',
  );
  requireDocument(
    style.fontSize === undefined || (Number.isFinite(style.fontSize) && style.fontSize >= 6 && style.fontSize <= 72),
    'Font size must be 6 to 72 points.',
  );
  requireDocument(validColor(style.textRgb), 'Colors must be six uppercase hex digits.');
  for (const flag of [style.bold, style.italic, style.underline, style.doubleUnderline, style.strikethrough]) {
    requireDocument(flag === undefined || typeof flag === 'boolean', 'Invalid rich text boolean style flag.');
  }
}

function validateCellRichText(cell: CellDocument): void {
  requireDocument(cell.content.kind === 'text', 'Rich text is only valid on text cells.');
  const runs = cell.richText;
  requireDocument(
    Array.isArray(runs) && runs.length >= 1 && runs.length <= richTextLimits.maxRunsPerCell,
    `Cell rich text must contain 1 to ${richTextLimits.maxRunsPerCell} runs.`,
  );
  let joined = '';
  for (const run of runs) {
    requireDocument(run && typeof run === 'object' && !Array.isArray(run), 'Invalid rich text run.');
    for (const key of Object.keys(run)) {
      requireDocument(key === 'text' || key === 'style', `Unsupported rich text run property "${key}".`);
    }
    requireDocument(typeof run.text === 'string' && run.text.length > 0, 'Rich text runs must be non-empty strings.');
    joined += run.text;
    if (run.style !== undefined) validateRunStyle(run.style);
  }
  requireDocument(joined === cell.content.value, 'Rich text runs must match cell text.');
}

function validateNames(document: WorkbookDocument, addId: (id: DocumentId) => void): void {
  requireDocument(Array.isArray(document.names) && document.names.length <= limits.names,
    'A workbook may contain at most 1,000 names and tables.');
  const names = new Set<string>();
  const tableNames = new Set<string>();
  const nonTableUpperNames = new Set<string>();
  const tables: WorkbookDocument['names'][number][] = [];
  for (const entry of document.names) {
    requireDocument(entry && typeof entry.name === 'string' && isValidWorkbookIdentifier(entry.name), 'Invalid workbook name.');
    addId(entry.id);
    if (entry.scopeSheetId !== undefined) {
      requireDocument(!entry.isTable, 'Tables must have workbook scope.');
      validateId(entry.scopeSheetId);
      requireDocument(document.sheets.some(s => s.id === entry.scopeSheetId), 'Name scope refers to a missing sheet.');
    }
    const upper = entry.name.toUpperCase();
    const scopedKey = `${entry.scopeSheetId ?? ''}\0${upper}`;
    requireDocument(!names.has(scopedKey), 'Duplicate workbook name.');
    names.add(scopedKey);
    if (entry.isTable) {
      requireDocument(!nonTableUpperNames.has(upper), 'Duplicate workbook name.');
      tableNames.add(upper);
    } else {
      requireDocument(!tableNames.has(upper), 'Duplicate workbook name.');
      nonTableUpperNames.add(upper);
    }
    requireDocument(entry.comment === undefined || validText(entry.comment), 'Invalid name comment.');
    if (entry.formula !== undefined) {
      requireDocument(!entry.isTable, 'Tables cannot use a formula definition.');
      requireDocument(
        typeof entry.formula === 'string' &&
        validText(entry.formula, limits.formulaLength) &&
        entry.formula.length >= 2 &&
        entry.formula.startsWith('='),
        'Invalid defined name formula.',
      );
    }
    validateExtent(entry.area);
    validateId(entry.area.sheetId);
    const sheet = document.sheets.find(sheet => sheet.id === entry.area.sheetId);
    requireDocument(entry.area.invalid || sheet, 'Name refers to a missing sheet.');
    const design = entry.design;
    requireDocument(design === undefined || design && entry.isTable &&
      isValidTableStyle(design.style, document.customTableStyles) &&
      (!design.totalRow || entry.area.rows >= (design.headerRow ? 2 : 1)), 'Invalid table design.');
    const labels = entry.headerLabels ?? [];
    requireDocument(Array.isArray(labels) && labels.length <= limits.columns && labels.every(label => validText(label)) &&
      (entry.isTable || labels.length === 0), 'Invalid detached table schema.');
    if (entry.isTable && !entry.area.invalid && sheet) {
      requireDocument(design?.headerRow !== false || labels.length === entry.area.columns &&
        labels.every(label => label.trim()) && new Set(labels.map(ordinalNameKey)).size === labels.length,
        'Table column labels must be nonblank and unique.');
      requireDocument(!tables.some(table => table.area.sheetId === sheet.id && overlaps(entry.area, table.area)),
        'Table extents cannot overlap.');
      requireDocument(!sheet.merges.some(merge => overlaps(entry.area, merge)), 'Cells in a table cannot be merged.');
      tables.push(entry);
    }
  }
}

function equalContentToCache(content: CellContent, expected: CellCache | null): boolean {
  if (expected == null) {
    return content.kind === 'blank';
  }
  switch (expected.kind) {
    case 'number':
      return content.kind === 'number' && expected.value === content.value;
    case 'boolean':
      return content.kind === 'boolean' && expected.value === content.value;
    case 'text':
      return content.kind === 'text' && expected.value === content.value;
    default:
      return content.kind === 'blank';
  }
}

function validateSpills(document: WorkbookDocument): void {
  const pythonChildren = new Map<DocumentId, { sheetId: DocumentId; cell: CellDocument }[]>();
  const formulaChildren = new Map<DocumentId, { sheetId: DocumentId; cell: CellDocument }[]>();
  const pivotChildren = new Map<DocumentId, { sheetId: DocumentId; cell: CellDocument }[]>();
  for (const sheet of document.sheets) {
    for (const cell of sheet.cells) {
      if (cell.spillOwner !== undefined) {
        const target = cell.spillKind === 'formula'
          ? formulaChildren
          : cell.spillKind === 'pivot'
            ? pivotChildren
            : pythonChildren;
        const list = target.get(cell.spillOwner) ?? [];
        list.push({ sheetId: sheet.id, cell });
        target.set(cell.spillOwner, list);
      }
    }
  }

  for (const [ownerId, children] of pythonChildren) {
    let anchorSheet: SheetDocument | undefined;
    let anchorCell: CellDocument | undefined;
    for (const s of document.sheets) {
      const match = s.cells.find(c => c.content.kind === 'python' && c.content.blockId === ownerId);
      if (match) {
        anchorSheet = s;
        anchorCell = match;
        break;
      }
    }
    if (!anchorSheet || !anchorCell || anchorCell.content.kind !== 'python') {
      throw new DocumentError('Spill anchor is missing.');
    }
    const block = anchorCell.content.block;
    if (!block || !block.spillActive || !block.lastTable) {
      throw new DocumentError('Orphaned spill children.');
    }
    const table = block.lastTable;
    const startRow = anchorCell.row;
    const startCol = anchorCell.column;
    const lastR = startRow + table.rows - 1;
    const lastC = startCol + table.columns - 1;
    requireDocument(inRange(lastR, 1, limits.rows) && inRange(lastC, 1, limits.columns), 'Selection exceeds rectangular cell limits.');

    for (const { sheetId, cell } of children) {
      if (sheetId !== anchorSheet.id || cell.row < startRow || cell.row > lastR || cell.column < startCol || cell.column > lastC || (cell.row === startRow && cell.column === startCol)) {
        throw new DocumentError('Cannot change part of a Python spill; edit or move its complete output at the anchor.');
      }
      const expectedIndex = (cell.row - startRow) * table.columns + (cell.column - startCol);
      const expected = table.cells[expectedIndex] ?? null;
      if (!equalContentToCache(cell.content, expected)) {
        throw new DocumentError(`Cannot change part of a Python spill at row ${cell.row}, column ${cell.column}; edit or move its complete output at the anchor.`);
      }
    }
  }

  for (const [ownerId, children] of formulaChildren) {
    let anchorSheet: SheetDocument | undefined;
    let anchorCell: CellDocument | undefined;
    for (const s of document.sheets) {
      const match = s.cells.find(c => c.id === ownerId && c.content.kind === 'formula');
      if (match) {
        anchorSheet = s;
        anchorCell = match;
        break;
      }
    }
    if (!anchorSheet || !anchorCell || !anchorCell.spillExtent) {
      throw new DocumentError('Formula spill anchor is missing.');
    }
    const lastR = anchorCell.row + anchorCell.spillExtent.rows - 1;
    const lastC = anchorCell.column + anchorCell.spillExtent.columns - 1;
    for (const { sheetId, cell } of children) {
      if (sheetId !== anchorSheet.id || cell.row < anchorCell.row || cell.row > lastR ||
          cell.column < anchorCell.column || cell.column > lastC ||
          (cell.row === anchorCell.row && cell.column === anchorCell.column)) {
        throw new DocumentError('Cannot change part of a formula spill; edit or move its complete output at the anchor.');
      }
    }
  }

  const pivotsById = new Map((document.pivots ?? []).map(pivot => [pivot.id, pivot]));
  for (const [ownerId, children] of pivotChildren) {
    const owner = pivotsById.get(ownerId);
    requireDocument(owner && owner.extent, 'PivotTable spill owner is missing.');
    const lastR = owner.extent.row + owner.extent.rows - 1;
    const lastC = owner.extent.column + owner.extent.columns - 1;
    for (const { sheetId, cell } of children) {
      requireDocument(sheetId === owner.target.sheetId && cell.row >= owner.extent.row && cell.row <= lastR &&
        cell.column >= owner.extent.column && cell.column <= lastC,
      'Cannot change part of a PivotTable; modify or refresh the PivotTable instead.');
    }
  }

  for (const sheet of document.sheets) {
    for (const cell of sheet.cells) {
      if (cell.content.kind === 'formula' && cell.spillExtent) {
        const startRow = cell.row;
        const startCol = cell.column;
        const lastR = startRow + cell.spillExtent.rows - 1;
        const lastC = startCol + cell.spillExtent.columns - 1;
        requireDocument(inRange(lastR, 1, limits.rows) && inRange(lastC, 1, limits.columns), 'Selection exceeds rectangular cell limits.');
        const children = formulaChildren.get(cell.id) ?? [];
        requireDocument(children.length === cell.spillExtent.rows * cell.spillExtent.columns - 1,
          'Formula spill children do not match spill extent.');
        const extent = { row: startRow, column: startCol, rows: cell.spillExtent.rows, columns: cell.spillExtent.columns };
        requireDocument(!sheet.merges.some(merge => overlaps(merge, extent)), 'Formula spill cannot overlap merged cells.');
        for (const name of document.names) {
          if (name.isTable && !name.area.invalid && name.area.sheetId === sheet.id) {
            requireDocument(!overlaps(name.area, extent), 'Formula spill cannot overlap a workbook table.');
          }
        }
        for (const pivot of document.pivots ?? []) {
          if (pivot.target.sheetId === sheet.id && pivot.extent) {
            requireDocument(!overlaps(pivot.extent, extent), 'Formula spill cannot overlap a PivotTable.');
          }
        }
      }
      if (cell.content.kind !== 'python' || !cell.content.block?.spillActive) continue;
      const table = cell.content.block.lastTable;
      if (!table) continue;
      const startRow = cell.row;
      const startCol = cell.column;
      const lastR = startRow + table.rows - 1;
      const lastC = startCol + table.columns - 1;
      requireDocument(inRange(lastR, 1, limits.rows) && inRange(lastC, 1, limits.columns), 'Selection exceeds rectangular cell limits.');
      const children = pythonChildren.get(cell.content.blockId) ?? [];
      if (children.length !== table.cells.length - 1) {
        throw new DocumentError('Cannot split a Python spill; select its complete output or its anchor.');
      }
      const pyExtent = { row: startRow, column: startCol, rows: table.rows, columns: table.columns };
      for (const name of document.names) {
        if (name.isTable && !name.area.invalid && name.area.sheetId === sheet.id) {
          if (overlaps(name.area, pyExtent)) {
            throw new DocumentError('Python spill cannot overlap a workbook table.');
          }
        }
      }
      for (const pivot of document.pivots ?? []) {
        if (pivot.target.sheetId === sheet.id && pivot.extent && overlaps(pivot.extent, pyExtent)) {
          throw new DocumentError('Python spill cannot overlap a PivotTable.');
        }
      }
    }
  }
}

function validateFigures(document: WorkbookDocument): void {
  const placements: FigurePlacement[] = [];
  for (const sheet of document.sheets) {
    for (const cell of sheet.cells) {
      if (cell.content.kind === 'python' && cell.content.block?.placements) {
        for (const p of cell.content.block.placements) {
          placements.push(p);
        }
      }
    }
  }
  if (placements.length > 32) {
    throw new DocumentError('Maximum 32 distinct figure placements per workbook.');
  }
  const placementIds = new Set<string>();
  for (const p of placements) {
    validateId(p.id);
    if (placementIds.has(p.id)) {
      throw new DocumentError('Maximum 32 distinct figure placements per workbook.');
    }
    placementIds.add(p.id);
    const sheet = document.sheets.find(s => s.id === p.sheetId);
    requireDocument(sheet, 'Placement refers to a missing sheet.');
    requireDocument(isCoordinate({ row: p.row, column: p.column }), 'Placement coordinate is outside grid.');
    requireDocument(inRange(p.rows, 1, limits.rows - p.row + 1), 'Placement row extent is invalid.');
    requireDocument(inRange(p.columns, 1, limits.columns - p.column + 1), 'Placement column extent is invalid.');
    requireDocument(p.row + p.rows - 1 <= worksheetViewport.rows && p.column + p.columns - 1 <= worksheetViewport.columns, 'Placement extent is outside viewport.');
    const { offsetX = 0, offsetY = 0, width = 0, height = 0 } = p;
    requireDocument(Number.isFinite(offsetX) && Number.isFinite(offsetY) && Number.isFinite(width) && Number.isFinite(height), 'Invalid floating figure position or size.');
    requireDocument(offsetX >= 0 && offsetX <= 4096 && offsetY >= 0 && offsetY <= 4096, 'Invalid floating figure position or size.');
    requireDocument((width === 0 && height === 0) || (width >= 80 && height >= 60 && width <= 49152 && height <= 4096000), 'Invalid floating figure position or size.');
    requireDocument((p.renderedFigure == null) === (p.renderedSourceId == null), 'Invalid chart render cache identity.');
    if (p.renderedSourceId != null) {
      requireDocument(p.renderedSourceId.length === 64 && /^[0-9a-fA-F]{64}$/.test(p.renderedSourceId), 'Invalid chart render cache identity.');
    }
    if (p.renderedFigure) {
      validateFigure(p.renderedFigure);
    }
  }
}

function validatePivots(document: WorkbookDocument, addId: (id: DocumentId) => void): void {
  if (document.pivots === undefined) return;
  requireDocument(Array.isArray(document.pivots) && document.pivots.length <= 200,
    'A workbook may contain at most 200 PivotTables.');
  const sheetIds = new Set(document.sheets.map(sheet => sheet.id));
  const pivotNames = new Set<string>();
  const placed: { readonly sheetId: DocumentId; readonly extent: CellExtent }[] = [];

  for (const pivot of document.pivots) {
    requireDocument(pivot && typeof pivot === 'object', 'Invalid PivotTable entry.');
    addId(pivot.id);
    requireDocument(typeof pivot.name === 'string' && pivot.name.trim().length > 0 && validText(pivot.name, 255),
      'PivotTable requires a valid name.');
    const nameKey = `${pivot.target.sheetId}\u0000${ordinalNameKey(pivot.name.trim())}`;
    requireDocument(!pivotNames.has(nameKey), 'Duplicate PivotTable name on this worksheet.');
    pivotNames.add(nameKey);

    validateTarget(pivot.target, sheetIds);
    const sheet = document.sheets.find(s => s.id === pivot.target.sheetId)!;

    if (pivot.source.kind === 'range') {
      validateExtent(pivot.source.area);
      requireDocument(pivot.source.area.invalid || sheetIds.has(pivot.source.area.sheetId),
        'PivotTable source refers to a missing sheet.');
    } else if (pivot.source.kind === 'consolidation') {
      requireDocument(Array.isArray(pivot.source.rangeSets) && pivot.source.rangeSets.length >= 1 && pivot.source.rangeSets.length <= 64,
        'PivotTable consolidation source requires 1 to 64 range sets.');
      for (const rs of pivot.source.rangeSets) {
        validateExtent(rs.area);
        requireDocument(rs.area.invalid || sheetIds.has(rs.area.sheetId),
          'PivotTable consolidation range set refers to a missing sheet.');
        if (rs.pageItems !== undefined) {
          requireDocument(Array.isArray(rs.pageItems) && rs.pageItems.length <= 4 && rs.pageItems.every((v: unknown) => typeof v === 'string'),
            'Invalid consolidation pageItems.');
        }
      }
      if (pivot.source.pageFieldNames !== undefined) {
        requireDocument(Array.isArray(pivot.source.pageFieldNames) && pivot.source.pageFieldNames.length <= 4 &&
          pivot.source.pageFieldNames.every((v: unknown) => typeof v === 'string' && v.trim().length > 0),
          'Invalid consolidation pageFieldNames.');
      }
    } else {
      validateId(pivot.source.tableId);
    }

    if (pivot.extent !== undefined) {
      validateExtent(pivot.extent);
      requireDocument(pivot.target.row >= pivot.extent.row &&
        pivot.target.row < pivot.extent.row + pivot.extent.rows &&
        pivot.target.column >= pivot.extent.column &&
        pivot.target.column < pivot.extent.column + pivot.extent.columns,
      'PivotTable target must lie inside its extent.');
      const ownedMergeKeys = new Set((pivot.ownedMerges ?? []).map((m: CellExtent) => `${m.row}:${m.column}:${m.rows}:${m.columns}`));
      requireDocument(
        !sheet.merges.some(merge => !ownedMergeKeys.has(`${merge.row}:${merge.column}:${merge.rows}:${merge.columns}`) && overlaps(merge, pivot.extent!)),
        'PivotTable cannot overlap merged cells.',
      );
      for (const name of document.names) {
        if (name.isTable && !name.area.invalid && name.area.sheetId === sheet.id) {
          requireDocument(!overlaps(name.area, pivot.extent), 'PivotTable cannot overlap a workbook table.');
        }
      }
      requireDocument(!placed.some(other => other.sheetId === sheet.id && overlaps(other.extent, pivot.extent!)),
        'PivotTables cannot overlap each other.');
      placed.push({ sheetId: sheet.id, extent: pivot.extent });
    }

    requireDocument(pivotReportLayouts.includes(pivot.reportLayout), 'Invalid PivotTable report layout.');
    requireDocument(pivotSubtotalPositions.includes(pivot.subtotals), 'Invalid PivotTable subtotals position.');
    requireDocument(isValidPivotStyle(pivot.style, document.customTableStyles, document.customPivotStyles), 'Invalid PivotTable style.');
    for (const af of [...pivot.rows, ...pivot.columns]) {
      requireDocument(
        af.numberFormat === undefined ||
        (typeof af.numberFormat === 'string' && validText(af.numberFormat, limits.numberFormatLength) &&
          af.numberFormat.length > 0 && !/[\u0000-\u001f]/u.test(af.numberFormat)),
        'Invalid PivotTable field number format.',
      );
    }
    for (const vf of pivot.values) {
      validateId(vf.id);
      requireDocument(pivotAggregations.includes(vf.aggregation), 'Invalid PivotTable aggregation.');
      requireDocument(vf.showValuesAs === undefined || pivotShowValuesAsModes.includes(vf.showValuesAs),
        'Invalid PivotTable Show Values As calculation.');
      requireDocument(
        vf.numberFormat === undefined ||
        (typeof vf.numberFormat === 'string' && validText(vf.numberFormat, limits.numberFormatLength) &&
          vf.numberFormat.length > 0 && !/[\u0000-\u001f]/u.test(vf.numberFormat)),
        'Invalid PivotTable value field number format.',
      );
    }
  }
}

function validateChartSeries(series: ChartSeries, seenIds: Set<DocumentId>): void {
  requireDocument(series && typeof series === 'object', 'Invalid chart series entry.');
  validateId(series.id);
  requireDocument(!seenIds.has(series.id), 'Chart series identities must be unique within a chart.');
  seenIds.add(series.id);
  requireDocument(typeof series.valuesRef === 'string' && series.valuesRef.length > 0 && validText(series.valuesRef, limits.formulaLength),
    'Chart series requires a valid values reference.');
  for (const optionalRef of [series.nameRef, series.categoriesRef, series.xValuesRef, series.bubbleSizesRef]) {
    if (optionalRef !== undefined) {
      requireDocument(typeof optionalRef === 'string' && optionalRef.length > 0 && validText(optionalRef, limits.formulaLength),
        'Invalid chart series reference.');
    }
  }
  if (series.colorIndex !== undefined) {
    requireDocument(Number.isInteger(series.colorIndex) && series.colorIndex >= 0 && series.colorIndex <= 1024, 'Invalid chart series color index.');
  }
  if (series.chartType !== undefined) {
    requireDocument(isValidChartType(series.chartType), 'Invalid chart series type.');
  }
  if (series.gapWidth !== undefined) {
    requireDocument(Number.isFinite(series.gapWidth) && series.gapWidth >= 0 && series.gapWidth <= 500, 'Invalid chart gap width.');
  }
  if (series.overlap !== undefined) {
    requireDocument(Number.isFinite(series.overlap) && series.overlap >= -100 && series.overlap <= 100, 'Invalid chart overlap.');
  }
  if (series.holeSize !== undefined) {
    requireDocument(Number.isFinite(series.holeSize) && series.holeSize >= 10 && series.holeSize <= 90, 'Invalid doughnut hole size.');
  }
  if (series.firstSliceAngle !== undefined) {
    requireDocument(Number.isFinite(series.firstSliceAngle) && series.firstSliceAngle >= 0 && series.firstSliceAngle <= 360, 'Invalid first slice angle.');
  }
  if (series.explosion !== undefined) {
    requireDocument(Number.isFinite(series.explosion) && series.explosion >= 0 && series.explosion <= 100, 'Invalid slice explosion.');
  }
  if (series.lineWidth !== undefined) {
    requireDocument(Number.isFinite(series.lineWidth) && series.lineWidth >= 0 && series.lineWidth <= 20, 'Invalid series line width.');
  }
  if (series.binCount !== undefined) {
    requireDocument(inRange(series.binCount, 1, 1000), 'Invalid histogram bin count.');
  }
  if (series.binWidth !== undefined) {
    requireDocument(Number.isFinite(series.binWidth) && series.binWidth > 0, 'Invalid histogram bin width.');
  }
  if (series.trendlines !== undefined) {
    requireDocument(Array.isArray(series.trendlines) && series.trendlines.length <= 16, 'Invalid chart trendlines.');
    for (const trend of series.trendlines) {
      validateId(trend.id);
      requireDocument(['linear', 'exponential', 'logarithmic', 'polynomial', 'power', 'movingAverage'].includes(trend.type),
        'Invalid chart trendline type.');
      if (trend.polynomialOrder !== undefined) {
        requireDocument(inRange(trend.polynomialOrder, 2, 6), 'Polynomial trendline order must be 2 to 6.');
      }
      if (trend.period !== undefined) {
        requireDocument(inRange(trend.period, 2, 1000), 'Moving average trendline period must be at least 2.');
      }
    }
  }
}

function validateCharts(document: WorkbookDocument, addId: (id: DocumentId) => void): void {
  if (document.charts === undefined) return;
  requireDocument(Array.isArray(document.charts) && document.charts.length <= 200,
    'A workbook may contain at most 200 charts.');
  const sheetIds = new Set(document.sheets.map(sheet => sheet.id));
  const chartNames = new Set<string>();

  for (const chart of document.charts) {
    requireDocument(chart && typeof chart === 'object', 'Invalid chart entry.');
    addId(chart.id);
    requireDocument(typeof chart.name === 'string' && chart.name.trim().length > 0 && validText(chart.name, 255),
      'Chart requires a valid name.');
    const nameKey = ordinalNameKey(chart.name.trim());
    requireDocument(!chartNames.has(nameKey), 'Duplicate chart name.');
    chartNames.add(nameKey);

    requireDocument(isValidChartType(chart.chartType), 'Invalid chart type.');
    requireDocument(chart.seriesBy === 'columns' || chart.seriesBy === 'rows', 'Invalid chart series orientation.');
    requireDocument(chart.hiddenEmptyMode === 'gaps' || chart.hiddenEmptyMode === 'zero' || chart.hiddenEmptyMode === 'connect',
      'Invalid chart hidden/empty cell mode.');
    requireDocument(typeof chart.showHiddenCells === 'boolean', 'Invalid chart showHiddenCells flag.');
    if (chart.showFieldButtons !== undefined) {
      requireDocument(typeof chart.showFieldButtons === 'boolean', 'Invalid chart showFieldButtons flag.');
    }
    if (chart.altText !== undefined) {
      requireDocument(typeof chart.altText === 'string' && chart.altText.length <= 4000, 'Invalid chart alt text.');
    }
    if (chart.decorative !== undefined) {
      requireDocument(typeof chart.decorative === 'boolean', 'Invalid chart decorative flag.');
    }
    if (chart.groupId !== undefined) {
      validateId(chart.groupId);
    }
    requireDocument(inRange(chart.styleId, 1, 48), 'Invalid chart style id.');
    requireDocument(typeof chart.paletteId === 'string' && chart.paletteId.length > 0 && validText(chart.paletteId, 64),
      'Invalid chart palette id.');
    if (chart.view3D !== undefined) {
      const v = chart.view3D;
      requireDocument(v && typeof v === 'object', 'Invalid chart view3D settings.');
      if (v.rotX !== undefined) requireDocument(Number.isFinite(v.rotX) && v.rotX >= -90 && v.rotX <= 90, 'Invalid chart view3D rotX.');
      if (v.rotY !== undefined) requireDocument(Number.isFinite(v.rotY) && v.rotY >= 0 && v.rotY <= 360, 'Invalid chart view3D rotY.');
      if (v.perspective !== undefined) requireDocument(Number.isFinite(v.perspective) && v.perspective >= 0 && v.perspective <= 240, 'Invalid chart view3D perspective.');
      if (v.depthPercent !== undefined) requireDocument(Number.isFinite(v.depthPercent) && v.depthPercent >= 20 && v.depthPercent <= 2000, 'Invalid chart view3D depthPercent.');
      if (v.hPercent !== undefined) requireDocument(Number.isFinite(v.hPercent) && v.hPercent >= 5 && v.hPercent <= 500, 'Invalid chart view3D hPercent.');
      if (v.rAngAx !== undefined) requireDocument(typeof v.rAngAx === 'boolean', 'Invalid chart view3D rAngAx.');
    }

    const p = chart.placement;
    requireDocument(p && typeof p === 'object' && sheetIds.has(p.sheetId), 'Chart placement refers to a missing sheet.');
    requireDocument(isCoordinate({ row: p.row, column: p.column }), 'Chart anchor coordinate is outside grid.');
    requireDocument(Number.isFinite(p.offsetX) && Number.isFinite(p.offsetY) &&
      p.offsetX >= -4096 && p.offsetX <= 4096 && p.offsetY >= -4096 && p.offsetY <= 4096,
    'Invalid chart placement offset.');
    requireDocument(Number.isFinite(p.width) && p.width >= 120 && p.width <= 4096 &&
      Number.isFinite(p.height) && p.height >= 90 && p.height <= 4096,
    'Invalid chart dimensions.');
    if (p.mode !== undefined) {
      requireDocument(p.mode === 'moveAndSize' || p.mode === 'moveOnly' || p.mode === 'freeFloating',
        'Invalid chart placement mode.');
    }
    if (p.zIndex !== undefined) {
      requireDocument(Number.isInteger(p.zIndex), 'Invalid chart zIndex.');
    }

    requireDocument(chart.source && typeof chart.source === 'object', 'Invalid chart source.');
    if (chart.source.kind === 'range') {
      requireDocument(typeof chart.source.formula === 'string' && chart.source.formula.length > 0 &&
        validText(chart.source.formula, limits.formulaLength),
      'Invalid chart source formula.');
    } else if (chart.source.kind === 'table') {
      validateId(chart.source.tableId);
    } else if (chart.source.kind === 'pivot') {
      validateId(chart.source.pivotId);
    } else {
      throw new DocumentError('Unsupported chart source kind.');
    }

    requireDocument(Array.isArray(chart.series) && chart.series.length <= 255, 'Invalid chart series list.');
    const seriesIds = new Set<DocumentId>();
    for (const entry of chart.series) {
      validateChartSeries(entry, seriesIds);
    }
    requireDocument(chart.elements && typeof chart.elements === 'object', 'Invalid chart elements.');
  }
}

function validateDrawingBorderStyle(border: DrawingBorderStyle, label: string): void {
  requireDocument(border && typeof border === 'object' && !Array.isArray(border), `Invalid ${label}.`);
  if (border.colorRgb !== undefined) {
    requireDocument(validColor(border.colorRgb), `${label} color must be 6 uppercase hex digits.`);
  }
  if (border.width !== undefined) {
    requireDocument(Number.isFinite(border.width) && border.width >= 0 && border.width <= 24,
      `Invalid ${label} width.`);
  }
  if (border.dash !== undefined) {
    requireDocument(isValidDrawingLineDash(border.dash), `Invalid ${label} dash style.`);
  }
  if (border.sketch !== undefined) {
    requireDocument(
      border.sketch === 'none' || border.sketch === 'curved' || border.sketch === 'freehand' || border.sketch === 'scribble',
      `Invalid ${label} sketch style.`,
    );
  }
}

function validateDrawingEffects(fx: unknown, label: string): void {
  requireDocument(fx && typeof fx === 'object' && !Array.isArray(fx), `Invalid ${label} effects.`);
  const effects = fx as Record<string, unknown>;
  for (const key of ['preset', 'shadow', 'reflection', 'bevel', 'rotation3d', 'borderRadius'] as const) {
    const val = effects[key];
    if (val !== undefined) {
      requireDocument(typeof val === 'string' && validText(val, 64), `Invalid ${label} ${key} effect.`);
    }
  }
  if (effects.softEdges !== undefined) {
    requireDocument(Number.isFinite(effects.softEdges) && (effects.softEdges as number) >= 0 && (effects.softEdges as number) <= 100,
      `Invalid ${label} soft edges radius.`);
  }
  if (effects.glow !== undefined) {
    const glow = effects.glow as Record<string, unknown>;
    requireDocument(glow && typeof glow === 'object' && !Array.isArray(glow), `Invalid ${label} glow effect.`);
    requireDocument(typeof glow.colorRgb === 'string' && /^[0-9A-F]{6}$/u.test(glow.colorRgb),
      `${label} glow color must be 6 uppercase hex digits.`);
    requireDocument(Number.isFinite(glow.size) && (glow.size as number) >= 0 && (glow.size as number) <= 150,
      `Invalid ${label} glow size.`);
  }
  if (effects.format3d !== undefined) {
    validateDrawing3dEffects(effects.format3d, label);
  }
}

function validateDrawing3dBevel(raw: unknown, label: string, field: string): void {
  requireDocument(raw && typeof raw === 'object' && !Array.isArray(raw), `Invalid ${label} ${field}.`);
  const b = raw as Record<string, unknown>;
  requireDocument(isValidDrawing3dBevelPreset(b.preset), `Invalid ${label} ${field} preset.`);
  requireDocument(
    typeof b.widthPt === 'number' && Number.isFinite(b.widthPt) && b.widthPt >= 0 && b.widthPt <= drawing3dLimits.maxBevelPt,
    `Invalid ${label} ${field} width.`,
  );
  requireDocument(
    typeof b.heightPt === 'number' && Number.isFinite(b.heightPt) && b.heightPt >= 0 && b.heightPt <= drawing3dLimits.maxBevelPt,
    `Invalid ${label} ${field} height.`,
  );
}

function validateDrawing3dEffects(raw: unknown, label: string): void {
  requireDocument(raw && typeof raw === 'object' && !Array.isArray(raw), `Invalid ${label} format3d effects.`);
  const f = raw as Record<string, unknown>;
  if (f.topBevel !== undefined) validateDrawing3dBevel(f.topBevel, label, 'topBevel');
  if (f.bottomBevel !== undefined) validateDrawing3dBevel(f.bottomBevel, label, 'bottomBevel');
  if (f.extrusionH !== undefined) {
    requireDocument(
      typeof f.extrusionH === 'number' && Number.isFinite(f.extrusionH) && f.extrusionH >= 0 && f.extrusionH <= drawing3dLimits.maxExtrusionPt,
      `Invalid ${label} extrusionH.`,
    );
  }
  if (f.contourW !== undefined) {
    requireDocument(
      typeof f.contourW === 'number' && Number.isFinite(f.contourW) && f.contourW >= 0 && f.contourW <= drawing3dLimits.maxContourPt,
      `Invalid ${label} contourW.`,
    );
  }
  for (const colorKey of ['extrusionColorRgb', 'contourColorRgb'] as const) {
    const c = f[colorKey];
    if (c !== undefined) {
      requireDocument(
        typeof c === 'string' && /^[0-9A-F]{6}$/u.test(c),
        `${label} ${colorKey} must be 6 uppercase hex digits.`,
      );
    }
  }
  if (f.material !== undefined) {
    requireDocument(isValidDrawing3dMaterial(f.material), `Invalid ${label} 3D material.`);
  }
  if (f.lightRig !== undefined) {
    requireDocument(isValidDrawing3dLightRig(f.lightRig), `Invalid ${label} 3D light rig.`);
  }
  if (f.lightDir !== undefined) {
    requireDocument(isValidDrawing3dLightDirection(f.lightDir), `Invalid ${label} 3D light direction.`);
  }
  for (const angleKey of ['lightAngle', 'rotX', 'rotY', 'rotZ'] as const) {
    const a = f[angleKey];
    if (a !== undefined) {
      requireDocument(
        typeof a === 'number' && Number.isFinite(a) && a >= 0 && a <= 360,
        `Invalid ${label} 3D ${angleKey}.`,
      );
    }
  }
  if (f.fov !== undefined) {
    requireDocument(
      typeof f.fov === 'number' && Number.isFinite(f.fov) && f.fov >= drawing3dLimits.minFovDeg && f.fov <= drawing3dLimits.maxFovDeg,
      `Invalid ${label} 3D camera fov.`,
    );
  }
  if (f.distanceFromGroundPt !== undefined) {
    requireDocument(
      typeof f.distanceFromGroundPt === 'number' &&
        Number.isFinite(f.distanceFromGroundPt) &&
        f.distanceFromGroundPt >= -drawing3dLimits.maxDistancePt &&
        f.distanceFromGroundPt <= drawing3dLimits.maxDistancePt,
      `Invalid ${label} 3D distanceFromGroundPt.`,
    );
  }
  if (f.cameraPreset !== undefined) {
    requireDocument(typeof f.cameraPreset === 'string' && validText(f.cameraPreset, 64), `Invalid ${label} 3D cameraPreset.`);
  }
}

function validateDrawingCommonMetadata(
  drawing: {
    readonly opacity?: number;
    readonly altText?: string;
    readonly decorative?: boolean;
    readonly hyperlink?: DrawingHyperlink;
    readonly groupId?: string;
    readonly hidden?: boolean;
  },
  label: string,
): void {
  if (drawing.opacity !== undefined) {
    requireDocument(Number.isFinite(drawing.opacity) && drawing.opacity >= 0 && drawing.opacity <= 1,
      `${label} opacity must be between 0 and 1.`);
  }
  if (drawing.altText !== undefined) {
    requireDocument(typeof drawing.altText === 'string' && validText(drawing.altText, 2000),
      `Invalid ${label} alt text.`);
  }
  if (drawing.decorative !== undefined) {
    requireDocument(typeof drawing.decorative === 'boolean', `Invalid ${label} decorative flag.`);
  }
  if (drawing.hyperlink !== undefined) {
    const link = drawing.hyperlink as Record<string, unknown>;
    requireDocument(link && typeof link === 'object' && !Array.isArray(link), `Invalid ${label} hyperlink.`);
    const hasTarget = typeof link.target === 'string' && link.target.length > 0;
    const hasLocation = typeof link.location === 'string' && link.location.length > 0;
    requireDocument(hasTarget || hasLocation, `${label} hyperlink requires a target or location.`);
    if (link.target !== undefined) {
      requireDocument(
        typeof link.target === 'string' &&
        link.target.length <= hyperlinkLimits.targetLength &&
        isValidHyperlinkTarget(link.target),
        `Invalid ${label} hyperlink target.`,
      );
    }
    if (link.location !== undefined) {
      requireDocument(
        typeof link.location === 'string' &&
        validText(link.location, hyperlinkLimits.locationLength),
        `Invalid ${label} hyperlink location.`,
      );
    }
    if (link.tooltip !== undefined) {
      requireDocument(
        typeof link.tooltip === 'string' &&
        link.tooltip.length <= hyperlinkLimits.tooltipLength &&
        !/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(link.tooltip),
        `Invalid ${label} hyperlink tooltip.`,
      );
    }
  }
  if (drawing.groupId !== undefined) {
    requireDocument(typeof drawing.groupId === 'string' && drawing.groupId.length > 0 && validText(drawing.groupId, 128),
      `Invalid ${label} group identifier.`);
  }
  if (drawing.hidden !== undefined) {
    requireDocument(typeof drawing.hidden === 'boolean', `Invalid ${label} hidden flag.`);
  }
}

function validateShapeTextStyleObject(rawTs: unknown): void {
  requireDocument(rawTs && typeof rawTs === 'object' && !Array.isArray(rawTs), 'Invalid shape textStyle.');
  const ts = rawTs as Record<string, unknown>;
  if (ts.fontFamily !== undefined) {
    requireDocument(typeof ts.fontFamily === 'string' && isFontFamily(ts.fontFamily), 'Invalid shape fontFamily.');
  }
  if (ts.fontSize !== undefined) {
    requireDocument(Number.isFinite(ts.fontSize) && (ts.fontSize as number) >= 6 && (ts.fontSize as number) <= 144,
      'Shape fontSize must be between 6 and 144.');
  }
  if (ts.bold !== undefined) requireDocument(typeof ts.bold === 'boolean', 'Invalid shape text bold flag.');
  if (ts.italic !== undefined) requireDocument(typeof ts.italic === 'boolean', 'Invalid shape text italic flag.');
  if (ts.underline !== undefined) requireDocument(typeof ts.underline === 'boolean', 'Invalid shape text underline flag.');
  if (ts.colorRgb !== undefined) {
    requireDocument(typeof ts.colorRgb === 'string' && validColor(ts.colorRgb), 'Shape text color must be 6 uppercase hex digits.');
  }
  if (ts.outlineColorRgb !== undefined) {
    requireDocument(typeof ts.outlineColorRgb === 'string' && validColor(ts.outlineColorRgb), 'Shape text outline color must be 6 uppercase hex digits.');
  }
  if (ts.shadow !== undefined) {
    requireDocument(ts.shadow === 'none' || ts.shadow === 'drop' || ts.shadow === 'glow',
      'Invalid shape text shadow.');
  }
  if (ts.glowColorRgb !== undefined) {
    requireDocument(typeof ts.glowColorRgb === 'string' && validColor(ts.glowColorRgb), 'Shape text glow color must be 6 uppercase hex digits.');
  }
  for (const key of ['shadowPreset', 'reflection', 'bevel', 'rotation3d', 'transform'] as const) {
    const val = ts[key];
    if (val !== undefined) {
      requireDocument(typeof val === 'string' && val.length > 0 && validText(val, 64),
        `Invalid shape text ${key} effect.`);
    }
  }
  if (ts.glow !== undefined) {
    const glow = ts.glow as Record<string, unknown>;
    requireDocument(glow && typeof glow === 'object' && !Array.isArray(glow), 'Invalid shape text glow effect.');
    requireDocument(typeof glow.colorRgb === 'string' && validColor(glow.colorRgb),
      'Shape text glow color must be 6 uppercase hex digits.');
    requireDocument(Number.isFinite(glow.size) && (glow.size as number) >= 1 && (glow.size as number) <= 64,
      'Shape text glow size must be between 1 and 64.');
  }
  if (ts.align !== undefined) {
    requireDocument(ts.align === 'left' || ts.align === 'center' || ts.align === 'right',
      'Invalid shape text horizontal alignment.');
  }
  if (ts.verticalAlign !== undefined) {
    requireDocument(ts.verticalAlign === 'top' || ts.verticalAlign === 'middle' || ts.verticalAlign === 'bottom',
      'Invalid shape text vertical alignment.');
  }
  if (ts.padding !== undefined) {
    const pad = ts.padding as Record<string, unknown>;
    requireDocument(pad && typeof pad === 'object' && !Array.isArray(pad), 'Invalid shape text padding.');
    for (const side of [pad.top, pad.right, pad.bottom, pad.left]) {
      requireDocument(Number.isFinite(side) && (side as number) >= 0 && (side as number) <= 256,
        'Invalid shape text padding value.');
    }
  }
}

function validateDrawingAdjustments(adjustments: unknown, label: string): void {
  if (adjustments === undefined) return;
  requireDocument(adjustments && typeof adjustments === 'object' && !Array.isArray(adjustments),
    `Invalid ${label} adjustments.`);
  const entries = Object.entries(adjustments as Record<string, unknown>);
  requireDocument(entries.length <= 16, `Too many ${label} adjustments.`);
  for (const [key, val] of entries) {
    requireDocument(key.length > 0 && validText(key, 64), `Invalid ${label} adjustment key.`);
    requireDocument(typeof val === 'number' && Number.isFinite(val) && val >= -360 && val <= 360,
      `Invalid ${label} adjustment value.`);
  }
}

function validateMediaAndDrawings(document: WorkbookDocument, addId: (id: DocumentId) => void): void {
  const mediaIds = new Set<DocumentId>();
  if (document.media !== undefined) {
    requireDocument(Array.isArray(document.media) && document.media.length <= mediaLimits.maxMediaAssets,
      `A workbook may contain at most ${mediaLimits.maxMediaAssets} media assets.`);
    for (const asset of document.media) {
      requireDocument(asset && typeof asset === 'object', 'Invalid media asset entry.');
      addId(asset.id);
      mediaIds.add(asset.id);
      requireDocument(isValidMediaMimeType(asset.mimeType), 'Unsupported media MIME type.');
      requireDocument(typeof asset.dataBase64 === 'string' && asset.dataBase64.length > 0 &&
        asset.dataBase64.length <= 22_369_624, 'Invalid or oversized media payload.');
      requireDocument(Number.isInteger(asset.width) && asset.width >= 1 && asset.width <= mediaLimits.maxDimension &&
        Number.isInteger(asset.height) && asset.height >= 1 && asset.height <= mediaLimits.maxDimension &&
        asset.width * asset.height <= mediaLimits.maxPixels, 'Invalid media asset dimensions.');
      if (asset.fileName !== undefined) {
        requireDocument(typeof asset.fileName === 'string' && validText(asset.fileName, 255), 'Invalid media file name.');
      }
    }
  }

  if (document.drawings === undefined) return;
  requireDocument(Array.isArray(document.drawings) && document.drawings.length <= mediaLimits.maxDrawingsPerWorkbook,
    `A workbook may contain at most ${mediaLimits.maxDrawingsPerWorkbook} drawings.`);
  const sheetIds = new Set(document.sheets.map(sheet => sheet.id));
  const drawingNames = new Set<string>();

  for (const drawing of document.drawings) {
    requireDocument(drawing && typeof drawing === 'object', 'Invalid drawing entry.');
    addId(drawing.id);
    requireDocument(typeof drawing.name === 'string' && drawing.name.trim().length > 0 && validText(drawing.name, 255),
      'Drawing requires a valid name.');
    const nameKey = ordinalNameKey(drawing.name.trim());
    requireDocument(!drawingNames.has(nameKey), 'Duplicate drawing name.');
    drawingNames.add(nameKey);

    const p = drawing.placement;
    requireDocument(p && typeof p === 'object' && sheetIds.has(p.sheetId), 'Drawing placement refers to a missing sheet.');
    requireDocument(isCoordinate({ row: p.row, column: p.column }), 'Drawing anchor coordinate is outside grid.');
    requireDocument(Number.isFinite(p.offsetX) && Number.isFinite(p.offsetY) &&
      p.offsetX >= -4096 && p.offsetX <= 4096 && p.offsetY >= -4096 && p.offsetY <= 4096,
    'Invalid drawing placement offset.');
    requireDocument(Number.isFinite(p.width) && p.width >= 16 && p.width <= 4096 &&
      Number.isFinite(p.height) && p.height >= 16 && p.height <= 4096,
    'Invalid drawing dimensions.');
    if (p.mode !== undefined) {
      requireDocument(p.mode === 'moveAndSize' || p.mode === 'moveOnly' || p.mode === 'freeFloating',
        'Invalid drawing placement mode.');
    }
    if (p.zIndex !== undefined) {
      requireDocument(Number.isInteger(p.zIndex), 'Invalid drawing zIndex.');
    }
    if (p.rotation !== undefined) {
      requireDocument(Number.isFinite(p.rotation) && p.rotation >= -3600 && p.rotation <= 3600,
        'Invalid drawing rotation.');
    }
    if (p.flipH !== undefined) {
      requireDocument(typeof p.flipH === 'boolean', 'Invalid drawing flipH flag.');
    }
    if (p.flipV !== undefined) {
      requireDocument(typeof p.flipV === 'boolean', 'Invalid drawing flipV flag.');
    }

    if (drawing.kind === 'picture') {
      requireDocument(mediaIds.has(drawing.mediaId), 'Picture references a missing media asset.');
      if (drawing.originalMediaId !== undefined) {
        requireDocument(typeof drawing.originalMediaId === 'string' && mediaIds.has(drawing.originalMediaId),
          'Picture originalMediaId references a missing media asset.');
      }
      if (drawing.inCell !== undefined) {
        requireDocument(typeof drawing.inCell === 'boolean', 'Invalid picture inCell flag.');
      }
      if (drawing.lockAspectRatio !== undefined) {
        requireDocument(typeof drawing.lockAspectRatio === 'boolean', 'Invalid picture lockAspectRatio flag.');
      }
      validateDrawingCommonMetadata(drawing, 'Picture');
      if (drawing.adjustments !== undefined) {
        const adj = drawing.adjustments;
        requireDocument(adj && typeof adj === 'object' && !Array.isArray(adj), 'Invalid picture adjustments.');
        if (adj.sharpness !== undefined) {
          requireDocument(Number.isFinite(adj.sharpness) && adj.sharpness >= -50 && adj.sharpness <= 50,
            'Invalid picture sharpness.');
        }
        if (adj.brightness !== undefined) {
          requireDocument(Number.isFinite(adj.brightness) && adj.brightness >= -100 && adj.brightness <= 100,
            'Invalid picture brightness.');
        }
        if (adj.contrast !== undefined) {
          requireDocument(Number.isFinite(adj.contrast) && adj.contrast >= -100 && adj.contrast <= 100,
            'Invalid picture contrast.');
        }
        if (adj.saturation !== undefined) {
          requireDocument(Number.isFinite(adj.saturation) && adj.saturation >= 0 && adj.saturation <= 400,
            'Invalid picture saturation.');
        }
        if (adj.temperature !== undefined) {
          requireDocument(Number.isFinite(adj.temperature) && adj.temperature >= 1500 && adj.temperature <= 15000,
            'Invalid picture color temperature.');
        }
        if (adj.recolor !== undefined) {
          requireDocument(typeof adj.recolor === 'string' && validText(adj.recolor, 64), 'Invalid picture recolor preset.');
        }
        if (adj.artisticEffect !== undefined) {
          requireDocument(typeof adj.artisticEffect === 'string' && validText(adj.artisticEffect, 64), 'Invalid picture artistic effect.');
        }
      }
      if (drawing.effects !== undefined) {
        validateDrawingEffects(drawing.effects, 'picture');
      }
      if (drawing.crop !== undefined) {
        const { top, right, bottom, left } = drawing.crop;
        requireDocument(
          Number.isFinite(top) && top >= 0 && top <= 0.9 &&
          Number.isFinite(right) && right >= 0 && right <= 0.9 &&
          Number.isFinite(bottom) && bottom >= 0 && bottom <= 0.9 &&
          Number.isFinite(left) && left >= 0 && left <= 0.9 &&
          top + bottom <= 0.95 && left + right <= 0.95,
          'Invalid picture crop margins.',
        );
      }
      if (drawing.border !== undefined) {
        requireDocument(drawing.border && typeof drawing.border === 'object', 'Invalid picture border.');
        requireDocument(validColor(drawing.border.colorRgb), 'Picture border color must be 6 uppercase hex digits.');
        validateDrawingBorderStyle(drawing.border, 'picture border');
      }
    } else if (drawing.kind === 'shape') {
      requireDocument(isValidShapePreset(drawing.preset), 'Invalid shape preset.');
      validateDrawingCommonMetadata(drawing, 'Shape');
      if (drawing.lockAspectRatio !== undefined) {
        requireDocument(typeof drawing.lockAspectRatio === 'boolean', 'Invalid shape lockAspectRatio flag.');
      }
      if (drawing.fill !== undefined) {
        requireDocument(drawing.fill && typeof drawing.fill === 'object' && !Array.isArray(drawing.fill),
          'Invalid shape fill.');
        const fk = drawing.fill.kind;
        requireDocument(
          fk === 'solid' || fk === 'none' || fk === 'gradient' || fk === 'texture' || fk === 'picture',
          'Invalid shape fill kind.',
        );
        if (drawing.fill.colorRgb !== undefined) {
          requireDocument(validColor(drawing.fill.colorRgb), 'Shape fill color must be 6 uppercase hex digits.');
        }
        if (drawing.fill.gradientVariant !== undefined) {
          requireDocument(typeof drawing.fill.gradientVariant === 'string' && validText(drawing.fill.gradientVariant, 64),
            'Invalid shape fill gradientVariant.');
        }
        if (drawing.fill.textureId !== undefined) {
          requireDocument(typeof drawing.fill.textureId === 'string' && validText(drawing.fill.textureId, 64),
            'Invalid shape fill textureId.');
        }
        if (drawing.fill.mediaId !== undefined) {
          requireDocument(typeof drawing.fill.mediaId === 'string' && mediaIds.has(drawing.fill.mediaId),
            'Shape picture fill references missing media.');
        }
        if (fk === 'picture') {
          requireDocument(typeof drawing.fill.mediaId === 'string' && mediaIds.has(drawing.fill.mediaId),
            'Shape picture fill requires valid mediaId.');
        }
      }
      if (drawing.outline !== undefined) {
        validateDrawingBorderStyle(drawing.outline, 'shape outline');
      }
      if (drawing.effects !== undefined) {
        validateDrawingEffects(drawing.effects, 'shape');
      }
      if (drawing.adjustments !== undefined) validateDrawingAdjustments(drawing.adjustments, 'shape');
      if (drawing.customPaths !== undefined) {
        requireDocument(Array.isArray(drawing.customPaths) && drawing.customPaths.length <= 256,
          'Invalid shape customPaths.');
        let vertexCount = 0;
        for (const sub of drawing.customPaths) {
          requireDocument(sub && typeof sub === 'object' && Array.isArray(sub.points) && sub.points.length >= 1,
            'Invalid shape custom subpath.');
          requireDocument(typeof sub.closed === 'boolean', 'Invalid shape custom subpath closed flag.');
          if (sub.fillRule !== undefined) {
            requireDocument(sub.fillRule === 'evenodd' || sub.fillRule === 'nonzero', 'Invalid custom subpath fillRule.');
          }
          if (sub.noFill !== undefined) requireDocument(typeof sub.noFill === 'boolean', 'Invalid custom subpath noFill.');
          if (sub.noStroke !== undefined) requireDocument(typeof sub.noStroke === 'boolean', 'Invalid custom subpath noStroke.');
          for (const pt of sub.points) {
            vertexCount++;
            requireDocument(vertexCount <= 1024, 'Shape customPaths exceed maximum vertex count.');
            requireDocument(
              pt && typeof pt === 'object' &&
              Number.isFinite(pt.x) && pt.x >= -2 && pt.x <= 3 &&
              Number.isFinite(pt.y) && pt.y >= -2 && pt.y <= 3,
              'Invalid shape custom path vertex coordinates.',
            );
            if (pt.kind !== undefined) {
              requireDocument(pt.kind === 'line' || pt.kind === 'cubic', 'Invalid custom vertex kind.');
            }
            for (const cp of [pt.cp1, pt.cp2]) {
              if (cp !== undefined) {
                requireDocument(
                  cp && typeof cp === 'object' &&
                  Number.isFinite(cp.x) && cp.x >= -2 && cp.x <= 3 &&
                  Number.isFinite(cp.y) && cp.y >= -2 && cp.y <= 3,
                  'Invalid shape custom path control point.',
                );
              }
            }
          }
        }
      }
      if (drawing.text !== undefined) {
        requireDocument(typeof drawing.text === 'string' && validText(drawing.text, 32_767),
          'Invalid shape text.');
      }
      if (drawing.textStyle !== undefined) {
        validateShapeTextStyleObject(drawing.textStyle);
      }
      if (drawing.textRuns !== undefined) {
        requireDocument(Array.isArray(drawing.textRuns) && drawing.textRuns.length <= 4096,
          'Invalid shape textRuns.');
        for (const run of drawing.textRuns) {
          requireDocument(run && typeof run === 'object' && !Array.isArray(run), 'Invalid shape textRun.');
          requireDocument(typeof run.text === 'string' && validText(run.text, 32_767), 'Invalid shape textRun text.');
          if (run.style !== undefined) validateShapeTextStyleObject(run.style);
        }
      }
    } else if (drawing.kind === 'connector') {
      requireDocument(isValidConnectorRouting(drawing.routing), 'Invalid connector routing.');
      validateDrawingCommonMetadata(drawing, 'Connector');
      for (const [label, pt] of [['startPoint', drawing.startPoint], ['endPoint', drawing.endPoint]] as const) {
        requireDocument(
          pt && typeof pt === 'object' && !Array.isArray(pt) &&
          Number.isFinite(pt.x) && pt.x >= 0 && pt.x <= 1 &&
          Number.isFinite(pt.y) && pt.y >= 0 && pt.y <= 1,
          `Invalid connector ${label}.`,
        );
      }
      if (drawing.startArrow !== undefined) {
        requireDocument(isValidConnectorArrowHead(drawing.startArrow), 'Invalid connector startArrow.');
      }
      if (drawing.endArrow !== undefined) {
        requireDocument(isValidConnectorArrowHead(drawing.endArrow), 'Invalid connector endArrow.');
      }
      if (drawing.outline !== undefined) {
        validateDrawingBorderStyle(drawing.outline, 'connector outline');
      }
      if (drawing.effects !== undefined) {
        validateDrawingEffects(drawing.effects, 'connector');
      }
      validateDrawingAdjustments(drawing.adjustments, 'connector');
    } else {
      throw new DocumentError('Unsupported drawing kind.');
    }
  }
}

function validateWorkbookTheme(theme: WorkbookTheme | undefined): void {
  if (theme === undefined) return;
  requireDocument(Boolean(theme) && typeof theme === 'object', 'Workbook theme must be an object.');
  requireDocument(validText(theme.name, 128) && theme.name.trim().length > 0, 'Invalid workbook theme name.');
  requireDocument(Boolean(theme.colors) && typeof theme.colors === 'object', 'Workbook theme colors must be an object.');
  requireDocument(validText(theme.colors.name, 128) && theme.colors.name.trim().length > 0, 'Invalid theme color scheme name.');
  for (const slot of themeColorSlots) {
    const val = theme.colors[slot];
    requireDocument(typeof val === 'string' && /^[0-9A-F]{6}$/iu.test(val), `Invalid theme color slot '${slot}'.`);
  }
  requireDocument(Boolean(theme.fonts) && typeof theme.fonts === 'object', 'Workbook theme fonts must be an object.');
  requireDocument(validText(theme.fonts.name, 128) && theme.fonts.name.trim().length > 0, 'Invalid theme font scheme name.');
  requireDocument(validText(theme.fonts.major, 128) && theme.fonts.major.trim().length > 0, 'Invalid theme major font.');
  requireDocument(validText(theme.fonts.minor, 128) && theme.fonts.minor.trim().length > 0, 'Invalid theme minor font.');
  requireDocument(isThemeEffectPreset(theme.effects), 'Invalid theme effect preset.');
  if (theme.effectsName !== undefined) {
    requireDocument(validText(theme.effectsName, 128), 'Invalid theme effect preset name.');
  }
  void isThemeColorSlot;
}

function validateSlicers(document: WorkbookDocument, addId: (id: DocumentId) => void): void {
  const slicers = document.slicers;
  if (slicers === undefined) return;
  requireDocument(Array.isArray(slicers), 'Workbook slicers must be an array.');
  const sheetIds = new Set(document.sheets.map(s => s.id));
  for (const s of slicers) {
    requireDocument(s && typeof s === 'object', 'Invalid slicer.');
    addId(s.id);
    requireDocument(typeof s.name === 'string' && s.name.trim().length > 0 && s.name.length <= 255, 'Invalid slicer name.');
    requireDocument(typeof s.caption === 'string' && s.caption.length <= 255, 'Invalid slicer caption.');
    requireDocument(sheetIds.has(s.sheetId), 'Slicer refers to a missing sheet.');
    requireDocument(typeof s.fieldName === 'string' && s.fieldName.trim().length > 0, 'Invalid slicer fieldName.');
    requireDocument(Array.isArray(s.pivotIds), 'Slicer pivotIds must be an array.');
    requireDocument(isValidSlicerStyle(s.style, document.customSlicerStyles), 'Invalid slicer style.');
    requireDocument(Number.isInteger(s.columns) && s.columns >= 1 && s.columns <= 8, 'Invalid slicer columns.');
    requireDocument(
      s.anchor && Number.isInteger(s.anchor.row) && s.anchor.row >= 1 &&
      Number.isInteger(s.anchor.column) && s.anchor.column >= 1 &&
      Number.isFinite(s.anchor.width) && s.anchor.width > 0 &&
      Number.isFinite(s.anchor.height) && s.anchor.height > 0,
      'Invalid slicer anchor.',
    );
    requireDocument(s.showHeader === undefined || typeof s.showHeader === 'boolean', 'Invalid slicer showHeader.');
    requireDocument(s.sortOrder === undefined || s.sortOrder === 'asc' || s.sortOrder === 'desc', 'Invalid slicer sortOrder.');
    requireDocument(s.buttonHeight === undefined || (Number.isFinite(s.buttonHeight) && s.buttonHeight >= 16 && s.buttonHeight <= 120), 'Invalid slicer buttonHeight.');
    requireDocument(s.zIndex === undefined || Number.isInteger(s.zIndex), 'Invalid slicer zIndex.');
    requireDocument(s.altText === undefined || typeof s.altText === 'string', 'Invalid slicer altText.');
  }
}

function validateTimelines(document: WorkbookDocument, addId: (id: DocumentId) => void): void {
  const timelines = document.timelines;
  if (timelines === undefined) return;
  requireDocument(Array.isArray(timelines), 'Workbook timelines must be an array.');
  const sheetIds = new Set(document.sheets.map(s => s.id));
  const allowedLevels = new Set<string>(timelineLevels);
  for (const t of timelines) {
    requireDocument(t && typeof t === 'object', 'Invalid timeline.');
    addId(t.id);
    requireDocument(typeof t.name === 'string' && t.name.trim().length > 0 && t.name.length <= 255, 'Invalid timeline name.');
    requireDocument(typeof t.caption === 'string' && t.caption.length <= 255, 'Invalid timeline caption.');
    requireDocument(sheetIds.has(t.sheetId), 'Timeline refers to a missing sheet.');
    requireDocument(typeof t.fieldName === 'string' && t.fieldName.trim().length > 0, 'Invalid timeline fieldName.');
    requireDocument(Array.isArray(t.pivotIds), 'Timeline pivotIds must be an array.');
    requireDocument(allowedLevels.has(t.level), 'Invalid timeline level.');
    requireDocument(isValidTimelineStyle(t.style, document.customTimelineStyles), 'Invalid timeline style.');
    requireDocument(
      t.anchor && Number.isInteger(t.anchor.row) && t.anchor.row >= 1 &&
      Number.isInteger(t.anchor.column) && t.anchor.column >= 1 &&
      Number.isFinite(t.anchor.width) && t.anchor.width > 0 &&
      Number.isFinite(t.anchor.height) && t.anchor.height > 0,
      'Invalid timeline anchor.',
    );
    requireDocument(t.startDate === undefined || typeof t.startDate === 'string', 'Invalid timeline startDate.');
    requireDocument(t.endDate === undefined || typeof t.endDate === 'string', 'Invalid timeline endDate.');
    requireDocument(t.showHeader === undefined || typeof t.showHeader === 'boolean', 'Invalid timeline showHeader.');
    requireDocument(t.showSelectionLabel === undefined || typeof t.showSelectionLabel === 'boolean', 'Invalid timeline showSelectionLabel.');
    requireDocument(t.showTimeLevel === undefined || typeof t.showTimeLevel === 'boolean', 'Invalid timeline showTimeLevel.');
    requireDocument(t.showScrollbar === undefined || typeof t.showScrollbar === 'boolean', 'Invalid timeline showScrollbar.');
    requireDocument(t.zIndex === undefined || Number.isInteger(t.zIndex), 'Invalid timeline zIndex.');
    requireDocument(t.altText === undefined || typeof t.altText === 'string', 'Invalid timeline altText.');
  }
}

const validatedSheetsArrayCache = new WeakMap<readonly SheetDocument[], ReadonlySet<DocumentId>>();

export function validateWorkbook(document: WorkbookDocument): void {
  requireDocument(document?.formatVersion === 1 && (document.dateSystem === '1900' || document.dateSystem === '1904'), 'Unsupported document version or date system.');
  requireDocument(Array.isArray(document.sheets) && inRange(document.sheets.length, 1, limits.sheets),
    `A workbook requires 1 to ${limits.sheets} sheets.`);
  const cachedSheetIds = Object.isFrozen(document.sheets) ? validatedSheetsArrayCache.get(document.sheets) : undefined;
  const ids = new Set<DocumentId>();
  function addId(id: DocumentId): void {
    validateId(id);
    requireDocument(!ids.has(id) && !(cachedSheetIds && cachedSheetIds.has(id)),
      'Workbook, sheet, cell and name identities must be unique.');
    ids.add(id);
  }
  function addKnownId(id: DocumentId): void {
    requireDocument(!ids.has(id), 'Workbook, sheet, cell and name identities must be unique.');
    ids.add(id);
  }
  addId(document.id);
  requireDocument(document.sheets.some(sheet => !sheet.hidden), 'A workbook must retain at least one visible worksheet.');
  if (!cachedSheetIds) {
    const sheetIdsOnly = new Set<DocumentId>();
    const addSheetId = (id: DocumentId): void => {
      addId(id);
      sheetIdsOnly.add(id);
    };
    const addKnownSheetId = (id: DocumentId): void => {
      addKnownId(id);
      sheetIdsOnly.add(id);
    };
    validateSheets(document, addSheetId, addKnownSheetId);
    if (Object.isFrozen(document.sheets) && document.sheets.every(sheet => Object.isFrozen(sheet))) {
      validatedSheetsArrayCache.set(document.sheets, sheetIdsOnly);
    }
  }
  validateNames(document, addId);
  validatePivots(document, addId);
  validateSlicers(document, addId);
  validateTimelines(document, addId);
  validateCharts(document, addId);
  validateMediaAndDrawings(document, addId);
  validateWorkbookProtection(document.protection);
  if (document.customSlicerStyles !== undefined) {
    requireDocument(Array.isArray(document.customSlicerStyles), 'Custom slicer styles must be an array.');
    const seenIds = new Set<string>();
    const hex6 = /^[0-9a-fA-F]{6}$/u;
    const allowedElements = new Set<string>(slicerStyleElementKeys);
    for (const cs of document.customSlicerStyles) {
      requireDocument(cs !== null && typeof cs === 'object' && !Array.isArray(cs), 'Invalid custom slicer style.');
      requireDocument(typeof cs.id === 'string' && isCustomSlicerStyle(cs.id), 'Invalid custom slicer style ID.');
      requireDocument(!seenIds.has(cs.id), 'Duplicate custom slicer style ID.');
      seenIds.add(cs.id);
      requireDocument(typeof cs.name === 'string' && cs.name.trim().length > 0 && cs.name.length <= 128, 'Invalid custom slicer style name.');
      requireDocument(cs.elements !== null && typeof cs.elements === 'object' && !Array.isArray(cs.elements), 'Invalid custom slicer style elements.');
      for (const [k, fmt] of Object.entries(cs.elements)) {
        requireDocument(allowedElements.has(k), `Invalid slicer style element "${k}".`);
        if (fmt === undefined) continue;
        requireDocument(fmt !== null && typeof fmt === 'object' && !Array.isArray(fmt), 'Invalid slicer style element format.');
        const f = fmt as { fillRgb?: unknown; textRgb?: unknown; borderRgb?: unknown };
        if (f.fillRgb !== undefined) requireDocument(typeof f.fillRgb === 'string' && hex6.test(f.fillRgb), 'Invalid slicer element fillRgb.');
        if (f.textRgb !== undefined) requireDocument(typeof f.textRgb === 'string' && hex6.test(f.textRgb), 'Invalid slicer element textRgb.');
        if (f.borderRgb !== undefined) requireDocument(typeof f.borderRgb === 'string' && hex6.test(f.borderRgb), 'Invalid slicer element borderRgb.');
      }
    }
  }
  if (document.defaultSlicerStyle !== undefined) {
    requireDocument(isValidSlicerStyle(document.defaultSlicerStyle, document.customSlicerStyles), 'Invalid default slicer style.');
  }
  if (document.customTimelineStyles !== undefined) {
    requireDocument(Array.isArray(document.customTimelineStyles), 'Custom timeline styles must be an array.');
    const seenIds = new Set<string>();
    const hex6 = /^[0-9a-fA-F]{6}$/u;
    const allowedElements = new Set<string>(timelineStyleElementKeys);
    for (const cs of document.customTimelineStyles) {
      requireDocument(cs !== null && typeof cs === 'object' && !Array.isArray(cs), 'Invalid custom timeline style.');
      requireDocument(typeof cs.id === 'string' && isCustomTimelineStyle(cs.id), 'Invalid custom timeline style ID.');
      requireDocument(!seenIds.has(cs.id), 'Duplicate custom timeline style ID.');
      seenIds.add(cs.id);
      requireDocument(typeof cs.name === 'string' && cs.name.trim().length > 0 && cs.name.length <= 128, 'Invalid custom timeline style name.');
      requireDocument(cs.elements !== null && typeof cs.elements === 'object' && !Array.isArray(cs.elements), 'Invalid custom timeline style elements.');
      for (const [k, fmt] of Object.entries(cs.elements)) {
        requireDocument(allowedElements.has(k), `Invalid timeline style element "${k}".`);
        if (fmt === undefined) continue;
        requireDocument(fmt !== null && typeof fmt === 'object' && !Array.isArray(fmt), 'Invalid timeline style element format.');
        const f = fmt as { fillRgb?: unknown; textRgb?: unknown; borderRgb?: unknown };
        if (f.fillRgb !== undefined) requireDocument(typeof f.fillRgb === 'string' && hex6.test(f.fillRgb), 'Invalid timeline element fillRgb.');
        if (f.textRgb !== undefined) requireDocument(typeof f.textRgb === 'string' && hex6.test(f.textRgb), 'Invalid timeline element textRgb.');
        if (f.borderRgb !== undefined) requireDocument(typeof f.borderRgb === 'string' && hex6.test(f.borderRgb), 'Invalid timeline element borderRgb.');
      }
    }
  }
  if (document.defaultTimelineStyle !== undefined) {
    requireDocument(isValidTimelineStyle(document.defaultTimelineStyle, document.customTimelineStyles), 'Invalid default timeline style.');
  }
  if (document.customTableStyles !== undefined) {
    requireDocument(Array.isArray(document.customTableStyles), 'Custom table styles must be an array.');
    const seenIds = new Set<string>();
    const hex6 = /^[0-9a-fA-F]{6}$/u;
    for (const cs of document.customTableStyles) {
      requireDocument(cs && typeof cs === 'object', 'Invalid custom table style.');
      requireDocument(typeof cs.id === 'string' && /^CustomTableStyle_[A-Za-z0-9_-]{1,64}$/u.test(cs.id), 'Invalid custom table style id.');
      requireDocument(!seenIds.has(cs.id), 'Duplicate custom table style id.');
      seenIds.add(cs.id);
      requireDocument(typeof cs.name === 'string' && cs.name.trim().length > 0 && cs.name.length <= 128, 'Invalid custom table style name.');
      requireDocument(cs.elements && typeof cs.elements === 'object', 'Invalid custom table style elements.');
      for (const [k, rawFmt] of Object.entries(cs.elements)) {
        requireDocument((tableStyleElementKeys as readonly string[]).includes(k), `Invalid table style element '${k}'.`);
        if (!rawFmt) continue;
        const fmt = rawFmt as {
          fillRgb?: string;
          fillDetails?: { pattern?: string; patternRgb?: string; gradientRgb?: string };
          textRgb?: string;
          borderRgb?: string;
          stripeSize?: number;
        };
        if (fmt.fillRgb !== undefined) requireDocument(hex6.test(fmt.fillRgb), 'Invalid table element fillRgb.');
        if (fmt.fillDetails !== undefined) {
          requireDocument(
            typeof fmt.fillDetails === 'object' && fmt.fillDetails !== null &&
            typeof fmt.fillDetails.pattern === 'string' && fmt.fillDetails.pattern.length > 0,
            'Invalid table element fillDetails.',
          );
          if (fmt.fillDetails.patternRgb !== undefined) {
            requireDocument(hex6.test(fmt.fillDetails.patternRgb), 'Invalid table element fillDetails.patternRgb.');
          }
          if (fmt.fillDetails.gradientRgb !== undefined) {
            requireDocument(hex6.test(fmt.fillDetails.gradientRgb), 'Invalid table element fillDetails.gradientRgb.');
          }
        }
        if (fmt.textRgb !== undefined) requireDocument(hex6.test(fmt.textRgb), 'Invalid table element textRgb.');
        if (fmt.borderRgb !== undefined) requireDocument(hex6.test(fmt.borderRgb), 'Invalid table element borderRgb.');
        if (fmt.stripeSize !== undefined) {
          requireDocument(
            typeof fmt.stripeSize === 'number' && Number.isInteger(fmt.stripeSize) && fmt.stripeSize >= 1 && fmt.stripeSize <= 9,
            'Invalid table element stripeSize.',
          );
        }
      }
    }
  }
  if (document.defaultTableStyle !== undefined) {
    requireDocument(isValidTableStyle(document.defaultTableStyle, document.customTableStyles), 'Invalid default table style.');
  }
  if (document.customPivotStyles !== undefined) {
    requireDocument(Array.isArray(document.customPivotStyles), 'Custom PivotTable styles must be an array.');
    const seenIds = new Set<string>();
    const hex6 = /^[0-9a-fA-F]{6}$/u;
    for (const cs of document.customPivotStyles) {
      requireDocument(cs && typeof cs === 'object', 'Invalid custom PivotTable style.');
      requireDocument(typeof cs.id === 'string' && /^CustomPivotStyle_[A-Za-z0-9_-]{1,64}$/u.test(cs.id), 'Invalid custom PivotTable style id.');
      requireDocument(!seenIds.has(cs.id), 'Duplicate custom PivotTable style id.');
      seenIds.add(cs.id);
      requireDocument(typeof cs.name === 'string' && cs.name.trim().length > 0 && cs.name.length <= 128, 'Invalid custom PivotTable style name.');
      requireDocument(cs.elements && typeof cs.elements === 'object', 'Invalid custom PivotTable style elements.');
      for (const [k, rawFmt] of Object.entries(cs.elements)) {
        requireDocument((pivotStyleElementKeys as readonly string[]).includes(k), `Invalid PivotTable style element '${k}'.`);
        if (!rawFmt) continue;
        const fmt = rawFmt as { fillRgb?: string; textRgb?: string; borderRgb?: string; stripeSize?: number };
        if (fmt.fillRgb !== undefined) requireDocument(hex6.test(fmt.fillRgb), 'Invalid PivotTable element fillRgb.');
        if (fmt.textRgb !== undefined) requireDocument(hex6.test(fmt.textRgb), 'Invalid PivotTable element textRgb.');
        if (fmt.borderRgb !== undefined) requireDocument(hex6.test(fmt.borderRgb), 'Invalid PivotTable element borderRgb.');
        if (fmt.stripeSize !== undefined) {
          requireDocument(
            typeof fmt.stripeSize === 'number' && Number.isInteger(fmt.stripeSize) && fmt.stripeSize >= 1 && fmt.stripeSize <= 9,
            'Invalid PivotTable element stripeSize.',
          );
        }
      }
    }
  }
  if (document.defaultPivotStyle !== undefined) {
    requireDocument(isValidPivotStyle(document.defaultPivotStyle, document.customTableStyles, document.customPivotStyles), 'Invalid default PivotTable style.');
  }
  if (document.defaultShapeStyle !== undefined) {
    const ds = document.defaultShapeStyle;
    requireDocument(Boolean(ds && typeof ds === 'object'), 'Invalid default shape style.');
    requireDocument(Boolean(ds.fill && typeof ds.fill === 'object'), 'Invalid default shape fill.');
    requireDocument(Boolean(ds.outline && typeof ds.outline === 'object'), 'Invalid default shape outline.');
    requireDocument(typeof ds.textColorRgb === 'string' && /^[0-9A-Fa-f]{6}$/u.test(ds.textColorRgb), 'Invalid default shape text color.');
    if (ds.opacity !== undefined) {
      requireDocument(typeof ds.opacity === 'number' && Number.isFinite(ds.opacity) && ds.opacity >= 0 && ds.opacity <= 1, 'Invalid default shape opacity.');
    }
  }
  if (document.defaultFontFamily !== undefined) {
    requireDocument(typeof document.defaultFontFamily === 'string' && isFontFamily(document.defaultFontFamily), 'Invalid default font family.');
  }
  if (document.defaultFontSize !== undefined) {
    requireDocument(typeof document.defaultFontSize === 'number' && Number.isFinite(document.defaultFontSize) &&
      document.defaultFontSize >= 6 && document.defaultFontSize <= 72, 'Invalid default font size.');
  }
  if (document.calculationMode !== undefined) {
    requireDocument(
      document.calculationMode === 'automatic' ||
      document.calculationMode === 'automaticNoTable' ||
      document.calculationMode === 'manual',
      'Invalid calculation mode.',
    );
  }
  if (document.customCellStyles !== undefined) {
    requireDocument(Array.isArray(document.customCellStyles), 'Custom cell styles must be an array.');
    const seenIds = new Set<string>();
    for (const cs of document.customCellStyles) {
      requireDocument(cs && typeof cs === 'object', 'Invalid custom cell style.');
      requireDocument(typeof cs.id === 'string' && /^CustomCellStyle_[A-Za-z0-9_-]{1,64}$/u.test(cs.id), 'Invalid custom cell style id.');
      requireDocument(!seenIds.has(cs.id), 'Duplicate custom cell style id.');
      seenIds.add(cs.id);
      requireDocument(typeof cs.name === 'string' && cs.name.trim().length > 0 && cs.name.length <= 128, 'Invalid custom cell style name.');
      requireDocument(cs.style !== undefined && typeof cs.style === 'object' && cs.style !== null, 'Invalid custom cell style definition.');
    }
  }
  validateWorkbookTheme(document.theme);
  validateSpills(document);
  validateFigures(document);
}
