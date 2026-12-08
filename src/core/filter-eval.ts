import { formatCellValue } from './formats/cell-format';
import { maskRows, RowMask } from './row-mask';
import {
  cellKey, resolvedCellStyle,
  type CellDocument, type FilterClause, type FilterCondition, type FilterCriterion, type SheetDocument, type SheetFilter,
} from './workbook';

export type FilterTextKeyOf = (cell: CellDocument | undefined, sheet?: SheetDocument) => string;

function defaultTextKey(cell: CellDocument | undefined, sheet?: SheetDocument): string {
  return formatCellValue(cell, cell && sheet ? resolvedCellStyle(sheet, cell, cell)?.numberFormat : undefined).text;
}

function numericScalar(cell: CellDocument | undefined): number | undefined {
  if (!cell) return undefined;
  const content = cell.content;
  if (content.kind === 'number') return content.value;
  if ((content.kind === 'formula' || content.kind === 'python') && cell.cache?.kind === 'number') {
    return cell.cache.value;
  }
  return undefined;
}

function rawTextScalar(cell: CellDocument | undefined, keyOf: FilterTextKeyOf, sheet: SheetDocument): string {
  if (!cell || cell.content.kind === 'blank') return '';
  if (cell.content.kind === 'text') return cell.content.value;
  return keyOf(cell, sheet);
}

function escapeWildcardRegex(pattern: string): RegExp {
  let source = '^';
  for (let index = 0; index < pattern.length; index++) {
    const ch = pattern[index]!;
    if (ch === '~' && index + 1 < pattern.length) {
      const next = pattern[index + 1]!;
      if (next === '*' || next === '?' || next === '~') {
        source += next.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
        index++;
        continue;
      }
    }
    if (ch === '*') source += '.*';
    else if (ch === '?') source += '.';
    else source += ch.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
  }
  source += '$';
  return new RegExp(source, 'iu');
}

function coerceNumericComparison(value: string | number): number | undefined {
  if (typeof value === 'number') return Number.isFinite(value) ? value : undefined;
  const trimmed = value.trim();
  if (!trimmed || /[*?]/u.test(trimmed)) return undefined;
  const parsed = Number(trimmed);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function evalClause(
  clause: FilterClause,
  cell: CellDocument | undefined,
  sheet: SheetDocument,
  keyOf: FilterTextKeyOf,
): boolean {
  const numCell = numericScalar(cell);
  const textCell = rawTextScalar(cell, keyOf, sheet);
  const textLower = textCell.toLowerCase();
  const op = clause.op;

  if (op === 'beginsWith' || op === 'endsWith' || op === 'contains' || op === 'notContains') {
    const needle = String(clause.value);
    const needleLower = needle.toLowerCase();
    if (op === 'contains') return needle.length === 0 ? true : textLower.includes(needleLower);
    if (op === 'notContains') return needle.length === 0 ? false : !textLower.includes(needleLower);
    if (op === 'beginsWith') return textLower.startsWith(needleLower);
    return textLower.endsWith(needleLower);
  }

  const targetNum = coerceNumericComparison(clause.value);
  if (typeof clause.value === 'number' || (targetNum !== undefined && numCell !== undefined)) {
    if (numCell === undefined || targetNum === undefined) {
      return op === 'neq';
    }
    switch (op) {
      case 'eq': return numCell === targetNum;
      case 'neq': return numCell !== targetNum;
      case 'gt': return numCell > targetNum;
      case 'gte': return numCell >= targetNum;
      case 'lt': return numCell < targetNum;
      case 'lte': return numCell <= targetNum;
    }
  }

  const targetStr = String(clause.value);
  if (op === 'eq' || op === 'neq') {
    const matches = targetStr.length === 0
      ? textCell.length === 0
      : /[*?~]/u.test(targetStr)
        ? escapeWildcardRegex(targetStr).test(textCell)
        : textLower === targetStr.toLowerCase();
    return op === 'eq' ? matches : !matches;
  }

  // Ordinal text comparison for <, <=, >, >= when comparing non-numeric text values.
  if (!cell || cell.content.kind === 'blank' || textCell.length === 0) return false;
  const targetLower = targetStr.toLowerCase();
  const cmp = textLower < targetLower ? -1 : textLower > targetLower ? 1 : 0;
  switch (op) {
    case 'gt': return cmp > 0;
    case 'gte': return cmp >= 0;
    case 'lt': return cmp < 0;
    case 'lte': return cmp <= 0;
  }
}

interface PreparedCondition {
  evalCell(cell: CellDocument | undefined, row: number, column: number): boolean;
}

function prepareCondition(
  sheet: SheetDocument,
  from: number,
  to: number,
  column: number,
  condition: FilterCondition,
  keyOf: FilterTextKeyOf,
): PreparedCondition {
  if (condition.kind === 'custom') {
    return {
      evalCell(cell) {
        const first = evalClause(condition.first, cell, sheet, keyOf);
        if (!condition.second) return first;
        if (condition.logic === 'and') return first && evalClause(condition.second, cell, sheet, keyOf);
        return first || evalClause(condition.second, cell, sheet, keyOf);
      },
    };
  }

  if (condition.kind === 'color') {
    const targetRgb = condition.rgb.toUpperCase();
    return {
      evalCell(cell, row, col) {
        const style = resolvedCellStyle(sheet, { row, column: col }, cell);
        const actual = ((condition.target === 'fill' ? style?.fillRgb : style?.textRgb) ?? '').toUpperCase();
        return actual === targetRgb;
      },
    };
  }

  const numbers: number[] = [];
  for (const cell of sheet.cells) {
    if (cell.column !== column || cell.row < from || cell.row > to) continue;
    const num = numericScalar(cell);
    if (num !== undefined && Number.isFinite(num)) numbers.push(num);
  }

  if (condition.kind === 'average') {
    if (numbers.length === 0) return { evalCell: () => false };
    const mean = numbers.reduce((acc, val) => acc + val, 0) / numbers.length;
    return {
      evalCell(cell) {
        const num = numericScalar(cell);
        if (num === undefined || !Number.isFinite(num)) return false;
        return condition.above ? num > mean : num < mean;
      },
    };
  }

  // Top 10 / Bottom 10 (Items or Percent)
  if (numbers.length === 0) return { evalCell: () => false };
  const rawCount = condition.percent
    ? Math.max(1, Math.floor((numbers.length * condition.count) / 100))
    : Math.max(1, Math.round(condition.count));
  const clamped = Math.min(numbers.length, rawCount);
  if (condition.top) {
    numbers.sort((a, b) => b - a);
    const threshold = numbers[clamped - 1]!;
    return {
      evalCell(cell) {
        const num = numericScalar(cell);
        return num !== undefined && Number.isFinite(num) && num >= threshold;
      },
    };
  }
  numbers.sort((a, b) => a - b);
  const threshold = numbers[clamped - 1]!;
  return {
    evalCell(cell) {
      const num = numericScalar(cell);
      return num !== undefined && Number.isFinite(num) && num <= threshold;
    },
  };
}

interface CompiledCriterion {
  readonly criterion: FilterCriterion;
  readonly allowedSet?: ReadonlySet<string>;
  readonly condition?: PreparedCondition;
}

/**
 * Evaluates all active filter criteria (allowed checklist values, custom comparisons, Top 10,
 * Above/Below Average, and cell/font color) into a sparse `RowMask`.
 */
export function evaluateFilterMask(
  sheet: SheetDocument,
  filter: SheetFilter | undefined = sheet.filter,
  exceptColumn?: number,
  keyOf: FilterTextKeyOf = defaultTextKey,
): RowMask {
  if (!filter) return RowMask.none();
  const active = filter.criteria.filter(criterion => criterion.column !== exceptColumn);
  if (active.length === 0) return RowMask.none();

  const from = filter.row + 1;
  const to = filter.row + filter.rows - 1;
  if (from > to) return RowMask.none();

  const hasCondition = active.some(criterion => criterion.condition !== undefined);
  if (!hasCondition) {
    const columns = new Set(active.map(criterion => criterion.column));
    const rules = active.map(criterion => ({
      column: criterion.column,
      allowed: new Set(criterion.allowed ?? []),
    }));
    const cells = [];
    for (const cell of sheet.cells) {
      if (cell.row < from || cell.row > to || !columns.has(cell.column)) continue;
      cells.push({ row: cell.row, column: cell.column, key: keyOf(cell, sheet) });
    }
    return maskRows(from, to, rules, keyOf(undefined, sheet), cells);
  }

  const compiled: CompiledCriterion[] = active.map(criterion => ({
    criterion,
    ...(criterion.allowed !== undefined ? { allowedSet: new Set(criterion.allowed) } : {}),
    ...(criterion.condition !== undefined
      ? { condition: prepareCondition(sheet, from, to, criterion.column, criterion.condition, keyOf) }
      : {}),
  }));

  const columns = new Set(active.map(c => c.column));
  const hasColorFilter = compiled.some(item => item.criterion.condition?.kind === 'color');
  const cellMap = new Map<number, CellDocument>();
  const candidateRows = new Set<number>();

  for (const cell of sheet.cells) {
    if (cell.row < from || cell.row > to || !columns.has(cell.column)) continue;
    cellMap.set(cellKey(cell), cell);
    candidateRows.add(cell.row);
  }

  if (hasColorFilter) {
    for (const rowDim of sheet.rows) {
      if (rowDim.index < from || rowDim.index > to) continue;
      if (rowDim.style?.fillRgb !== undefined || rowDim.style?.textRgb !== undefined) {
        candidateRows.add(rowDim.index);
      }
    }
  }

  const blankKey = keyOf(undefined, sheet);
  const evalCriterion = (item: CompiledCriterion, row: number, cell: CellDocument | undefined): boolean => {
    const col = item.criterion.column;
    if (item.allowedSet && !item.allowedSet.has(cell ? keyOf(cell, sheet) : blankKey)) {
      return false;
    }
    if (item.condition && !item.condition.evalCell(cell, row, col)) {
      return false;
    }
    return true;
  };

  // Baseline for completely unpopulated & unstyled rows: only column/sheet styles can vary by column, not row.
  const baselinePasses = compiled.every(item => evalCriterion(item, 0, undefined));
  const matched: number[] = [];
  for (const row of candidateRows) {
    const accepted = compiled.every(item =>
      evalCriterion(item, row, cellMap.get(cellKey({ row, column: item.criterion.column }))));
    if (baselinePasses ? !accepted : accepted) {
      matched.push(row);
    }
  }
  matched.sort((left, right) => left - right);
  return baselinePasses ? RowMask.hidden(from, to, matched) : RowMask.shown(from, to, matched);
}

/** Distinct fill and font RGB colors visible in one AutoFilter column. */
export function columnColors(
  sheet: SheetDocument,
  filter: SheetFilter,
  column: number,
): { readonly fills: readonly string[]; readonly fonts: readonly string[] } {
  const from = filter.row + 1;
  const to = filter.row + filter.rows - 1;
  const excluded = evaluateFilterMask(sheet, filter, column);
  const fills = new Set<string>();
  const fonts = new Set<string>();

  for (const cell of sheet.cells) {
    if (cell.column !== column || cell.row < from || cell.row > to || excluded.has(cell.row)) continue;
    const style = resolvedCellStyle(sheet, cell, cell);
    if (style?.fillRgb) fills.add(style.fillRgb);
    if (style?.textRgb) fonts.add(style.textRgb);
  }
  for (const rowDim of sheet.rows) {
    if (rowDim.index < from || rowDim.index > to || excluded.has(rowDim.index)) continue;
    if (rowDim.style?.fillRgb) fills.add(rowDim.style.fillRgb);
    if (rowDim.style?.textRgb) fonts.add(rowDim.style.textRgb);
  }
  const colStyle = sheet.columns.find(col => col.index === column)?.style;
  if (colStyle?.fillRgb) fills.add(colStyle.fillRgb);
  if (colStyle?.textRgb) fonts.add(colStyle.textRgb);

  return {
    fills: [...fills].sort(),
    fonts: [...fonts].sort(),
  };
}
