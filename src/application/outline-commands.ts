import { formatCellValue } from '../core/formats/cell-format';
import { assertSheetPermission } from '../core/protection';
import { columnLetters, copyReferences, parseFormula } from '../core/formula-references';
import {
  computeOutlineGroups, effectiveOutlineSettings, isDimensionEmpty, outlineLimits, type OutlineGroup,
} from '../core/outline';
import {
  cellKey, documentLimits, findCell, ownDto, resolvedCellStyle,
  type AxisDimension, type CellDocument, type CellExtent, type CellStyle, type Coordinate,
  type DocumentId, type IdFactory, type SheetDocument, type SortLevel, type WorkbookDocument,
} from '../core/workbook';
import { extentContains, lastColumn, lastRow } from '../core/workbook-names';
import { ordinalNameKey, overlaps, requireDocument, validateExtent, validateWorkbook } from '../core/workbook-validation';
import { compareSortKeys, currentRegion, sortDataMulti, sortKeyFor, type TextOrder } from './data-commands';
import { editAxis } from './structure-commands';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

export interface AxisRange {
  readonly start: number;
  readonly end: number;
}

export interface SubtotalFunctionSpec {
  readonly code: number;
  readonly label: string;
  readonly suffix: string;
}

export const subtotalFunctions: readonly SubtotalFunctionSpec[] = Object.freeze([
  { code: 9, label: 'Sum', suffix: 'Total' },
  { code: 3, label: 'Count', suffix: 'Count' },
  { code: 1, label: 'Average', suffix: 'Average' },
  { code: 4, label: 'Max', suffix: 'Max' },
  { code: 5, label: 'Min', suffix: 'Min' },
  { code: 6, label: 'Product', suffix: 'Product' },
  { code: 2, label: 'Count Numbers', suffix: 'Count' },
  { code: 7, label: 'StdDev', suffix: 'StdDev' },
  { code: 8, label: 'StdDevp', suffix: 'StdDevp' },
  { code: 10, label: 'Var', suffix: 'Var' },
  { code: 11, label: 'Varp', suffix: 'Varp' },
]);

export interface SubtotalRequest {
  readonly range: CellExtent;
  readonly groupByColumn: number;
  readonly functionCode: number;
  readonly subtotalColumns: readonly number[];
  readonly replaceCurrent: boolean;
  readonly summaryBelow: boolean;
}

function sheetOrThrow(document: WorkbookDocument, sheetId: DocumentId): SheetDocument {
  const sheet = document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  return sheet;
}

function replaceSheet(document: WorkbookDocument, next: SheetDocument): WorkbookDocument {
  return ownDto({
    ...document,
    sheets: document.sheets.map(s => (s.id === next.id ? next : s)),
  });
}

function axisMax(axis: 'row' | 'column'): number {
  return axis === 'row' ? documentLimits.rows : documentLimits.columns;
}

function normalizeRanges(ranges: readonly AxisRange[], maxIndex: number): readonly AxisRange[] {
  const sorted = ranges
    .map(r => ({
      start: Math.min(r.start, r.end),
      end: Math.max(r.start, r.end),
    }))
    .filter(r => Number.isInteger(r.start) && Number.isInteger(r.end) && r.start >= 1 && r.end <= maxIndex);
  requireDocument(sorted.length > 0, 'Select one or more rows or columns.');
  sorted.sort((a, b) => a.start - b.start || a.end - b.end);
  const merged: AxisRange[] = [];
  for (const r of sorted) {
    const prev = merged.at(-1);
    if (prev && r.start <= prev.end + 1) {
      merged[merged.length - 1] = { start: prev.start, end: Math.max(prev.end, r.end) };
    } else {
      merged.push(r);
    }
  }
  const total = merged.reduce((sum, r) => sum + (r.end - r.start + 1), 0);
  requireDocument(total <= documentLimits.cells, `Outline selection exceeds the ${documentLimits.cells.toLocaleString('en-US')}-track limit.`);
  return merged;
}

function finalizeDimensions(map: Map<number, AxisDimension>): readonly AxisDimension[] {
  const result: AxisDimension[] = [];
  for (const dim of map.values()) {
    if (!isDimensionEmpty(dim)) result.push(dim);
  }
  return result.sort((a, b) => a.index - b.index);
}

function withDimField(
  dim: AxisDimension | undefined,
  index: number,
  patch: { hidden?: boolean | undefined; outlineLevel?: number | undefined; collapsed?: boolean | undefined },
): AxisDimension {
  const hidden = 'hidden' in patch ? patch.hidden : dim?.hidden;
  const outlineLevel = 'outlineLevel' in patch ? patch.outlineLevel : dim?.outlineLevel;
  const collapsed = 'collapsed' in patch ? patch.collapsed : dim?.collapsed;
  return {
    index,
    ...(dim?.size !== undefined && { size: dim.size }),
    ...(hidden ? { hidden: true } : {}),
    ...(dim?.style !== undefined && { style: dim.style }),
    ...(outlineLevel !== undefined && outlineLevel > 0 ? { outlineLevel } : {}),
    ...(collapsed ? { collapsed: true } : {}),
  };
}

export function groupAxis(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  axis: 'row' | 'column',
  ranges: readonly AxisRange[],
): StructureCommand | undefined {
  const sheet = sheetOrThrow(basis.document, sheetId);
  assertSheetPermission(sheet, axis === 'row' ? 'formatRows' : 'formatColumns');
  const maxIndex = axisMax(axis);
  const normalized = normalizeRanges(ranges, maxIndex);
  const key = axis === 'row' ? 'rows' : 'columns';
  const map = new Map<number, AxisDimension>(sheet[key].map(d => [d.index, d]));
  let changed = false;

  for (const range of normalized) {
    for (let idx = range.start; idx <= range.end; idx++) {
      const existing = map.get(idx);
      const prevLevel = existing?.outlineLevel ?? 0;
      const nextLevel = Math.min(outlineLimits.maxLevel, prevLevel + 1);
      if (nextLevel !== prevLevel) {
        map.set(idx, withDimField(existing, idx, { outlineLevel: nextLevel }));
        changed = true;
      }
    }
  }
  if (!changed) return undefined;

  const nextSheet: SheetDocument = { ...sheet, [key]: finalizeDimensions(map) };
  return {
    kind: 'structure',
    document: replaceSheet(basis.document, nextSheet),
    label: axis === 'row' ? 'Group rows' : 'Group columns',
  };
}

export function ungroupAxis(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  axis: 'row' | 'column',
  ranges: readonly AxisRange[],
): StructureCommand | undefined {
  const sheet = sheetOrThrow(basis.document, sheetId);
  const maxIndex = axisMax(axis);
  const normalized = normalizeRanges(ranges, maxIndex);
  const key = axis === 'row' ? 'rows' : 'columns';
  const settings = effectiveOutlineSettings(sheet);
  const summaryAfter = axis === 'row' ? settings.summaryBelow : settings.summaryRight;
  const map = new Map<number, AxisDimension>(sheet[key].map(d => [d.index, d]));
  let changed = false;

  for (const range of normalized) {
    for (let idx = range.start; idx <= range.end; idx++) {
      const existing = map.get(idx);
      const prevLevel = existing?.outlineLevel ?? 0;
      if (prevLevel <= 0) continue;
      const nextLevel = prevLevel - 1;
      // Unhide tracks that leave the outline completely so they aren't stranded invisible.
      const nextHidden = nextLevel === 0 ? false : existing?.hidden;
      map.set(
        idx,
        withDimField(existing, idx, {
          outlineLevel: nextLevel > 0 ? nextLevel : undefined,
          hidden: nextHidden,
        }),
      );
      changed = true;
    }
  }
  if (!changed) return undefined;

  const nextDims = finalizeDimensions(map);
  const remainingGroups = computeOutlineGroups(nextDims, summaryAfter, maxIndex);
  const validSummaryIndices = new Set(remainingGroups.map(g => g.summaryIndex));
  let cleaned = false;
  for (const [idx, dim] of map) {
    if (dim.collapsed && !validSummaryIndices.has(idx)) {
      map.set(idx, withDimField(dim, idx, { collapsed: false }));
      cleaned = true;
    }
  }
  const finalDims = cleaned ? finalizeDimensions(map) : nextDims;
  const nextSheet: SheetDocument = { ...sheet, [key]: finalDims };
  return {
    kind: 'structure',
    document: replaceSheet(basis.document, nextSheet),
    label: axis === 'row' ? 'Ungroup rows' : 'Ungroup columns',
  };
}

export function clearOutline(basis: WorkbookSnapshot, sheetId: DocumentId): StructureCommand | undefined {
  const sheet = sheetOrThrow(basis.document, sheetId);
  const clearAxis = (dims: readonly AxisDimension[]) => {
    let changed = false;
    const next: AxisDimension[] = [];
    for (const dim of dims) {
      if ((dim.outlineLevel ?? 0) > 0 || dim.collapsed) {
        changed = true;
        const cleaned = withDimField(dim, dim.index, {
          outlineLevel: undefined,
          collapsed: false,
          hidden: (dim.outlineLevel ?? 0) > 0 ? false : dim.hidden,
        });
        if (!isDimensionEmpty(cleaned)) next.push(cleaned);
      } else {
        next.push(dim);
      }
    }
    return { dims: next, changed };
  };

  const rowsResult = clearAxis(sheet.rows);
  const colsResult = clearAxis(sheet.columns);
  if (!rowsResult.changed && !colsResult.changed) return undefined;

  const nextSheet: SheetDocument = {
    ...sheet,
    rows: rowsResult.dims,
    columns: colsResult.dims,
  };
  return {
    kind: 'structure',
    document: replaceSheet(basis.document, nextSheet),
    label: 'Clear outline',
  };
}

export function toggleOutlineGroup(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  axis: 'row' | 'column',
  group: OutlineGroup,
  expand?: boolean,
): StructureCommand | undefined {
  const sheet = sheetOrThrow(basis.document, sheetId);
  const key = axis === 'row' ? 'rows' : 'columns';
  const settings = effectiveOutlineSettings(sheet);
  const summaryAfter = axis === 'row' ? settings.summaryBelow : settings.summaryRight;
  const maxIndex = axisMax(axis);
  const allGroups = computeOutlineGroups(sheet[key], summaryAfter, maxIndex);
  const shouldExpand = expand ?? group.collapsed;
  const map = new Map<number, AxisDimension>(sheet[key].map(d => [d.index, d]));
  let changed = false;

  if (!shouldExpand) {
    for (let idx = group.start; idx <= group.end; idx++) {
      const existing = map.get(idx);
      if (!existing?.hidden) {
        map.set(idx, withDimField(existing, idx, { hidden: true }));
        changed = true;
      }
    }
    const summaryDim = map.get(group.summaryIndex);
    if (!summaryDim?.collapsed) {
      map.set(group.summaryIndex, withDimField(summaryDim, group.summaryIndex, { collapsed: true }));
      changed = true;
    }
  } else {
    const deeperCollapsed = allGroups.filter(g => g.level > group.level && g.collapsed);
    for (let idx = group.start; idx <= group.end; idx++) {
      const keptHiddenByDeeper = deeperCollapsed.some(g => idx >= g.start && idx <= g.end);
      if (keptHiddenByDeeper) continue;
      const existing = map.get(idx);
      if (existing?.hidden) {
        map.set(idx, withDimField(existing, idx, { hidden: false }));
        changed = true;
      }
    }
    const summaryDim = map.get(group.summaryIndex);
    if (summaryDim?.collapsed) {
      map.set(group.summaryIndex, withDimField(summaryDim, group.summaryIndex, { collapsed: false }));
      changed = true;
    }
  }

  if (!changed) return undefined;
  const nextSheet: SheetDocument = { ...sheet, [key]: finalizeDimensions(map) };
  return {
    kind: 'structure',
    document: replaceSheet(basis.document, nextSheet),
    label: shouldExpand ? 'Show detail' : 'Hide detail',
  };
}

export function showHideDetailAtSelection(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  anchor: Coordinate,
  show: boolean,
): StructureCommand | undefined {
  const sheet = sheetOrThrow(basis.document, sheetId);
  const settings = effectiveOutlineSettings(sheet);
  const rowGroups = computeOutlineGroups(sheet.rows, settings.summaryBelow, documentLimits.rows);
  const colGroups = computeOutlineGroups(sheet.columns, settings.summaryRight, documentLimits.columns);

  const pickGroup = (groups: readonly OutlineGroup[], index: number): OutlineGroup | undefined => {
    const matching = groups.filter(g => show ? g.collapsed : !g.collapsed);
    // Prefer summary index match (innermost or outermost depending on action), then detail span innermost.
    const onSummary = matching.filter(g => g.summaryIndex === index);
    if (onSummary.length > 0) {
      onSummary.sort((a, b) => (show ? a.level - b.level : b.level - a.level));
      return onSummary[0];
    }
    const inDetail = matching.filter(g => index >= g.start && index <= g.end);
    if (inDetail.length > 0) {
      inDetail.sort((a, b) => b.level - a.level);
      return inDetail[0];
    }
    return undefined;
  };

  const rowGroup = pickGroup(rowGroups, anchor.row);
  if (rowGroup) return toggleOutlineGroup(basis, sheetId, 'row', rowGroup, show);

  const colGroup = pickGroup(colGroups, anchor.column);
  if (colGroup) return toggleOutlineGroup(basis, sheetId, 'column', colGroup, show);

  return undefined;
}

export function collapseOutlineToLevel(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  axis: 'row' | 'column',
  targetLevel: number,
): StructureCommand | undefined {
  requireDocument(Number.isInteger(targetLevel) && targetLevel >= 1 && targetLevel <= 8, 'Invalid outline level.');
  const sheet = sheetOrThrow(basis.document, sheetId);
  const key = axis === 'row' ? 'rows' : 'columns';
  const maxIndex = axisMax(axis);
  const settings = effectiveOutlineSettings(sheet);
  const summaryAfter = axis === 'row' ? settings.summaryBelow : settings.summaryRight;
  const groups = computeOutlineGroups(sheet[key], summaryAfter, maxIndex);
  if (groups.length === 0) return undefined;

  const map = new Map<number, AxisDimension>(sheet[key].map(d => [d.index, d]));
  let changed = false;

  for (const dim of sheet[key]) {
    const level = dim.outlineLevel ?? 0;
    if (level <= 0) continue;
    const shouldHide = level >= targetLevel;
    if (Boolean(dim.hidden) !== shouldHide) {
      map.set(dim.index, withDimField(map.get(dim.index), dim.index, { hidden: shouldHide }));
      changed = true;
    }
  }

  const collapsedSummaryIndices = new Set<number>();
  const allSummaryIndices = new Set<number>();
  for (const g of groups) {
    allSummaryIndices.add(g.summaryIndex);
    if (g.level >= targetLevel) collapsedSummaryIndices.add(g.summaryIndex);
  }
  for (const summaryIdx of allSummaryIndices) {
    const existing = map.get(summaryIdx);
    const shouldCollapse = collapsedSummaryIndices.has(summaryIdx);
    if (Boolean(existing?.collapsed) !== shouldCollapse) {
      map.set(summaryIdx, withDimField(existing, summaryIdx, { collapsed: shouldCollapse }));
      changed = true;
    }
  }

  if (!changed) return undefined;
  const nextSheet: SheetDocument = { ...sheet, [key]: finalizeDimensions(map) };
  return {
    kind: 'structure',
    document: replaceSheet(basis.document, nextSheet),
    label: `Outline level ${targetLevel}`,
  };
}

export function setOutlineSettings(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  settings: { readonly summaryBelow: boolean; readonly summaryRight: boolean },
): StructureCommand | undefined {
  const sheet = sheetOrThrow(basis.document, sheetId);
  const current = effectiveOutlineSettings(sheet);
  if (current.summaryBelow === settings.summaryBelow && current.summaryRight === settings.summaryRight) {
    return undefined;
  }
  const { outline: _prev, ...rest } = sheet;
  const nextSheet: SheetDocument = settings.summaryBelow && settings.summaryRight
    ? rest
    : { ...rest, outline: { summaryBelow: settings.summaryBelow, summaryRight: settings.summaryRight } };
  return {
    kind: 'structure',
    document: replaceSheet(basis.document, nextSheet),
    label: 'Outline settings',
  };
}

export function autoOutline(basis: WorkbookSnapshot, sheetId: DocumentId): StructureCommand | undefined {
  const sheet = sheetOrThrow(basis.document, sheetId);
  const settings = effectiveOutlineSettings(sheet);
  const rowSpans = new Map<string, AxisRange>();
  const colSpans = new Map<string, AxisRange>();

  const addSpan = (map: Map<string, AxisRange>, start: number, end: number) => {
    if (start > end) return;
    map.set(`${start}:${end}`, { start, end });
  };

  for (const cell of sheet.cells) {
    if (cell.content.kind !== 'formula') continue;
    let refs;
    try {
      refs = parseFormula(cell.content.source).references;
    } catch {
      continue;
    }

    const sameRowSingleCols: number[] = [];
    const sameColSingleRows: number[] = [];

    for (const ref of refs) {
      if (ref.sheet !== undefined && ordinalNameKey(ref.sheet) !== ordinalNameKey(sheet.name)) continue;
      const r1 = ref.first.row;
      const r2 = ref.last.row;
      const c1 = ref.first.column;
      const c2 = ref.last.column;
      if (r1 === undefined || r2 === undefined || c1 === undefined || c2 === undefined) continue;

      const top = Math.min(r1, r2);
      const bottom = Math.max(r1, r2);
      const left = Math.min(c1, c2);
      const right = Math.max(c1, c2);

      if (ref.range) {
        if (left === cell.column && right === cell.column && bottom > top) {
          if (settings.summaryBelow ? bottom < cell.row : top > cell.row) {
            addSpan(rowSpans, top, bottom);
          }
        } else if (top === cell.row && bottom === cell.row && right > left) {
          if (settings.summaryRight ? right < cell.column : left > cell.column) {
            addSpan(colSpans, left, right);
          }
        }
      } else {
        if (top === cell.row && (settings.summaryRight ? left < cell.column : left > cell.column)) {
          sameRowSingleCols.push(left);
        } else if (left === cell.column && (settings.summaryBelow ? top < cell.row : top > cell.row)) {
          sameColSingleRows.push(top);
        }
      }
    }

    const addContiguousSingles = (items: number[], summaryIdx: number, after: boolean, target: Map<string, AxisRange>) => {
      if (items.length < 2) return;
      const sorted = [...new Set(items)].sort((a, b) => a - b);
      const isContiguous = sorted.every((v, i) => i === 0 || v === sorted[i - 1]! + 1);
      if (!isContiguous) return;
      const first = sorted[0]!;
      const last = sorted.at(-1)!;
      if (after ? last + 1 === summaryIdx : first - 1 === summaryIdx) {
        addSpan(target, first, last);
      }
    };

    addContiguousSingles(sameRowSingleCols, cell.column, settings.summaryRight, colSpans);
    addContiguousSingles(sameColSingleRows, cell.row, settings.summaryBelow, rowSpans);
  }

  if (rowSpans.size === 0 && colSpans.size === 0) return undefined;

  const applySpans = (existing: readonly AxisDimension[], spans: Iterable<AxisRange>): readonly AxisDimension[] => {
    const spanList = [...spans];
    if (spanList.length === 0) return existing;
    const levels = new Map<number, number>();
    for (const span of spanList) {
      for (let idx = span.start; idx <= span.end; idx++) {
        levels.set(idx, Math.min(outlineLimits.maxLevel, (levels.get(idx) ?? 0) + 1));
      }
    }
    const map = new Map<number, AxisDimension>(existing.map(d => [d.index, d]));
    for (const dim of existing) {
      if ((dim.outlineLevel ?? 0) > 0 || dim.collapsed) {
        map.set(dim.index, withDimField(dim, dim.index, { outlineLevel: undefined, collapsed: false, hidden: false }));
      }
    }
    for (const [idx, level] of levels) {
      map.set(idx, withDimField(map.get(idx), idx, { outlineLevel: level }));
    }
    return finalizeDimensions(map);
  };

  const nextSheet: SheetDocument = {
    ...sheet,
    rows: applySpans(sheet.rows, rowSpans.values()),
    columns: applySpans(sheet.columns, colSpans.values()),
  };
  return {
    kind: 'structure',
    document: replaceSheet(basis.document, nextSheet),
    label: 'Auto Outline',
  };
}

export function detectSubtotalRange(sheet: SheetDocument, anchor: Coordinate): CellExtent | undefined {
  const hasPopulated = sheet.cells.some(c =>
    c.row === anchor.row && c.column === anchor.column &&
    c.content.kind !== 'blank' && !(c.content.kind === 'text' && c.content.value.length === 0));
  if (!hasPopulated) return undefined;
  const dummyDoc: WorkbookDocument = {
    id: 'detect',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [sheet],
    names: [],
  };
  const region = currentRegion(dummyDoc, { sheetId: sheet.id, row: anchor.row, column: anchor.column, rows: 1, columns: 1 });
  return { row: region.row, column: region.column, rows: region.rows, columns: region.columns };
}

function isSubtotalFormulaRow(sheet: SheetDocument, row: number, startCol: number, endCol: number): boolean {
  for (let col = startCol; col <= endCol; col++) {
    const cell = findCell(sheet, { row, column: col });
    if (cell?.content.kind === 'formula' && /^\s*=SUBTOTAL\s*\(/iu.test(cell.content.source)) {
      return true;
    }
  }
  return false;
}

export function detectDefaultSubtotalGroupByColumn(sheet: SheetDocument, range: CellExtent): number {
  const endCol = lastColumn(range);
  const endRow = lastRow(range);
  const inRangeCol = (col: number | undefined): col is number =>
    col !== undefined && col >= range.column && col <= endCol;
  const extentOverlap = (a: CellExtent, b: CellExtent): boolean =>
    !(lastRow(a) < b.row || lastRow(b) < a.row || lastColumn(a) < b.column || lastColumn(b) < a.column);

  if (sheet.sortState && extentOverlap(sheet.sortState.range, range)) {
    const primary = sheet.sortState.levels[0]?.column;
    if (inRangeCol(primary)) return primary;
  }
  if (sheet.filter && extentOverlap(sheet.filter, range)) {
    const primary = sheet.filter.sortLevels?.[0]?.column ?? sheet.filter.sort?.column;
    if (inRangeCol(primary)) return primary;
  }

  const dataRows: number[] = [];
  for (let r = range.row + 1; r <= endRow; r++) {
    if (!isSubtotalFormulaRow(sheet, r, range.column, endCol)) {
      dataRows.push(r);
    }
  }
  if (dataRows.length >= 2) {
    for (let col = range.column; col <= endCol; col++) {
      const distinct = new Set<string>();
      let runs = 0;
      let prevKey: string | undefined;
      let hasNonEmpty = false;
      for (const r of dataRows) {
        const cell = findCell(sheet, { row: r, column: col });
        const style = resolvedCellStyle(sheet, { row: r, column: col }, cell);
        const key = formatCellValue(cell, style?.numberFormat).text.trim().toLowerCase();
        if (key.length > 0) hasNonEmpty = true;
        distinct.add(key);
        if (runs === 0 || key !== prevKey) {
          runs += 1;
          prevKey = key;
        }
      }
      if (hasNonEmpty && runs === distinct.size && distinct.size > 1 && distinct.size < dataRows.length) {
        return col;
      }
    }
  }
  return range.column;
}

function assertSubtotalGuards(doc: WorkbookDocument, sheet: SheetDocument, range: CellExtent): void {
  validateExtent(range);
  requireDocument(range.rows >= 2, 'Subtotal requires a header row and at least one data row.');
  for (const name of doc.names) {
    if (name.isTable && !name.area.invalid && name.area.sheetId === sheet.id) {
      requireDocument(!overlaps(name.area, range), 'Cannot apply subtotals to an Excel Table.');
    }
  }
  for (const pivot of doc.pivots ?? []) {
    if (pivot.target.sheetId === sheet.id && pivot.extent) {
      requireDocument(!overlaps(pivot.extent, range), 'Cannot apply subtotals over a PivotTable.');
    }
  }
  for (const merge of sheet.merges) {
    requireDocument(!overlaps(merge, range), 'Unmerge cells before applying subtotals.');
  }
  const endR = lastRow(range);
  const endC = lastColumn(range);
  for (const cell of sheet.cells) {
    if (cell.row >= range.row && cell.row <= endR && cell.column >= range.column && cell.column <= endC) {
      requireDocument(
        !cell.spillOwner && !cell.spillExtent && cell.content.kind !== 'python',
        'Cannot apply subtotals over spilled or Python cells.',
      );
    }
  }
}

function stripSubtotalRowsInDoc(
  basis: WorkbookSnapshot,
  doc: WorkbookDocument,
  sheetId: DocumentId,
  range: CellExtent,
): { doc: WorkbookDocument; range: CellExtent; removedCount: number } {
  let currentDoc = doc;
  let currentRange = range;
  const sheet = sheetOrThrow(currentDoc, sheetId);
  const endC = lastColumn(currentRange);
  const subtotalRows: number[] = [];
  for (let r = currentRange.row + 1; r <= lastRow(currentRange); r++) {
    if (isSubtotalFormulaRow(sheet, r, currentRange.column, endC)) {
      subtotalRows.push(r);
    }
  }
  // Delete bottom to top so reference rewrites stay accurate.
  for (let i = subtotalRows.length - 1; i >= 0; i--) {
    const r = subtotalRows[i]!;
    const cmd = editAxis({ ...basis, document: currentDoc }, sheetId, { axis: 'row', start: r, count: 1, delete: true });
    currentDoc = cmd.document;
    currentRange = { ...currentRange, rows: Math.max(1, currentRange.rows - 1) };
  }
  // Clear outline levels/collapsed/hidden on rows inside the cleaned range.
  const updatedSheet = sheetOrThrow(currentDoc, sheetId);
  const map = new Map<number, AxisDimension>(updatedSheet.rows.map(d => [d.index, d]));
  let cleared = false;
  const maxR = lastRow(currentRange);
  for (let r = currentRange.row; r <= maxR; r++) {
    const dim = map.get(r);
    if (dim && ((dim.outlineLevel ?? 0) > 0 || dim.collapsed || dim.hidden)) {
      map.set(r, withDimField(dim, r, { outlineLevel: undefined, collapsed: false, hidden: false }));
      cleared = true;
    }
  }
  if (cleared) {
    currentDoc = replaceSheet(currentDoc, { ...updatedSheet, rows: finalizeDimensions(map) });
  }
  return { doc: currentDoc, range: currentRange, removedCount: subtotalRows.length };
}

export function removeSubtotals(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  range: CellExtent,
): StructureCommand | undefined {
  const sheet = sheetOrThrow(basis.document, sheetId);
  assertSubtotalGuards(basis.document, sheet, range);
  const { doc, removedCount } = stripSubtotalRowsInDoc(basis, basis.document, sheetId, range);
  const hadOutline = sheet.rows.some(d => d.index >= range.row && d.index <= lastRow(range) && ((d.outlineLevel ?? 0) > 0 || d.collapsed));
  if (removedCount === 0 && !hadOutline) return undefined;
  validateWorkbook(doc);
  return {
    kind: 'structure',
    document: ownDto(doc),
    label: 'Remove subtotals',
  };
}

export function applySubtotals(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  request: SubtotalRequest,
  makeId: IdFactory,
): StructureCommand {
  const initialSheet = sheetOrThrow(basis.document, sheetId);
  assertSubtotalGuards(basis.document, initialSheet, request.range);
  const spec = subtotalFunctions.find(f => f.code === request.functionCode);
  requireDocument(spec, 'Invalid subtotal function.');
  const rangeEndCol = lastColumn(request.range);
  requireDocument(
    request.groupByColumn >= request.range.column && request.groupByColumn <= rangeEndCol,
    'Group-by column must be inside the subtotal range.',
  );
  const uniqueSubCols = [...new Set(request.subtotalColumns)].sort((a, b) => a - b);
  requireDocument(uniqueSubCols.length > 0, 'Select at least one column to subtotal.');
  for (const col of uniqueSubCols) {
    requireDocument(col >= request.range.column && col <= rangeEndCol, 'Subtotal columns must be inside the range.');
  }

  let currentDoc = basis.document;
  let workRange = request.range;
  if (request.replaceCurrent) {
    const stripped = stripSubtotalRowsInDoc(basis, currentDoc, sheetId, workRange);
    currentDoc = stripped.doc;
    workRange = stripped.range;
  }
  requireDocument(workRange.rows >= 2, 'Subtotal requires a header row and at least one data row.');

  const workSheet = sheetOrThrow(currentDoc, sheetId);
  const headerRow = workRange.row;
  const firstDataRow = headerRow + 1;
  const lastDataRow = lastRow(workRange);

  // Build consecutive groups based on formatted display value of groupByColumn.
  interface DataGroup {
    readonly displayValue: string;
    readonly key: string;
    readonly startRow: number;
    readonly endRow: number;
  }
  const groups: DataGroup[] = [];
  for (let r = firstDataRow; r <= lastDataRow; r++) {
    const cell = findCell(workSheet, { row: r, column: request.groupByColumn });
    const style = resolvedCellStyle(workSheet, { row: r, column: request.groupByColumn }, cell);
    const displayValue = formatCellValue(cell, style?.numberFormat).text;
    const key = displayValue.toLowerCase();
    const prev = groups.at(-1);
    if (prev && prev.key === key && prev.endRow === r - 1) {
      groups[groups.length - 1] = { ...prev, endRow: r };
    } else {
      groups.push({ displayValue, key, startRow: r, endRow: r });
    }
  }
  requireDocument(groups.length > 0, 'No data rows to subtotal.');

  const insertedTotal = groups.length + 1;
  requireDocument(lastDataRow + insertedTotal <= documentLimits.rows, 'Subtotals would exceed the worksheet row limit.');
  requireDocument(
    workSheet.cells.length + insertedTotal * (1 + uniqueSubCols.length) <= documentLimits.cells,
    'Subtotals would exceed the workbook cell limit.',
  );

  // Insert summary rows bottom-to-top using editAxis so all existing cells & formulas shift cleanly.
  interface SummaryRowSpec {
    readonly row: number;
    readonly label: string;
    readonly dataStart: number;
    readonly dataEnd: number;
    readonly isGrand: boolean;
  }
  const summarySpecs: SummaryRowSpec[] = [];

  if (request.summaryBelow) {
    // 1) Insert Grand Total row below all data.
    currentDoc = editAxis({ ...basis, document: currentDoc }, sheetId, { axis: 'row', start: lastDataRow + 1, count: 1, delete: false }).document;
    // 2) Insert group subtotal rows from bottom group to top group.
    for (let i = groups.length - 1; i >= 0; i--) {
      const g = groups[i]!;
      currentDoc = editAxis({ ...basis, document: currentDoc }, sheetId, { axis: 'row', start: g.endRow + 1, count: 1, delete: false }).document;
    }
    // Compute final coordinates after all insertions.
    let offset = 0;
    for (const g of groups) {
      const dataStart = g.startRow + offset;
      const dataEnd = g.endRow + offset;
      const summaryRow = dataEnd + 1;
      const baseLabel = g.displayValue.trim().length > 0 ? g.displayValue : '(Blank)';
      summarySpecs.push({
        row: summaryRow,
        label: `${baseLabel} ${spec.suffix}`,
        dataStart,
        dataEnd,
        isGrand: false,
      });
      offset += 1;
    }
    const grandRow = lastDataRow + groups.length + 1;
    summarySpecs.push({
      row: grandRow,
      label: `Grand ${spec.suffix}`,
      dataStart: firstDataRow,
      dataEnd: grandRow - 1,
      isGrand: true,
    });
  } else {
    // Summary above:
    // Insert group subtotal rows bottom-to-top at g.startRow, then Grand Total at firstDataRow.
    for (let i = groups.length - 1; i >= 0; i--) {
      const g = groups[i]!;
      currentDoc = editAxis({ ...basis, document: currentDoc }, sheetId, { axis: 'row', start: g.startRow, count: 1, delete: false }).document;
    }
    currentDoc = editAxis({ ...basis, document: currentDoc }, sheetId, { axis: 'row', start: firstDataRow, count: 1, delete: false }).document;

    const grandRow = firstDataRow;
    let offset = 1; // shifted down by Grand Total row
    for (const g of groups) {
      const summaryRow = g.startRow + offset;
      offset += 1; // shifted down by this group's summary row
      const dataStart = g.startRow + offset;
      const dataEnd = g.endRow + offset;
      const baseLabel = g.displayValue.trim().length > 0 ? g.displayValue : '(Blank)';
      summarySpecs.push({
        row: summaryRow,
        label: `${baseLabel} ${spec.suffix}`,
        dataStart,
        dataEnd,
        isGrand: false,
      });
    }
    const lastFinalDataRow = lastDataRow + offset;
    summarySpecs.push({
      row: grandRow,
      label: `Grand ${spec.suffix}`,
      dataStart: grandRow + 1,
      dataEnd: lastFinalDataRow,
      isGrand: true,
    });
  }

  // Write label & =SUBTOTAL(...) cells, and set outline levels on detail (2) and group subtotal (1) rows.
  const populatedSheet = sheetOrThrow(currentDoc, sheetId);
  const cellMap = new Map<number, CellDocument>(populatedSheet.cells.map(c => [cellKey(c), c]));
  const rowMap = new Map<number, AxisDimension>(populatedSheet.rows.map(d => [d.index, d]));

  const writeBoldCell = (
    row: number,
    column: number,
    content: CellDocument['content'],
    inheritedStyle?: CellStyle,
  ) => {
    const key = cellKey({ row, column });
    const existing = cellMap.get(key);
    const merged: CellStyle = {
      ...(inheritedStyle ?? {}),
      ...(existing?.style ?? {}),
      bold: true,
    };
    cellMap.set(key, {
      id: existing?.id ?? makeId(),
      row,
      column,
      content,
      style: merged,
    });
  };

  const grandSpec = summarySpecs.find(s => s.isGrand)!;
  const firstBlockRow = firstDataRow;
  const lastBlockRow = request.summaryBelow ? grandSpec.row : grandSpec.dataEnd;

  const groupSummaryRowSet = new Set(summarySpecs.filter(s => !s.isGrand).map(s => s.row));
  const allSummaryRowSet = new Set(summarySpecs.map(s => s.row));

  const detailStyleForColumn = (
    startRow: number,
    endRow: number,
    column: number,
    inheritNumberFormat: boolean,
  ): CellStyle => {
    let fontFamily: string | undefined;
    let fontSize: number | undefined;
    let alignment: string | undefined;
    let verticalAlignment: string | undefined;
    let numberFormat: string | undefined;

    const scan = (fromRow: number, toRow: number) => {
      for (let r = fromRow; r <= toRow; r++) {
        if (allSummaryRowSet.has(r)) continue;
        const coord = { row: r, column };
        const style = resolvedCellStyle(populatedSheet, coord, findCell(populatedSheet, coord));
        if (!style) continue;
        if (fontFamily === undefined && style.fontFamily !== undefined) fontFamily = style.fontFamily;
        if (fontSize === undefined && style.fontSize !== undefined) fontSize = style.fontSize;
        if (alignment === undefined && style.alignment !== undefined) alignment = style.alignment;
        if (verticalAlignment === undefined && style.verticalAlignment !== undefined) {
          verticalAlignment = style.verticalAlignment;
        }
        if (
          inheritNumberFormat &&
          numberFormat === undefined &&
          style.numberFormat &&
          style.numberFormat.trim().length > 0 &&
          style.numberFormat.trim().toLowerCase() !== 'general'
        ) {
          numberFormat = style.numberFormat;
        }
      }
    };

    scan(startRow, endRow);
    if (
      fontFamily === undefined &&
      fontSize === undefined &&
      alignment === undefined &&
      verticalAlignment === undefined &&
      numberFormat === undefined &&
      (startRow !== firstBlockRow || endRow !== lastBlockRow)
    ) {
      scan(firstBlockRow, lastBlockRow);
    } else if (inheritNumberFormat && numberFormat === undefined && (startRow !== firstBlockRow || endRow !== lastBlockRow)) {
      const saved = { fontFamily, fontSize, alignment, verticalAlignment };
      scan(firstBlockRow, lastBlockRow);
      fontFamily = saved.fontFamily ?? fontFamily;
      fontSize = saved.fontSize ?? fontSize;
      alignment = saved.alignment ?? alignment;
      verticalAlignment = saved.verticalAlignment ?? verticalAlignment;
    }

    return {
      ...(fontFamily !== undefined ? { fontFamily } : {}),
      ...(fontSize !== undefined ? { fontSize } : {}),
      ...(alignment !== undefined ? { alignment } : {}),
      ...(verticalAlignment !== undefined ? { verticalAlignment } : {}),
      ...(numberFormat !== undefined ? { numberFormat } : {}),
    };
  };

  const inheritSubtotalNumberFormat = spec.code !== 2 && spec.code !== 3;

  for (let r = firstBlockRow; r <= lastBlockRow; r++) {
    const existingDim = rowMap.get(r);
    if (r === grandSpec.row) {
      if (existingDim && ((existingDim.outlineLevel ?? 0) > 0 || existingDim.collapsed)) {
        rowMap.set(r, withDimField(existingDim, r, { outlineLevel: undefined, collapsed: false }));
      }
    } else if (groupSummaryRowSet.has(r)) {
      rowMap.set(r, withDimField(existingDim, r, { outlineLevel: 1, collapsed: false, hidden: false }));
    } else {
      rowMap.set(r, withDimField(existingDim, r, { outlineLevel: 2, collapsed: false, hidden: false }));
    }
  }

  for (const item of summarySpecs) {
    const labelStyle = detailStyleForColumn(item.dataStart, item.dataEnd, request.groupByColumn, false);
    writeBoldCell(item.row, request.groupByColumn, { kind: 'text', value: item.label }, labelStyle);
    for (const col of uniqueSubCols) {
      const colName = columnLetters(col);
      const valueStyle = detailStyleForColumn(item.dataStart, item.dataEnd, col, inheritSubtotalNumberFormat);
      writeBoldCell(item.row, col, {
        kind: 'formula',
        source: `=SUBTOTAL(${spec.code},${colName}${item.dataStart}:${colName}${item.dataEnd})`,
      }, valueStyle);
    }
  }

  const settings = effectiveOutlineSettings(populatedSheet);
  const { outline: _oldOutline, ...restSheet } = populatedSheet;
  const nextOutline = request.summaryBelow && settings.summaryRight
    ? undefined
    : { summaryBelow: request.summaryBelow, summaryRight: settings.summaryRight };

  const finalSheet: SheetDocument = {
    ...restSheet,
    cells: [...cellMap.values()].sort((a, b) => a.row - b.row || a.column - b.column),
    rows: finalizeDimensions(rowMap),
    ...(nextOutline ? { outline: nextOutline } : {}),
  };

  const finalDoc = replaceSheet(currentDoc, finalSheet);
  validateWorkbook(finalDoc);
  return {
    kind: 'structure',
    document: finalDoc,
    label: 'Subtotal',
  };
}

export interface SubtotalSortInspection {
  readonly hasSubtotals: boolean;
  readonly hasVisibleDetailRows: boolean;
}

export function inspectSubtotalsInRange(
  sheet: SheetDocument,
  range: CellExtent,
  hasHeader: boolean,
): SubtotalSortInspection {
  const first = hasHeader ? range.row + 1 : range.row;
  const endR = lastRow(range);
  const endC = lastColumn(range);
  if (first > endR) return { hasSubtotals: false, hasVisibleDetailRows: false };

  const rowDimMap = new Map<number, AxisDimension>(sheet.rows.map(d => [d.index, d]));
  let hasSubtotals = false;
  let hasVisibleDetailRows = false;
  for (let r = first; r <= endR; r++) {
    if (isSubtotalFormulaRow(sheet, r, range.column, endC)) {
      hasSubtotals = true;
    } else if (!rowDimMap.get(r)?.hidden) {
      hasVisibleDetailRows = true;
    }
  }
  return { hasSubtotals, hasVisibleDetailRows: hasSubtotals && hasVisibleDetailRows };
}

export function removeSubtotalsAndSort(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  range: CellExtent,
  levels: readonly SortLevel[],
  hasHeader: boolean,
  caseSensitive: boolean,
  order?: TextOrder,
): StructureCommand {
  const sheet = sheetOrThrow(basis.document, sheetId);
  validateExtent(range);
  const { doc: cleanedDoc, range: cleanedRange } = stripSubtotalRowsInDoc(basis, basis.document, sheetId, range);
  const sorted = sortDataMulti(
    { ...basis, document: cleanedDoc },
    { sheetId: sheet.id, ...cleanedRange },
    levels,
    hasHeader,
    caseSensitive,
    order,
  );
  return {
    kind: 'structure',
    document: sorted.document,
    label: 'Remove subtotals and sort',
  };
}

function rewriteBlockSubtotalFormula(source: string, oldStart: number, oldEnd: number, newStart: number, newEnd: number): string {
  const match = /^(\s*=SUBTOTAL\s*\(\s*\d+\s*,\s*\$?[A-Z]+)\$?(\d+)(\s*:\s*\$?[A-Z]+)\$?(\d+)(\s*\)\s*)$/iu.exec(source);
  if (!match) return copyReferences(source, newStart - oldStart, 0);
  const r1 = Number(match[2]);
  const r2 = Number(match[4]);
  const minR = Math.min(r1, r2);
  const maxR = Math.max(r1, r2);
  if (minR >= oldStart && maxR <= oldEnd) {
    const startOut = r1 <= r2 ? newStart : newEnd;
    const endOut = r1 <= r2 ? newEnd : newStart;
    return `${match[1]}${startOut}${match[3]}${endOut}${match[5]}`;
  }
  return copyReferences(source, newStart - oldStart, 0);
}

export function sortCollapsedSubtotalGroups(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  range: CellExtent,
  levels: readonly SortLevel[],
  hasHeader: boolean,
  caseSensitive: boolean,
  order?: TextOrder,
): StructureCommand {
  validateExtent(range);
  const sheet = sheetOrThrow(basis.document, sheetId);
  requireDocument(levels.length > 0 && levels.length <= 64, 'Select at least one sort level.');
  const endC = lastColumn(range);
  for (const level of levels) {
    requireDocument(level.column >= range.column && level.column <= endC, 'The sort key must be a column inside the selection.');
  }

  const first = hasHeader ? range.row + 1 : range.row;
  const endR = lastRow(range);
  requireDocument(first <= endR, 'There are no records to sort under the header.');
  requireDocument(!sheet.merges.some(merge => overlaps(merge, range)), 'Unmerge cells before sorting this range.');

  const rowDimMap = new Map<number, AxisDimension>(sheet.rows.map(d => [d.index, d]));
  const summaryBelow = effectiveOutlineSettings(sheet).summaryBelow;

  let groupStart = first;
  let groupEnd = endR;
  if (summaryBelow) {
    if (isSubtotalFormulaRow(sheet, endR, range.column, endC) && (rowDimMap.get(endR)?.outlineLevel ?? 0) === 0) {
      groupEnd = endR - 1;
    }
  } else if (isSubtotalFormulaRow(sheet, first, range.column, endC) && (rowDimMap.get(first)?.outlineLevel ?? 0) === 0) {
    groupStart = first + 1;
  }

  interface SubtotalGroupBlock {
    readonly summaryRow: number;
    readonly detailRows: number[];
    readonly rows: number[];
  }
  const blocks: SubtotalGroupBlock[] = [];
  if (summaryBelow) {
    let pendingDetails: number[] = [];
    for (let r = groupStart; r <= groupEnd; r++) {
      if (isSubtotalFormulaRow(sheet, r, range.column, endC)) {
        blocks.push({ summaryRow: r, detailRows: pendingDetails, rows: [...pendingDetails, r] });
        pendingDetails = [];
      } else {
        pendingDetails.push(r);
      }
    }
    groupEnd -= pendingDetails.length;
  } else {
    let active: SubtotalGroupBlock | undefined;
    for (let r = groupStart; r <= groupEnd; r++) {
      if (isSubtotalFormulaRow(sheet, r, range.column, endC)) {
        active = { summaryRow: r, detailRows: [], rows: [r] };
        blocks.push(active);
      } else if (active) {
        active.detailRows.push(r);
        active.rows.push(r);
      } else {
        groupStart = r + 1;
      }
    }
  }

  if (blocks.length <= 1) {
    return {
      kind: 'structure',
      document: basis.document,
      label: 'Sort subtotaled groups',
    };
  }

  const located = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
  const compiledLevels = levels.map(level => {
    const customRank = level.on === 'values' && level.customList?.length
      ? new Map(level.customList.map((item, idx) => [item.trim().toLowerCase(), idx]))
      : undefined;
    const keys = level.on === 'values'
      ? blocks.map((b, idx) => sortKeyFor(located.get(cellKey({ row: b.summaryRow, column: level.column })), idx))
      : undefined;
    const tokens = level.on === 'cellColor' || level.on === 'fontColor'
      ? blocks.map(b => {
          const cell = located.get(cellKey({ row: b.summaryRow, column: level.column }));
          const style = resolvedCellStyle(sheet, { row: b.summaryRow, column: level.column }, cell);
          const rgb = level.on === 'cellColor' ? (style?.fillRgb ?? '') : (style?.textRgb ?? '');
          return rgb.toUpperCase();
        })
      : undefined;
    const targetToken = (level.color ?? '').toUpperCase();
    return { level, customRank, keys, tokens, targetToken };
  });

  const sortedBlocks = blocks
    .map((block, index) => ({ block, index }))
    .sort((left, right) => {
      for (const compiled of compiledLevels) {
        const { level } = compiled;
        if (compiled.tokens) {
          const matchLeft = compiled.tokens[left.index] === compiled.targetToken;
          const matchRight = compiled.tokens[right.index] === compiled.targetToken;
          if (matchLeft !== matchRight) {
            return level.ascending ? (matchLeft ? -1 : 1) : (matchLeft ? 1 : -1);
          }
          continue;
        }
        const leftKey = compiled.keys![left.index]!;
        const rightKey = compiled.keys![right.index]!;
        if (compiled.customRank && leftKey.kind === 'text' && rightKey.kind === 'text') {
          const rankLeft = compiled.customRank.get(leftKey.text.trim().toLowerCase());
          const rankRight = compiled.customRank.get(rightKey.text.trim().toLowerCase());
          if (rankLeft !== undefined || rankRight !== undefined) {
            if (rankLeft !== undefined && rankRight !== undefined) {
              if (rankLeft !== rankRight) return (rankLeft - rankRight) * (level.ascending ? 1 : -1);
              continue;
            }
            return rankLeft !== undefined ? -1 : 1;
          }
        }
        const cmp = compareSortKeys(
          { ...leftKey, index: 0 },
          { ...rightKey, index: 0 },
          level.ascending,
          caseSensitive,
          order,
        );
        if (cmp !== 0) return cmp;
      }
      return left.index - right.index;
    })
    .map(item => item.block);

  const oldToNewRow = new Map<number, number>();
  const summaryRewriteInfo = new Map<number, { oldStart: number; oldEnd: number; newStart: number; newEnd: number }>();
  let cursor = groupStart;
  for (const block of sortedBlocks) {
    const newBlockRows: number[] = [];
    for (const oldR of block.rows) {
      oldToNewRow.set(oldR, cursor);
      newBlockRows.push(cursor);
      cursor += 1;
    }
    if (block.detailRows.length > 0) {
      const oldDetailStart = block.detailRows[0]!;
      const oldDetailEnd = block.detailRows[block.detailRows.length - 1]!;
      const newDetailRows = block.detailRows.map(r => oldToNewRow.get(r)!);
      const newDetailStart = Math.min(...newDetailRows);
      const newDetailEnd = Math.max(...newDetailRows);
      summaryRewriteInfo.set(block.summaryRow, {
        oldStart: oldDetailStart,
        oldEnd: oldDetailEnd,
        newStart: newDetailStart,
        newEnd: newDetailEnd,
      });
    }
  }

  const nextCells: CellDocument[] = [];
  for (const cell of sheet.cells) {
    if (cell.row >= groupStart && cell.row <= groupEnd && cell.column >= range.column && cell.column <= endC) {
      const destRow = oldToNewRow.get(cell.row);
      if (destRow === undefined) {
        nextCells.push(cell);
        continue;
      }
      const delta = destRow - cell.row;
      let content = cell.content;
      if (content.kind === 'formula') {
        const subInfo = summaryRewriteInfo.get(cell.row);
        if (subInfo && /^\s*=SUBTOTAL\s*\(/iu.test(content.source)) {
          content = {
            kind: 'formula',
            source: rewriteBlockSubtotalFormula(content.source, subInfo.oldStart, subInfo.oldEnd, subInfo.newStart, subInfo.newEnd),
          };
        } else if (delta !== 0) {
          content = { kind: 'formula', source: copyReferences(content.source, delta, 0) };
        }
      }
      nextCells.push(destRow === cell.row && content === cell.content ? cell : { ...cell, row: destRow, content });
    } else {
      nextCells.push(cell);
    }
  }

  const nextRowMap = new Map<number, AxisDimension>(rowDimMap);
  for (let r = groupStart; r <= groupEnd; r++) {
    nextRowMap.delete(r);
  }
  for (const [oldR, newR] of oldToNewRow) {
    const origDim = rowDimMap.get(oldR);
    if (origDim) {
      nextRowMap.set(newR, { ...origDim, index: newR });
    }
  }

  const nextSheet: SheetDocument = {
    ...sheet,
    cells: nextCells.sort((a, b) => a.row - b.row || a.column - b.column),
    rows: finalizeDimensions(nextRowMap),
  };
  const nextDoc = replaceSheet(basis.document, nextSheet);
  validateWorkbook(nextDoc);
  return {
    kind: 'structure',
    document: nextDoc,
    label: 'Sort subtotaled groups',
  };
}
