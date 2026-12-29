import { evaluateSheetConditionalFormats } from '../calculation/conditional-format';
import {
  conditionalFormatLimits, iconSetCount, remapExtentsForRemovedRows, remapExtentsForSort,
  withConditionalFormats, type ConditionalFormatRule, type IconSetName,
} from '../core/conditional-format';
import { remapDataValidationsForRemovedRows, remapDataValidationsForSort, withDataValidations } from '../core/data-validation';
import { applyFlashFill, synthesizeFlashFill } from '../core/flash-fill';
import { formatCellValue } from '../core/formats/cell-format';
import { columnLetters, copyReferences } from '../core/formula-references';
import { columnColors, evaluateFilterMask } from '../core/filter-eval';
import { assertNoCseOverlap } from '../core/cse-arrays';
import { assertSheetPermission, assertSheetUnlockedForEdit, isSheetProtected, PROTECTED_SHEET_MESSAGE, ProtectionError } from '../core/protection';
import { RowMask } from '../core/row-mask';
import { compactCommentsForDeletedRows, remapCommentsForSort } from '../core/comment';
import {
  compactHyperlinksForDeletedRows,
  parseCellReferenceOrRange,
  remapHyperlinksForSort,
  splitLocationSheetAndRef,
} from '../core/hyperlink';
import {
  convertTextToColumnsCell,
  splitTextToColumnsPreview,
  type TextToColumnsColumnFormat,
  type TextToColumnsOptions,
} from '../core/text-to-columns';
import {
  rewriteSparklineFormula,
  withSparklineGroups,
  type SparklineGroup,
} from '../core/sparkline';
import { cellKey, documentLimits, findCell, resolvedCellStyle, worksheetViewport, type CellContent, type CellDocument, type CellExtent,
  type CellStyle, type IdFactory, type SheetDocument, type SheetFilter, type SortLevel, type WorkbookDocument, type WorkbookName } from '../core/workbook';
import { extentContains, lastColumn, lastRow, ownsTableFilter, tableDesign, tableInputExtent, tablesOnSheet } from '../core/workbook-names';
import { overlaps, requireDocument, validateExtent } from '../core/workbook-validation';
import { rewritePythonContent } from '../python/references';
import { parseEntry } from './editing-commands';
import { unlockedRangesForSheet, type WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

// Single-key row sort and one selected-value AutoFilter. Visibility is derived from criteria;
// manually hidden rows stay on the axis and are never cleared by the filter.
export type SortKind = 'number' | 'text' | 'boolean' | 'error' | 'blank';
export interface SortKey {
  readonly kind: SortKind;
  readonly number: number;
  readonly text: string;
  readonly flag: boolean;
  readonly index: number;
}
export type TextOrder = (left: string, right: string, caseSensitive: boolean) => number;

const ordinalOrder: TextOrder = (left, right, caseSensitive) => {
  const first = caseSensitive ? left : left.toLowerCase();
  const second = caseSensitive ? right : right.toLowerCase();
  if (first !== second) return first < second ? -1 : 1;
  return left < right ? -1 : left > right ? 1 : 0;
};

/** Builds the locale collation used by the sort and filter menus. */
export function localeTextOrder(locale: string): TextOrder {
  const insensitive = new Intl.Collator(locale, { sensitivity: 'accent', usage: 'sort' });
  const sensitive = new Intl.Collator(locale, { sensitivity: 'variant', usage: 'sort' });
  return (left, right, caseSensitive) => (caseSensitive ? sensitive : insensitive).compare(left, right);
}
const blankKey = (index: number): SortKey => ({ kind: 'blank', number: 0, text: '', flag: false, index });

/** Display text used as a filter value, shared with the native SUBTOTAL filter key. */
export function filterKey(cell: CellDocument | undefined, numberFormat?: string): string {
  return formatCellValue(cell, numberFormat).text;
}

export function sortKeyFor(cell: CellDocument | undefined, index: number): SortKey {
  if (!cell || cell.content.kind === 'blank') return blankKey(index);
  const content = cell.content;
  if (content.kind === 'number') return { kind: 'number', number: content.value, text: '', flag: false, index };
  if (content.kind === 'text') return content.value.length === 0 ? blankKey(index) :
    { kind: 'text', number: 0, text: content.value, flag: false, index };
  if (content.kind === 'boolean') return { kind: 'boolean', number: 0, text: '', flag: content.value, index };
  const cache = cell.cache;
  if (!cache) return blankKey(index);
  if (cache.kind === 'number') return { kind: 'number', number: cache.value, text: '', flag: false, index };
  if (cache.kind === 'boolean') return { kind: 'boolean', number: 0, text: '', flag: cache.value, index };
  if (cache.kind === 'error') return { kind: 'error', number: 0, text: cache.value, flag: false, index };
  return cache.value.length === 0 ? blankKey(index) :
    { kind: 'text', number: 0, text: cache.value, flag: false, index };
}

function sortRank(kind: SortKind, ascending: boolean): number {
  switch (kind) {
    case 'blank': return 4;
    case 'number': return ascending ? 0 : 3;
    case 'text': return ascending ? 1 : 2;
    case 'boolean': return ascending ? 2 : 1;
    default: return ascending ? 3 : 0;
  }
}

function compareSortKeysOnly(left: SortKey, right: SortKey, ascending: boolean, caseSensitive: boolean,
  order: TextOrder = ordinalOrder): number {
  const rank = sortRank(left.kind, ascending) - sortRank(right.kind, ascending);
  if (rank !== 0) return rank;
  if (left.kind === 'blank') return 0;
  const direction = ascending ? 1 : -1;
  const value = left.kind === 'number' ? left.number === right.number ? 0 : left.number < right.number ? -1 : 1 :
    left.kind === 'text' ? order(left.text, right.text, caseSensitive) :
    left.kind === 'boolean' ? (left.flag === right.flag ? 0 : left.flag ? 1 : -1) :
    ordinalOrder(left.text, right.text, true);
  return value * direction;
}

export function compareSortKeys(left: SortKey, right: SortKey, ascending: boolean, caseSensitive: boolean,
  order: TextOrder = ordinalOrder): number {
  const cmp = compareSortKeysOnly(left, right, ascending, caseSensitive, order);
  return cmp !== 0 ? cmp : left.index - right.index;
}

export const builtinCustomSortLists: readonly {
  readonly id: string;
  readonly label: string;
  readonly values: readonly string[];
}[] = [
  { id: 'weekdays-short', label: 'Sun, Mon, Tue, Wed, Thu, Fri, Sat', values: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'] },
  { id: 'weekdays-long', label: 'Sunday, Monday, Tuesday, Wednesday, Thursday, Friday, Saturday', values: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'] },
  { id: 'months-short', label: 'Jan, Feb, Mar, Apr, May, Jun, Jul, Aug, Sep, Oct, Nov, Dec', values: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'] },
  { id: 'months-long', label: 'January, February, March, April, May, June, July, August, September, October, November, December', values: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'] },
];

export { columnColors };

export interface SortIconOption {
  readonly key: string;
  readonly iconSet: IconSetName;
  readonly index: number;
  readonly label: string;
}

function formatIconSetTitle(iconSet: IconSetName): string {
  return iconSet
    .replace(/^(\d+)([A-Z])/u, '$1 $2')
    .replace(/([a-z])([A-Z])/gu, '$1 $2')
    .replace(/(\D)(\d+)$/u, '$1 $2');
}

/** Distinct Conditional Formatting icons evaluated in one column of a candidate sort range. */
export function sortColumnIcons(
  document: WorkbookDocument,
  sheet: SheetDocument,
  range: CellExtent,
  column: number,
  hasHeader: boolean,
): readonly SortIconOption[] {
  if (!sheet.conditionalFormats?.length) return [];
  const first = hasHeader ? range.row + 1 : range.row;
  const last = lastRow(range);
  if (first > last) return [];
  const cfResult = evaluateSheetConditionalFormats(document, sheet.id);
  const found = new Map<string, SortIconOption>();
  for (let row = first; row <= last; row++) {
    const icon = cfResult.get(row, column)?.icon;
    if (!icon) continue;
    const key = `${icon.iconSet}:${icon.index}`;
    if (found.has(key)) continue;
    const count = iconSetCount(icon.iconSet);
    found.set(key, {
      key,
      iconSet: icon.iconSet,
      index: icon.index,
      label: `${formatIconSetTitle(icon.iconSet)} (${icon.index + 1} of ${count})`,
    });
  }
  return [...found.values()].sort((a, b) => a.iconSet.localeCompare(b.iconSet) || b.index - a.index);
}

/** Distinct fill and font RGB colors (including evaluated CF rules) present in one column of a sort range. */
export function sortColumnColors(
  sheet: SheetDocument,
  range: CellExtent,
  column: number,
  hasHeader: boolean,
  document?: WorkbookDocument,
): { readonly fills: readonly string[]; readonly fonts: readonly string[] } {
  const first = hasHeader ? range.row + 1 : range.row;
  const last = lastRow(range);
  const fills = new Set<string>();
  const fonts = new Set<string>();
  for (const cell of sheet.cells) {
    if (cell.column !== column || cell.row < first || cell.row > last) continue;
    const style = resolvedCellStyle(sheet, cell, cell);
    if (style?.fillRgb) fills.add(style.fillRgb);
    if (style?.textRgb) fonts.add(style.textRgb);
  }
  for (const rowDim of sheet.rows) {
    if (rowDim.index < first || rowDim.index > last) continue;
    if (rowDim.style?.fillRgb) fills.add(rowDim.style.fillRgb);
    if (rowDim.style?.textRgb) fonts.add(rowDim.style.textRgb);
  }
  const colStyle = sheet.columns.find(col => col.index === column)?.style;
  if (colStyle?.fillRgb) fills.add(colStyle.fillRgb);
  if (colStyle?.textRgb) fonts.add(colStyle.textRgb);
  if (document && sheet.conditionalFormats?.length && first <= last) {
    const cfResult = evaluateSheetConditionalFormats(document, sheet.id);
    for (let row = first; row <= last; row++) {
      const cf = cfResult.get(row, column);
      const cfFill = cf?.dxf?.fillRgb ?? cf?.colorScaleFillRgb;
      if (cfFill) fills.add(cfFill);
      if (cf?.dxf?.textRgb) fonts.add(cf.dxf.textRgb);
    }
  }
  return { fills: [...fills].sort(), fonts: [...fonts].sort() };
}

function sameExtent(left: CellExtent, right: CellExtent) {
  return left.row === right.row && left.column === right.column &&
    left.rows === right.rows && left.columns === right.columns;
}

function extentOf(area: CellExtent): CellExtent {
  return { row: area.row, column: area.column, rows: area.rows, columns: area.columns };
}

function replaceSheet(document: WorkbookDocument, next: SheetDocument): WorkbookDocument {
  return { ...document, sheets: document.sheets.map(sheet => sheet.id === next.id ? next : sheet) };
}

function sheetById(document: WorkbookDocument, sheetId: string): SheetDocument | undefined {
  return document.sheets.find(sheet => sheet.id === sheetId);
}

export function setFilter(basis: WorkbookSnapshot, sheetId: string, filter: SheetFilter | null): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  requireDocument(sheet, 'Sheet no longer exists.');
  if (isSheetProtected(sheet)) {
    // Exact Excel semantics: Use AutoFilter lets users filter an existing AutoFilter,
    // but toggling AutoFilter on or off is always disallowed on a protected sheet.
    const togglingOn = !sheet.filter && filter !== null;
    const togglingOff = Boolean(sheet.filter) && filter === null;
    if (togglingOn || togglingOff) {
      throw new ProtectionError(PROTECTED_SHEET_MESSAGE);
    }
    assertSheetPermission(sheet, 'autoFilter');
  }
  const { filter: _prior, ...rest } = sheet;
  return {
    kind: 'structure',
    label: filter === null ? 'Remove filter' : 'Filter',
    document: replaceSheet(basis.document, { ...rest, ...(filter !== null && { filter }) }),
  };
}

/**
 * Sort complete records by one or more priority levels (values, custom lists, cell fill color, or font color).
 * Blanks stay last on value sorts, equal keys keep their original order, and moving formulas shift relative references.
 */
export function sortDataMulti(
  basis: WorkbookSnapshot,
  range: CellExtent & { readonly sheetId: string },
  levels: readonly SortLevel[],
  hasHeader: boolean,
  caseSensitive: boolean,
  order: TextOrder = ordinalOrder,
): StructureCommand {
  validateExtent(range);
  const sheet = sheetById(basis.document, range.sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  assertSheetPermission(sheet, 'sort');
  assertSheetUnlockedForEdit(sheet, range, unlockedRangesForSheet(basis, sheet.id));
  assertNoCseOverlap(sheet, range);
  requireDocument(!sheet.cells.some(cell => extentContains(range, cell) &&
    (cell.spillOwner || cell.content.kind === 'python' && cell.content.block?.spillActive)),
  'Cannot sort a Python spill. Sort the DataFrame in its source or insert a values copy first.');
  requireDocument(levels.length > 0 && levels.length <= 64, 'Select at least one sort level.');
  for (const level of levels) {
    requireDocument(level.column >= range.column && level.column <= lastColumn(range),
      'The sort key must be a column inside the selection.');
  }
  let work = extentOf(range);
  let matchedTable: WorkbookName | undefined;
  for (const table of basis.document.names) {
    if (!table.isTable || table.area.invalid || table.area.sheetId !== range.sheetId) continue;
    const extent = extentOf(table.area);
    if (!overlaps(extent, work)) continue;
    matchedTable = table;
    const design = tableDesign(table);
    if (design.totalRow && lastRow(work) >= lastRow(extent)) {
      if (sameExtent(work, extent)) work = extentOf(tableInputExtent(table));
      else throw new Error("Exclude the table's total row from sorting.");
    }
    const firstData = hasHeader ? work.row + 1 : work.row;
    if (firstData < extent.row + (design.headerRow ? 1 : 0) || lastRow(work) > lastRow(extent) ||
        work.column !== extent.column || lastColumn(work) !== lastColumn(extent)) {
      throw new Error('Sort complete table records across all table columns, excluding its header and cells outside its extent.');
    }
  }
  const first = hasHeader ? work.row + 1 : work.row;
  requireDocument(first <= lastRow(work), 'There are no records to sort under the header.');
  requireDocument(lastRow(work) - first + 1 <= documentLimits.cells, 'Sort selection is too large.');
  requireDocument(!sheet.merges.some(merge => overlaps(merge, work)), 'Unmerge cells before sorting this range.');
  const rows = Array.from({ length: lastRow(work) - first + 1 }, (_, index) => first + index);
  const located = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
  const cfResult = levels.some(l => l.on !== 'values') && sheet.conditionalFormats?.length
    ? evaluateSheetConditionalFormats(basis.document, sheet.id)
    : undefined;

  const compiledLevels = levels.map(level => {
    const customRank = level.on === 'values' && level.customList?.length
      ? new Map(level.customList.map((item, idx) => [item.trim().toLowerCase(), idx]))
      : undefined;
    const keys = level.on === 'values'
      ? rows.map((row, index) => sortKeyFor(located.get(cellKey({ row, column: level.column })), index))
      : undefined;
    const tokens = level.on === 'icon'
      ? rows.map(row => {
          const icon = cfResult?.get(row, level.column)?.icon;
          return icon ? `${icon.iconSet}:${icon.index}` : '';
        })
      : level.on !== 'values'
        ? rows.map(row => {
            const cell = located.get(cellKey({ row, column: level.column }));
            const style = resolvedCellStyle(sheet, { row, column: level.column }, cell);
            const cf = cfResult?.get(row, level.column);
            const rgb = level.on === 'cellColor'
              ? (cf?.dxf?.fillRgb ?? cf?.colorScaleFillRgb ?? style?.fillRgb ?? '')
              : (cf?.dxf?.textRgb ?? style?.textRgb ?? '');
            return rgb.toUpperCase();
          })
        : undefined;
    const targetToken = level.on === 'icon' ? (level.icon ?? '') : (level.color ?? '').toUpperCase();
    return { level, targetToken, customRank, keys, tokens };
  });

  const ordered = rows.map((row, index) => ({ row, index })).sort((left, right) => {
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
      const cmp = compareSortKeysOnly(leftKey, rightKey, level.ascending, caseSensitive, order);
      if (cmp !== 0) return cmp;
    }
    return left.index - right.index;
  }).map(item => item.row);
  const block = new Map<number, CellDocument>();
  const rest: CellDocument[] = [];
  for (const cell of sheet.cells) {
    if (cell.row >= first && cell.row <= lastRow(work) && cell.column >= work.column && cell.column <= lastColumn(work)) {
      block.set(cellKey(cell), cell);
    } else rest.push(cell);
  }
  const placed: CellDocument[] = [];
  for (let index = 0; index < rows.length; index++) {
    const source = ordered[index]!;
    const destination = rows[index]!;
    for (let column = work.column; column <= lastColumn(work); column++) {
      const cell = block.get(cellKey({ row: source, column }));
      if (!cell) continue;
      const content = destination === source ? cell.content : cell.content.kind === 'formula' ?
        { kind: 'formula' as const, source: copyReferences(cell.content.source, destination - source, 0) } :
        cell.content.kind === 'python' ?
          rewritePythonContent(cell.content, reference => copyReferences(reference, destination - source, 0)) :
        cell.content;
      placed.push(destination === source && content === cell.content ? cell : { ...cell, row: destination, content });
    }
  }
  let updated: SheetDocument = withDataValidations(
    withSparklineGroups(
      withConditionalFormats(
        { ...sheet, cells: [...rest, ...placed] },
        remapConditionalFormatsForSort(sheet.conditionalFormats, first, lastRow(work), work.column, lastColumn(work), ordered, rows),
      ),
      remapSparklineGroupsForSort(sheet.sparklineGroups, first, lastRow(work), work.column, lastColumn(work), ordered, rows),
    ),
    remapDataValidationsForSort(sheet.dataValidations, first, lastRow(work), work.column, lastColumn(work), ordered, rows),
  );
  if (sheet.comments?.length || sheet.hyperlinks?.length) {
    const sortRowMap = new Map<number, number>();
    for (let index = 0; index < rows.length; index++) {
      sortRowMap.set(ordered[index]!, rows[index]!);
    }
    const sortExtent = { row: first, column: work.column, rows: lastRow(work) - first + 1, columns: work.columns };
    if (sheet.comments?.length) {
      const nextComments = remapCommentsForSort(sheet.comments, sortExtent, sortRowMap);
      if (nextComments !== sheet.comments) {
        const { comments: _prevComments, ...restSheet } = updated;
        updated = nextComments?.length ? { ...restSheet, comments: nextComments } : restSheet;
      }
    }
    if (sheet.hyperlinks?.length) {
      const nextHyperlinks = remapHyperlinksForSort(sheet.hyperlinks, sortExtent, sortRowMap);
      if (nextHyperlinks !== sheet.hyperlinks) {
        const { hyperlinks: _prevHyperlinks, ...restSheet } = updated;
        updated = nextHyperlinks?.length ? { ...restSheet, hyperlinks: nextHyperlinks } : restSheet;
      }
    }
  }
  const primary = levels[0]!;
  const filter = sheet.filter;
  if (filter && work.row <= lastRow(filter) && lastRow(work) >= filter.row &&
      work.column <= lastColumn(filter) && lastColumn(work) >= filter.column) {
    const matches = work.column <= filter.column && lastColumn(work) >= lastColumn(filter) &&
      levels.every(level => level.column >= filter.column && level.column <= lastColumn(filter)) &&
      lastRow(work) === lastRow(filter) && (hasHeader ? work.row === filter.row : work.row === filter.row + 1);
    const { sort: _sort, sortLevels: _sortLevels, ...withoutSort } = filter;
    updated = {
      ...updated,
      filter: matches
        ? { ...withoutSort, sort: { column: primary.column, ascending: primary.ascending }, sortLevels: levels }
        : withoutSort,
    };
  } else if (!filter && matchedTable) {
    const design = tableDesign(matchedTable);
    if (design.headerRow && design.filterButton) {
      const input = tableInputExtent(matchedTable);
      if (work.row === input.row && work.column === input.column &&
          work.rows === input.rows && work.columns === input.columns) {
        updated = {
          ...updated,
          filter: {
            row: input.row,
            column: input.column,
            rows: input.rows,
            columns: input.columns,
            criteria: [],
            sort: { column: primary.column, ascending: primary.ascending },
            sortLevels: levels,
          },
        };
      }
    }
  }
  updated = {
    ...updated,
    sortState: {
      range: work,
      header: hasHeader,
      caseSensitive,
      levels,
    },
  };
  return { kind: 'structure', label: 'Sort', document: replaceSheet(basis.document, updated) };
}

/** Clears remembered sort levels and header sort arrows when all sort levels are deleted. */
export function clearSortState(
  basis: WorkbookSnapshot,
  sheetId: string,
  range: CellExtent,
): StructureCommand {
  validateExtent(range);
  const sheet = sheetById(basis.document, sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  const { sortState: priorSortState, ...baseSheet } = sheet;
  let nextSheet: SheetDocument = baseSheet;
  if (priorSortState && !overlaps(priorSortState.range, range)) {
    nextSheet = { ...nextSheet, sortState: priorSortState };
  }
  const filter = sheet.filter;
  if (filter && overlaps(filter, range)) {
    const { sort: _sort, sortLevels: _sortLevels, ...withoutSort } = filter;
    nextSheet = { ...nextSheet, filter: withoutSort };
  }
  return { kind: 'structure', label: 'Clear sort', document: replaceSheet(basis.document, nextSheet) };
}

/**
 * Sort complete records by one column. Blanks stay last in both directions, equal keys keep their
 * original order, and moving formulas shift their relative references by the row delta.
 */
export function sortData(basis: WorkbookSnapshot, range: CellExtent & { readonly sheetId: string }, keyColumn: number,
  hasHeader: boolean, ascending: boolean, caseSensitive: boolean, order: TextOrder = ordinalOrder): StructureCommand {
  return sortDataMulti(basis, range, [{ column: keyColumn, on: 'values', ascending }], hasHeader, caseSensitive, order);
}

/** Normalized key matching Excel's Remove Duplicates equality (case-insensitive text, unformatted numbers). */
export function duplicateKeyFor(cell: CellDocument | undefined): string {
  if (!cell || cell.content.kind === 'blank') return 'z:';
  const content = cell.content;
  if (content.kind === 'number') return 'n:' + (content.value === 0 ? 0 : content.value);
  if (content.kind === 'text') return content.value.length === 0 ? 'z:' : 's:' + content.value.toUpperCase();
  if (content.kind === 'boolean') return 'b:' + (content.value ? 1 : 0);
  const cache = cell.cache;
  if (!cache) return 'z:';
  if (cache.kind === 'number') return 'n:' + (cache.value === 0 ? 0 : cache.value);
  if (cache.kind === 'boolean') return 'b:' + (cache.value ? 1 : 0);
  if (cache.kind === 'error') return 'e:' + cache.value.toUpperCase();
  return cache.value.length === 0 ? 'z:' : 's:' + cache.value.toUpperCase();
}

export interface RemoveDuplicatesResult {
  readonly command: StructureCommand | undefined;
  readonly removedCount: number;
  readonly uniqueCount: number;
  readonly range: CellExtent;
}

/**
 * Deletes duplicate rows within a contiguous range by comparing the selected columns,
 * keeping the first occurrence and shifting remaining rows upward inside the range.
 */
export function removeDuplicates(
  basis: WorkbookSnapshot,
  range: CellExtent & { readonly sheetId: string },
  keyColumns: readonly number[],
  hasHeader: boolean,
): RemoveDuplicatesResult {
  validateExtent(range);
  const sheet = sheetById(basis.document, range.sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  assertSheetUnlockedForEdit(sheet, range, unlockedRangesForSheet(basis, sheet.id));
  assertNoCseOverlap(sheet, range);
  requireDocument(
    !sheet.cells.some(cell => extentContains(range, cell) &&
      (cell.spillOwner || cell.spillExtent || (cell.content.kind === 'python' && cell.content.block?.spillActive))),
    'Cannot remove duplicates in a range containing a spill or PivotTable.',
  );
  const columns = [...new Set(keyColumns)].sort((left, right) => left - right);
  requireDocument(columns.length > 0, 'Select at least one column to check for duplicates.');
  requireDocument(
    columns.every(column => column >= range.column && column <= lastColumn(range)),
    'Duplicate check columns must be inside the selection.',
  );

  let work = extentOf(range);
  let matchedTable: WorkbookName | undefined;
  for (const table of basis.document.names) {
    if (!table.isTable || table.area.invalid || table.area.sheetId !== range.sheetId) continue;
    const extent = extentOf(table.area);
    if (!overlaps(extent, work)) continue;
    const design = tableDesign(table);
    if (design.totalRow && lastRow(work) >= lastRow(extent)) {
      if (sameExtent(work, extent)) work = extentOf(tableInputExtent(table));
      else throw new Error("Exclude the table's total row before removing duplicates.");
    }
    const firstData = hasHeader ? work.row + 1 : work.row;
    if (firstData < extent.row + (design.headerRow ? 1 : 0) || lastRow(work) > lastRow(extent) ||
        work.column !== extent.column || lastColumn(work) !== lastColumn(extent)) {
      throw new Error('Remove duplicates across complete table records (all table columns), excluding its header and cells outside its extent.');
    }
    matchedTable = table;
  }

  const first = hasHeader ? work.row + 1 : work.row;
  const lastWorkRow = lastRow(work);
  requireDocument(first <= lastWorkRow, 'There are no records to check under the header.');
  requireDocument(lastWorkRow - first + 1 <= documentLimits.cells, 'Remove duplicates selection is too large.');
  requireDocument(!sheet.merges.some(merge => overlaps(merge, work)), 'Unmerge cells before removing duplicates in this range.');

  const located = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
  const seenKeys = new Set<string>();
  const keptRows: number[] = [];
  for (let row = first; row <= lastWorkRow; row++) {
    const composite = columns.map(column => {
      const key = duplicateKeyFor(located.get(cellKey({ row, column })));
      return key.length + ':' + key;
    }).join('|');
    if (seenKeys.has(composite)) continue;
    seenKeys.add(composite);
    keptRows.push(row);
  }

  const totalRecords = lastWorkRow - first + 1;
  const removedCount = totalRecords - keptRows.length;
  if (removedCount === 0) {
    return { command: undefined, removedCount: 0, uniqueCount: keptRows.length, range: work };
  }

  const matchedDesign = matchedTable ? tableDesign(matchedTable) : undefined;
  const oldTotalRow = matchedTable && matchedDesign?.totalRow ? lastRow(matchedTable.area) : undefined;
  const totalStartCol = matchedTable ? matchedTable.area.column : 0;
  const totalEndCol = matchedTable ? lastColumn(matchedTable.area) : 0;

  const block = new Map<number, CellDocument>();
  const totalRowCells: CellDocument[] = [];
  const rest: CellDocument[] = [];
  for (const cell of sheet.cells) {
    if (cell.row >= first && cell.row <= lastWorkRow && cell.column >= work.column && cell.column <= lastColumn(work)) {
      block.set(cellKey(cell), cell);
    } else if (oldTotalRow !== undefined && cell.row === oldTotalRow && cell.column >= totalStartCol && cell.column <= totalEndCol) {
      totalRowCells.push(cell);
    } else {
      rest.push(cell);
    }
  }

  const rowMap = new Map<number, number>();
  const placed: CellDocument[] = [];
  for (let index = 0; index < keptRows.length; index++) {
    const source = keptRows[index]!;
    const destination = first + index;
    rowMap.set(source, destination);
    for (let column = work.column; column <= lastColumn(work); column++) {
      const cell = block.get(cellKey({ row: source, column }));
      if (!cell) continue;
      const content = destination === source ? cell.content : cell.content.kind === 'formula' ?
        { kind: 'formula' as const, source: copyReferences(cell.content.source, destination - source, 0) } :
        cell.content.kind === 'python' ?
          rewritePythonContent(cell.content, reference => copyReferences(reference, destination - source, 0)) :
        cell.content;
      placed.push(destination === source && content === cell.content ? cell : { ...cell, row: destination, content });
    }
  }

  if (matchedTable && oldTotalRow !== undefined && matchedDesign) {
    const newTotalRow = oldTotalRow - removedCount;
    const dataFirst = matchedTable.area.row + Number(matchedDesign.headerRow);
    const newDataLast = newTotalRow - 1;
    for (const cell of totalRowCells) {
      const { cache: _cache, requiresExternalCalculation: _external, ...base } = cell;
      if (cell.content.kind === 'formula') {
        const subtotalMatch = /^=SUBTOTAL\(\s*(\d+)\s*,\s*[A-Z]+\d+\s*:\s*[A-Z]+\d+\s*\)$/iu.exec(cell.content.source);
        const nextSource = subtotalMatch && dataFirst <= newDataLast
          ? `=SUBTOTAL(${subtotalMatch[1]},${columnLetters(cell.column)}${dataFirst}:${columnLetters(cell.column)}${newDataLast})`
          : copyReferences(cell.content.source, -removedCount, 0);
        placed.push({ ...base, row: newTotalRow, content: { kind: 'formula', source: nextSource } });
      } else if (cell.content.kind === 'python') {
        placed.push({
          ...base,
          row: newTotalRow,
          content: rewritePythonContent(cell.content, reference => copyReferences(reference, -removedCount, 0)),
        });
      } else {
        placed.push({ ...cell, row: newTotalRow });
      }
    }
  }

  let updated: SheetDocument = withDataValidations(
    withSparklineGroups(
      withConditionalFormats(
        { ...sheet, cells: [...rest, ...placed] },
        remapConditionalFormatsForRemovedRows(sheet.conditionalFormats, first, lastWorkRow, work.column, lastColumn(work), rowMap),
      ),
      remapSparklineGroupsForRemovedRows(sheet.sparklineGroups, first, lastWorkRow, work.column, lastColumn(work), rowMap),
    ),
    remapDataValidationsForRemovedRows(sheet.dataValidations, first, lastWorkRow, work.column, lastColumn(work), rowMap),
  );
  if (sheet.comments?.length || sheet.hyperlinks?.length) {
    const dupRowMap = new Map<number, number | undefined>();
    for (let row = first; row <= lastWorkRow; row++) {
      dupRowMap.set(row, rowMap.get(row));
    }
    const dupExtent = { row: first, column: work.column, rows: lastWorkRow - first + 1, columns: work.columns };
    if (sheet.comments?.length) {
      const nextComments = compactCommentsForDeletedRows(sheet.comments, dupExtent, dupRowMap);
      if (nextComments !== sheet.comments) {
        const { comments: _prevComments, ...restSheet } = updated;
        updated = nextComments?.length ? { ...restSheet, comments: nextComments } : restSheet;
      }
    }
    if (sheet.hyperlinks?.length) {
      const nextHyperlinks = compactHyperlinksForDeletedRows(sheet.hyperlinks, dupExtent, dupRowMap);
      if (nextHyperlinks !== sheet.hyperlinks) {
        const { hyperlinks: _prevHyperlinks, ...restSheet } = updated;
        updated = nextHyperlinks?.length ? { ...restSheet, hyperlinks: nextHyperlinks } : restSheet;
      }
    }
  }

  const filter = sheet.filter;
  if (filter && ((matchedTable && ownsTableFilter(filter, matchedTable)) ||
      (filter.row === work.row && filter.column === work.column && filter.columns === work.columns &&
        lastRow(filter) === lastWorkRow))) {
    const nextRows = Math.max(1, filter.rows - removedCount);
    updated = { ...updated, filter: { ...filter, rows: nextRows } };
  }

  let nextDocument = replaceSheet(basis.document, updated);
  if (matchedTable) {
    const resizedTable: WorkbookName = {
      ...matchedTable,
      area: { ...matchedTable.area, rows: matchedTable.area.rows - removedCount },
    };
    nextDocument = {
      ...nextDocument,
      names: nextDocument.names.map(name => name.id === matchedTable.id ? resizedTable : name),
    };
  }

  return {
    command: { kind: 'structure', label: 'Remove duplicates', document: nextDocument },
    removedCount,
    uniqueCount: keptRows.length,
    range: work,
  };
}

function remapConditionalFormatsForRemovedRows(
  rules: readonly ConditionalFormatRule[] | undefined,
  firstRow: number,
  lastWorkRow: number,
  firstCol: number,
  lastWorkCol: number,
  rowMap: ReadonlyMap<number, number>,
): readonly ConditionalFormatRule[] | undefined {
  if (!rules?.length) return rules;
  let changed = false;
  const nextRules: ConditionalFormatRule[] = [];
  for (const rule of rules) {
    const nextAreas = remapExtentsForRemovedRows(
      rule.appliesTo,
      firstRow,
      lastWorkRow,
      firstCol,
      lastWorkCol,
      rowMap,
      conditionalFormatLimits.areasPerRule,
    );
    if (!nextAreas) {
      nextRules.push(rule);
      continue;
    }
    changed = true;
    if (nextAreas.length > 0) nextRules.push({ ...rule, appliesTo: nextAreas });
  }
  return changed ? nextRules : rules;
}

function remapSparklineGroupsForRemovedRows(
  groups: readonly SparklineGroup[] | undefined,
  firstRow: number,
  lastWorkRow: number,
  firstCol: number,
  lastWorkCol: number,
  rowMap: ReadonlyMap<number, number>,
): readonly SparklineGroup[] | undefined {
  if (!groups?.length) return groups;
  let changed = false;
  const nextGroups: SparklineGroup[] = [];
  for (const group of groups) {
    let groupChanged = false;
    const sparklines = [];
    for (const item of group.sparklines) {
      const { row, column } = item.location;
      if (row < firstRow || row > lastWorkRow || column < firstCol || column > lastWorkCol) {
        sparklines.push(item);
        continue;
      }
      const destRow = rowMap.get(row);
      if (destRow === undefined) {
        groupChanged = true;
        changed = true;
        continue;
      }
      if (destRow === row) {
        sparklines.push(item);
        continue;
      }
      groupChanged = true;
      changed = true;
      const dr = destRow - row;
      sparklines.push({
        location: { row: destRow, column },
        formula: rewriteSparklineFormula(item.formula, source => copyReferences(source, dr, 0)),
      });
    }
    if (!groupChanged) nextGroups.push(group);
    else if (sparklines.length > 0) nextGroups.push({ ...group, sparklines });
  }
  return changed ? nextGroups : groups;
}

function remapConditionalFormatsForSort(
  rules: readonly ConditionalFormatRule[] | undefined,
  firstRow: number,
  lastSortRow: number,
  firstCol: number,
  lastSortCol: number,
  ordered: readonly number[],
  rows: readonly number[],
): readonly ConditionalFormatRule[] | undefined {
  if (!rules?.length) return rules;
  const rowMap = new Map<number, number>();
  let anyMoved = false;
  for (let i = 0; i < rows.length; i++) {
    rowMap.set(ordered[i]!, rows[i]!);
    if (ordered[i] !== rows[i]) anyMoved = true;
  }
  if (!anyMoved) return rules;

  let changed = false;
  const nextRules = rules.map(rule => {
    const nextAreas = remapExtentsForSort(
      rule.appliesTo,
      firstRow,
      lastSortRow,
      firstCol,
      lastSortCol,
      rowMap,
      conditionalFormatLimits.areasPerRule,
    );
    if (!nextAreas) return rule;
    changed = true;
    return { ...rule, appliesTo: nextAreas };
  });
  return changed ? nextRules : rules;
}

function remapSparklineGroupsForSort(
  groups: readonly SparklineGroup[] | undefined,
  firstRow: number,
  lastSortRow: number,
  firstCol: number,
  lastSortCol: number,
  ordered: readonly number[],
  rows: readonly number[],
): readonly SparklineGroup[] | undefined {
  if (!groups?.length) return groups;
  const rowMap = new Map<number, number>();
  let anyMoved = false;
  for (let i = 0; i < rows.length; i++) {
    rowMap.set(ordered[i]!, rows[i]!);
    if (ordered[i] !== rows[i]) anyMoved = true;
  }
  if (!anyMoved) return groups;

  let changed = false;
  const nextGroups = groups.map(group => {
    let groupChanged = false;
    const sparklines = group.sparklines.map(item => {
      const { row, column } = item.location;
      if (row < firstRow || row > lastSortRow || column < firstCol || column > lastSortCol) {
        return item;
      }
      const destRow = rowMap.get(row);
      if (destRow === undefined || destRow === row) return item;
      groupChanged = true;
      changed = true;
      const dr = destRow - row;
      return {
        location: { row: destRow, column },
        formula: rewriteSparklineFormula(item.formula, source => copyReferences(source, dr, 0)),
      };
    });
    return groupChanged ? { ...group, sparklines } : group;
  });
  return changed ? nextGroups : groups;
}

/** Rows hidden by filter criteria. Manually hidden dimensions are not part of this mask. */
export function filteredRows(sheet: SheetDocument, filter: SheetFilter | undefined = sheet.filter,
  exceptColumn?: number): RowMask {
  return evaluateFilterMask(sheet, filter, exceptColumn);
}

export function recordSummary(sheet: SheetDocument): string | undefined {
  const filter = sheet.filter;
  if (!filter || filter.rows < 2) return undefined;
  const from = filter.row + 1;
  const to = lastRow(filter);
  const filtered = filteredRows(sheet);
  let manualOnly = 0;
  for (const row of sheet.rows) {
    if (!row.hidden || row.index < from || row.index > to || filtered.has(row.index)) continue;
    manualOnly++;
  }
  const visible = (to - from + 1) - filtered.countIn(from, to) - manualOnly;
  return visible + ' of ' + (filter.rows - 1) + ' records';
}

export function looksLikeHeader(basis: WorkbookSnapshot, range: CellExtent & { readonly sheetId: string }): boolean {
  if (range.rows < 2) return false;
  const sheet = sheetById(basis.document, range.sheetId);
  if (!sheet) return false;
  for (let column = range.column; column <= lastColumn(range); column++) {
    const header = findCell(sheet, { row: range.row, column });
    const below = findCell(sheet, { row: range.row + 1, column });
    if (header?.content.kind === 'text' && header.content.value.length > 0 &&
        (below?.content.kind === 'number' || below?.content.kind === 'boolean')) return true;
  }
  return false;
}

function isPopulated(cell: CellDocument): boolean {
  return cell.content.kind !== 'blank' && !(cell.content.kind === 'text' && cell.content.value.length === 0);
}

export function currentRegion(document: WorkbookDocument, seed: CellExtent & { readonly sheetId: string },
  maxRow = worksheetViewport.rows, maxColumn = worksheetViewport.columns): CellExtent & { readonly sheetId: string } {
  validateExtent(seed);
  const sheet = sheetById(document, seed.sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  const filled = new Set<number>();
  for (const cell of sheet.cells) {
    if (isPopulated(cell)) filled.add(cellKey(cell));
  }
  const seedBottom = lastRow(seed);
  const seedRight = lastColumn(seed);
  const seen = new Set<number>();
  const queue: { row: number; column: number }[] = [];
  for (const cell of sheet.cells) {
    if (!isPopulated(cell)) continue;
    if (cell.row >= seed.row && cell.row <= seedBottom && cell.column >= seed.column && cell.column <= seedRight) {
      const key = cellKey(cell);
      if (!seen.has(key)) {
        seen.add(key);
        queue.push({ row: cell.row, column: cell.column });
      }
    }
  }
  if (!queue.length) return seed;
  let top = Number.MAX_SAFE_INTEGER, left = Number.MAX_SAFE_INTEGER, bottom = 0, right = 0;
  for (let head = 0; head < queue.length; head++) {
    const { row, column } = queue[head]!;
    top = Math.min(top, row); left = Math.min(left, column);
    bottom = Math.max(bottom, row); right = Math.max(right, column);
    for (const [nr, nc] of [[row - 1, column], [row + 1, column], [row, column - 1], [row, column + 1]] as const) {
      if (nr < 1 || nc < 1 || nr > maxRow || nc > maxColumn) continue;
      const key = cellKey({ row: nr, column: nc });
      if (filled.has(key) && !seen.has(key)) {
        seen.add(key);
        queue.push({ row: nr, column: nc });
      }
    }
  }
  return { sheetId: seed.sheetId, row: top, column: left, rows: bottom - top + 1, columns: right - left + 1 };
}

export function filterRange(document: WorkbookDocument, selection: CellExtent & { readonly sheetId: string },
  maxRow = worksheetViewport.rows, maxColumn = worksheetViewport.columns): CellExtent & { readonly sheetId: string } {
  validateExtent(selection);
  const table = document.names.find(name => name.isTable && !name.area.invalid && name.area.sheetId === selection.sheetId &&
    extentContains(name.area, { row: selection.row, column: selection.column }) &&
    extentContains(name.area, { row: lastRow(selection), column: lastColumn(selection) }));
  if (table) {
    const input = tableInputExtent(table);
    return { sheetId: input.sheetId, row: input.row, column: input.column, rows: input.rows, columns: input.columns };
  }
  return selection.rows * selection.columns === 1 ? currentRegion(document, selection, maxRow, maxColumn) : selection;
}

export interface FilterValue { readonly key: string; readonly label: string }

/** Distinct keys of one column, excluding rows another column already hides. */
export function columnValues(sheet: SheetDocument, filter: SheetFilter, column: number,
  order: TextOrder = ordinalOrder): readonly FilterValue[] {
  const from = filter.row + 1;
  const to = lastRow(filter);
  const excluded = filteredRows(sheet, filter, column);
  const keys = new Set<string>();
  const list: { key: string; label: string; sort: SortKey }[] = [];
  let populatedVisible = 0;
  for (const cell of sheet.cells) {
    if (cell.column !== column || cell.row < from || cell.row > to || excluded.has(cell.row)) continue;
    populatedVisible++;
    const key = filterKey(cell, resolvedCellStyle(sheet, cell, cell)?.numberFormat);
    if (keys.has(key)) continue;
    keys.add(key);
    list.push({ key, label: key.length === 0 ? '(Blanks)' : key, sort: sortKeyFor(cell, cell.row) });
  }
  const visible = (to - from + 1) - excluded.countIn(from, to);
  const blank = filterKey(undefined);
  if (visible > populatedVisible && !keys.has(blank)) {
    list.push({ key: blank, label: '(Blanks)', sort: sortKeyFor(undefined, from) });
  }
  list.sort((left, right) => compareSortKeys(left.sort, right.sort, true, false, order));
  return list.map(({ key, label }) => ({ key, label }));
}

export function headerLabel(sheet: SheetDocument, row: number, column: number): string {
  const cell = findCell(sheet, { row, column });
  const text = filterKey(cell, resolvedCellStyle(sheet, { row, column }, cell)?.numberFormat);
  return text.length === 0 ? 'Column ' + columnLetters(column) : text;
}

export function rangeLabel(range: CellExtent): string {
  const first = columnLetters(range.column) + range.row;
  const last = columnLetters(lastColumn(range)) + lastRow(range);
  return range.rows === 1 && range.columns === 1 ? first : first + ':' + last;
}

export interface FlashFillResult {
  readonly command: StructureCommand;
  readonly filledCount: number;
  readonly range: CellExtent;
}

const flashFillNoPatternMessage =
  "We looked at all the data next to your selection and didn't see a pattern for filling in values for you. " +
  'Enter one or two examples of the output you want, keep the active cell in that column, and try Flash Fill again.';

/**
 * Infers a string-transformation pattern from adjacent source column(s) and example cell(s)
 * in the target column, then fills blank cells in the contiguous data block in one atomic command.
 */
export function flashFill(
  basis: WorkbookSnapshot,
  selection: CellExtent & { readonly sheetId: string },
  makeId: IdFactory,
  locale?: string,
): FlashFillResult {
  validateExtent(selection);
  requireDocument(selection.columns === 1, 'Select a single cell or single-column range to use Flash Fill.');
  const sheet = sheetById(basis.document, selection.sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  assertSheetUnlockedForEdit(sheet, selection, unlockedRangesForSheet(basis, sheet.id));
  assertNoCseOverlap(sheet, selection);

  const targetCol = selection.column;
  const located = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
  const isCellPopulated = (row: number, col: number) => {
    const cell = located.get(cellKey({ row, column: col }));
    return !!cell && isPopulated(cell);
  };

  const enclosingTable = basis.document.names.find(name =>
    name.isTable &&
    !name.area.invalid &&
    name.area.sheetId === selection.sheetId &&
    extentContains(name.area, { row: selection.row, column: selection.column }) &&
    extentContains(name.area, { row: lastRow(selection), column: lastColumn(selection) }));

  let sourceCols: number[] = [];
  let topRow: number;
  let bottomRow: number;

  if (enclosingTable) {
    const design = tableDesign(enclosingTable);
    const tableFirstData = enclosingTable.area.row + Number(design.headerRow);
    const tableLastData = lastRow(enclosingTable.area) - Number(design.totalRow);
    for (let col = enclosingTable.area.column; col <= lastColumn(enclosingTable.area); col++) {
      if (col !== targetCol) sourceCols.push(col);
    }
    requireDocument(sourceCols.length > 0 && tableFirstData <= tableLastData, flashFillNoPatternMessage);
    if (selection.rows > 1) {
      topRow = Math.max(tableFirstData, selection.row);
      bottomRow = Math.min(tableLastData, lastRow(selection));
    } else {
      topRow = tableFirstData;
      bottomRow = tableLastData;
    }
  } else {
    let anchorRow = selection.row;
    if (selection.rows > 1) {
      for (let r = selection.row; r <= lastRow(selection); r++) {
        if (isCellPopulated(r, targetCol - 1) || isCellPopulated(r, targetCol + 1)) {
          anchorRow = r;
          break;
        }
      }
    } else if (!isCellPopulated(selection.row, targetCol - 1) && !isCellPopulated(selection.row, targetCol + 1)) {
      if (selection.row > 1 && (isCellPopulated(selection.row - 1, targetCol - 1) || isCellPopulated(selection.row - 1, targetCol + 1))) {
        anchorRow = selection.row - 1;
      }
    }

    const rowHasCol = (col: number) => {
      if (selection.rows === 1) return isCellPopulated(anchorRow, col);
      for (let r = selection.row; r <= lastRow(selection); r++) {
        if (isCellPopulated(r, col)) return true;
      }
      return false;
    };

    const leftCols: number[] = [];
    for (let col = targetCol - 1; col >= 1 && rowHasCol(col); col--) leftCols.push(col);
    leftCols.reverse();

    const rightCols: number[] = [];
    for (let col = targetCol + 1; col <= worksheetViewport.columns && rowHasCol(col); col++) rightCols.push(col);

    sourceCols = [...leftCols, ...rightCols];
    requireDocument(sourceCols.length > 0, flashFillNoPatternMessage);

    const rowHasSourceOrTarget = (row: number) =>
      isCellPopulated(row, targetCol) || sourceCols.some(col => isCellPopulated(row, col));

    if (selection.rows > 1) {
      topRow = selection.row;
      bottomRow = lastRow(selection);
    } else {
      topRow = anchorRow;
      while (topRow > 1 && rowHasSourceOrTarget(topRow - 1)) topRow--;
      bottomRow = anchorRow;
      while (bottomRow < worksheetViewport.rows && rowHasSourceOrTarget(bottomRow + 1)) bottomRow++;
    }
  }

  requireDocument(topRow <= bottomRow, flashFillNoPatternMessage);
  requireDocument(bottomRow - topRow + 1 <= documentLimits.cells, 'Flash Fill selection is too large.');

  const targetExtent: CellExtent = { row: topRow, column: targetCol, rows: bottomRow - topRow + 1, columns: 1 };
  const sourceRegionLeft = Math.min(targetCol, ...sourceCols);
  const sourceRegionRight = Math.max(targetCol, ...sourceCols);
  const fullRegion: CellExtent = {
    row: topRow,
    column: sourceRegionLeft,
    rows: bottomRow - topRow + 1,
    columns: sourceRegionRight - sourceRegionLeft + 1,
  };

  requireDocument(!sheet.merges.some(merge => overlaps(merge, fullRegion)), 'Unmerge cells before using Flash Fill.');
  requireDocument(
    !sheet.cells.some(cell => extentContains(targetExtent, cell) &&
      (cell.spillOwner || cell.spillExtent || (cell.content.kind === 'python' && cell.content.block?.spillActive))),
    'Cannot use Flash Fill on a range containing a spill or PivotTable.',
  );

  const rowInputs = (row: number): string[] => sourceCols.map(col => {
    const cell = located.get(cellKey({ row, column: col }));
    return filterKey(cell, resolvedCellStyle(sheet, { row, column: col }, cell)?.numberFormat);
  });

  const examples: { readonly row: number; readonly inputs: readonly string[]; readonly output: string }[] = [];
  const blankRows: number[] = [];

  for (let row = topRow; row <= bottomRow; row++) {
    const inputs = rowInputs(row);
    const targetCell = located.get(cellKey({ row, column: targetCol }));
    if (targetCell && isPopulated(targetCell)) {
      const output = filterKey(targetCell, resolvedCellStyle(sheet, { row, column: targetCol }, targetCell)?.numberFormat);
      if (inputs.some(val => val.length > 0) && output.length > 0) {
        examples.push({ row, inputs, output });
      }
    } else if (inputs.some(val => val.length > 0)) {
      blankRows.push(row);
    }
  }

  requireDocument(blankRows.length > 0, 'All cells in the Flash Fill range already contain values.');
  requireDocument(examples.length > 0, flashFillNoPatternMessage);

  let program = synthesizeFlashFill(examples);
  if (!program && !enclosingTable && examples.length >= 2 && examples[0]!.row === topRow) {
    program = synthesizeFlashFill(examples.slice(1));
  }
  requireDocument(program !== null, flashFillNoPatternMessage);

  const nextMap = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
  let filledCount = 0;

  for (const row of blankRows) {
    const inputs = rowInputs(row);
    const produced = applyFlashFill(program, inputs);
    if (produced === null || produced.length === 0) continue;

    const prior = nextMap.get(cellKey({ row, column: targetCol }));
    const effectiveStyle = resolvedCellStyle(sheet, { row, column: targetCol }, prior);
    const content: CellContent = effectiveStyle?.numberFormat === '@' || produced.startsWith('=') || /^0\d+$/.test(produced)
      ? { kind: 'text', value: produced }
      : parseEntry(produced, effectiveStyle, locale, { makeId });

    const nextCell: CellDocument = {
      id: prior?.id ?? makeId(),
      row,
      column: targetCol,
      content,
      ...(prior?.style !== undefined && { style: prior.style }),
    };
    nextMap.set(cellKey(nextCell), nextCell);
    filledCount++;
  }

  requireDocument(filledCount > 0, flashFillNoPatternMessage);

  const updated: SheetDocument = { ...sheet, cells: [...nextMap.values()] };
  return {
    command: { kind: 'structure', label: 'Flash Fill', document: replaceSheet(basis.document, updated) },
    filledCount,
    range: targetExtent,
  };
}

export interface TextToColumnsSource {
  readonly sheetId: string;
  readonly extent: CellExtent;
  readonly lines: readonly string[];
}

export interface TextToColumnsDestination {
  readonly sheetId: string;
  readonly row: number;
  readonly column: number;
}

export interface TextToColumnsInspection {
  readonly outputExtent: CellExtent;
  readonly activeColumnIndices: readonly number[];
  readonly willOverwrite: boolean;
}

export interface TextToColumnsResult {
  readonly command: StructureCommand;
  readonly outputExtent: CellExtent;
  readonly writtenCount: number;
}

/**
 * Resolves a single-column source selection for Text to Columns, trimming full-column or
 * trailing-blank selections to a bounded row range and validating that data is present.
 */
export function resolveTextToColumnsSource(
  document: WorkbookDocument,
  sheetId: string,
  selection: CellExtent,
): TextToColumnsSource {
  validateExtent(selection);
  requireDocument(
    selection.columns === 1,
    'You can only convert one column at a time. The range can be many rows tall, but no more than one column wide.',
  );
  const sheet = sheetById(document, sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');

  const selTop = selection.row;
  const selBottom = lastRow(selection);
  const populatedInColumn = sheet.cells.filter(
    cell => cell.column === selection.column && cell.row >= selTop && cell.row <= selBottom && isPopulated(cell),
  );
  requireDocument(populatedInColumn.length > 0, 'No data was selected to parse.');

  let minRow = selBottom;
  let maxRow = selTop;
  for (const cell of populatedInColumn) {
    if (cell.row < minRow) minRow = cell.row;
    if (cell.row > maxRow) maxRow = cell.row;
  }

  const topRow = selection.rows === worksheetViewport.rows ? minRow : selTop;
  const bottomRow = maxRow;
  const rowCount = bottomRow - topRow + 1;
  requireDocument(rowCount <= documentLimits.cells, 'Selected Text to Columns range exceeds cell limit.');

  const located = new Map(populatedInColumn.map(cell => [cell.row, cell]));
  const lines: string[] = [];
  for (let row = topRow; row <= bottomRow; row++) {
    const cell = located.get(row);
    if (!cell) {
      lines.push('');
    } else if (cell.content.kind === 'text') {
      lines.push(cell.content.value);
    } else {
      lines.push(filterKey(cell, resolvedCellStyle(sheet, { row, column: selection.column }, cell)?.numberFormat));
    }
  }

  return {
    sheetId,
    extent: { row: topRow, column: selection.column, rows: rowCount, columns: 1 },
    lines,
  };
}

/**
 * Parses a destination reference (e.g. `$B$1`, `=B1`, `Sheet2!A1`, or `'My Sheet'!$C$3`)
 * into a top-left worksheet coordinate on an existing sheet.
 */
export function parseTextToColumnsDestination(
  text: string,
  document: WorkbookDocument,
  defaultSheetId: string,
): TextToColumnsDestination {
  const trimmed = text.trim();
  const normalized = trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;
  const parts = splitLocationSheetAndRef(normalized);
  requireDocument(parts !== undefined, 'Enter a valid destination cell reference (for example, $B$1).');

  let targetSheetId = defaultSheetId;
  if (parts.sheetName !== undefined) {
    const targetSheet = document.sheets.find(s => s.name.toLowerCase() === parts.sheetName!.toLowerCase());
    requireDocument(targetSheet, `Worksheet "${parts.sheetName}" does not exist.`);
    targetSheetId = targetSheet.id;
  } else {
    requireDocument(sheetById(document, defaultSheetId), 'The worksheet no longer exists.');
  }

  const parsed = parseCellReferenceOrRange(parts.ref);
  requireDocument(parsed !== undefined, 'Enter a valid destination cell reference (for example, $B$1).');
  requireDocument(
    parsed.row >= 1 &&
      parsed.row <= worksheetViewport.rows &&
      parsed.column >= 1 &&
      parsed.column <= worksheetViewport.columns,
    'Destination cell is outside worksheet bounds.',
  );

  return { sheetId: targetSheetId, row: parsed.row, column: parsed.column };
}

function activeTextToColumnsIndices(columnCount: number, formats: readonly TextToColumnsColumnFormat[]): number[] {
  const indices: number[] = [];
  for (let i = 0; i < columnCount; i++) {
    const fmt = formats[i];
    if (!fmt || fmt.kind !== 'skip') indices.push(i);
  }
  return indices;
}

/**
 * Inspects the split output geometry and checks whether non-empty target cells outside
 * the source column would be overwritten.
 */
export function inspectTextToColumnsDestination(
  document: WorkbookDocument,
  source: TextToColumnsSource,
  destination: TextToColumnsDestination,
  options: TextToColumnsOptions,
): TextToColumnsInspection {
  const destSheet = sheetById(document, destination.sheetId);
  requireDocument(destSheet, 'Destination worksheet no longer exists.');

  const preview = splitTextToColumnsPreview(source.lines, options);
  const activeColumnIndices = activeTextToColumnsIndices(preview.columnCount, options.columnFormats);
  requireDocument(activeColumnIndices.length > 0, 'Select at least one column to import.');

  const outputExtent: CellExtent = {
    row: destination.row,
    column: destination.column,
    rows: source.lines.length,
    columns: activeColumnIndices.length,
  };
  requireDocument(
    lastRow(outputExtent) <= worksheetViewport.rows && lastColumn(outputExtent) <= worksheetViewport.columns,
    'Destination range exceeds worksheet bounds.',
  );
  requireDocument(
    outputExtent.rows * outputExtent.columns <= documentLimits.cells,
    'Text to Columns output exceeds cell limit.',
  );

  const willOverwrite = destSheet.cells.some(cell => {
    if (!isPopulated(cell) || !extentContains(outputExtent, cell)) return false;
    if (destination.sheetId !== source.sheetId) return true;
    return !extentContains(source.extent, cell);
  });

  return { outputExtent, activeColumnIndices, willOverwrite };
}

function mergeTextToColumnsCellStyle(
  priorStyle: CellStyle | undefined,
  content: CellContent,
  numberFormat: string | undefined,
): CellStyle | undefined {
  if (numberFormat !== undefined) {
    return { ...priorStyle, numberFormat };
  }
  if (priorStyle?.numberFormat === '@' && content.kind !== 'text' && content.kind !== 'blank') {
    const { numberFormat: _cleared, ...rest } = priorStyle;
    return Object.keys(rest).length > 0 ? rest : undefined;
  }
  return priorStyle;
}

/**
 * Splits a single-column source range into delimited or fixed-width columns and writes
 * converted cell values to the target destination in one atomic Undo/Redo command.
 */
export function textToColumns(
  basis: WorkbookSnapshot,
  source: TextToColumnsSource,
  destination: TextToColumnsDestination,
  options: TextToColumnsOptions,
  makeId: IdFactory,
  locale?: string,
): TextToColumnsResult {
  const destSheet = sheetById(basis.document, destination.sheetId);
  requireDocument(destSheet, 'Destination worksheet no longer exists.');

  const preview = splitTextToColumnsPreview(source.lines, options);
  const { outputExtent, activeColumnIndices } = inspectTextToColumnsDestination(
    basis.document,
    source,
    destination,
    options,
  );
  assertSheetUnlockedForEdit(destSheet, outputExtent, unlockedRangesForSheet(basis, destSheet.id));
  assertNoCseOverlap(destSheet, outputExtent);

  requireDocument(
    !destSheet.merges.some(merge => overlaps(merge, outputExtent)),
    'Unmerge cells in the destination range before using Text to Columns.',
  );
  requireDocument(
    !destSheet.cells.some(
      cell =>
        extentContains(outputExtent, cell) &&
        (cell.spillOwner || cell.spillExtent || (cell.content.kind === 'python' && cell.content.block?.spillActive)),
    ),
    'Cannot overwrite a spill or PivotTable range with Text to Columns.',
  );
  for (const table of tablesOnSheet(basis.document, destination.sheetId)) {
    if (!overlaps(table.area, outputExtent)) continue;
    const design = tableDesign(table);
    const dataTop = table.area.row + Number(design.headerRow);
    const dataBottom = lastRow(table.area) - Number(design.totalRow);
    const insideTableData =
      outputExtent.row >= dataTop &&
      lastRow(outputExtent) <= dataBottom &&
      outputExtent.column >= table.area.column &&
      lastColumn(outputExtent) <= lastColumn(table.area);
    requireDocument(insideTableData, 'Cannot split text across a Table boundary.');
  }

  const nextMap = new Map(destSheet.cells.map(cell => [cellKey(cell), cell]));
  let writtenCount = 0;

  for (let rowOffset = 0; rowOffset < source.lines.length; rowOffset++) {
    const targetRow = destination.row + rowOffset;
    const splitRow = preview.rows[rowOffset] ?? [];

    for (let outColOffset = 0; outColOffset < activeColumnIndices.length; outColOffset++) {
      const srcColIdx = activeColumnIndices[outColOffset]!;
      const targetCol = destination.column + outColOffset;
      const raw = splitRow[srcColIdx] ?? '';
      const format = options.columnFormats[srcColIdx] ?? { kind: 'general' };
      const parsed = convertTextToColumnsCell(raw, format, options.numericOptions, locale);

      const key = cellKey({ row: targetRow, column: targetCol });
      const prior = nextMap.get(key);
      const nextStyle = mergeTextToColumnsCellStyle(prior?.style, parsed.content, parsed.numberFormat);

      if (parsed.content.kind === 'blank' && (!nextStyle || Object.keys(nextStyle).length === 0)) {
        nextMap.delete(key);
      } else {
        const nextCell: CellDocument = {
          id: prior?.id ?? makeId(),
          row: targetRow,
          column: targetCol,
          content: parsed.content,
          ...(nextStyle !== undefined ? { style: nextStyle } : {}),
        };
        nextMap.set(key, nextCell);
      }

      if (parsed.content.kind !== 'blank') {
        writtenCount++;
      }
    }
  }

  const updated: SheetDocument = { ...destSheet, cells: [...nextMap.values()] };
  return {
    command: { kind: 'structure', label: 'Text to Columns', document: replaceSheet(basis.document, updated) },
    outputExtent,
    writtenCount,
  };
}

/** Extract non-empty trimmed string entries from a cell range reference for Custom Lists import. */
export function extractCustomListFromRange(
  document: WorkbookDocument,
  activeSheetId: string,
  rangeText: string,
): { readonly ok: true; readonly entries: readonly string[] } | { readonly ok: false; readonly error: string } {
  const cleaned = rangeText.trim().replace(/^=/u, '').trim();
  if (!cleaned) {
    return { ok: false, error: 'Enter a valid cell range reference.' };
  }
  const parts = splitLocationSheetAndRef(cleaned);
  if (!parts) {
    return { ok: false, error: 'Enter a valid cell range reference.' };
  }
  const targetSheet = parts.sheetName
    ? document.sheets.find(s => s.name.toLowerCase() === parts.sheetName!.toLowerCase())
    : document.sheets.find(s => s.id === activeSheetId);
  if (!targetSheet) {
    return { ok: false, error: 'The referenced worksheet could not be found.' };
  }
  const extent = parseCellReferenceOrRange(parts.ref);
  if (!extent) {
    return { ok: false, error: 'Enter a valid cell range reference.' };
  }

  const maxRow = lastRow(extent);
  const maxCol = lastColumn(extent);
  const located = new Map(targetSheet.cells.map(cell => [cellKey(cell), cell]));
  const entries: string[] = [];

  for (let row = extent.row; row <= maxRow; row++) {
    for (let col = extent.column; col <= maxCol; col++) {
      const cell = located.get(cellKey({ row, column: col }));
      if (!cell) continue;
      let raw: string | undefined;
      switch (cell.content.kind) {
        case 'text':
          raw = cell.content.value;
          break;
        case 'number':
          raw = String(cell.content.value);
          break;
        case 'boolean':
          raw = cell.content.value ? 'TRUE' : 'FALSE';
          break;
        case 'formula':
          if (cell.cache?.kind === 'text') raw = cell.cache.value;
          else if (cell.cache?.kind === 'number') raw = String(cell.cache.value);
          else if (cell.cache?.kind === 'boolean') raw = cell.cache.value ? 'TRUE' : 'FALSE';
          break;
        default:
          break;
      }
      if (raw === undefined) continue;
      const trimmed = raw.trim();
      if (!trimmed || trimmed.includes('\0') || trimmed.length > 256) continue;
      entries.push(trimmed);
      if (entries.length >= 256) break;
    }
    if (entries.length >= 256) break;
  }

  if (entries.length < 2) {
    return { ok: false, error: 'Select a range containing at least two non-empty entries.' };
  }
  return { ok: true, entries };
}
