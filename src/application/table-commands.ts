import { rewriteChartFormulaRefs } from '../core/chart';
import type { CustomTableStyle, CustomTableStyleId, TableStyleId } from '../core/table-style';
import { assertSheetUnlockedForEdit } from '../core/protection';
import { normalizeRulePriorities, rewriteConditionalFormatFormulas, withConditionalFormats } from '../core/conditional-format';
import { rewriteDataValidationRuleFormulas, withDataValidations } from '../core/data-validation';
import { rewriteSparklineGroupFormulas, withSparklineGroups } from '../core/sparkline';
import { columnLetters, parseFormula, quoteSheet, referenceBox, renameTableReferences, shiftEnclosedRows } from '../core/formula-references';
import { formatCellValue } from '../core/formats/cell-format';
import { cellKey, documentLimits, findCell, resolvedCellStyle, type CellContent, type CellDocument, type CellExtent, type Coordinate, type IdFactory, type SheetDocument,
  type TableDesign, type WorkbookDocument, type WorkbookName } from '../core/workbook';
import { lastColumn, lastRow, ownsTableFilter, tableDesign, tableInputExtent, visibleDefinedNames } from '../core/workbook-names';
import { ordinalNameKey, overlaps, requireDocument, validateExtent } from '../core/workbook-validation';
import { editAxis } from './structure-commands';
import { renamePythonContent } from '../python/references';
import { unlockedRangesForSheet, type WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

type Extent = WorkbookName['area'];

export function refersTo(document: WorkbookDocument, area: Extent): string {
  if (area.invalid) return '=#REF!';
  const sheet = document.sheets.find(sheet => sheet.id === area.sheetId)!;
  const address = (row: number, column: number) => '$' + columnLetters(column) + '$' + row;
  const end = area.rows === 1 && area.columns === 1 ? '' : ':' + address(lastRow(area), lastColumn(area));
  return '=' + quoteSheet(sheet.name) + address(area.row, area.column) + end;
}

export function parseNameExtent(document: WorkbookDocument, sheetId: string, value: string): Extent {
  const source = '=' + value.trim().replace(/^=/u, '');
  let parsed: ReturnType<typeof parseFormula> | undefined;
  try { parsed = parseFormula(source); } catch { /* Show the same extent guidance for all syntax errors. */ }
  const ref = parsed?.expression.kind === 'reference' ? parsed.expression.reference : undefined;
  requireDocument(ref && ref.first.row !== undefined && ref.first.column !== undefined &&
    source.slice(1, ref.start).trim() === '' && source.slice(ref.end).trim() === '',
  'Enter one A1 cell or rectangle, for example =Sheet1!$A$3:$F$28.');
  const sheet = document.sheets.find(sheet => ref.sheet === undefined ? sheet.id === sheetId :
    ordinalNameKey(sheet.name) === ordinalNameKey(ref.sheet));
  requireDocument(sheet, 'The reference must identify an existing worksheet.');
  const bounds = referenceBox(ref);
  const area = { sheetId: sheet.id, row: bounds.top, column: bounds.left,
    rows: bounds.bottom - bounds.top + 1, columns: bounds.right - bounds.left + 1 };
  validateExtent(area);
  return area;
}

export function nextTableName(document: WorkbookDocument): string {
  const used = new Set(document.names.map(name => ordinalNameKey(name.name)));
  let n = 1;
  while (used.has('TABLE_' + n)) n++;
  return 'Table_' + n;
}

function tableSheet(document: WorkbookDocument, area: Extent) {
  validateExtent(area);
  const sheet = document.sheets.find(sheet => sheet.id === area.sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  return sheet;
}

function replaceSheet(document: WorkbookDocument, next: SheetDocument): WorkbookDocument {
  return { ...document, sheets: document.sheets.map(sheet => sheet.id === next.id ? next : sheet) };
}

function renamePython(document: WorkbookDocument, oldName: string, newName: string): WorkbookDocument {
  const sheets = document.sheets.map(sheet => {
    const cells = sheet.cells.map(cell => {
      if (cell.content.kind === 'python') {
        return { ...cell, content: renamePythonContent(cell.content, oldName, newName) };
      }
      if (cell.content.kind === 'formula') {
        const source = renameTableReferences(cell.content.source, oldName, newName);
        if (source === cell.content.source) return cell;
        const { cache: _cache, ...rest } = cell;
        return { ...rest, content: { ...cell.content, source } };
      }
      return cell;
    });
    const nextCf = sheet.conditionalFormats?.map(rule =>
      rewriteConditionalFormatFormulas(rule, source => renameTableReferences(source, oldName, newName)),
    );
    const cfChanged = nextCf && sheet.conditionalFormats &&
      nextCf.some((rule, idx) => rule !== sheet.conditionalFormats![idx]);
    const nextSparklines = sheet.sparklineGroups?.map(group =>
      rewriteSparklineGroupFormulas(group, source => renameTableReferences(source, oldName, newName)),
    );
    const sparkChanged = nextSparklines && sheet.sparklineGroups &&
      nextSparklines.some((group, idx) => group !== sheet.sparklineGroups![idx]);
    const nextValidations = sheet.dataValidations?.map(rule =>
      rewriteDataValidationRuleFormulas(rule, source => renameTableReferences(source, oldName, newName)),
    );
    const dvChanged = nextValidations && sheet.dataValidations &&
      nextValidations.some((rule, idx) => rule !== sheet.dataValidations![idx]);
    const updatedCells = cells.some((cell, index) => cell !== sheet.cells[index]) ? { ...sheet, cells } : sheet;
    const updatedCf = cfChanged ? withConditionalFormats(updatedCells, nextCf) : updatedCells;
    const updatedSpark = sparkChanged ? withSparklineGroups(updatedCf, nextSparklines) : updatedCf;
    return dvChanged ? withDataValidations(updatedSpark, nextValidations) : updatedSpark;
  });
  const charts = document.charts?.map(chart =>
    rewriteChartFormulaRefs(chart, source => renameTableReferences(source, oldName, newName)),
  );
  return { ...document, sheets, ...(charts ? { charts } : {}) };
}

function put(document: WorkbookDocument, entry: WorkbookName): WorkbookDocument {
  const normalized: WorkbookName = { ...entry, isTable: Boolean(entry.isTable) };
  const prior = document.names.find(name => name.id === normalized.id);
  requireDocument(!prior || !!prior.isTable === !!normalized.isTable, 'A definition cannot change kind.');
  const result = { ...document, names: prior ? document.names.map(name => name === prior ? normalized : name) : [...document.names, normalized] };
  return prior && prior.name !== normalized.name ? renamePython(result, prior.name, normalized.name) : result;
}

function tableById(document: WorkbookDocument, id: string): WorkbookName {
  const table = document.names.find(name => name.id === id && name.isTable && !name.area.invalid);
  requireDocument(table, 'Select a valid table.');
  return table;
}

function checkTableSpace(document: WorkbookDocument, table: WorkbookName) {
  const { area } = table;
  const sheet = tableSheet(document, area);
  requireDocument(!document.names.some(name => name.id !== table.id && name.isTable && !name.area.invalid &&
    name.area.sheetId === area.sheetId && overlaps(name.area, area)), 'Tables cannot overlap.');
  requireDocument(!sheet.merges.some(merge => overlaps(merge, area)), 'Unmerge cells before including them in a table.');
  return sheet;
}

function rowCells(document: WorkbookDocument, area: Extent, row: number) {
  const sheet = tableSheet(document, area);
  return Array.from({ length: area.columns }, (_, index) => findCell(sheet, { row, column: area.column + index }));
}

function writeRow(document: WorkbookDocument, area: Extent, row: number,
  contents: readonly (CellContent | undefined)[], makeId: IdFactory, offset = 0,
  numberFormats?: readonly (string | undefined)[]): WorkbookDocument {
  const sheet = tableSheet(document, area);
  const cells = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
  contents.forEach((content, index) => {
    if (content === undefined) return;
    const point = { row, column: area.column + offset + index };
    const key = cellKey(point);
    const old = cells.get(key);
    const inheritedFormat = numberFormats?.[index];
    const nextStyle = inheritedFormat && !old?.style?.numberFormat
      ? { ...old?.style, numberFormat: inheritedFormat }
      : old?.style;
    if (content.kind === 'text' && old?.content.kind === 'text' && old.content.value === content.value &&
        nextStyle === old.style) return;
    requireDocument(old?.content.kind !== 'python', 'A table header or total cannot replace a Python cell.');
    if (content.kind === 'blank' && !nextStyle) cells.delete(key);
    else cells.set(key, { ...point, id: old?.id ?? makeId(), content, ...(nextStyle && { style: nextStyle }) });
  });
  return replaceSheet(document, { ...sheet, cells: [...cells.values()] });
}

function columnDataNumberFormat(document: WorkbookDocument, table: WorkbookName, column: number): string | undefined {
  const sheet = tableSheet(document, table.area);
  const input = tableInputExtent(table);
  const first = input.row + Number(input.headerRow);
  const last = lastRow(input);
  for (let row = last; row >= first; row--) {
    const cell = findCell(sheet, { row, column });
    const fmt = resolvedCellStyle(sheet, { row, column }, cell)?.numberFormat;
    if (fmt && fmt.toLowerCase() !== 'general') return fmt;
  }
  return undefined;
}

function totalNumberFormatFor(document: WorkbookDocument, table: WorkbookName, column: number, code: number): string | undefined {
  if (!code || code === 102 || code === 103) return undefined;
  return columnDataNumberFormat(document, table, column);
}

const blank = { kind: 'blank' } as const;
const labelContent = (value: string) => ({ kind: 'text', value } as const);

function labelsFromHeader(document: WorkbookDocument, area: Extent) {
  return rowCells(document, area, area.row).map(cell => cell?.content.kind === 'text' ? cell.content.value : '');
}

function uniqueLabels(labels: readonly string[]): string[] {
  const used = new Set<string>();
  return labels.map((text, index) => {
    const base = text.trim() ? text : 'Column' + (index + 1);
    let value = base, suffix = 2;
    while (used.has(ordinalNameKey(value))) value = base + suffix++;
    used.add(ordinalNameKey(value));
    return value;
  });
}

function validLabels(labels: readonly string[]) {
  return labels.every(label => label.trim()) && new Set(labels.map(ordinalNameKey)).size === labels.length;
}

export function selectionHasHeaders(document: WorkbookDocument, area: Extent): boolean {
  return validLabels(labelsFromHeader(document, area));
}

function normalizeHeaders(document: WorkbookDocument, table: WorkbookName, makeId: IdFactory) {
  if (!tableDesign(table).headerRow) return document;
  const { area } = table;
  const labels = uniqueLabels(rowCells(document, area, area.row).map(cell =>
    cell?.content.kind === 'text' ? cell.content.value : formatCellValue(cell).text));
  return writeRow(document, area, area.row, labels.map(labelContent), makeId);
}

function withoutFilter(sheet: SheetDocument): SheetDocument {
  const { filter: _filter, ...rest } = sheet;
  return rest;
}

function syncFilter(document: WorkbookDocument, table: WorkbookName, prior?: WorkbookName): WorkbookDocument {
  const source = prior && !prior.area.invalid ? tableSheet(document, prior.area) : undefined;
  const owned = source && prior && ownsTableFilter(source.filter, prior) ? source.filter : undefined;
  if (source && owned) document = replaceSheet(document, withoutFilter(source));
  const { headerRow, totalRow: _total, filterButton } = tableDesign(table);
  if (!headerRow || !filterButton || table.area.invalid) return document;
  const sheet = tableSheet(document, table.area);
  requireDocument(!owned || !sheet.filter, 'Remove the destination sheet filter before moving this filtered table.');
  if (sheet.filter) return document;
  const { row, column, rows, columns } = tableInputExtent(table);
  const inColumn = (index: number) => index >= column && index < column + columns;
  const sort = owned?.sort;
  const sortLevels = owned?.sortLevels?.filter(level => inColumn(level.column));
  return replaceSheet(document, { ...sheet, filter: { row, column, rows, columns,
    criteria: owned?.criteria.filter(item => inColumn(item.column)) ?? [],
    ...(sort && inColumn(sort.column) && { sort }),
    ...(sortLevels && sortLevels.length > 0 && { sortLevels }) } });
}

export function defineName(basis: WorkbookSnapshot, entry: WorkbookName): StructureCommand {
  return { kind: 'structure', label: 'Define workbook name', document: put(basis.document, entry) };
}

export function deleteNames(basis: WorkbookSnapshot, ids: readonly string[]): StructureCommand {
  const uniqueIds = [...new Set(ids)];
  requireDocument(uniqueIds.length > 0, 'Select at least one workbook name to delete.');
  const entries = uniqueIds.map(id => {
    const entry = basis.document.names.find(name => name.id === id);
    requireDocument(entry && !entry.isTable, 'Select the entire table on the worksheet and press Delete to remove it.');
    return entry;
  });
  const deletedSet = new Set(entries);
  let document: WorkbookDocument = {
    ...basis.document,
    names: basis.document.names.filter(name => !deletedSet.has(name)),
  };
  for (const entry of entries) {
    document = renamePython(document, entry.name, '#REF!');
  }
  return {
    kind: 'structure',
    label: entries.length === 1 ? 'Delete workbook name' : 'Delete workbook names',
    document,
  };
}

export function deleteName(basis: WorkbookSnapshot, id: string): StructureCommand {
  return deleteNames(basis, [id]);
}

export function createTable(basis: WorkbookSnapshot, entry: WorkbookName, hasHeaders: boolean, makeId: IdFactory): StructureCommand {
  let { document } = basis;
  let table: WorkbookName = { ...entry, isTable: true, design: { ...tableDesign(entry), style: entry.design?.style ?? 'TableStyleMedium2',
    headerRow: true, totalRow: false } };
  const { area } = table;
  const sheet = checkTableSpace(document, table);
  assertSheetUnlockedForEdit(sheet, area, unlockedRangesForSheet(basis, sheet.id));
  const populated = sheet.cells.some(cell => overlaps(area, { ...cell, rows: 1, columns: 1 }) && cell.content.kind !== 'blank');
  if (!hasHeaders && populated) {
    document = editAxis(basis, sheet.id, { axis: 'row', start: area.row, count: 1,
      lane: [area.column, lastColumn(area)], delete: false }).document;
    table = { ...table, area: { ...area, rows: area.rows + 1 } };
  } else if (!populated && area.rows === 1) {
    table = { ...table, area: { ...area, rows: 2 } };
  }
  checkTableSpace(document, table);
  document = put(normalizeHeaders(document, table, makeId), table);
  return { kind: 'structure', label: 'Create table', document: syncFilter(document, table) };
}

export const totalFunctions = [
  ['None', 0], ['Average', 101], ['Count', 103], ['Count Numbers', 102], ['Max', 104], ['Min', 105], ['Sum', 109],
] as const;

export function totalFunction(cell: CellDocument | undefined): number {
  if (cell?.content.kind !== 'formula') return 0;
  const source = cell.content.source;
  return Number(/^=SUBTOTAL\(\s*(\d+)\s*,/iu.exec(source)?.[1] ?? 0);
}

function totalContent(table: WorkbookName, column: number, code: number): CellContent {
  if (!code) return blank;
  const letter = columnLetters(column);
  const input = tableInputExtent(table);
  const first = input.row + Number(input.headerRow), last = lastRow(input);
  const source = first <= last ? `=SUBTOTAL(${code},${letter}${first}:${letter}${last})`
    : code === 101 ? '=0/0' : '=0';
  return { kind: 'formula', source };
}

function ensureTotalSpace(document: WorkbookDocument, table: WorkbookName) {
  checkTableSpace(document, table);
  requireDocument(rowCells(document, table.area, lastRow(table.area)).every(cell => !cell || cell.content.kind === 'blank'),
    'The total row would overwrite occupied cells. Move the content below the table first.');
}

function shiftRowBlock(document: WorkbookDocument, lane: Extent, firstRow: number, lastRow: number, dr: number): WorkbookDocument {
  const sheet = tableSheet(document, lane);
  const cells = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
  const endColumn = lastColumn(lane);
  const downward = dr > 0;
  for (let row = downward ? lastRow : firstRow; downward ? row >= firstRow : row <= lastRow; row += downward ? -1 : 1) {
    for (let column = lane.column; column <= endColumn; column++) {
      const source = cells.get(cellKey({ row, column }));
      const destKey = cellKey({ row: row + dr, column });
      if (!source) {
        cells.delete(destKey);
        continue;
      }
      const content = source.content.kind === 'formula'
        ? { kind: 'formula' as const, source: shiftEnclosedRows(source.content.source, firstRow, lastRow, dr) }
        : source.content;
      const { cache: _cache, requiresExternalCalculation: _external, ...rest } = source;
      cells.set(destKey, { ...rest, row: row + dr, column, content });
    }
  }
  const vacated = downward ? firstRow : lastRow;
  for (let column = lane.column; column <= endColumn; column++) cells.delete(cellKey({ row: vacated, column }));
  return replaceSheet(document, { ...sheet, cells: [...cells.values()] });
}

function columnLane(prior: Extent, next: Extent): Extent {
  const column = Math.min(prior.column, next.column);
  const columns = Math.max(lastColumn(prior), lastColumn(next)) - column + 1;
  return { ...prior, column, columns };
}

export function setTotalFunction(basis: WorkbookSnapshot, id: string, column: number, code: number, makeId: IdFactory): StructureCommand {
  const table = tableById(basis.document, id);
  requireDocument(Number.isInteger(column) && column >= table.area.column && column <= lastColumn(table.area) &&
    tableDesign(table).totalRow && totalFunctions.some(([, option]) => option === code),
  'Select a total-row cell and a supported function.');
  const fmt = totalNumberFormatFor(basis.document, table, column, code);
  const document = writeRow(basis.document, table.area, lastRow(table.area),
    [totalContent(table, column, code)], makeId, column - table.area.column, [fmt]);
  return { kind: 'structure', label: 'Table total function', document };
}

export function changeTableDesign(basis: WorkbookSnapshot, id: string, patch: Partial<TableDesign>, makeId: IdFactory): StructureCommand {
  let { document } = basis;
  const prior = tableById(document, id);
  const old = tableDesign(prior), design = { ...old, ...patch };
  let table = { ...prior, design };
  let { area } = prior;
  if (old.headerRow && !design.headerRow) {
    requireDocument(area.rows > 1 + Number(old.totalRow), 'Add a data row before removing the table header.');
    const labels = labelsFromHeader(document, area);
    requireDocument(validLabels(labels), 'Table headers must be nonblank unique text. Repair the first row of the table.');
    document = writeRow(document, area, area.row, labels.map(() => blank), makeId);
    area = { ...area, row: area.row + 1, rows: area.rows - 1 };
    table = { ...table, headerLabels: labels };
  } else if (!old.headerRow && design.headerRow) {
    requireDocument(area.row > 1, 'There is no worksheet row above the table for its header.');
    const labels = prior.headerLabels!;
    const row = area.row - 1;
    requireDocument(rowCells(document, area, row).every((cell, i) => !cell || cell.content.kind === 'blank' ||
      cell.content.kind === 'text' && cell.content.value === labels[i]),
    'The former header row contains changed worksheet values. Move them before restoring the header.');
    document = writeRow(document, area, row, labels.map(labelContent), makeId);
    area = { ...area, row, rows: area.rows + 1 };
    const { headerLabels: _labels, ...rest } = table;
    table = rest;
  }
  if (!old.totalRow && design.totalRow) {
    area = { ...area, rows: area.rows + 1 };
    const nextTable = { ...table, area };
    ensureTotalSpace(document, nextTable);
    const totals = Array.from({ length: area.columns }, (_, i) => i === area.columns - 1
      ? totalContent(nextTable, area.column + i, 109) : i === 0 ? labelContent('Total') : undefined);
    const formats = Array.from({ length: area.columns }, (_, i) => i === area.columns - 1
      ? totalNumberFormatFor(document, nextTable, area.column + i, 109) : undefined);
    document = writeRow(document, area, lastRow(area), totals, makeId, 0, formats);
  } else if (old.totalRow && !design.totalRow) {
    requireDocument(area.rows > 1, 'Add a data row before removing totals.');
    document = writeRow(document, area, lastRow(area), Array.from({ length: area.columns }, () => blank), makeId);
    area = { ...area, rows: area.rows - 1 };
  }
  table = { ...table, area };
  checkTableSpace(document, table);
  return { kind: 'structure', label: 'Table Design', document: syncFilter(put(document, table), table, prior) };
}

function syncTableColumnRules(document: WorkbookDocument, prior: WorkbookName, table: WorkbookName): WorkbookDocument {
  if (prior.area.invalid || table.area.invalid || prior.area.sheetId !== table.area.sheetId) return document;
  const sheet = tableSheet(document, table.area);
  const oldDesign = tableDesign(prior);
  const newDesign = tableDesign(table);
  const oldDataTop = prior.area.row + (oldDesign.headerRow ? 1 : 0);
  const oldDataBottom = lastRow(prior.area) - (oldDesign.totalRow ? 1 : 0);
  const newDataTop = table.area.row + (newDesign.headerRow ? 1 : 0);
  const newDataBottom = lastRow(table.area) - (newDesign.totalRow ? 1 : 0);
  const oldFullTop = prior.area.row;
  const oldFullBottom = lastRow(prior.area);
  const newFullTop = table.area.row;
  const newFullBottom = lastRow(table.area);
  const oldLeft = prior.area.column;
  const oldRight = lastColumn(prior.area);
  const newLeft = table.area.column;
  const newRight = lastColumn(table.area);

  const remapExtent = (area: CellExtent): CellExtent | undefined => {
    if (area.column < oldLeft || lastColumn(area) > oldRight) return area;
    let targetTop: number;
    let targetBottom: number;
    if (oldDataTop <= oldDataBottom && area.row === oldDataTop && lastRow(area) === oldDataBottom) {
      targetTop = newDataTop;
      targetBottom = newDataBottom;
    } else if (area.row === oldFullTop && lastRow(area) === oldFullBottom) {
      targetTop = newFullTop;
      targetBottom = newFullBottom;
    } else {
      return area;
    }
    if (targetTop > targetBottom) return undefined;
    const allColumns = area.column === oldLeft && lastColumn(area) === oldRight;
    const colLeft = allColumns ? newLeft : Math.max(area.column, newLeft);
    const colRight = allColumns ? newRight : Math.min(lastColumn(area), newRight);
    if (colLeft > colRight) return undefined;
    const rows = targetBottom - targetTop + 1;
    const columns = colRight - colLeft + 1;
    if (area.row === targetTop && area.column === colLeft && area.rows === rows && area.columns === columns) {
      return area;
    }
    return { row: targetTop, column: colLeft, rows, columns };
  };

  let updated = sheet;
  if (sheet.conditionalFormats && sheet.conditionalFormats.length > 0) {
    let cfChanged = false;
    const nextCf = [];
    for (const rule of sheet.conditionalFormats) {
      let areasChanged = false;
      const areas: CellExtent[] = [];
      for (const area of rule.appliesTo) {
        const mapped = remapExtent(area);
        if (mapped !== area) areasChanged = true;
        if (mapped) areas.push(mapped);
      }
      if (areasChanged) cfChanged = true;
      if (areas.length > 0) {
        nextCf.push(areasChanged ? { ...rule, appliesTo: areas } : rule);
      }
    }
    if (cfChanged) {
      updated = withConditionalFormats(updated, normalizeRulePriorities(nextCf));
    }
  }
  if (updated.dataValidations && updated.dataValidations.length > 0) {
    let dvChanged = false;
    const nextDv = [];
    for (const rule of updated.dataValidations) {
      let sqrefChanged = false;
      const sqref: CellExtent[] = [];
      for (const area of rule.sqref) {
        const mapped = remapExtent(area);
        if (mapped !== area) sqrefChanged = true;
        if (mapped) sqref.push(mapped);
      }
      if (sqrefChanged) dvChanged = true;
      if (sqref.length > 0) {
        nextDv.push(sqrefChanged ? { ...rule, sqref } : rule);
      }
    }
    if (dvChanged) {
      updated = withDataValidations(updated, nextDv);
    }
  }
  return updated === sheet ? document : replaceSheet(document, updated);
}

export function resizeTable(basis: WorkbookSnapshot, entry: WorkbookName, makeId: IdFactory): StructureCommand {
  let { document } = basis;
  const prior = document.names.find(name => name.id === entry.id);
  requireDocument(prior?.isTable, 'Select a table to resize.');
  let table = { ...prior, name: entry.name, comment: entry.comment ?? '', area: entry.area };
  const { area } = table;
  if (area.invalid) return { kind: 'structure', label: 'Edit table', document: put(document, table) };
  const { headerRow, totalRow } = tableDesign(table);
  checkTableSpace(document, table);
  requireDocument(!totalRow || area.rows > Number(headerRow), 'Include a row for table totals.');
  if (!headerRow) {
    const labels = prior.headerLabels ?? [];
    table = { ...table, headerLabels: uniqueLabels(Array.from({ length: area.columns }, (_, i) =>
      labels[area.column + i - prior.area.column] ?? '')) };
  }
  const moved = prior.area.invalid || prior.area.sheetId !== area.sheetId || prior.area.row !== area.row ||
    prior.area.column !== area.column || prior.area.rows !== area.rows || prior.area.columns !== area.columns;
  if (!moved) return { kind: 'structure', label: 'Edit table', document: put(document, table) };
  if (totalRow) {
    const previous = prior.area.invalid ? [] : rowCells(document, prior.area, lastRow(prior.area));
    const functions = previous.map(totalFunction);
    const sameOrigin = !prior.area.invalid && prior.area.sheetId === area.sheetId && prior.area.row === area.row;
    const oldLast = prior.area.invalid ? 0 : lastRow(prior.area);
    const newLast = lastRow(area);
    if (sameOrigin && newLast < oldLast) document = shiftRowBlock(document, prior.area, newLast, oldLast - 1, 1);
    else if (sameOrigin && newLast > oldLast) document = shiftRowBlock(document, columnLane(prior.area, area), oldLast + 1, newLast, -1);
    else if (previous.length) document = writeRow(document, prior.area, lastRow(prior.area), previous.map(() => blank), makeId);
    ensureTotalSpace(document, table);
    const totals = Array.from({ length: area.columns }, (_, i) => {
      const code = functions[i] ?? 0;
      if (code) return totalContent(table, area.column + i, code);
      if (i === 0 && area.columns > 1 && functions[0] === 0) return labelContent('Total');
      return blank;
    });
    const formats = Array.from({ length: area.columns }, (_, i) => {
      const code = functions[i] ?? 0;
      return code ? totalNumberFormatFor(document, table, area.column + i, code) : undefined;
    });
    document = writeRow(document, area, lastRow(area), totals, makeId, 0, formats);
  }
  document = syncTableColumnRules(put(normalizeHeaders(document, table, makeId), table), prior, table);
  return { kind: 'structure', label: 'Resize table', document: syncFilter(document, table, prior) };
}

export function renameTable(basis: WorkbookSnapshot, id: string, name: string): StructureCommand {
  const table = tableById(basis.document, id);
  const trimmed = name.trim();
  requireDocument(trimmed.length > 0, 'Enter a valid table name.');
  return { kind: 'structure', label: 'Rename table', document: put(basis.document, { ...table, name: trimmed }) };
}

export function createCustomTableStyle(
  basis: WorkbookSnapshot,
  customStyle: CustomTableStyle,
  options?: { readonly applyToTableId?: string; readonly setAsDefault?: boolean },
): StructureCommand {
  const existing = basis.document.customTableStyles ?? [];
  const nextStyles = existing.some(s => s.id === customStyle.id)
    ? existing.map(s => (s.id === customStyle.id ? customStyle : s))
    : [...existing, customStyle];
  let document: WorkbookDocument = {
    ...basis.document,
    customTableStyles: nextStyles,
    ...(options?.setAsDefault ? { defaultTableStyle: customStyle.id } : {}),
  };
  if (options?.applyToTableId) {
    const table = tableById(document, options.applyToTableId);
    const design = { ...tableDesign(table), style: customStyle.id };
    document = put(document, { ...table, design });
  }
  return { kind: 'structure', label: 'New table style', document };
}

export function applyTableStyleAndClearFormatting(
  basis: WorkbookSnapshot,
  tableId: string,
  style: TableStyleId,
): StructureCommand {
  const table = tableById(basis.document, tableId);
  const design = { ...tableDesign(table), style };
  const area = table.area;
  const sheets = basis.document.sheets.map(sheet => {
    if (sheet.id !== area.sheetId) return sheet;
    let changed = false;
    const cells = sheet.cells.map(cell => {
      if (
        cell.row < area.row ||
        cell.row > lastRow(area) ||
        cell.column < area.column ||
        cell.column > lastColumn(area) ||
        !cell.style
      ) {
        return cell;
      }
      const {
        fillRgb: _fillRgb,
        fillTheme: _fillTheme,
        fillDetails: _fillDetails,
        textRgb: _textRgb,
        textTheme: _textTheme,
        bold: _bold,
        italic: _italic,
        underline: _underline,
        strikethrough: _strikethrough,
        borders: _borders,
        borderDetails: _borderDetails,
        ...restStyle
      } = cell.style;
      changed = true;
      if (Object.keys(restStyle).length === 0) {
        const { style: _removed, ...restCell } = cell;
        return restCell;
      }
      return { ...cell, style: restStyle };
    });
    return changed ? { ...sheet, cells } : sheet;
  });
  const nextDoc = put({ ...basis.document, sheets }, { ...table, design });
  return { kind: 'structure', label: 'Apply table style and clear formatting', document: nextDoc };
}

export function deleteCustomTableStyle(
  basis: WorkbookSnapshot,
  styleId: CustomTableStyleId,
): StructureCommand {
  const existing = basis.document.customTableStyles ?? [];
  const nextStyles = existing.filter(s => s.id !== styleId);
  const names = basis.document.names.map(name => {
    if (!name.isTable || name.design?.style !== styleId) return name;
    return { ...name, design: { ...tableDesign(name), style: 'TableStyleMedium2' as const } };
  });
  const { defaultTableStyle, customTableStyles: _oldStyles, ...restDoc } = basis.document;
  const document: WorkbookDocument = {
    ...restDoc,
    names,
    ...(nextStyles.length > 0 ? { customTableStyles: nextStyles } : {}),
    ...(defaultTableStyle !== undefined && defaultTableStyle !== styleId ? { defaultTableStyle } : {}),
  };
  return { kind: 'structure', label: 'Delete table style', document };
}

export function setDefaultTableStyle(
  basis: WorkbookSnapshot,
  styleId: TableStyleId,
): StructureCommand {
  return {
    kind: 'structure',
    label: 'Set default table style',
    document: { ...basis.document, defaultTableStyle: styleId },
  };
}

export function deleteTableSelection(basis: WorkbookSnapshot, selections: readonly { sheetId: string; row: number; column: number; rows: number; columns: number }[]): StructureCommand | undefined {
  const { document } = basis;
  const tablesToRemove: WorkbookName[] = [];
  for (const table of document.names) {
    if (!table.isTable || table.area.invalid) continue;
    const isEnclosed = selections.some(sel =>
      sel.sheetId === table.area.sheetId &&
      sel.row <= table.area.row &&
      lastRow(sel) >= lastRow(table.area) &&
      sel.column <= table.area.column &&
      lastColumn(sel) >= lastColumn(table.area)
    );
    if (isEnclosed) tablesToRemove.push(table);
  }
  if (!tablesToRemove.length) return undefined;

  const removedIds = new Set(tablesToRemove.map(t => t.id));
  const names = document.names.filter(n => !removedIds.has(n.id));
  const sheets = document.sheets.map(sheet => {
    const sheetSelections = selections.filter(s => s.sheetId === sheet.id);
    if (!sheetSelections.length) return sheet;
    const cells = sheet.cells.map(cell => {
      const inSel = sheetSelections.some(sel =>
        cell.row >= sel.row && cell.row <= lastRow(sel) &&
        cell.column >= sel.column && cell.column <= lastColumn(sel)
      );
      if (!inSel) return cell;
      const { cache: _c, ...restCell } = cell;
      return { ...restCell, content: blank, requiresExternalCalculation: false };
    }).filter(cell => cell.content.kind !== 'blank' || cell.style !== undefined);

    let filter = sheet.filter;
    if (filter && tablesToRemove.some(t => ownsTableFilter(filter, t))) {
      filter = undefined;
    }
    const { filter: _f, ...rest } = sheet;
    return { ...rest, cells, ...(filter && { filter }) };
  });

  return {
    kind: 'structure',
    label: 'Delete selection',
    document: { ...document, sheets, names },
  };
}

export function createNamesFromSelection(
  basis: WorkbookSnapshot,
  candidates: readonly { readonly name: string; readonly area: WorkbookName['area'] }[],
  makeId: IdFactory,
): StructureCommand {
  requireDocument(candidates.length > 0, 'No valid names could be created from the selected cells.');
  const nextNames = [...basis.document.names];
  for (const candidate of candidates) {
    const key = ordinalNameKey(candidate.name);
    const tableCollision = nextNames.find(entry => entry.isTable && ordinalNameKey(entry.name) === key);
    requireDocument(!tableCollision, `Cannot replace table "${tableCollision?.name}" with a defined name.`);
    const existingIdx = nextNames.findIndex(entry => entry.scopeSheetId === undefined && ordinalNameKey(entry.name) === key);
    if (existingIdx >= 0) {
      const existing = nextNames[existingIdx]!;
      nextNames[existingIdx] = { ...existing, name: candidate.name, area: candidate.area, isTable: false };
    } else {
      nextNames.push({ id: makeId(), name: candidate.name, area: candidate.area, isTable: false });
    }
  }
  requireDocument(nextNames.length <= documentLimits.names, 'A workbook may contain at most 1,000 names and tables.');
  return { kind: 'structure', label: 'Create names from selection', document: { ...basis.document, names: nextNames } };
}

export interface ApplyNamesOptions {
  readonly nameIds: readonly string[];
  readonly ignoreRelativeAbsolute: boolean;
  readonly useRowAndColumnNames: boolean;
  readonly omitColumnNameIfSameColumn: boolean;
  readonly omitRowNameIfSameRow: boolean;
  readonly nameOrder: 'rowColumn' | 'columnRow';
}

export function applyNames(
  basis: WorkbookSnapshot,
  sheetId: string,
  selection: readonly CellExtent[],
  options: ApplyNamesOptions,
): StructureCommand {
  const currentSheet = basis.document.sheets.find(s => s.id === sheetId);
  requireDocument(currentSheet, 'The worksheet no longer exists.');
  const selectedIdSet = new Set(options.nameIds);
  const selectedNames = basis.document.names
    .filter(n => !n.isTable && !n.area.invalid && (n.scopeSheetId === undefined || n.scopeSheetId === sheetId) && selectedIdSet.has(n.id))
    .sort((a, b) => Number(b.scopeSheetId !== undefined) - Number(a.scopeSheetId !== undefined));
  requireDocument(selectedNames.length > 0, 'Select at least one defined name to apply.');

  const wholeSheet = selection.length === 1 && selection[0]!.rows === 1 && selection[0]!.columns === 1;
  const inScope = (row: number, column: number) =>
    wholeSheet || selection.some(sel => row >= sel.row && row <= lastRow(sel) && column >= sel.column && column <= lastColumn(sel));

  const sheetsByName = new Map(basis.document.sheets.map(s => [ordinalNameKey(s.name), s]));
  let changedCount = 0;

  const cells = currentSheet.cells.map(cell => {
    if (cell.content.kind !== 'formula' || !inScope(cell.row, cell.column)) return cell;
    let parsed: ReturnType<typeof parseFormula>;
    try {
      parsed = parseFormula(cell.content.source);
    } catch {
      return cell;
    }
    if (parsed.references.length === 0) return cell;

    const pieces: string[] = [];
    let end = 0;
    for (const ref of parsed.references) {
      const raw = cell.content.source.slice(ref.start, ref.end);
      let replacement = raw;

      if (ref.endSheet === undefined) {
        const refSheet = ref.sheet === undefined ? currentSheet : sheetsByName.get(ordinalNameKey(ref.sheet));
        if (refSheet) {
          const box = referenceBox(ref);
          const isAbsolute = ref.first.lockRow && ref.first.lockColumn &&
            (!ref.range || (ref.last.lockRow && ref.last.lockColumn));
          if (options.ignoreRelativeAbsolute || isAbsolute) {
            const directMatch = selectedNames.find(name =>
              name.area.sheetId === refSheet.id &&
              name.area.row === box.top &&
              name.area.column === box.left &&
              lastRow(name.area) === box.bottom &&
              lastColumn(name.area) === box.right,
            );
            if (directMatch) {
              replacement = directMatch.name;
            } else if (options.useRowAndColumnNames && box.top === box.bottom && box.left === box.right) {
              const rowName = selectedNames.find(name =>
                name.area.sheetId === refSheet.id &&
                name.area.rows === 1 &&
                name.area.columns > 1 &&
                name.area.row === box.top &&
                box.left >= name.area.column &&
                box.left <= lastColumn(name.area),
              );
              const colName = selectedNames.find(name =>
                name.area.sheetId === refSheet.id &&
                name.area.columns === 1 &&
                name.area.rows > 1 &&
                name.area.column === box.left &&
                box.top >= name.area.row &&
                box.top <= lastRow(name.area),
              );
              const sameCol = refSheet.id === sheetId && box.left === cell.column;
              const sameRow = refSheet.id === sheetId && box.top === cell.row;
              if (rowName && colName) {
                if (sameCol && options.omitColumnNameIfSameColumn) replacement = rowName.name;
                else if (sameRow && options.omitRowNameIfSameRow) replacement = colName.name;
                else replacement = options.nameOrder === 'rowColumn'
                  ? `${rowName.name} ${colName.name}`
                  : `${colName.name} ${rowName.name}`;
              } else if (rowName && sameCol && options.omitColumnNameIfSameColumn) {
                replacement = rowName.name;
              } else if (colName && sameRow && options.omitRowNameIfSameRow) {
                replacement = colName.name;
              }
            }
          }
        }
      }

      pieces.push(cell.content.source.slice(end, ref.start), replacement);
      end = ref.end;
    }
    pieces.push(cell.content.source.slice(end));
    const nextSource = pieces.join('');
    if (nextSource === cell.content.source) return cell;

    changedCount++;
    const { cache: _cache, ...rest } = cell;
    return { ...rest, content: { kind: 'formula' as const, source: nextSource } };
  });

  requireDocument(changedCount > 0, 'Cannot find any references to replace.');
  return { kind: 'structure', label: 'Apply names', document: replaceSheet(basis.document, { ...currentSheet, cells }) };
}

export function pasteNameList(
  basis: WorkbookSnapshot,
  sheetId: string,
  origin: Coordinate,
  makeId: IdFactory,
): StructureCommand {
  const sheet = basis.document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  const names = visibleDefinedNames(basis.document, sheetId)
    .slice()
    .sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
  requireDocument(names.length > 0, 'There are no defined names to paste.');
  requireDocument(
    origin.row >= 1 && origin.row + names.length - 1 <= documentLimits.rows &&
    origin.column >= 1 && origin.column + 1 <= documentLimits.columns,
    'Cannot paste list of names past the worksheet boundary.',
  );

  const cells = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
  const writeTextCell = (point: Coordinate, value: string) => {
    const key = cellKey(point);
    const old = cells.get(key);
    requireDocument(
      old?.content.kind !== 'python' && old?.spillOwner === undefined && old?.spillKind === undefined,
      'Cannot paste list of names over a Python cell or spilled range.',
    );
    const { cache: _cache, requiresExternalCalculation: _external, ...rest } = old ?? {};
    cells.set(key, {
      ...rest,
      ...point,
      id: old?.id ?? makeId(),
      content: { kind: 'text', value },
    });
  };

  names.forEach((entry, index) => {
    const row = origin.row + index;
    writeTextCell({ row, column: origin.column }, entry.name);
    writeTextCell({ row, column: origin.column + 1 }, refersTo(basis.document, entry.area));
  });

  return {
    kind: 'structure',
    label: 'Paste list of names',
    document: replaceSheet(basis.document, { ...sheet, cells: [...cells.values()] }),
  };
}
