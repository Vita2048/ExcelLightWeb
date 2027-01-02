import { columnLetters, escapeStructuredColumn, parseFormula, quoteSheet, type FormulaReference, type StructuredReference } from './formula-references';
import { formatCellValue } from './formats/cell-format';
import { DocumentError, documentLimits, findCell, resolvedCellStyle, type CellExtent, type Coordinate, type DocumentId, type SheetDocument, type TableDesign, type WorkbookDocument, type WorkbookName } from './workbook';
import { ordinalNameKey } from './workbook-validation';

export const tableStyles = ['TableStyleMedium2', 'TableStyleMedium7', 'TableStyleMedium3', 'TableStyleMedium6'] as const;
export const newTableDesign: Readonly<Required<TableDesign>> = Object.freeze({
  style: 'TableStyleMedium2', headerRow: true, totalRow: false, firstColumn: false, lastColumn: false,
  bandedRows: true, bandedColumns: false, filterButton: true,
});

export function tableDesign(name: WorkbookName): Required<TableDesign> {
  const design = name.design;
  return { ...newTableDesign, ...design,
    bandedRows: design?.bandedRows ?? true, bandedColumns: design?.bandedColumns ?? false,
    firstColumn: design?.firstColumn ?? false, lastColumn: design?.lastColumn ?? false,
    filterButton: design?.filterButton ?? true };
}

export const lastRow = (area: CellExtent) => area.row + area.rows - 1;
export const lastColumn = (area: CellExtent) => area.column + area.columns - 1;

export function extentContains(area: CellExtent, point: Coordinate): boolean {
  return point.row >= area.row && point.row <= lastRow(area) &&
    point.column >= area.column && point.column <= lastColumn(area);
}

export function tableAt(tables: readonly WorkbookName[], point: Coordinate): WorkbookName | undefined {
  return tables.find(table => extentContains(table.area, point));
}

export function tablesOnSheet(document: WorkbookDocument, sheetId: string): readonly WorkbookName[] {
  return document.names.filter(name => name.isTable && !name.area.invalid && name.area.sheetId === sheetId);
}

export function tableInputExtent(table: WorkbookName) {
  const { headerRow, totalRow } = tableDesign(table);
  return { ...table.area, rows: table.area.rows - Number(totalRow), headerRow };
}

export function ownsTableFilter(filter: CellExtent | undefined, table: WorkbookName): boolean {
  const input = tableInputExtent(table);
  return !!filter && input.headerRow && filter.row === input.row && filter.column === input.column &&
    filter.rows === input.rows && filter.columns === input.columns;
}

export function visibleDefinedNames(document: WorkbookDocument, sheetId?: string): readonly WorkbookName[] {
  const byKey = new Map<string, WorkbookName>();
  for (const entry of document.names) {
    if (entry.isTable) continue;
    if (entry.scopeSheetId !== undefined && entry.scopeSheetId !== sheetId) continue;
    const key = ordinalNameKey(entry.name);
    const existing = byKey.get(key);
    if (!existing || entry.scopeSheetId !== undefined) {
      byKey.set(key, entry);
    }
  }
  return [...byKey.values()];
}

export function findWorkbookName(
  document: WorkbookDocument,
  name: string,
  contextSheetId?: string,
): WorkbookName | undefined {
  const targetUpper = name.trim().toUpperCase();
  if (!targetUpper) return undefined;
  return (
    (contextSheetId !== undefined
      ? document.names.find(n => n.scopeSheetId === contextSheetId && n.name.toUpperCase() === targetUpper)
      : undefined) ??
    document.names.find(n => n.scopeSheetId === undefined && n.name.toUpperCase() === targetUpper) ??
    (contextSheetId === undefined
      ? document.names.find(n => n.name.toUpperCase() === targetUpper)
      : undefined)
  );
}

export function nameRefersTo(document: WorkbookDocument, entry: WorkbookName): string {
  if (entry.formula !== undefined) return entry.formula;
  const area = entry.area;
  if (area.invalid) return '=#REF!';
  const sheet = document.sheets.find(s => s.id === area.sheetId);
  if (!sheet) return '=#REF!';
  const addr = (row: number, column: number) => '$' + columnLetters(column) + '$' + row;
  const end = area.rows === 1 && area.columns === 1 ? '' : ':' + addr(lastRow(area), lastColumn(area));
  return '=' + quoteSheet(sheet.name) + addr(area.row, area.column) + end;
}

/** Rewrites OOXML `_xlfn.ANCHORARRAY(ref)` / `ANCHORARRAY(ref)` into canonical `ref#` spill syntax. */
export function normalizeAnchorArrayFormula(raw: string): string {
  return raw.replace(
    /(?:_xlfn\.)?ANCHORARRAY\(\s*((?:'(?:[^']|'')+'|[A-Za-z0-9_.-]+)!)?(\$?[A-Za-z]{1,3}\$?[0-9]+)\s*\)/giu,
    '$1$2#',
  );
}

export interface SheetCellExtent {
  readonly sheetId: DocumentId;
  readonly extent: CellExtent;
}

/** Parses a defined-name formula, wrapping unparenthesized comma-separated unions in `(...)`. */
export function parseDefinedNameFormula(rawText: string): string {
  const rawBody = rawText.trim();
  const body = rawBody.startsWith('=') ? rawBody.slice(1).trim() : rawBody;
  if (!body) throw new Error('Enter a valid formula or range.');
  const normalized = normalizeAnchorArrayFormula(body);
  const candidate = '=' + normalized;
  try {
    parseFormula(candidate);
    return candidate;
  } catch (err) {
    if (normalized.includes(',')) {
      const wrapped = `=(${normalized})`;
      const parsed = parseFormula(wrapped);
      if (parsed.expression.kind === 'union') return wrapped;
    }
    throw err;
  }
}

export function parseRefersToAreas(
  document: WorkbookDocument,
  refersToText: string,
  contextSheetId?: DocumentId,
): readonly SheetCellExtent[] {
  const rawBody = refersToText.trim();
  const body = rawBody.startsWith('=') ? rawBody.slice(1).trim() : rawBody;
  if (!body) return [];
  const normalized = normalizeAnchorArrayFormula(body);
  let parsed: ReturnType<typeof parseFormula> | undefined;
  try {
    parsed = parseFormula('=' + normalized);
  } catch {
    if (normalized.includes(',')) {
      try {
        const wrapped = parseFormula(`=(${normalized})`);
        if (wrapped.expression.kind === 'union') parsed = wrapped;
      } catch {
        return [];
      }
    }
  }
  if (!parsed) return [];

  const refs: FormulaReference[] = [];
  const extractRef = (node: ReturnType<typeof parseFormula>['expression']): FormulaReference | undefined => {
    if (node.kind === 'reference') return node.reference;
    if (node.kind === 'spill' && node.target.kind === 'reference') return node.target.reference;
    return undefined;
  };
  const single = extractRef(parsed.expression);
  if (single) {
    refs.push(single);
  } else if (parsed.expression.kind === 'union') {
    for (const part of parsed.expression.parts) {
      const ref = extractRef(part);
      if (ref) refs.push(ref);
    }
  } else {
    return [];
  }

  const out: SheetCellExtent[] = [];
  for (const ref of refs) {
    if (ref.endSheet !== undefined) continue;
    let sheetId: DocumentId | undefined;
    if (ref.sheet !== undefined) {
      const targetKey = ordinalNameKey(ref.sheet);
      sheetId = document.sheets.find(s => ordinalNameKey(s.name) === targetKey)?.id;
    } else {
      sheetId = contextSheetId;
    }
    if (!sheetId) continue;
    const row1 = ref.first.row ?? 1;
    const row2 = ref.last.row ?? documentLimits.rows;
    const col1 = ref.first.column ?? 1;
    const col2 = ref.last.column ?? documentLimits.columns;
    const top = Math.min(row1, row2);
    const bottom = Math.max(row1, row2);
    const left = Math.min(col1, col2);
    const right = Math.max(col1, col2);
    if (top < 1 || bottom > documentLimits.rows || left < 1 || right > documentLimits.columns) continue;
    out.push({
      sheetId,
      extent: { row: top, column: left, rows: bottom - top + 1, columns: right - left + 1 },
    });
  }
  return out;
}

export interface ResolvedWorkbookNameAreas {
  readonly sheetId: DocumentId;
  readonly areas: readonly CellExtent[];
}

export function resolveWorkbookNameAreas(
  document: WorkbookDocument,
  reference: string,
  contextSheetId?: DocumentId,
): ResolvedWorkbookNameAreas | undefined {
  const match = /^([a-z_][a-z_0-9]*)(\[#(?:all|data)\])?$/iu.exec(reference.trim());
  if (!match) return undefined;
  const selector = match[2]?.toUpperCase();
  const entry = findWorkbookName(document, match[1]!, contextSheetId);
  if (!entry || (selector && !entry.isTable)) return undefined;
  if (entry.formula === undefined) {
    if (entry.area.invalid) return undefined;
    if (selector !== '[#DATA]') {
      const { row, column, rows, columns } = entry.area;
      return { sheetId: entry.area.sheetId, areas: [{ row, column, rows, columns }] };
    }
    const input = tableInputExtent(entry);
    return {
      sheetId: entry.area.sheetId,
      areas: [{
        row: input.row + Number(input.headerRow),
        column: entry.area.column,
        rows: input.rows - Number(input.headerRow),
        columns: entry.area.columns,
      }],
    };
  }
  let parsed;
  try {
    parsed = parseFormula(entry.formula);
  } catch {
    return undefined;
  }
  const refs: FormulaReference[] = [];
  if (parsed.expression.kind === 'reference') {
    refs.push(parsed.expression.reference);
  } else if (
    parsed.expression.kind === 'union' &&
    parsed.expression.parts.every(part => part.kind === 'reference')
  ) {
    for (const part of parsed.expression.parts) {
      if (part.kind === 'reference') refs.push(part.reference);
    }
  } else {
    return undefined;
  }
  if (refs.length === 0) return undefined;

  let sheetId: DocumentId | undefined;
  const areas: CellExtent[] = [];
  for (const ref of refs) {
    if (ref.endSheet !== undefined) return undefined;
    let refSheetId: DocumentId | undefined;
    if (ref.sheet !== undefined) {
      const targetKey = ordinalNameKey(ref.sheet);
      refSheetId = document.sheets.find(s => ordinalNameKey(s.name) === targetKey)?.id;
    } else {
      refSheetId = entry.scopeSheetId ?? contextSheetId;
    }
    if (!refSheetId) return undefined;
    if (sheetId === undefined) sheetId = refSheetId;
    else if (sheetId !== refSheetId) return undefined;

    const row1 = ref.first.row ?? 1;
    const row2 = ref.last.row ?? documentLimits.rows;
    const col1 = ref.first.column ?? 1;
    const col2 = ref.last.column ?? documentLimits.columns;
    const top = Math.min(row1, row2);
    const bottom = Math.max(row1, row2);
    const left = Math.min(col1, col2);
    const right = Math.max(col1, col2);
    if (top < 1 || bottom > documentLimits.rows || left < 1 || right > documentLimits.columns) {
      return undefined;
    }
    areas.push({ row: top, column: left, rows: bottom - top + 1, columns: right - left + 1 });
  }
  return sheetId && areas.length > 0 ? { sheetId, areas } : undefined;
}

export function resolveWorkbookName(
  document: WorkbookDocument,
  reference: string,
  contextSheetId?: string,
): WorkbookName['area'] | undefined {
  const match = /^([a-z_][a-z_0-9]*)(\[#(?:all|data)\])?$/iu.exec(reference.trim());
  if (!match) return;
  const selector = match[2]?.toUpperCase();
  const entry = findWorkbookName(document, match[1]!, contextSheetId);
  if (!entry || selector && !entry.isTable) return;
  if (entry.formula !== undefined) return;
  if (entry.area.invalid || selector !== '[#DATA]') return entry.area;
  const input = tableInputExtent(entry);
  return { ...entry.area, row: input.row + Number(input.headerRow), rows: input.rows - Number(input.headerRow) };
}

export function matchingTableStructuredReference(
  document: WorkbookDocument,
  sheetId: string,
  range: CellExtent,
): string | undefined {
  for (const table of tablesOnSheet(document, sheetId)) {
    const design = tableDesign(table);
    const top = table.area.row;
    const bottom = lastRow(table.area);
    const dataTop = top + Number(design.headerRow);
    const dataBottom = bottom - Number(design.totalRow);
    const left = table.area.column;
    const right = lastColumn(table.area);
    if (range.column < left || lastColumn(range) > right) continue;
    const labels = tableColumnLabels(document, table);

    if (dataTop <= dataBottom && range.row === dataTop && lastRow(range) === dataBottom) {
      if (range.columns === 1) {
        const label = labels[range.column - left];
        if (label) return `${table.name}[${escapeStructuredColumn(label)}]`;
      } else if (range.column === left && range.columns === table.area.columns) {
        return `${table.name}[#Data]`;
      } else {
        const startLabel = labels[range.column - left];
        const endLabel = labels[lastColumn(range) - left];
        if (startLabel && endLabel) {
          return `${table.name}[[${escapeStructuredColumn(startLabel)}]:[${escapeStructuredColumn(endLabel)}]]`;
        }
      }
    }

    if (range.column === left && range.columns === table.area.columns) {
      if (range.row === top && lastRow(range) === bottom) return `${table.name}[#All]`;
      if (design.headerRow && range.row === top && range.rows === 1) return `${table.name}[#Headers]`;
      if (design.totalRow && range.row === bottom && range.rows === 1) return `${table.name}[#Totals]`;
    }
  }
  return undefined;
}

export function tableColumnLabels(document: WorkbookDocument, table: WorkbookName): readonly string[] {
  const design = tableDesign(table);
  if (!design.headerRow) return table.headerLabels ?? [];
  const sheet = document.sheets.find(item => item.id === table.area.sheetId);
  if (!sheet) return [];
  const labels: string[] = [];
  for (let col = table.area.column; col <= lastColumn(table.area); col++) {
    const cell = findCell(sheet, { row: table.area.row, column: col });
    if (cell?.content.kind === 'text') labels.push(cell.content.value);
    else if (cell?.content.kind === 'number') labels.push(String(cell.content.value));
    else if (cell?.content.kind === 'boolean') labels.push(cell.content.value ? 'TRUE' : 'FALSE');
    else labels.push('');
  }
  return labels;
}

export function resolveStructuredReference(
  document: WorkbookDocument,
  ref: StructuredReference,
  formulaLocation?: { readonly sheetId: string; readonly row: number; readonly column: number },
): WorkbookName['area'] | undefined {
  const table = ref.table
    ? document.names.find(name => name.isTable && ordinalNameKey(name.name) === ordinalNameKey(ref.table!))
    : formulaLocation
      ? tableAt(tablesOnSheet(document, formulaLocation.sheetId), formulaLocation)
      : undefined;
  if (!table) return undefined;
  if (table.area.invalid) return table.area;

  const design = tableDesign(table);
  const top = table.area.row;
  const bottom = lastRow(table.area);
  const dataTop = top + Number(design.headerRow);
  const dataBottom = bottom - Number(design.totalRow);

  const has = (spec: StructuredReference['specifiers'][number]) => ref.specifiers.includes(spec);
  const hasAll = has('#All');
  const hasHeaders = has('#Headers');
  const hasTotals = has('#Totals');
  const hasThisRow = has('@') || has('#This Row');
  const hasData = has('#Data') || ref.specifiers.length === 0;

  if (hasHeaders && !design.headerRow) return undefined;
  if (hasTotals && !design.totalRow) return undefined;
  if (hasHeaders && hasTotals && !has('#Data')) return undefined;

  let row: number;
  let rows: number;
  if (hasThisRow) {
    if (!formulaLocation || (!ref.table && formulaLocation.sheetId !== table.area.sheetId) ||
        formulaLocation.row < dataTop || formulaLocation.row > dataBottom) {
      return undefined;
    }
    row = formulaLocation.row;
    rows = 1;
  } else if (hasAll) {
    row = top;
    rows = table.area.rows;
  } else if (hasHeaders && has('#Data') && hasTotals) {
    row = top;
    rows = table.area.rows;
  } else if (hasHeaders && has('#Data')) {
    row = top;
    rows = dataBottom - top + 1;
  } else if (has('#Data') && hasTotals) {
    row = dataTop;
    rows = bottom - dataTop + 1;
  } else if (hasHeaders) {
    row = top;
    rows = 1;
  } else if (hasTotals) {
    row = bottom;
    rows = 1;
  } else if (hasData) {
    row = dataTop;
    rows = dataBottom - dataTop + 1;
  } else {
    return undefined;
  }

  if (rows < 1) return undefined;

  let column = table.area.column;
  let columns = table.area.columns;
  if (ref.startColumn !== undefined) {
    const labels = tableColumnLabels(document, table);
    const startIdx = labels.findIndex(label => ordinalNameKey(label) === ordinalNameKey(ref.startColumn!));
    if (startIdx < 0) return undefined;
    const endIdx = ref.endColumn !== undefined
      ? labels.findIndex(label => ordinalNameKey(label) === ordinalNameKey(ref.endColumn!))
      : startIdx;
    if (endIdx < 0) return undefined;
    const left = Math.min(startIdx, endIdx);
    const right = Math.max(startIdx, endIdx);
    column = table.area.column + left;
    columns = right - left + 1;
  }

  return { sheetId: table.area.sheetId, row, column, rows, columns };
}

export function migrateDetachedHeaders(document: WorkbookDocument): WorkbookDocument {
  if (!document.names || document.names.length === 0) return document;
  const migrated = document.names.map(name => {
    if (!name || !name.area || name.area.invalid || !name.isTable) return name;
    const sheet = document.sheets.find(s => s.id === name.area.sheetId);
    if (!sheet) return name;
    const design = tableDesign(name);
    if (design.headerRow || (name.headerLabels && name.headerLabels.length > 0)) return name;
    try {
      const labels: string[] = [];
      const seen = new Set<string>();
      for (let col = name.area.column; col <= lastColumn(name.area); col++) {
        const cell = findCell(sheet, { row: name.area.row, column: col });
        if (!cell || cell.content.kind !== 'text') throw new Error('Table headers must be nonblank unique text.');
        const val = cell.content.value;
        if (!val || !val.trim()) throw new Error('Table headers must be nonblank unique text.');
        const key = val.toUpperCase();
        if (seen.has(key)) throw new Error('Table headers must be nonblank unique text.');
        seen.add(key);
        labels.push(val);
      }
      return name.area.rows > 1
        ? { ...name, area: { ...name.area, row: name.area.row + 1, rows: name.area.rows - 1 }, headerLabels: labels }
        : { ...name, area: { ...name.area, invalid: true }, headerLabels: labels };
    } catch {
      return { ...name, area: { ...name.area, invalid: true } };
    }
  });
  return { ...document, names: migrated };
}

export interface CreateFromSelectionOptions {
  readonly topRow: boolean;
  readonly leftColumn: boolean;
  readonly bottomRow: boolean;
  readonly rightColumn: boolean;
}

export interface CreateNameCandidate {
  readonly name: string;
  readonly area: WorkbookName['area'];
  readonly existing?: WorkbookName;
}

const r1c1ReservedPattern = /^(?:r[0-9]*c[0-9]*|r|c)$/iu;
const a1CandidatePattern = /^([A-Za-z]{1,3})([1-9][0-9]*)$/u;
const validDefinedNamePattern = /^[A-Za-z_\\][A-Za-z_0-9.\\]{0,254}$/u;

export function isReservedWorkbookName(name: string): boolean {
  if (r1c1ReservedPattern.test(name)) return true;
  const match = a1CandidatePattern.exec(name);
  if (!match) return false;
  let col = 0;
  for (const ch of match[1]!.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  const row = Number(match[2]);
  return col <= 16_384 && row <= 1_048_576;
}

export function isValidWorkbookIdentifier(name: string): boolean {
  return validDefinedNamePattern.test(name) && !isReservedWorkbookName(name);
}

export function sanitizeDefinedName(raw: string): string | undefined {
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  let name = trimmed.replace(/[^A-Za-z0-9_]/gu, '_');
  if (/^[0-9]/u.test(name)) name = '_' + name;
  if (isReservedWorkbookName(name)) name += '_';
  if (name.length > 255) {
    name = name.slice(0, 255);
    if (isReservedWorkbookName(name)) name = name.slice(0, 254) + '_';
  }
  if (!isValidWorkbookIdentifier(name)) return undefined;
  return name;
}

function isTextLabel(sheet: SheetDocument, point: Coordinate): boolean {
  const cell = findCell(sheet, point);
  if (!cell) return false;
  if (cell.content.kind === 'text') return cell.content.value.trim().length > 0;
  if (cell.content.kind === 'formula' && cell.cache?.kind === 'text') return cell.cache.value.trim().length > 0;
  if (cell.content.kind === 'number' || (cell.content.kind === 'formula' && cell.cache?.kind === 'number')) {
    const fmt = resolvedCellStyle(sheet, point, cell)?.numberFormat;
    if (fmt && fmt !== 'General') {
      const formatted = formatCellValue(cell, fmt).text.trim();
      if (/\p{L}/u.test(formatted) && !/^[+-]?\d+(?:[.,]\d+)?e[+-]?\d+$/iu.test(formatted)) {
        return true;
      }
    }
  }
  return false;
}

function isNonTextCell(sheet: SheetDocument, point: Coordinate): boolean {
  const cell = findCell(sheet, point);
  if (!cell) return false;
  if (isTextLabel(sheet, point)) return false;
  if (cell.content.kind === 'number' || cell.content.kind === 'boolean') return true;
  if (cell.content.kind === 'formula' && cell.cache && cell.cache.kind !== 'text') return true;
  if (cell.content.kind === 'formula' && !cell.cache) return true;
  return false;
}

export function inferCreateFromSelectionDefaults(
  document: WorkbookDocument,
  sheetId: string,
  extent: CellExtent,
): CreateFromSelectionOptions {
  const sheet = document.sheets.find(s => s.id === sheetId);
  if (!sheet) return { topRow: false, leftColumn: false, bottomRow: false, rightColumn: false };

  const top = extent.row;
  const bottom = lastRow(extent);
  const left = extent.column;
  const right = lastColumn(extent);

  const rowCheckStart = extent.columns > 1 ? left + 1 : left;
  const rowCheckEnd = extent.columns > 2 ? right - 1 : right;
  const hasRowHeader = (headerRow: number, adjacentRow: number): boolean => {
    let textCount = 0;
    let adjNonTextOrBlank = false;
    let adjAllText = true;
    for (let col = rowCheckStart; col <= rowCheckEnd; col++) {
      if (isTextLabel(sheet, { row: headerRow, column: col })) textCount++;
      const adjText = isTextLabel(sheet, { row: adjacentRow, column: col });
      if (!adjText) adjAllText = false;
      if (isNonTextCell(sheet, { row: adjacentRow, column: col }) || !findCell(sheet, { row: adjacentRow, column: col })) {
        adjNonTextOrBlank = true;
      }
    }
    return textCount > 0 && (!adjAllText || adjNonTextOrBlank && extent.rows === 2);
  };

  let topRow = false;
  let bottomRow = false;
  if (extent.rows > 1) {
    topRow = hasRowHeader(top, top + 1);
    if (!topRow) bottomRow = hasRowHeader(bottom, bottom - 1);
  }

  const colStart = topRow ? top + 1 : top;
  const colEnd = bottomRow ? bottom - 1 : bottom;
  const hasColHeader = (headerCol: number, adjacentCol: number): boolean => {
    if (colStart > colEnd) return false;
    let textCount = 0;
    let adjNonTextOrBlank = false;
    let adjAllText = true;
    for (let row = colStart; row <= colEnd; row++) {
      if (isTextLabel(sheet, { row, column: headerCol })) textCount++;
      const adjText = isTextLabel(sheet, { row, column: adjacentCol });
      if (!adjText) adjAllText = false;
      if (isNonTextCell(sheet, { row, column: adjacentCol }) || !findCell(sheet, { row, column: adjacentCol })) {
        adjNonTextOrBlank = true;
      }
    }
    return textCount > 0 && (!adjAllText || adjNonTextOrBlank && extent.columns === 2);
  };

  let leftColumn = false;
  let rightColumn = false;
  if (extent.columns > 1) {
    leftColumn = hasColHeader(left, left + 1);
    if (!leftColumn) rightColumn = hasColHeader(right, right - 1);
  }

  return { topRow, leftColumn, bottomRow, rightColumn };
}

function readHeaderLabel(sheet: SheetDocument, point: Coordinate): string {
  const cell = findCell(sheet, point);
  if (!cell || cell.content.kind === 'blank') return '';
  return formatCellValue(cell, resolvedCellStyle(sheet, point, cell)?.numberFormat).text;
}

export function planCreateNamesFromSelection(
  document: WorkbookDocument,
  sheetId: string,
  extent: CellExtent,
  options: CreateFromSelectionOptions,
): readonly CreateNameCandidate[] {
  if (extent.rows < 2 && extent.columns < 2) {
    throw new DocumentError('Select a range of at least two cells to create names from selection.');
  }
  if (!options.topRow && !options.leftColumn && !options.bottomRow && !options.rightColumn) {
    throw new DocumentError('Select at least one header location.');
  }
  const sheet = document.sheets.find(s => s.id === sheetId);
  if (!sheet) throw new DocumentError('The worksheet no longer exists.');

  const dataTop = extent.row + (options.topRow ? 1 : 0);
  const dataBottom = lastRow(extent) - (options.bottomRow ? 1 : 0);
  const dataLeft = extent.column + (options.leftColumn ? 1 : 0);
  const dataRight = lastColumn(extent) - (options.rightColumn ? 1 : 0);

  if (dataTop > dataBottom || dataLeft > dataRight) {
    throw new DocumentError('The selected range is too small for the chosen options.');
  }

  const rawEntries: { readonly labelPoint: Coordinate; readonly area: WorkbookName['area'] }[] = [];
  const dataBodyArea: WorkbookName['area'] = {
    sheetId,
    row: dataTop,
    column: dataLeft,
    rows: dataBottom - dataTop + 1,
    columns: dataRight - dataLeft + 1,
  };

  if (options.topRow && options.leftColumn) {
    rawEntries.push({ labelPoint: { row: extent.row, column: extent.column }, area: dataBodyArea });
  }
  if (options.topRow && options.rightColumn) {
    rawEntries.push({ labelPoint: { row: extent.row, column: lastColumn(extent) }, area: dataBodyArea });
  }
  if (options.bottomRow && options.leftColumn) {
    rawEntries.push({ labelPoint: { row: lastRow(extent), column: extent.column }, area: dataBodyArea });
  }
  if (options.bottomRow && options.rightColumn) {
    rawEntries.push({ labelPoint: { row: lastRow(extent), column: lastColumn(extent) }, area: dataBodyArea });
  }

  if (options.topRow) {
    for (let col = dataLeft; col <= dataRight; col++) {
      rawEntries.push({
        labelPoint: { row: extent.row, column: col },
        area: { sheetId, row: dataTop, column: col, rows: dataBottom - dataTop + 1, columns: 1 },
      });
    }
  }
  if (options.bottomRow) {
    for (let col = dataLeft; col <= dataRight; col++) {
      rawEntries.push({
        labelPoint: { row: lastRow(extent), column: col },
        area: { sheetId, row: dataTop, column: col, rows: dataBottom - dataTop + 1, columns: 1 },
      });
    }
  }
  if (options.leftColumn) {
    for (let row = dataTop; row <= dataBottom; row++) {
      rawEntries.push({
        labelPoint: { row, column: extent.column },
        area: { sheetId, row, column: dataLeft, rows: 1, columns: dataRight - dataLeft + 1 },
      });
    }
  }
  if (options.rightColumn) {
    for (let row = dataTop; row <= dataBottom; row++) {
      rawEntries.push({
        labelPoint: { row, column: lastColumn(extent) },
        area: { sheetId, row, column: dataLeft, rows: 1, columns: dataRight - dataLeft + 1 },
      });
    }
  }

  const existingByKey = new Map(
    document.names
      .filter(entry => entry.isTable || entry.scopeSheetId === undefined)
      .map(entry => [ordinalNameKey(entry.name), entry]),
  );
  const candidates: CreateNameCandidate[] = [];
  for (const item of rawEntries) {
    const rawLabel = readHeaderLabel(sheet, item.labelPoint);
    const name = sanitizeDefinedName(rawLabel);
    if (!name) continue;
    const key = ordinalNameKey(name);
    const existing = existingByKey.get(key);
    if (existing?.isTable) {
      throw new DocumentError(`Cannot replace table "${existing.name}" with a defined name.`);
    }
    candidates.push({
      name,
      area: item.area,
      ...(existing ? { existing } : {}),
    });
  }

  if (candidates.length === 0) {
    throw new DocumentError('No valid names could be created from the selected cells.');
  }
  return candidates;
}
