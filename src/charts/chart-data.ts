import {
  chartCategoryOf,
  type ChartDocument,
  type ChartSeries,
  type ChartSource,
  type ChartType,
} from '../core/chart';
import { displayCellValue, formatCellValue, formatNumber } from '../core/formats/cell-format';
import {
  columnLetters,
  parseFormula,
  quoteSheet,
  referenceBox,
  sameSheet,
  type FormulaReference,
  type StructuredReference,
} from '../core/formula-references';
import { RowMask } from '../core/row-mask';
import { evaluateFilterMask } from '../core/filter-eval';
import {
  documentLimits,
  findCell,
  resolvedCellStyle,
  type CellDocument,
  type CellExtent,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
  type WorkbookName,
} from '../core/workbook';
import { lastColumn, lastRow, tableDesign } from '../core/workbook-names';
import { ordinalNameKey } from '../core/workbook-validation';

export interface ResolvedSheetArea {
  readonly sheetId: DocumentId;
  readonly row: number;
  readonly column: number;
  readonly rows: number;
  readonly columns: number;
}

export interface InferredChartSeries {
  readonly name?: string;
  readonly nameRef?: string;
  readonly categoriesRef?: string;
  readonly valuesRef: string;
  readonly xValuesRef?: string;
  readonly bubbleSizesRef?: string;
}

export interface InferredChartData {
  readonly seriesBy: 'columns' | 'rows';
  readonly series: readonly InferredChartSeries[];
  readonly area?: ResolvedSheetArea;
}

export interface ResolvedChartPoint {
  readonly categoryIndex: number;
  readonly value: number | null;
  readonly raw: string | number | boolean | null;
  readonly formatted: string;
  readonly numberFormat?: string;
  readonly x?: number | null;
  readonly size?: number | null;
  readonly isBlank: boolean;
}

export interface ResolvedChartSeries {
  readonly id: DocumentId;
  readonly name: string;
  readonly chartType: ChartType;
  readonly secondaryAxis: boolean;
  readonly hidden: boolean;
  readonly connectGaps: boolean;
  readonly points: readonly ResolvedChartPoint[];
  readonly valuesFormat?: string;
  readonly sourceSeries: ChartSeries;
}

export interface ResolvedChartData {
  readonly title: string;
  readonly categories: readonly string[];
  readonly allCategories: readonly string[];
  readonly categoryLevels?: readonly (readonly string[])[];
  readonly series: readonly ResolvedChartSeries[];
  readonly visibleCategoryIndices: readonly number[];
}

function sheetById(document: WorkbookDocument, sheetId: DocumentId): SheetDocument | undefined {
  return document.sheets.find(sheet => sheet.id === sheetId);
}

function sheetByName(document: WorkbookDocument, name: string): SheetDocument | undefined {
  return document.sheets.find(sheet => sameSheet(sheet.name, name));
}

export function formatAbsoluteAreaRef(
  sheetName: string,
  row: number,
  column: number,
  rows: number,
  columns: number,
): string {
  const start = `$${columnLetters(column)}$${row}`;
  if (rows <= 1 && columns <= 1) return `=${quoteSheet(sheetName)}${start}`;
  const end = `$${columnLetters(column + columns - 1)}$${row + rows - 1}`;
  return `=${quoteSheet(sheetName)}${start}:${end}`;
}

function areaFromReference(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  ref: FormulaReference,
): ResolvedSheetArea | undefined {
  const targetSheet = ref.sheet ? sheetByName(document, ref.sheet) : sheetById(document, fallbackSheetId);
  if (!targetSheet) return undefined;
  const box = referenceBox(ref);
  const top = Math.max(1, Math.min(documentLimits.rows, box.top));
  const left = Math.max(1, Math.min(documentLimits.columns, box.left));
  const bottom = Math.max(top, Math.min(documentLimits.rows, box.bottom));
  const right = Math.max(left, Math.min(documentLimits.columns, box.right));
  return {
    sheetId: targetSheet.id,
    row: top,
    column: left,
    rows: bottom - top + 1,
    columns: right - left + 1,
  };
}

function tableColumnHeaders(document: WorkbookDocument, table: WorkbookName): readonly string[] {
  const design = tableDesign(table);
  if (!design.headerRow) {
    return table.headerLabels ?? Array.from({ length: table.area.columns }, (_, i) => `Column${i + 1}`);
  }
  const sheet = sheetById(document, table.area.sheetId);
  if (!sheet) return Array.from({ length: table.area.columns }, (_, i) => `Column${i + 1}`);
  return Array.from({ length: table.area.columns }, (_, i) => {
    const cell = findCell(sheet, { row: table.area.row, column: table.area.column + i });
    const text = formatCellValue(cell).text.trim();
    return text || `Column${i + 1}`;
  });
}

function resolveStructuredExtent(
  document: WorkbookDocument,
  ref: StructuredReference,
): ResolvedSheetArea | undefined {
  if (!ref.table) return undefined;
  const key = ordinalNameKey(ref.table);
  const table = document.names.find(n => n.isTable && !n.area.invalid && ordinalNameKey(n.name) === key);
  if (!table) return undefined;
  const design = tableDesign(table);
  const hasHeaders = design.headerRow;
  const hasTotals = design.totalRow;
  const totalRows = table.area.rows;
  let startRow = table.area.row + (hasHeaders ? 1 : 0);
  let endRow = lastRow(table.area) - (hasTotals ? 1 : 0);
  const specs = new Set(ref.specifiers);
  if (specs.has('#All')) {
    startRow = table.area.row;
    endRow = lastRow(table.area);
  } else if (specs.has('#Headers')) {
    if (!hasHeaders) return undefined;
    startRow = table.area.row;
    endRow = table.area.row;
  } else if (specs.has('#Totals')) {
    if (!hasTotals) return undefined;
    startRow = lastRow(table.area);
    endRow = lastRow(table.area);
  } else if (totalRows <= (hasHeaders ? 1 : 0) + (hasTotals ? 1 : 0)) {
    return undefined;
  }
  if (endRow < startRow) return undefined;

  let startCol = table.area.column;
  let endCol = lastColumn(table.area);
  if (ref.startColumn !== undefined) {
    const headers = tableColumnHeaders(document, table);
    const startIdx = headers.findIndex(h => ordinalNameKey(h) === ordinalNameKey(ref.startColumn!));
    if (startIdx < 0) return undefined;
    const endIdx = ref.endColumn !== undefined
      ? headers.findIndex(h => ordinalNameKey(h) === ordinalNameKey(ref.endColumn!))
      : startIdx;
    if (endIdx < 0) return undefined;
    startCol = table.area.column + Math.min(startIdx, endIdx);
    endCol = table.area.column + Math.max(startIdx, endIdx);
  }
  return {
    sheetId: table.area.sheetId,
    row: startRow,
    column: startCol,
    rows: endRow - startRow + 1,
    columns: endCol - startCol + 1,
  };
}

export function splitUnionFormula(formula: string): readonly string[] {
  let body = formula.trim();
  if (body.startsWith('=')) body = body.slice(1).trim();
  if (!body) return [];
  // Strip redundant outer parentheses wrapping a union like =(A1:B2,D1:D2)
  if (body.startsWith('(') && body.endsWith(')')) {
    let depth = 0;
    let inSingle = false;
    let inDouble = false;
    let wrapsAll = true;
    for (let i = 0; i < body.length; i++) {
      const ch = body[i]!;
      if (ch === "'" && !inDouble) {
        if (inSingle && body[i + 1] === "'") { i++; continue; }
        inSingle = !inSingle;
      } else if (ch === '"' && !inSingle) {
        if (inDouble && body[i + 1] === '"') { i++; continue; }
        inDouble = !inDouble;
      } else if (!inSingle && !inDouble) {
        if (ch === '(') depth++;
        else if (ch === ')') {
          depth--;
          if (depth === 0 && i < body.length - 1) { wrapsAll = false; break; }
        }
      }
    }
    if (wrapsAll && depth === 0) body = body.slice(1, -1).trim();
  }
  const parts: string[] = [];
  let start = 0;
  let parenDepth = 0;
  let braceDepth = 0;
  let inSingle = false;
  let inDouble = false;
  for (let i = 0; i < body.length; i++) {
    const ch = body[i]!;
    if (ch === "'" && !inDouble) {
      if (inSingle && body[i + 1] === "'") { i++; continue; }
      inSingle = !inSingle;
    } else if (ch === '"' && !inSingle) {
      if (inDouble && body[i + 1] === '"') { i++; continue; }
      inDouble = !inDouble;
    } else if (!inSingle && !inDouble) {
      if (ch === '(') parenDepth++;
      else if (ch === ')') parenDepth = Math.max(0, parenDepth - 1);
      else if (ch === '{') braceDepth++;
      else if (ch === '}') braceDepth = Math.max(0, braceDepth - 1);
      else if ((ch === ',' || ch === ';') && parenDepth === 0 && braceDepth === 0) {
        const token = body.slice(start, i).trim();
        if (token) parts.push(token);
        start = i + 1;
      }
    }
  }
  const tail = body.slice(start).trim();
  if (tail) parts.push(tail);
  return parts;
}

export function parseInlineNumericArray(formula: string): readonly (number | null)[] | undefined {
  let body = formula.trim();
  if (body.startsWith('=')) body = body.slice(1).trim();
  if (!body.startsWith('{') || !body.endsWith('}')) return undefined;
  const inner = body.slice(1, -1).trim();
  if (!inner) return [];
  const tokens: string[] = [];
  let start = 0;
  let inDouble = false;
  for (let i = 0; i < inner.length; i++) {
    const ch = inner[i]!;
    if (ch === '"') {
      if (inDouble && inner[i + 1] === '"') { i++; continue; }
      inDouble = !inDouble;
    } else if (!inDouble && (ch === ',' || ch === ';')) {
      tokens.push(inner.slice(start, i).trim());
      start = i + 1;
    }
  }
  tokens.push(inner.slice(start).trim());
  return tokens.map(token => {
    if (!token || token === '""') return null;
    const num = Number(token);
    return Number.isFinite(num) ? num : null;
  });
}

function resolveSingleFormulaExtent(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  formula: string,
): ResolvedSheetArea | undefined {
  const normalized = formula.trim().startsWith('=') ? formula.trim() : `=${formula.trim()}`;
  if (normalized.length <= 1 || normalized === '=#REF!') return undefined;
  let parsed: ReturnType<typeof parseFormula>;
  try {
    parsed = parseFormula(normalized);
  } catch {
    return undefined;
  }
  const expr = parsed.expression;
  if (expr.kind === 'reference') {
    return areaFromReference(document, fallbackSheetId, expr.reference);
  }
  if (expr.kind === 'spill' && expr.target.kind === 'reference') {
    const anchorArea = areaFromReference(document, fallbackSheetId, expr.target.reference);
    if (!anchorArea) return undefined;
    const sheet = sheetById(document, anchorArea.sheetId);
    const anchor = sheet && findCell(sheet, { row: anchorArea.row, column: anchorArea.column });
    if (anchor?.spillExtent) {
      return {
        sheetId: anchorArea.sheetId,
        row: anchorArea.row,
        column: anchorArea.column,
        rows: anchor.spillExtent.rows,
        columns: anchor.spillExtent.columns,
      };
    }
    if (anchor?.content.kind === 'python' && anchor.content.block?.spillActive && anchor.content.block.lastTable) {
      return {
        sheetId: anchorArea.sheetId,
        row: anchorArea.row,
        column: anchorArea.column,
        rows: anchor.content.block.lastTable.rows,
        columns: anchor.content.block.lastTable.columns,
      };
    }
    return anchorArea;
  }
  if (expr.kind === 'name') {
    const key = ordinalNameKey(expr.name);
    const entry = document.names.find(n => !n.area.invalid && ordinalNameKey(n.name) === key);
    if (!entry) return undefined;
    return {
      sheetId: entry.area.sheetId,
      row: entry.area.row,
      column: entry.area.column,
      rows: entry.area.rows,
      columns: entry.area.columns,
    };
  }
  if (expr.kind === 'structured') {
    return resolveStructuredExtent(document, expr.reference);
  }
  return undefined;
}

export function resolveFormulaAreas(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  formula: string,
): readonly ResolvedSheetArea[] {
  const parts = splitUnionFormula(formula);
  if (parts.length === 0) return [];
  if (parts.length === 1) {
    const single = resolveSingleFormulaExtent(document, fallbackSheetId, parts[0]!);
    return single ? [single] : [];
  }
  const areas: ResolvedSheetArea[] = [];
  for (const part of parts) {
    const area = resolveSingleFormulaExtent(document, fallbackSheetId, part);
    if (!area) return [];
    if (areas.length > 0 && area.sheetId !== areas[0]!.sheetId) return [];
    areas.push(area);
  }
  return areas;
}

export function resolveFormulaExtent(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  formula: string,
): ResolvedSheetArea | undefined {
  const areas = resolveFormulaAreas(document, fallbackSheetId, formula);
  if (areas.length === 0) return undefined;
  if (areas.length === 1) return areas[0];
  let minRow = Number.POSITIVE_INFINITY;
  let minCol = Number.POSITIVE_INFINITY;
  let maxRow = 0;
  let maxCol = 0;
  for (const area of areas) {
    minRow = Math.min(minRow, area.row);
    minCol = Math.min(minCol, area.column);
    maxRow = Math.max(maxRow, area.row + area.rows - 1);
    maxCol = Math.max(maxCol, area.column + area.columns - 1);
  }
  return {
    sheetId: areas[0]!.sheetId,
    row: minRow,
    column: minCol,
    rows: maxRow - minRow + 1,
    columns: maxCol - minCol + 1,
  };
}

export function resolveChartSourceArea(
  document: WorkbookDocument,
  source: ChartSource,
  fallbackSheetId: DocumentId,
): ResolvedSheetArea | undefined {
  if (source.kind === 'range') {
    return resolveFormulaExtent(document, fallbackSheetId, source.formula);
  }
  if (source.kind === 'table') {
    const table = document.names.find(n => n.id === source.tableId && n.isTable && !n.area.invalid);
    if (!table) return undefined;
    const design = tableDesign(table);
    const dataRows = Math.max(1, table.area.rows - (design.totalRow ? 1 : 0));
    return {
      sheetId: table.area.sheetId,
      row: table.area.row,
      column: table.area.column,
      rows: dataRows,
      columns: table.area.columns,
    };
  }
  const pivot = (document.pivots ?? []).find(p => p.id === source.pivotId);
  if (!pivot || !pivot.extent) return undefined;
  const filterOffset = pivot.filters.length > 0 ? pivot.filters.length + 1 : 0;
  const colBannerOffset = pivot.columns.length > 0
    ? (pivot.showFieldHeaders !== false ? pivot.columns.length : Math.max(0, pivot.columns.length - 1))
    : 0;
  const rowOffset = filterOffset + colBannerOffset;
  const row = pivot.extent.row + rowOffset;
  const rows = Math.max(1, pivot.extent.rows - rowOffset - (pivot.grandTotals.columns ? 1 : 0));
  const columns = Math.max(1, pivot.extent.columns - (pivot.grandTotals.rows && pivot.columns.length > 0 ? 1 : 0));
  return {
    sheetId: pivot.target.sheetId,
    row,
    column: pivot.extent.column,
    rows,
    columns,
  };
}

function readCellNumericValue(cell: CellDocument | undefined): {
  readonly value: number | null;
  readonly raw: string | number | boolean | null;
  readonly isBlank: boolean;
} {
  const displayed = displayCellValue(cell);
  if (!displayed || displayed.kind === 'blank') {
    return { value: null, raw: null, isBlank: true };
  }
  if (displayed.kind === 'number') {
    return Number.isFinite(displayed.value)
      ? { value: displayed.value, raw: displayed.value, isBlank: false }
      : { value: null, raw: null, isBlank: false };
  }
  if (displayed.kind === 'boolean') {
    return { value: displayed.value ? 1 : 0, raw: displayed.value, isBlank: false };
  }
  if (displayed.kind === 'text') {
    return { value: null, raw: displayed.value, isBlank: false };
  }
  if (displayed.kind === 'error') {
    return { value: null, raw: displayed.value, isBlank: false };
  }
  return { value: null, raw: null, isBlank: true };
}

function readCellFormattedText(sheet: SheetDocument, point: Coordinate): string {
  const cell = findCell(sheet, point);
  const style = resolvedCellStyle(sheet, point, cell);
  return formatCellValue(cell, style?.numberFormat).text;
}

function isCellNumericOrBlank(sheet: SheetDocument, point: Coordinate): 'numeric' | 'text' | 'blank' {
  const displayed = displayCellValue(findCell(sheet, point));
  if (!displayed || displayed.kind === 'blank') return 'blank';
  if (displayed.kind === 'number') return 'numeric';
  return 'text';
}

function formatColumnUnionRef(
  sheetName: string,
  row: number,
  rows: number,
  columns: readonly number[],
): string {
  const runs: { start: number; count: number }[] = [];
  for (const col of columns) {
    const prev = runs.at(-1);
    if (prev && prev.start + prev.count === col) prev.count++;
    else runs.push({ start: col, count: 1 });
  }
  if (runs.length === 1) {
    return formatAbsoluteAreaRef(sheetName, row, runs[0]!.start, rows, runs[0]!.count);
  }
  return '=' + runs.map(r => formatAbsoluteAreaRef(sheetName, row, r.start, rows, r.count).slice(1)).join(',');
}

function formatRowUnionRef(
  sheetName: string,
  rows: readonly number[],
  column: number,
  columns: number,
): string {
  const runs: { start: number; count: number }[] = [];
  for (const row of rows) {
    const prev = runs.at(-1);
    if (prev && prev.start + prev.count === row) prev.count++;
    else runs.push({ start: row, count: 1 });
  }
  if (runs.length === 1) {
    return formatAbsoluteAreaRef(sheetName, runs[0]!.start, column, runs[0]!.count, columns);
  }
  return '=' + runs.map(r => formatAbsoluteAreaRef(sheetName, r.start, column, r.count, columns).slice(1)).join(',');
}

function inferChartSeriesFromGrid(
  sheet: SheetDocument,
  rowList: readonly number[],
  colList: readonly number[],
  chartType: ChartType,
  preferredSeriesBy?: 'columns' | 'rows',
  area?: ResolvedSheetArea,
): InferredChartData {
  let hasTopHeaders = false;
  if (rowList.length >= 2) {
    let topText = 0;
    let bodyNumeric = 0;
    for (const col of colList) {
      const topKind = isCellNumericOrBlank(sheet, { row: rowList[0]!, column: col });
      const nextKind = isCellNumericOrBlank(sheet, { row: rowList[1]!, column: col });
      if (topKind === 'text') topText++;
      if (nextKind === 'numeric') bodyNumeric++;
    }
    hasTopHeaders = topText > 0 && (bodyNumeric > 0 || topText >= Math.max(1, colList.length - 1));
  }

  let hasLeftLabels = false;
  if (colList.length >= 2) {
    let leftText = 0;
    let rightNumeric = 0;
    const startOffset = hasTopHeaders ? 1 : 0;
    for (let r = startOffset; r < rowList.length; r++) {
      const leftKind = isCellNumericOrBlank(sheet, { row: rowList[r]!, column: colList[0]! });
      const nextKind = isCellNumericOrBlank(sheet, { row: rowList[r]!, column: colList[1]! });
      if (leftKind === 'text') leftText++;
      if (nextKind === 'numeric') rightNumeric++;
    }
    hasLeftLabels = leftText > 0 && rightNumeric > 0;
  }

  const dataRows = hasTopHeaders ? rowList.slice(1) : rowList;
  const dataCols = hasLeftLabels ? colList.slice(1) : colList;
  const category = chartCategoryOf(chartType);
  const seriesBy: 'columns' | 'rows' = preferredSeriesBy ??
    (category === 'scatter' ? 'columns' : dataRows.length >= dataCols.length ? 'columns' : 'rows');

  if (category === 'scatter') {
    const xCol = colList[0]!;
    const firstYIdx = colList.length >= 2 ? 1 : 0;
    const xValuesRef = formatRowUnionRef(sheet.name, dataRows, xCol, 1);
    const series: InferredChartSeries[] = [];
    if (chartType === 'bubble') {
      for (let i = firstYIdx; i < colList.length; i += 2) {
        const col = colList[i]!;
        const name = hasTopHeaders ? readCellFormattedText(sheet, { row: rowList[0]!, column: col }) : `Series ${series.length + 1}`;
        const nameRef = hasTopHeaders ? formatAbsoluteAreaRef(sheet.name, rowList[0]!, col, 1, 1) : undefined;
        const valuesRef = formatRowUnionRef(sheet.name, dataRows, col, 1);
        const sizeCol = i + 1 < colList.length ? colList[i + 1] : undefined;
        const bubbleSizesRef = sizeCol !== undefined ? formatRowUnionRef(sheet.name, dataRows, sizeCol, 1) : undefined;
        series.push({
          name: name || `Series ${series.length + 1}`,
          ...(nameRef && { nameRef }),
          xValuesRef,
          valuesRef,
          ...(bubbleSizesRef && { bubbleSizesRef }),
        });
      }
    } else {
      for (let i = firstYIdx; i < colList.length; i++) {
        const col = colList[i]!;
        const name = hasTopHeaders ? readCellFormattedText(sheet, { row: rowList[0]!, column: col }) : `Series ${series.length + 1}`;
        const nameRef = hasTopHeaders ? formatAbsoluteAreaRef(sheet.name, rowList[0]!, col, 1, 1) : undefined;
        const valuesRef = formatRowUnionRef(sheet.name, dataRows, col, 1);
        series.push({
          name: name || `Series ${series.length + 1}`,
          ...(nameRef && { nameRef }),
          xValuesRef,
          valuesRef,
        });
      }
    }
    return { seriesBy: 'columns', series, ...(area && { area }) };
  }

  if (seriesBy === 'columns') {
    const categoriesRef = hasLeftLabels
      ? formatRowUnionRef(sheet.name, dataRows, colList[0]!, 1)
      : undefined;
    const series: InferredChartSeries[] = [];
    for (const col of dataCols) {
      const name = hasTopHeaders ? readCellFormattedText(sheet, { row: rowList[0]!, column: col }) : '';
      const nameRef = hasTopHeaders ? formatAbsoluteAreaRef(sheet.name, rowList[0]!, col, 1, 1) : undefined;
      const valuesRef = formatRowUnionRef(sheet.name, dataRows, col, 1);
      series.push({
        name: name || `Series ${series.length + 1}`,
        ...(nameRef && { nameRef }),
        ...(categoriesRef && { categoriesRef }),
        valuesRef,
      });
    }
    return { seriesBy, series, ...(area && { area }) };
  }

  const categoriesRef = hasTopHeaders
    ? formatColumnUnionRef(sheet.name, rowList[0]!, 1, dataCols)
    : undefined;
  const series: InferredChartSeries[] = [];
  for (const row of dataRows) {
    const name = hasLeftLabels ? readCellFormattedText(sheet, { row, column: colList[0]! }) : '';
    const nameRef = hasLeftLabels ? formatAbsoluteAreaRef(sheet.name, row, colList[0]!, 1, 1) : undefined;
    const valuesRef = formatColumnUnionRef(sheet.name, row, 1, dataCols);
    series.push({
      name: name || `Series ${series.length + 1}`,
      ...(nameRef && { nameRef }),
      ...(categoriesRef && { categoriesRef }),
      valuesRef,
    });
  }
  return { seriesBy, series, ...(area && { area }) };
}

function resolveFormulaCells(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  formula: string,
): { readonly sheetId: DocumentId; readonly sheetName: string; readonly cells: readonly Coordinate[] } | undefined {
  const areas = resolveFormulaAreas(document, fallbackSheetId, formula);
  if (areas.length === 0) return undefined;
  const sheet = sheetById(document, areas[0]!.sheetId);
  if (!sheet) return undefined;
  const cells: Coordinate[] = [];
  for (const area of areas) {
    if (area.sheetId !== sheet.id) return undefined;
    for (let r = area.row; r < area.row + area.rows; r++) {
      for (let c = area.column; c < area.column + area.columns; c++) {
        cells.push({ row: r, column: c });
      }
    }
  }
  return { sheetId: sheet.id, sheetName: sheet.name, cells };
}

function formatCellsUnionRef(sheetName: string, cells: readonly Coordinate[]): string {
  if (cells.length === 0) return '';
  const runs: { row: number; column: number; rows: number; columns: number; dir?: 'row' | 'col' }[] = [];
  for (const cell of cells) {
    const prev = runs.at(-1);
    if (prev) {
      if (prev.dir !== 'col' && cell.row === prev.row && cell.column === prev.column + prev.columns) {
        prev.columns++;
        prev.dir = 'row';
        continue;
      }
      if (prev.dir !== 'row' && cell.column === prev.column && cell.row === prev.row + prev.rows) {
        prev.rows++;
        prev.dir = 'col';
        continue;
      }
    }
    runs.push({ row: cell.row, column: cell.column, rows: 1, columns: 1 });
  }
  if (runs.length === 1) {
    const r = runs[0]!;
    return formatAbsoluteAreaRef(sheetName, r.row, r.column, r.rows, r.columns);
  }
  return '=' + runs
    .map(r => formatAbsoluteAreaRef(sheetName, r.row, r.column, r.rows, r.columns).slice(1))
    .join(',');
}

export function transposeChartSeries(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  series: readonly ChartSeries[],
  nextSeriesBy: 'columns' | 'rows',
  chartType: ChartType = 'clusteredColumn',
  source?: ChartSource,
): InferredChartData {
  if (series.length === 0 || chartCategoryOf(chartType) === 'scatter') {
    return source
      ? inferChartSeriesFromSource(document, source, fallbackSheetId, chartType, nextSeriesBy)
      : { seriesBy: nextSeriesBy, series: [] };
  }

  const firstCatRef = series.find(s => s.categoriesRef)?.categoriesRef;
  const catResolved = firstCatRef ? resolveFormulaCells(document, fallbackSheetId, firstCatRef) : undefined;
  const catSheet = catResolved ? sheetById(document, catResolved.sheetId) : undefined;

  const resolvedValues = series.map(s => resolveFormulaCells(document, fallbackSheetId, s.valuesRef));
  if (
    resolvedValues.every((r): r is NonNullable<typeof r> => r !== undefined && r.cells.length > 0) &&
    resolvedValues.every(r => r.sheetId === resolvedValues[0]!.sheetId)
  ) {
    const sheetId = resolvedValues[0]!.sheetId;
    const sheetName = resolvedValues[0]!.sheetName;
    const maxLen = resolvedValues.reduce((max, r) => Math.max(max, r.cells.length), 0);

    const nameCells: Coordinate[] = [];
    for (const s of series) {
      if (!s.nameRef) {
        nameCells.length = 0;
        break;
      }
      const nameResolved = resolveFormulaCells(document, fallbackSheetId, s.nameRef);
      if (!nameResolved || nameResolved.sheetId !== sheetId || nameResolved.cells.length === 0) {
        nameCells.length = 0;
        break;
      }
      nameCells.push(nameResolved.cells[0]!);
    }
    const newCategoriesRef = nameCells.length === series.length
      ? formatCellsUnionRef(sheetName, nameCells)
      : undefined;

    const transposed: InferredChartSeries[] = [];
    for (let j = 0; j < maxLen; j++) {
      const pointCells = resolvedValues
        .map(r => r.cells[j])
        .filter((c): c is Coordinate => c !== undefined);
      if (pointCells.length === 0) continue;
      const valuesRef = formatCellsUnionRef(sheetName, pointCells);
      const catCell = catResolved?.cells[j];
      const nameRef = catResolved && catCell
        ? formatAbsoluteAreaRef(catResolved.sheetName, catCell.row, catCell.column, 1, 1)
        : undefined;
      const catText = catSheet && catCell ? readCellFormattedText(catSheet, catCell) : '';
      const name = catText || `Series ${j + 1}`;
      transposed.push({
        name,
        ...(nameRef && { nameRef }),
        ...(newCategoriesRef && { categoriesRef: newCategoriesRef }),
        valuesRef,
      });
    }
    if (transposed.length > 0) {
      return { seriesBy: nextSeriesBy, series: transposed };
    }
  }

  const inlineSeries = series.map(s => parseInlineNumericArray(s.valuesRef));
  if (inlineSeries.every((arr): arr is readonly (number | null)[] => arr !== undefined && arr.length > 0)) {
    const maxLen = inlineSeries.reduce((max, arr) => Math.max(max, arr.length), 0);
    const transposed: InferredChartSeries[] = [];
    for (let j = 0; j < maxLen; j++) {
      const vals = inlineSeries.map(arr => arr[j] ?? null).map(v => (v === null ? '""' : String(v)));
      const catCell = catResolved?.cells[j];
      const nameRef = catResolved && catCell
        ? formatAbsoluteAreaRef(catResolved.sheetName, catCell.row, catCell.column, 1, 1)
        : undefined;
      const catText = catSheet && catCell ? readCellFormattedText(catSheet, catCell) : '';
      const name = catText || `Series ${j + 1}`;
      transposed.push({
        name,
        ...(nameRef && { nameRef }),
        valuesRef: `={${vals.join(',')}}`,
      });
    }
    if (transposed.length > 0) {
      return { seriesBy: nextSeriesBy, series: transposed };
    }
  }

  return source
    ? inferChartSeriesFromSource(document, source, fallbackSheetId, chartType, nextSeriesBy)
    : { seriesBy: nextSeriesBy, series: [] };
}

export function inferChartSeriesFromSource(
  document: WorkbookDocument,
  source: ChartSource,
  fallbackSheetId: DocumentId,
  chartType: ChartType = 'clusteredColumn',
  preferredSeriesBy?: 'columns' | 'rows',
): InferredChartData {
  if (source.kind === 'range') {
    const areas = resolveFormulaAreas(document, fallbackSheetId, source.formula);
    if (areas.length > 1) {
      const first = areas[0]!;
      const sheet = sheetById(document, first.sheetId);
      if (!sheet) return { seriesBy: preferredSeriesBy ?? 'columns', series: [] };
      const columnAligned = areas.every(a => a.row === first.row && a.rows === first.rows);
      if (columnAligned) {
        const colSet = new Set<number>();
        for (const a of areas) {
          for (let c = a.column; c < a.column + a.columns; c++) colSet.add(c);
        }
        const colList = [...colSet].sort((a, b) => a - b);
        const rowList = Array.from({ length: first.rows }, (_, i) => first.row + i);
        const bounding = resolveFormulaExtent(document, fallbackSheetId, source.formula);
        return inferChartSeriesFromGrid(sheet, rowList, colList, chartType, preferredSeriesBy, bounding);
      }
      const rowAligned = areas.every(a => a.column === first.column && a.columns === first.columns);
      if (rowAligned) {
        const rowSet = new Set<number>();
        for (const a of areas) {
          for (let r = a.row; r < a.row + a.rows; r++) rowSet.add(r);
        }
        const rowList = [...rowSet].sort((a, b) => a - b);
        const colList = Array.from({ length: first.columns }, (_, i) => first.column + i);
        const bounding = resolveFormulaExtent(document, fallbackSheetId, source.formula);
        return inferChartSeriesFromGrid(sheet, rowList, colList, chartType, preferredSeriesBy, bounding);
      }
    }
  }

  const area = resolveChartSourceArea(document, source, fallbackSheetId);
  if (!area) {
    return { seriesBy: preferredSeriesBy ?? 'columns', series: [] };
  }
  const sheet = sheetById(document, area.sheetId);
  if (!sheet) {
    return { seriesBy: preferredSeriesBy ?? 'columns', series: [] };
  }
  const rowList = Array.from({ length: area.rows }, (_, i) => area.row + i);
  const colList = Array.from({ length: area.columns }, (_, i) => area.column + i);
  return inferChartSeriesFromGrid(sheet, rowList, colList, chartType, preferredSeriesBy, area);
}

function sheetFilterMask(sheet: SheetDocument): RowMask {
  return evaluateFilterMask(sheet);
}

interface SheetVisibility {
  readonly hiddenRows: ReadonlySet<number>;
  readonly hiddenCols: ReadonlySet<number>;
  readonly filterMask: RowMask;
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

function enumerateVisibleCoordinates(
  document: WorkbookDocument,
  visCache: Map<DocumentId, SheetVisibility>,
  area: ResolvedSheetArea,
  showHiddenCells: boolean,
): readonly Coordinate[] {
  const sheet = sheetById(document, area.sheetId);
  if (!sheet) return [];
  const vis = showHiddenCells ? undefined : getSheetVisibility(visCache, sheet);
  const coords: Coordinate[] = [];
  for (let r = area.row; r < area.row + area.rows; r++) {
    if (vis && (vis.hiddenRows.has(r) || vis.filterMask.has(r))) continue;
    for (let c = area.column; c < area.column + area.columns; c++) {
      if (vis && vis.hiddenCols.has(c)) continue;
      coords.push({ row: r, column: c });
    }
  }
  return coords;
}

function resolveChartTitle(document: WorkbookDocument, chart: ChartDocument): string {
  const title = chart.elements.title;
  if (!title || !title.show) return '';
  if (title.formulaRef) {
    const area = resolveFormulaExtent(document, chart.placement.sheetId, title.formulaRef);
    if (area) {
      const sheet = sheetById(document, area.sheetId);
      if (sheet) {
        const text = readCellFormattedText(sheet, { row: area.row, column: area.column });
        if (text) return text;
      }
    }
  }
  return title.text ?? '';
}

export function resolveChartData(document: WorkbookDocument, chart: ChartDocument): ResolvedChartData {
  const visCache = new Map<DocumentId, SheetVisibility>();
  const hiddenCatSet = new Set(chart.hiddenCategories ?? []);

  const effectiveSeries: readonly ChartSeries[] = chart.series.length > 0
    ? chart.series
    : inferChartSeriesFromSource(
      document,
      chart.source,
      chart.placement.sheetId,
      chart.chartType,
      chart.seriesBy,
    ).series.map((item, idx) => ({
      id: `${chart.id}:auto:${idx}`,
      ...item,
    }));

  function resolveVisiblePoints(formula: string | undefined): readonly { readonly sheet: SheetDocument; readonly point: Coordinate }[] {
    if (!formula) return [];
    const areas = resolveFormulaAreas(document, chart.placement.sheetId, formula);
    const items: { sheet: SheetDocument; point: Coordinate }[] = [];
    for (const area of areas) {
      const sheet = sheetById(document, area.sheetId);
      if (!sheet) continue;
      for (const point of enumerateVisibleCoordinates(document, visCache, area, chart.showHiddenCells)) {
        items.push({ sheet, point });
      }
    }
    return items;
  }

  // Resolve categories from the first series with categoriesRef, or numeric 1..N fallback.
  let rawCategories: string[] = [];
  let rawCategoryLevels: string[][] | undefined;
  const firstCatRef = effectiveSeries.find(s => s.categoriesRef)?.categoriesRef;
  if (firstCatRef) {
    const catAreas = resolveFormulaAreas(document, chart.placement.sheetId, firstCatRef);
    const singleCat = catAreas.length === 1 ? catAreas[0]! : undefined;
    const catSheet = singleCat ? sheetById(document, singleCat.sheetId) : undefined;
    if (singleCat && catSheet && singleCat.rows > 1 && singleCat.columns > 1) {
      const vis = chart.showHiddenCells ? undefined : getSheetVisibility(visCache, catSheet);
      if (chart.seriesBy === 'rows') {
        const lastByRow = new Array<string>(singleCat.rows).fill('');
        const levelCount = singleCat.rows;
        rawCategoryLevels = Array.from({ length: levelCount }, () => []);
        for (let c = 0; c < singleCat.columns; c++) {
          const col = singleCat.column + c;
          if (vis && vis.hiddenCols.has(col)) continue;
          const levelValues = new Array<string>(levelCount).fill('');
          const parts: string[] = [];
          for (let r = 0; r < singleCat.rows; r++) {
            const row = singleCat.row + r;
            if (vis && (vis.hiddenRows.has(row) || vis.filterMask.has(row))) continue;
            let text = readCellFormattedText(catSheet, { row, column: col }).trim();
            if (r < singleCat.rows - 1) {
              if (text) {
                lastByRow[r] = text;
                for (let k = r + 1; k < lastByRow.length; k++) lastByRow[k] = '';
              } else {
                text = lastByRow[r]!;
              }
            }
            levelValues[levelCount - 1 - r] = text;
            if (text) parts.push(text);
          }
          for (let lvl = 0; lvl < levelCount; lvl++) rawCategoryLevels[lvl]!.push(levelValues[lvl]!);
          rawCategories.push(parts.join(' '));
        }
      } else {
        const lastByCol = new Array<string>(singleCat.columns).fill('');
        const levelCount = singleCat.columns;
        rawCategoryLevels = Array.from({ length: levelCount }, () => []);
        for (let r = 0; r < singleCat.rows; r++) {
          const row = singleCat.row + r;
          if (vis && (vis.hiddenRows.has(row) || vis.filterMask.has(row))) continue;
          const levelValues = new Array<string>(levelCount).fill('');
          const parts: string[] = [];
          for (let c = 0; c < singleCat.columns; c++) {
            const col = singleCat.column + c;
            if (vis && vis.hiddenCols.has(col)) continue;
            let text = readCellFormattedText(catSheet, { row, column: col }).trim();
            if (c < singleCat.columns - 1) {
              if (text) {
                lastByCol[c] = text;
                for (let k = c + 1; k < lastByCol.length; k++) lastByCol[k] = '';
              } else {
                text = lastByCol[c]!;
              }
            }
            levelValues[levelCount - 1 - c] = text;
            if (text) parts.push(text);
          }
          for (let lvl = 0; lvl < levelCount; lvl++) rawCategoryLevels[lvl]!.push(levelValues[lvl]!);
          rawCategories.push(parts.join(' '));
        }
      }
    } else {
      rawCategories = resolveVisiblePoints(firstCatRef).map(({ sheet, point }) => readCellFormattedText(sheet, point));
    }
  }

  const resolvedSeriesRaw: {
    series: ChartSeries;
    name: string;
    valuesFormat?: string;
    points: ResolvedChartPoint[];
    rawPointCount: number;
  }[] = [];

  for (let sIdx = 0; sIdx < effectiveSeries.length; sIdx++) {
    const s = effectiveSeries[sIdx]!;
    let name = s.name ?? `Series ${sIdx + 1}`;
    if (s.nameRef) {
      const nameArea = resolveFormulaExtent(document, chart.placement.sheetId, s.nameRef);
      if (nameArea) {
        const sheet = sheetById(document, nameArea.sheetId);
        if (sheet) {
          const text = readCellFormattedText(sheet, { row: nameArea.row, column: nameArea.column });
          if (text) name = text;
        }
      }
    }

    const valItems = resolveVisiblePoints(s.valuesRef);
    const inlineVals = valItems.length === 0 ? parseInlineNumericArray(s.valuesRef) : undefined;
    const xItems = resolveVisiblePoints(s.xValuesRef);
    const inlineX = xItems.length === 0 && s.xValuesRef ? parseInlineNumericArray(s.xValuesRef) : undefined;
    const sizeItems = resolveVisiblePoints(s.bubbleSizesRef);
    const inlineSizes = sizeItems.length === 0 && s.bubbleSizesRef ? parseInlineNumericArray(s.bubbleSizesRef) : undefined;

    let firstFormat: string | undefined;
    const points: ResolvedChartPoint[] = [];
    const totalCount = valItems.length > 0 ? valItems.length : (inlineVals?.length ?? 0);
    for (let i = 0; i < totalCount; i++) {
      if (hiddenCatSet.has(i)) continue;
      let value: number | null;
      let raw: string | number | boolean | null;
      let formatted: string;
      let numberFormat: string | undefined;
      let isBlank: boolean;

      if (valItems.length > 0) {
        const { sheet: valSheet, point: pt } = valItems[i]!;
        const cell = findCell(valSheet, pt);
        const style = resolvedCellStyle(valSheet, pt, cell);
        if (firstFormat === undefined && style?.numberFormat) firstFormat = style.numberFormat;
        numberFormat = style?.numberFormat;
        const extracted = readCellNumericValue(cell);
        value = extracted.value;
        if (extracted.isBlank && chart.hiddenEmptyMode === 'zero') {
          value = 0;
        }
        raw = extracted.raw;
        isBlank = extracted.isBlank;
        formatted = value !== null
          ? formatNumber(value, style?.numberFormat).text
          : extracted.isBlank && chart.hiddenEmptyMode === 'zero'
            ? formatNumber(0, style?.numberFormat).text
            : formatCellValue(cell, style?.numberFormat).text;
      } else {
        const inlineVal = inlineVals?.[i] ?? null;
        value = inlineVal === null && chart.hiddenEmptyMode === 'zero' ? 0 : inlineVal;
        raw = value;
        isBlank = inlineVal === null;
        formatted = value !== null ? String(value) : '';
      }

      let x: number | null | undefined;
      if (xItems.length > 0) {
        const xItem = xItems[i];
        x = xItem ? readCellNumericValue(findCell(xItem.sheet, xItem.point)).value : null;
      } else if (inlineX) {
        x = inlineX[i] ?? null;
      }

      let size: number | null | undefined;
      if (sizeItems.length > 0) {
        const sizeItem = sizeItems[i];
        size = sizeItem ? readCellNumericValue(findCell(sizeItem.sheet, sizeItem.point)).value : null;
      } else if (inlineSizes) {
        size = inlineSizes[i] ?? null;
      }

      points.push({
        categoryIndex: i,
        value,
        raw,
        formatted,
        ...(numberFormat && { numberFormat }),
        ...(x !== undefined && { x }),
        ...(size !== undefined && { size }),
        isBlank,
      });
    }

    resolvedSeriesRaw.push({
      series: s,
      name,
      ...(firstFormat !== undefined && { valuesFormat: firstFormat }),
      points,
      rawPointCount: totalCount,
    });
  }

  const maxPoints = resolvedSeriesRaw.reduce(
    (max, item) => Math.max(max, item.rawPointCount),
    rawCategories.length,
  );
  const allCategories: string[] = [];
  const categories: string[] = [];
  const visibleCategoryIndices: number[] = [];
  for (let i = 0; i < maxPoints; i++) {
    const label = rawCategories[i] ?? String(i + 1);
    allCategories.push(label);
    if (hiddenCatSet.has(i)) continue;
    visibleCategoryIndices.push(i);
    categories.push(label);
  }

  const categoryLevels = rawCategoryLevels && rawCategoryLevels.length >= 2
    ? rawCategoryLevels.map(lvl => visibleCategoryIndices.map(i => lvl[i] ?? ''))
    : undefined;

  return {
    title: resolveChartTitle(document, chart),
    categories,
    allCategories,
    ...(categoryLevels ? { categoryLevels } : {}),
    visibleCategoryIndices,
    series: resolvedSeriesRaw.map(item => ({
      id: item.series.id,
      name: item.name,
      chartType: item.series.chartType ?? chart.chartType,
      secondaryAxis: item.series.secondaryAxis ?? false,
      hidden: item.series.hidden ?? false,
      connectGaps: chart.hiddenEmptyMode === 'connect',
      points: item.points,
      ...(item.valuesFormat && { valuesFormat: item.valuesFormat }),
      sourceSeries: item.series,
    })),
  };
}
