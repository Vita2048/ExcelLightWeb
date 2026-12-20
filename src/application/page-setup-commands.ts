import { columnIndex, columnLetters } from '../core/formula-references';
import {
  normalizePageSetup,
  pageSetupLimits,
  type AxisSpan,
  type PageHeaderFooter,
  type PageMargins,
  type PageOrientation,
  type PageScaleMode,
  type PageSheetOptions,
  type PaperSizeCode,
  type PrintTitles,
  type SheetPageSetup,
} from '../core/page-setup';
import {
  documentLimits,
  ownDto,
  type CellExtent,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { requireDocument, validateExtent, validateWorkbook } from '../core/workbook-validation';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

function sheetOrThrow(document: WorkbookDocument, sheetId: DocumentId): SheetDocument {
  const sheet = document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  return sheet;
}

function buildPageSetupCommand(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  label: string,
  updater: (current: SheetPageSetup | undefined) => SheetPageSetup | undefined,
): StructureCommand {
  const sheet = sheetOrThrow(basis.document, sheetId);
  const normalized = normalizePageSetup(updater(sheet.pageSetup));
  const { pageSetup: _prev, ...rest } = sheet;
  const nextSheet: SheetDocument = normalized !== undefined
    ? { ...rest, pageSetup: normalized }
    : rest;
  const nextDoc = ownDto({
    ...basis.document,
    sheets: basis.document.sheets.map(s => (s.id === sheetId ? nextSheet : s)),
  });
  validateWorkbook(nextDoc);
  return { kind: 'structure', label, document: nextDoc };
}

export function setPageSetup(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  setup: SheetPageSetup | undefined,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Page Setup', () => setup);
}

export function setPageOrientation(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  orientation: PageOrientation,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Page Orientation', current => ({
    ...current,
    orientation,
  }));
}

export function setPaperSize(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  paperSize: PaperSizeCode,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Paper Size', current => ({
    ...current,
    paperSize,
  }));
}

export function setPageMargins(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  margins: PageMargins,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Page Margins', current => ({
    ...current,
    margins,
  }));
}

export function setPageScaleMode(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  scaleMode: PageScaleMode,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Scale to Fit', current => ({
    ...current,
    scaleMode,
  }));
}

export function setPrintArea(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  printArea: CellExtent,
): StructureCommand {
  validateExtent(printArea);
  return buildPageSetupCommand(basis, sheetId, 'Set Print Area', current => ({
    ...current,
    printArea,
  }));
}

export function clearPrintArea(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Clear Print Area', current => {
    if (!current) return undefined;
    const { printArea: _removed, ...rest } = current;
    return rest;
  });
}

function addSortedUnique(list: readonly number[] | undefined, value: number, maxIndex: number): readonly number[] {
  if (!Number.isInteger(value) || value < 2 || value > maxIndex) return list ?? [];
  const next = new Set(list ?? []);
  next.add(value);
  requireDocument(next.size <= pageSetupLimits.maxManualBreaks,
    `At most ${pageSetupLimits.maxManualBreaks} manual page breaks are allowed.`);
  return [...next].sort((a, b) => a - b);
}

/**
 * Matches Excel's Insert Page Break rules:
 * - Selecting an entire row or a cell in column A inserts a horizontal row break above the row.
 * - Selecting an entire column or a cell in row 1 inserts a vertical column break left of the column.
 * - Selecting an interior cell inserts both breaks.
 */
export function insertPageBreak(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  activeCell: Coordinate,
  options?: { readonly fullRow?: boolean; readonly fullColumn?: boolean },
): StructureCommand {
  const fullRow = options?.fullRow ?? false;
  const fullColumn = options?.fullColumn ?? false;
  const insertRow = fullRow || (!fullColumn && (activeCell.column === 1 || activeCell.row > 1));
  const insertCol = fullColumn || (!fullRow && (activeCell.row === 1 || activeCell.column > 1));

  return buildPageSetupCommand(basis, sheetId, 'Insert Page Break', current => {
    const rowBreaks = insertRow && activeCell.row > 1
      ? addSortedUnique(current?.rowBreaks, activeCell.row, documentLimits.rows)
      : current?.rowBreaks;
    const colBreaks = insertCol && activeCell.column > 1
      ? addSortedUnique(current?.colBreaks, activeCell.column, documentLimits.columns)
      : current?.colBreaks;
    return {
      ...current,
      ...(rowBreaks && rowBreaks.length > 0 ? { rowBreaks } : {}),
      ...(colBreaks && colBreaks.length > 0 ? { colBreaks } : {}),
    };
  });
}

export function removePageBreak(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  activeCell: Coordinate,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Remove Page Break', current => {
    if (!current) return undefined;
    const rowBreaks = current.rowBreaks?.filter(r => r !== activeCell.row);
    const colBreaks = current.colBreaks?.filter(c => c !== activeCell.column);
    const { rowBreaks: _rb, colBreaks: _cb, ...rest } = current;
    return {
      ...rest,
      ...(rowBreaks && rowBreaks.length > 0 ? { rowBreaks } : {}),
      ...(colBreaks && colBreaks.length > 0 ? { colBreaks } : {}),
    };
  });
}

export function resetAllPageBreaks(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Reset All Page Breaks', current => {
    if (!current) return undefined;
    const { rowBreaks: _rb, colBreaks: _cb, ...rest } = current;
    return rest;
  });
}

export function movePageBreak(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  axis: 'row' | 'col',
  fromIndex: number,
  toIndex: number | undefined,
): StructureCommand {
  const maxIndex = axis === 'row' ? documentLimits.rows : documentLimits.columns;
  return buildPageSetupCommand(basis, sheetId, 'Move Page Break', current => {
    const key = axis === 'row' ? 'rowBreaks' : 'colBreaks';
    const existing = current?.[key] ?? [];
    const filtered = existing.filter(index => index !== fromIndex);
    const nextBreaks = toIndex !== undefined && Number.isInteger(toIndex) && toIndex >= 2 && toIndex <= maxIndex
      ? addSortedUnique(filtered, toIndex, maxIndex)
      : filtered;
    const base = { ...current };
    delete base[key];
    return nextBreaks.length > 0 ? { ...base, [key]: nextBreaks } : base;
  });
}

export function setPrintTitles(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  printTitles: PrintTitles | undefined,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Print Titles', current => {
    if (!current && !printTitles) return undefined;
    const { printTitles: _prev, ...rest } = current ?? {};
    return printTitles ? { ...rest, printTitles } : rest;
  });
}

export function setPageHeaderFooter(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  headerFooter: PageHeaderFooter | undefined,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Header/Footer', current => {
    if (!current && !headerFooter) return undefined;
    const { headerFooter: _prev, ...rest } = current ?? {};
    return headerFooter ? { ...rest, headerFooter } : rest;
  });
}

export function setPageSheetOptions(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  patch: Partial<PageSheetOptions>,
): StructureCommand {
  return buildPageSetupCommand(basis, sheetId, 'Sheet Options', current => ({
    ...current,
    sheetOptions: {
      ...current?.sheetOptions,
      ...patch,
    },
  }));
}

export function formatPrintAreaAddress(extent: CellExtent | undefined): string {
  if (!extent) return '';
  const start = `$${columnLetters(extent.column)}$${extent.row}`;
  const endRow = extent.row + extent.rows - 1;
  const endCol = extent.column + extent.columns - 1;
  if (extent.rows === 1 && extent.columns === 1) return start;
  return `${start}:$${columnLetters(endCol)}$${endRow}`;
}

export function parsePrintAreaAddress(raw: string): CellExtent | undefined | 'invalid' {
  const trimmed = raw.trim().replace(/^=/, '');
  if (!trimmed) return undefined;
  const sheetPart = trimmed.includes('!') ? trimmed.slice(trimmed.lastIndexOf('!') + 1) : trimmed;
  const match = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(sheetPart.trim());
  if (!match) return 'invalid';
  const c1 = columnIndex(match[1]!.toUpperCase());
  const r1 = Number(match[2]);
  const c2 = match[3] ? columnIndex(match[3].toUpperCase()) : c1;
  const r2 = match[4] ? Number(match[4]) : r1;
  if (
    !Number.isInteger(r1) || !Number.isInteger(r2) ||
    r1 < 1 || r2 < 1 || r1 > documentLimits.rows || r2 > documentLimits.rows ||
    c1 < 1 || c2 < 1 || c1 > documentLimits.columns || c2 > documentLimits.columns
  ) {
    return 'invalid';
  }
  const minR = Math.min(r1, r2);
  const maxR = Math.max(r1, r2);
  const minC = Math.min(c1, c2);
  const maxC = Math.max(c1, c2);
  return { row: minR, column: minC, rows: maxR - minR + 1, columns: maxC - minC + 1 };
}

export function formatRepeatRows(span: AxisSpan | undefined): string {
  if (!span) return '';
  return `$${span.start}:$${span.end}`;
}

export function parseRepeatRows(raw: string): AxisSpan | undefined | 'invalid' {
  const trimmed = raw.trim().replace(/^=/, '');
  if (!trimmed) return undefined;
  const sheetPart = trimmed.includes('!') ? trimmed.slice(trimmed.lastIndexOf('!') + 1) : trimmed;
  const match = /^\$?(\d+)(?::\$?(\d+))?$/.exec(sheetPart.trim());
  if (!match) return 'invalid';
  const r1 = Number(match[1]);
  const r2 = match[2] ? Number(match[2]) : r1;
  if (!Number.isInteger(r1) || !Number.isInteger(r2) || r1 < 1 || r2 < 1 || r1 > documentLimits.rows || r2 > documentLimits.rows) {
    return 'invalid';
  }
  return { start: Math.min(r1, r2), end: Math.max(r1, r2) };
}

export function formatRepeatColumns(span: AxisSpan | undefined): string {
  if (!span) return '';
  return `$${columnLetters(span.start)}:$${columnLetters(span.end)}`;
}

export function parseRepeatColumns(raw: string): AxisSpan | undefined | 'invalid' {
  const trimmed = raw.trim().replace(/^=/, '');
  if (!trimmed) return undefined;
  const sheetPart = trimmed.includes('!') ? trimmed.slice(trimmed.lastIndexOf('!') + 1) : trimmed;
  const match = /^\$?([A-Za-z]{1,3})(?::\$?([A-Za-z]{1,3}))?$/.exec(sheetPart.trim());
  if (!match) return 'invalid';
  const c1 = columnIndex(match[1]!.toUpperCase());
  const c2 = match[2] ? columnIndex(match[2].toUpperCase()) : c1;
  if (c1 < 1 || c2 < 1 || c1 > documentLimits.columns || c2 > documentLimits.columns) {
    return 'invalid';
  }
  return { start: Math.min(c1, c2), end: Math.max(c1, c2) };
}
