import { shiftBox, shiftIndex, type AxisEdit } from './axis-edit';
import { columnIndex, columnLetters, type ReferenceBox } from './formula-references';
import {
  cellKey,
  documentLimits,
  inRange,
  type CellExtent,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from './workbook';
import { ordinalNameKey } from './workbook-validation';

export interface CellHyperlink {
  readonly row: number;
  readonly column: number;
  readonly target?: string;
  readonly location?: string;
  readonly tooltip?: string;
}

export const hyperlinkLimits = Object.freeze({
  hyperlinksPerSheet: 50_000,
  targetLength: 2048,
  locationLength: 1024,
  tooltipLength: 255,
});

/** Dark-mode readable Excel hyperlink blue. */
export const defaultHyperlinkTextRgb = '6CB4EE';

const controlCharsPattern = /[\u0000-\u001f\u007f]/u;
const schemePattern = /^([A-Za-z][A-Za-z0-9+.-]*):/u;
const httpTargetPattern = /^https?:\/\/[^\s/?#]+/iu;
const mailtoTargetPattern = /^mailto:([^\s?]+)(?:\?(.*))?$/iu;
const cellEndpointPattern = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)$/u;
const simpleSheetPattern = /^[\p{L}_][\p{L}\p{N}_.]*$/u;
const ambiguousSheetPattern = /^(?:[A-Za-z]{1,3}[0-9]+|R[0-9]*C[0-9]*|TRUE|FALSE)$/iu;

export function isValidHyperlinkTarget(target: string): boolean {
  if (typeof target !== 'string' || target.length === 0 || target.length > hyperlinkLimits.targetLength) {
    return false;
  }
  if (controlCharsPattern.test(target) || target.trim() !== target) {
    return false;
  }
  const schemeMatch = schemePattern.exec(target);
  if (!schemeMatch) return false;
  const scheme = schemeMatch[1]!.toLowerCase();
  if (scheme === 'http' || scheme === 'https') {
    return httpTargetPattern.test(target) && !/\s/u.test(target);
  }
  if (scheme === 'mailto') {
    const match = mailtoTargetPattern.exec(target);
    return !!match && match[1]!.length > 0 && !/\s/u.test(match[1]!);
  }
  return false;
}

function decodeSafe(value: string): string {
  try {
    return decodeURIComponent(value.replaceAll('+', ' '));
  } catch {
    return value;
  }
}

export function formatEmailTarget(email: string, subject?: string): string {
  const cleaned = email.trim().replace(/^mailto:/iu, '').trim();
  if (!cleaned) return '';
  const trimmedSubject = subject?.trim();
  if (trimmedSubject) {
    return `mailto:${cleaned}?subject=${encodeURIComponent(trimmedSubject)}`;
  }
  return `mailto:${cleaned}`;
}

export function parseEmailTarget(target: string): { readonly email: string; readonly subject: string } | undefined {
  if (!target.toLowerCase().startsWith('mailto:')) return undefined;
  const withoutScheme = target.slice(7);
  const queryIndex = withoutScheme.indexOf('?');
  const rawAddress = queryIndex >= 0 ? withoutScheme.slice(0, queryIndex) : withoutScheme;
  const rawQuery = queryIndex >= 0 ? withoutScheme.slice(queryIndex + 1) : '';
  let subject = '';
  if (rawQuery) {
    for (const part of rawQuery.split('&')) {
      const eq = part.indexOf('=');
      const key = eq >= 0 ? part.slice(0, eq) : part;
      const val = eq >= 0 ? part.slice(eq + 1) : '';
      if (decodeSafe(key).toLowerCase() === 'subject') {
        subject = decodeSafe(val);
        break;
      }
    }
  }
  return { email: decodeSafe(rawAddress), subject };
}

export function formatSheetNameForLocation(sheetName: string): string {
  if (simpleSheetPattern.test(sheetName) && !ambiguousSheetPattern.test(sheetName)) {
    return sheetName;
  }
  return `'${sheetName.replaceAll("'", "''")}'`;
}

export function formatInternalLocation(sheetName: string, cellRef: string): string {
  return `${formatSheetNameForLocation(sheetName)}!${cellRef.trim()}`;
}

interface ParsedCellPoint {
  readonly row: number;
  readonly column: number;
  readonly lockRow: boolean;
  readonly lockColumn: boolean;
}

function parseCellPoint(raw: string): ParsedCellPoint | undefined {
  const match = cellEndpointPattern.exec(raw.trim());
  if (!match) return undefined;
  const column = columnIndex(match[2]!);
  const row = Number(match[4]);
  if (!inRange(row, 1, documentLimits.rows) || !inRange(column, 1, documentLimits.columns)) {
    return undefined;
  }
  return {
    row,
    column,
    lockColumn: match[1] === '$',
    lockRow: match[3] === '$',
  };
}

export function parseCellReferenceOrRange(ref: string): CellExtent | undefined {
  const trimmed = ref.trim();
  if (!trimmed) return undefined;
  const colon = trimmed.indexOf(':');
  if (colon < 0) {
    const pt = parseCellPoint(trimmed);
    return pt ? { row: pt.row, column: pt.column, rows: 1, columns: 1 } : undefined;
  }
  const first = parseCellPoint(trimmed.slice(0, colon));
  const second = parseCellPoint(trimmed.slice(colon + 1));
  if (!first || !second) return undefined;
  const top = Math.min(first.row, second.row);
  const bottom = Math.max(first.row, second.row);
  const left = Math.min(first.column, second.column);
  const right = Math.max(first.column, second.column);
  return {
    row: top,
    column: left,
    rows: bottom - top + 1,
    columns: right - left + 1,
  };
}

export function isValidCellReferenceInput(ref: string): boolean {
  return parseCellReferenceOrRange(ref) !== undefined;
}

export function splitLocationSheetAndRef(location: string): { readonly sheetName?: string; readonly ref: string } | undefined {
  const trimmed = location.trim();
  if (!trimmed) return undefined;
  if (trimmed.startsWith("'")) {
    let i = 1;
    let sheetName = '';
    while (i < trimmed.length) {
      const ch = trimmed[i]!;
      if (ch === "'") {
        if (trimmed[i + 1] === "'") {
          sheetName += "'";
          i += 2;
          continue;
        }
        if (trimmed[i + 1] === '!') {
          const ref = trimmed.slice(i + 2).trim();
          return ref ? { sheetName, ref } : undefined;
        }
        return undefined;
      }
      sheetName += ch;
      i++;
    }
    return undefined;
  }
  const bang = trimmed.indexOf('!');
  if (bang >= 0) {
    const sheetName = trimmed.slice(0, bang).trim();
    const ref = trimmed.slice(bang + 1).trim();
    if (!sheetName || !ref) return undefined;
    return { sheetName, ref };
  }
  return { ref: trimmed };
}

export function parseInternalLocation(
  workbook: WorkbookDocument,
  activeSheetId: DocumentId,
  location: string,
): { readonly sheetId: DocumentId; readonly extent: CellExtent } | undefined {
  const trimmed = location.trim();
  if (!trimmed) return undefined;

  const findDefinedName = (nameText: string, scopeId: DocumentId | undefined) => {
    const targetKey = ordinalNameKey(nameText);
    if (scopeId !== undefined) {
      const scoped = workbook.names.find(
        n => n.scopeSheetId === scopeId && !n.area.invalid && ordinalNameKey(n.name) === targetKey,
      );
      if (scoped) return scoped;
    }
    return workbook.names.find(
      n => n.scopeSheetId === undefined && !n.area.invalid && ordinalNameKey(n.name) === targetKey,
    );
  };

  if (!trimmed.includes('!')) {
    const named = findDefinedName(trimmed, activeSheetId);
    if (named) {
      return {
        sheetId: named.area.sheetId,
        extent: {
          row: named.area.row,
          column: named.area.column,
          rows: named.area.rows,
          columns: named.area.columns,
        },
      };
    }
  }

  const split = splitLocationSheetAndRef(trimmed);
  if (!split) return undefined;

  let targetSheet: SheetDocument | undefined;
  if (split.sheetName !== undefined) {
    const sheetKey = ordinalNameKey(split.sheetName);
    targetSheet = workbook.sheets.find(s => ordinalNameKey(s.name) === sheetKey);
    if (!targetSheet) return undefined;
    const scopedName = findDefinedName(split.ref, targetSheet.id);
    if (scopedName && scopedName.area.sheetId === targetSheet.id) {
      return {
        sheetId: scopedName.area.sheetId,
        extent: {
          row: scopedName.area.row,
          column: scopedName.area.column,
          rows: scopedName.area.rows,
          columns: scopedName.area.columns,
        },
      };
    }
  } else {
    targetSheet = workbook.sheets.find(s => s.id === activeSheetId);
    if (!targetSheet) return undefined;
  }

  const extent = parseCellReferenceOrRange(split.ref);
  if (!extent) return undefined;
  return { sheetId: targetSheet.id, extent };
}

export function normalizeHyperlink(link: CellHyperlink): CellHyperlink {
  const target = link.target?.trim();
  const location = link.location?.trim();
  const tooltip = link.tooltip?.trim();
  return {
    row: link.row,
    column: link.column,
    ...(target ? { target: target.slice(0, hyperlinkLimits.targetLength) } : {}),
    ...(location ? { location: location.slice(0, hyperlinkLimits.locationLength) } : {}),
    ...(tooltip ? { tooltip: tooltip.slice(0, hyperlinkLimits.tooltipLength) } : {}),
  };
}

export function sortHyperlinks(links: readonly CellHyperlink[]): readonly CellHyperlink[] {
  return [...links].sort((a, b) => (a.row !== b.row ? a.row - b.row : a.column - b.column));
}

export function findHyperlinkAt(
  sheet: Pick<SheetDocument, 'hyperlinks'>,
  coord: Coordinate,
): CellHyperlink | undefined {
  return sheet.hyperlinks?.find(item => item.row === coord.row && item.column === coord.column);
}

function extentContains(extent: CellExtent, coord: Coordinate): boolean {
  return coord.row >= extent.row &&
    coord.row < extent.row + extent.rows &&
    coord.column >= extent.column &&
    coord.column < extent.column + extent.columns;
}

export function hyperlinksInExtents(
  sheet: Pick<SheetDocument, 'hyperlinks'>,
  extents: readonly CellExtent[],
): readonly CellHyperlink[] {
  if (!sheet.hyperlinks?.length || extents.length === 0) return [];
  return sheet.hyperlinks.filter(link => extents.some(extent => extentContains(extent, link)));
}

export function hasHyperlinkInExtents(
  sheet: Pick<SheetDocument, 'hyperlinks'>,
  extents: readonly CellExtent[],
): boolean {
  if (!sheet.hyperlinks?.length || extents.length === 0) return false;
  return sheet.hyperlinks.some(link => extents.some(extent => extentContains(extent, link)));
}

export function resolveHyperlinkAnchor(sheet: Pick<SheetDocument, 'merges'>, coord: Coordinate): Coordinate {
  const merge = sheet.merges.find(m =>
    coord.row >= m.row && coord.row < m.row + m.rows &&
    coord.column >= m.column && coord.column < m.column + m.columns);
  return merge ? { row: merge.row, column: merge.column } : coord;
}

function formatEndpointWithLocks(
  row: number,
  column: number,
  lockRow: boolean,
  lockColumn: boolean,
): string {
  return `${lockColumn ? '$' : ''}${columnLetters(column)}${lockRow ? '$' : ''}${row}`;
}

function rewriteLocationRefForAxisEdit(
  location: string,
  edit: AxisEdit,
  editedSheetName: string,
  linkSheetName: string,
): string {
  const split = splitLocationSheetAndRef(location);
  if (!split) return location;
  const targetSheetName = split.sheetName ?? linkSheetName;
  if (ordinalNameKey(targetSheetName) !== ordinalNameKey(editedSheetName)) {
    return location;
  }
  const colon = split.ref.indexOf(':');
  const firstPt = parseCellPoint(colon < 0 ? split.ref : split.ref.slice(0, colon));
  const secondPt = colon < 0 ? firstPt : parseCellPoint(split.ref.slice(colon + 1));
  if (!firstPt || !secondPt) return location;

  const box: ReferenceBox = {
    top: Math.min(firstPt.row, secondPt.row),
    bottom: Math.max(firstPt.row, secondPt.row),
    left: Math.min(firstPt.column, secondPt.column),
    right: Math.max(firstPt.column, secondPt.column),
  };
  const shifted = shiftBox(edit, box);
  const prefix = split.sheetName !== undefined ? `${formatSheetNameForLocation(split.sheetName)}!` : '';
  if (!shifted || shifted.length === 0) {
    return `${prefix}#REF!`;
  }
  const nextBox = shifted[0]!;
  const startText = formatEndpointWithLocks(
    nextBox.top,
    nextBox.left,
    firstPt.lockRow,
    firstPt.lockColumn,
  );
  if (colon < 0 && nextBox.top === nextBox.bottom && nextBox.left === nextBox.right) {
    return `${prefix}${startText}`;
  }
  const endText = formatEndpointWithLocks(
    nextBox.bottom,
    nextBox.right,
    secondPt.lockRow,
    secondPt.lockColumn,
  );
  return `${prefix}${startText}:${endText}`;
}

export function rewriteHyperlinksForAxisEdit(
  links: readonly CellHyperlink[] | undefined,
  edit: AxisEdit,
  editedSheetName: string,
  isSameSheet: boolean,
  linkSheetName: string,
): readonly CellHyperlink[] | undefined {
  if (!links?.length) return links;
  const next: CellHyperlink[] = [];
  for (const link of links) {
    let row = link.row;
    let column = link.column;
    if (isSameSheet) {
      const laneCoord = edit.axis === 'row' ? link.column : link.row;
      const axisCoord = edit.axis === 'row' ? link.row : link.column;
      if (!edit.lane || (laneCoord >= edit.lane[0] && laneCoord <= edit.lane[1])) {
        const shifted = shiftIndex(edit, axisCoord);
        if (shifted === undefined) continue;
        if (edit.axis === 'row') row = shifted;
        else column = shifted;
      }
    }
    const nextLocation = link.location !== undefined
      ? rewriteLocationRefForAxisEdit(link.location, edit, editedSheetName, linkSheetName)
      : undefined;
    next.push({
      ...link,
      row,
      column,
      ...(nextLocation !== undefined ? { location: nextLocation } : {}),
    });
  }
  return next.length > 0 ? sortHyperlinks(next) : undefined;
}

export function rewriteHyperlinksForSheetRename(
  links: readonly CellHyperlink[] | undefined,
  oldName: string,
  newName: string,
): readonly CellHyperlink[] | undefined {
  if (!links?.length) return links;
  const oldKey = ordinalNameKey(oldName);
  let changed = false;
  const next = links.map(link => {
    if (!link.location) return link;
    const split = splitLocationSheetAndRef(link.location);
    if (!split?.sheetName || ordinalNameKey(split.sheetName) !== oldKey) return link;
    changed = true;
    return {
      ...link,
      location: formatInternalLocation(newName, split.ref),
    };
  });
  return changed ? next : links;
}

export function remapHyperlinksForSort(
  links: readonly CellHyperlink[] | undefined,
  extent: CellExtent,
  oldRowToNewRow: ReadonlyMap<number, number>,
): readonly CellHyperlink[] | undefined {
  if (!links?.length) return links;
  let changed = false;
  const next = links.map(link => {
    if (!extentContains(extent, link)) return link;
    const targetRow = oldRowToNewRow.get(link.row);
    if (targetRow === undefined || targetRow === link.row) return link;
    changed = true;
    return { ...link, row: targetRow };
  });
  return changed ? sortHyperlinks(next) : links;
}

export function compactHyperlinksForDeletedRows(
  links: readonly CellHyperlink[] | undefined,
  extent: CellExtent,
  oldRowToNewRow: ReadonlyMap<number, number | undefined>,
): readonly CellHyperlink[] | undefined {
  if (!links?.length) return links;
  let changed = false;
  const next: CellHyperlink[] = [];
  for (const link of links) {
    if (!extentContains(extent, link)) {
      next.push(link);
      continue;
    }
    const targetRow = oldRowToNewRow.get(link.row);
    if (targetRow === undefined) {
      changed = true;
      continue;
    }
    if (targetRow !== link.row) changed = true;
    next.push(targetRow === link.row ? link : { ...link, row: targetRow });
  }
  if (!changed) return links;
  return next.length > 0 ? sortHyperlinks(next) : undefined;
}

export function sortHyperlinksByKey(links: readonly CellHyperlink[]): readonly CellHyperlink[] {
  return [...links].sort((a, b) => cellKey(a) - cellKey(b));
}
