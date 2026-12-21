import { assertSheetPermission } from '../core/protection';
import {
  columnLetters, parseFormula, quoteSheet, referenceBox, sameSheet,
} from '../core/formula-references';
import {
  extentContainsPoint,
  findSparklineAt,
  normalizeSparklineFormula,
  removeSparklinesInExtents,
  sparklineLimits,
  withSparklineGroups,
  type SparklineGroup,
  type SparklineItem,
} from '../core/sparkline';
import type {
  CellExtent, Coordinate, DocumentId, IdFactory, SheetDocument, WorkbookDocument,
} from '../core/workbook';
import { ordinalNameKey, requireDocument, validateExtent } from '../core/workbook-validation';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

type ClearablePatch<T> = {
  readonly [K in keyof T]?: undefined extends T[K] ? T[K] | undefined : T[K];
};
export type SparklineGroupInput = Omit<SparklineGroup, 'id'>;
export type SparklineGroupPatch = ClearablePatch<Omit<SparklineGroup, 'id' | 'sparklines'>>;

function sheetById(document: WorkbookDocument, sheetId: DocumentId): SheetDocument {
  const sheet = document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  return sheet;
}

function replaceSheetSparklineGroups(
  document: WorkbookDocument,
  sheetId: DocumentId,
  groups: readonly SparklineGroup[] | undefined,
): WorkbookDocument {
  assertSheetPermission(sheetById(document, sheetId), 'objects');
  return {
    ...document,
    sheets: document.sheets.map(sheet => sheet.id === sheetId ? withSparklineGroups(sheet, groups) : sheet),
  };
}

function formatRangeRef(
  prefix: string,
  top: number,
  left: number,
  bottom: number,
  right: number,
): string {
  const start = `${columnLetters(left)}${top}`;
  if (top === bottom && left === right) return `${prefix}${start}`;
  return `${prefix}${start}:${columnLetters(right)}${bottom}`;
}

interface ResolvedFormulaTarget {
  readonly sheetId: DocumentId;
  readonly prefix: string;
  readonly row: number;
  readonly column: number;
  readonly rows: number;
  readonly columns: number;
  readonly isName: boolean;
}

function resolveDataTarget(
  document: WorkbookDocument,
  defaultSheetId: DocumentId,
  dataRangeFormula: string,
): ResolvedFormulaTarget {
  const body = normalizeSparklineFormula(dataRangeFormula);
  requireDocument(body.length > 0, 'Enter a valid data range for the sparkline.');
  let parsed: ReturnType<typeof parseFormula>;
  try {
    parsed = parseFormula(`=${body}`);
  } catch {
    throw new Error('Enter a valid A1 cell or range reference for the sparkline data.');
  }
  const expr = parsed.expression;
  if (expr.kind === 'reference') {
    const ref = expr.reference;
    requireDocument(ref.endSheet === undefined, 'Sparkline data range must reference a single worksheet.');
    const targetSheet = ref.sheet !== undefined
      ? document.sheets.find(s => sameSheet(s.name, ref.sheet!))
      : sheetById(document, defaultSheetId);
    requireDocument(targetSheet, 'Sparkline data range refers to a missing worksheet.');
    const box = referenceBox(ref);
    const prefix = targetSheet.id === defaultSheetId ? '' : quoteSheet(targetSheet.name);
    return {
      sheetId: targetSheet.id,
      prefix,
      row: box.top,
      column: box.left,
      rows: box.bottom - box.top + 1,
      columns: box.right - box.left + 1,
      isName: false,
    };
  }
  if (expr.kind === 'name') {
    const key = ordinalNameKey(expr.name);
    const entry = document.names.find(n => !n.area.invalid && ordinalNameKey(n.name) === key);
    requireDocument(entry, 'Sparkline data range name does not exist.');
    const targetSheet = sheetById(document, entry.area.sheetId);
    const prefix = targetSheet.id === defaultSheetId ? '' : quoteSheet(targetSheet.name);
    return {
      sheetId: targetSheet.id,
      prefix,
      row: entry.area.row,
      column: entry.area.column,
      rows: entry.area.rows,
      columns: entry.area.columns,
      isName: true,
    };
  }
  throw new Error('Enter a valid A1 cell or range reference for the sparkline data.');
}

/**
 * Validates and pairs a `dataRangeFormula` against a 1D (or 1x1) `locationExtent` on `defaultSheetId`.
 * Supports splitting 2D data blocks by rows (for vertical locations) or by columns (for horizontal locations).
 */
export function pairSparklineDataAndLocations(
  document: WorkbookDocument,
  defaultSheetId: DocumentId,
  dataRangeFormula: string,
  locationExtent: CellExtent,
): readonly SparklineItem[] {
  validateExtent(locationExtent);
  sheetById(document, defaultSheetId);
  requireDocument(locationExtent.rows === 1 || locationExtent.columns === 1,
    'Sparkline location range must be a single row or a single column.');
  const count = Math.max(locationExtent.rows, locationExtent.columns);
  requireDocument(count <= sparklineLimits.itemsPerGroup,
    `A sparkline group may contain at most ${sparklineLimits.itemsPerGroup} sparklines.`);

  const target = resolveDataTarget(document, defaultSheetId, dataRangeFormula);
  const normalized = normalizeSparklineFormula(dataRangeFormula);

  if (count === 1) {
    return [{
      location: { row: locationExtent.row, column: locationExtent.column },
      formula: target.isName ? normalized : formatRangeRef(
        target.prefix,
        target.row,
        target.column,
        target.row + target.rows - 1,
        target.column + target.columns - 1,
      ),
    }];
  }

  const verticalLocations = locationExtent.rows > 1;
  const splitByRows = verticalLocations
    ? target.rows === count
    : target.columns !== count && target.rows === count;
  const splitByCols = verticalLocations
    ? target.rows !== count && target.columns === count
    : target.columns === count;

  requireDocument(splitByRows || splitByCols,
    'Location range and data range must have matching row or column counts.');

  const items: SparklineItem[] = [];
  for (let i = 0; i < count; i++) {
    const location: Coordinate = verticalLocations
      ? { row: locationExtent.row + i, column: locationExtent.column }
      : { row: locationExtent.row, column: locationExtent.column + i };
    const formula = splitByRows
      ? formatRangeRef(
        target.prefix,
        target.row + i,
        target.column,
        target.row + i,
        target.column + target.columns - 1,
      )
      : formatRangeRef(
        target.prefix,
        target.row,
        target.column + i,
        target.row + target.rows - 1,
        target.column + i,
      );
    items.push({ location, formula });
  }
  return items;
}

function itemExtents(items: readonly SparklineItem[]): readonly CellExtent[] {
  return items.map(item => ({ row: item.location.row, column: item.location.column, rows: 1, columns: 1 }));
}

function cleanPatch<T extends object>(base: T, patch: ClearablePatch<T>): T {
  const merged: Record<string, unknown> = { ...(base as Record<string, unknown>) };
  for (const [key, value] of Object.entries(patch)) {
    if (value === undefined) {
      delete merged[key];
    } else {
      merged[key] = value;
    }
  }
  return merged as T;
}

export function createSparklineGroup(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  input: SparklineGroupInput,
  makeId: IdFactory,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const normalizedItems = input.sparklines.map(item => ({
    location: item.location,
    formula: normalizeSparklineFormula(item.formula),
  }));
  const cleaned = removeSparklinesInExtents(sheet.sparklineGroups, itemExtents(normalizedItems)) ?? [];
  const created: SparklineGroup = {
    ...input,
    id: makeId(),
    sparklines: normalizedItems,
  };
  return {
    kind: 'structure',
    label: 'Insert Sparkline',
    document: replaceSheetSparklineGroups(basis.document, sheetId, [...cleaned, created]),
  };
}

export function updateSparklineGroup(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  groupId: DocumentId,
  patch: SparklineGroupPatch,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.sparklineGroups ?? [];
  const index = existing.findIndex(g => g.id === groupId);
  requireDocument(index >= 0, 'The sparkline group no longer exists.');
  const updated = existing.map((group, idx) => {
    if (idx !== index) return group;
    const normalizedPatch: SparklineGroupPatch = patch.dateAxisRange !== undefined
      ? { ...patch, dateAxisRange: normalizeSparklineFormula(patch.dateAxisRange) }
      : patch;
    return cleanPatch<SparklineGroup>(group, normalizedPatch);
  });
  return {
    kind: 'structure',
    label: 'Update Sparkline',
    document: replaceSheetSparklineGroups(basis.document, sheetId, updated),
  };
}

export function editSparklineGroupData(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  groupId: DocumentId,
  dataRangeFormula: string,
  locationExtent: CellExtent,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.sparklineGroups ?? [];
  const targetGroup = existing.find(g => g.id === groupId);
  requireDocument(targetGroup, 'The sparkline group no longer exists.');
  const nextItems = pairSparklineDataAndLocations(basis.document, sheetId, dataRangeFormula, locationExtent);
  const occupiedExtents = itemExtents(nextItems);
  const nextGroups: SparklineGroup[] = [];
  for (const group of existing) {
    if (group.id === groupId) {
      nextGroups.push({ ...group, sparklines: nextItems });
      continue;
    }
    const kept = group.sparklines.filter(item => !occupiedExtents.some(ext => extentContainsPoint(ext, item.location)));
    if (kept.length > 0) {
      nextGroups.push(kept.length === group.sparklines.length ? group : { ...group, sparklines: kept });
    }
  }
  return {
    kind: 'structure',
    label: 'Edit Sparkline Data',
    document: replaceSheetSparklineGroups(basis.document, sheetId, nextGroups),
  };
}

export function editSingleSparklineData(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  location: Coordinate,
  dataRangeFormula: string,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const found = findSparklineAt(sheet, location);
  requireDocument(found, 'No sparkline exists at the selected cell.');
  const target = resolveDataTarget(basis.document, sheetId, dataRangeFormula);
  const formula = target.isName
    ? normalizeSparklineFormula(dataRangeFormula)
    : formatRangeRef(
      target.prefix,
      target.row,
      target.column,
      target.row + target.rows - 1,
      target.column + target.columns - 1,
    );
  const nextGroups = (sheet.sparklineGroups ?? []).map(group => {
    if (group.id !== found.group.id) return group;
    const sparklines = group.sparklines.map((item, idx) =>
      idx === found.index ? { ...item, formula } : item,
    );
    return { ...group, sparklines };
  });
  return {
    kind: 'structure',
    label: 'Edit Sparkline Data',
    document: replaceSheetSparklineGroups(basis.document, sheetId, nextGroups),
  };
}

export function groupSparklines(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  extents: readonly CellExtent[],
  makeId: IdFactory,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.sparklineGroups ?? [];
  const selectedItems: SparklineItem[] = [];
  let templateGroup: SparklineGroup | undefined;
  const remainingGroups: SparklineGroup[] = [];

  for (const group of existing) {
    const kept: SparklineItem[] = [];
    for (const item of group.sparklines) {
      if (extents.some(ext => extentContainsPoint(ext, item.location))) {
        if (!templateGroup) templateGroup = group;
        selectedItems.push(item);
      } else {
        kept.push(item);
      }
    }
    if (kept.length > 0) {
      remainingGroups.push(kept.length === group.sparklines.length ? group : { ...group, sparklines: kept });
    }
  }

  requireDocument(templateGroup && selectedItems.length >= 1, 'Select cells containing sparklines to group.');
  const grouped: SparklineGroup = {
    ...templateGroup,
    id: makeId(),
    sparklines: selectedItems,
  };
  return {
    kind: 'structure',
    label: 'Group Sparklines',
    document: replaceSheetSparklineGroups(basis.document, sheetId, [...remainingGroups, grouped]),
  };
}

export function ungroupSparklines(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  extents: readonly CellExtent[],
  makeId: IdFactory,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.sparklineGroups ?? [];
  const nextGroups: SparklineGroup[] = [];
  let anyChanged = false;

  for (const group of existing) {
    const hasHit = group.sparklines.some(item => extents.some(ext => extentContainsPoint(ext, item.location)));
    if (!hasHit || group.sparklines.length <= 1) {
      nextGroups.push(group);
      continue;
    }
    const kept: SparklineItem[] = [];
    const split: SparklineGroup[] = [];
    for (const item of group.sparklines) {
      if (extents.some(ext => extentContainsPoint(ext, item.location))) {
        split.push({ ...group, id: makeId(), sparklines: [item] });
      } else {
        kept.push(item);
      }
    }
    anyChanged = true;
    if (kept.length > 0) {
      nextGroups.push({ ...group, sparklines: kept });
      nextGroups.push(...split);
    } else {
      // Reuse the original group ID on the first ungrouped item when the entire group splits.
      const [first, ...rest] = split;
      nextGroups.push({ ...first!, id: group.id }, ...rest);
    }
  }

  requireDocument(anyChanged, 'Select grouped sparklines to ungroup.');
  return {
    kind: 'structure',
    label: 'Ungroup Sparklines',
    document: replaceSheetSparklineGroups(basis.document, sheetId, nextGroups),
  };
}

export function clearSparklines(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  extents: readonly CellExtent[],
  scope: 'selected' | 'groups',
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.sparklineGroups;
  if (!existing || existing.length === 0) {
    return { kind: 'structure', label: 'Clear Sparklines', document: basis.document };
  }
  const next = scope === 'selected'
    ? removeSparklinesInExtents(existing, extents)
    : existing.filter(group => !group.sparklines.some(item => extents.some(ext => extentContainsPoint(ext, item.location))));
  return {
    kind: 'structure',
    label: scope === 'groups' ? 'Clear Sparkline Groups' : 'Clear Sparklines',
    document: replaceSheetSparklineGroups(basis.document, sheetId, next),
  };
}
