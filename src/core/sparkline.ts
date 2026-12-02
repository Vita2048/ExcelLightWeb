import type { AxisEdit } from './axis-edit';
import { axisLimit, shiftIndex } from './axis-edit';
import {
  rewriteSheetReferences, shiftReferences,
} from './formula-references';
import {
  type CellExtent, type Coordinate, type DocumentId, type IdFactory, type SheetDocument,
} from './workbook';

export const sparklineLimits = Object.freeze({
  groupsPerSheet: 2000,
  itemsPerGroup: 10_000,
  minLineWeight: 0.25,
  maxLineWeight: 6,
});

export const sparklineTypes = Object.freeze(['line', 'column', 'stacked'] as const);
export type SparklineType = typeof sparklineTypes[number];

export const sparklineEmptyCellModes = Object.freeze(['gap', 'zero', 'span'] as const);
export type SparklineEmptyCellMode = typeof sparklineEmptyCellModes[number];

export const sparklineAxisScaleTypes = Object.freeze(['individual', 'group', 'custom'] as const);
export type SparklineAxisScaleType = typeof sparklineAxisScaleTypes[number];

export const sparklineColorKeys = Object.freeze([
  'series',
  'negative',
  'axis',
  'markers',
  'first',
  'last',
  'high',
  'low',
] as const);
export type SparklineColorKey = typeof sparklineColorKeys[number];

export interface SparklineColors {
  readonly series?: string;
  readonly negative?: string;
  readonly axis?: string;
  readonly markers?: string;
  readonly first?: string;
  readonly last?: string;
  readonly high?: string;
  readonly low?: string;
}

export interface SparklineItem {
  readonly location: Coordinate;
  readonly formula: string;
}

export interface SparklineGroup {
  readonly id: DocumentId;
  readonly type: SparklineType;
  readonly sparklines: readonly SparklineItem[];
  readonly stylePreset?: string;
  readonly lineWeight?: number;
  readonly displayEmptyCellsAs?: SparklineEmptyCellMode;
  readonly displayHidden?: boolean;
  readonly rightToLeft?: boolean;
  readonly displayXAxis?: boolean;
  readonly markers?: boolean;
  readonly high?: boolean;
  readonly low?: boolean;
  readonly first?: boolean;
  readonly last?: boolean;
  readonly negative?: boolean;
  readonly dateAxis?: boolean;
  readonly dateAxisRange?: string;
  readonly minAxisType?: SparklineAxisScaleType;
  readonly maxAxisType?: SparklineAxisScaleType;
  readonly manualMin?: number;
  readonly manualMax?: number;
  readonly colors?: SparklineColors;
}

/** Trims whitespace and strips a single leading `=` from a sparkline range expression. */
export function normalizeSparklineFormula(raw: string): string {
  const trimmed = raw.trim();
  return trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;
}

/** Rewrites cell/sheet/table references inside a sparkline formula expression. */
export function rewriteSparklineFormula(
  formula: string,
  rewrite: (source: string) => string,
): string {
  const trimmed = normalizeSparklineFormula(formula);
  if (!trimmed) return formula;
  const prefixed = `=${trimmed}`;
  const rewritten = rewrite(prefixed);
  if (rewritten === prefixed) return formula;
  return rewritten.startsWith('=') ? rewritten.slice(1) : rewritten;
}

/** Rewrites all item data formulas and optional `dateAxisRange` in a sparkline group. */
export function rewriteSparklineGroupFormulas(
  group: SparklineGroup,
  rewrite: (source: string) => string,
): SparklineGroup {
  let itemsChanged = false;
  const sparklines = group.sparklines.map(item => {
    const formula = rewriteSparklineFormula(item.formula, rewrite);
    if (formula !== item.formula) {
      itemsChanged = true;
      return { ...item, formula };
    }
    return item;
  });
  const dateAxisRange = group.dateAxisRange !== undefined
    ? rewriteSparklineFormula(group.dateAxisRange, rewrite)
    : undefined;
  const dateChanged = dateAxisRange !== group.dateAxisRange;
  if (!itemsChanged && !dateChanged) return group;
  return {
    ...group,
    ...(itemsChanged ? { sparklines } : {}),
    ...(dateChanged && dateAxisRange !== undefined ? { dateAxisRange } : {}),
  };
}

/** Returns a sheet snapshot with `sparklineGroups` updated (omitted when empty). */
export function withSparklineGroups(
  sheet: SheetDocument,
  groups: readonly SparklineGroup[] | undefined,
): SheetDocument {
  if (groups === sheet.sparklineGroups) return sheet;
  const { sparklineGroups: _prev, ...rest } = sheet;
  return groups && groups.length > 0 ? { ...rest, sparklineGroups: groups } : rest;
}

export interface FoundSparkline {
  readonly group: SparklineGroup;
  readonly item: SparklineItem;
  readonly index: number;
}

/** Finds the sparkline located at `point`, if any. */
export function findSparklineAt(
  sheet: SheetDocument,
  point: Coordinate,
): FoundSparkline | undefined {
  const groups = sheet.sparklineGroups;
  if (!groups || groups.length === 0) return undefined;
  for (const group of groups) {
    for (let i = 0; i < group.sparklines.length; i++) {
      const item = group.sparklines[i]!;
      if (item.location.row === point.row && item.location.column === point.column) {
        return { group, item, index: i };
      }
    }
  }
  return undefined;
}

export function extentContainsPoint(extent: CellExtent, point: Coordinate): boolean {
  return point.row >= extent.row && point.row < extent.row + extent.rows &&
    point.column >= extent.column && point.column < extent.column + extent.columns;
}

/** Removes sparkline items whose locations fall inside any of `extents`, dropping empty groups. */
export function removeSparklinesInExtents(
  groups: readonly SparklineGroup[] | undefined,
  extents: readonly CellExtent[],
): readonly SparklineGroup[] | undefined {
  if (!groups || groups.length === 0 || extents.length === 0) return groups;
  let changed = false;
  const next: SparklineGroup[] = [];
  for (const group of groups) {
    const kept = group.sparklines.filter(item => !extents.some(ext => extentContainsPoint(ext, item.location)));
    if (kept.length !== group.sparklines.length) {
      changed = true;
      if (kept.length > 0) {
        next.push({ ...group, sparklines: kept });
      }
    } else {
      next.push(group);
    }
  }
  return changed ? (next.length > 0 ? next : undefined) : groups;
}

function locationInEditLane(location: Coordinate, edit: AxisEdit): boolean {
  if (!edit.lane) return true;
  const cross = edit.axis === 'row' ? location.column : location.row;
  return cross >= edit.lane[0] && cross <= edit.lane[1];
}

/** Shifts sparkline locations (on `isSameSheet`) and rewrites source/date formulas on row/column edits. */
export function shiftSparklineGroups(
  groups: readonly SparklineGroup[] | undefined,
  groupSheetName: string,
  editedSheetName: string,
  isSameSheet: boolean,
  edit: AxisEdit,
  sheetOrder?: readonly string[],
): readonly SparklineGroup[] | undefined {
  if (!groups || groups.length === 0) return groups;
  const limit = axisLimit(edit.axis);
  let changed = false;
  const nextGroups: SparklineGroup[] = [];
  for (const group of groups) {
    let itemsChanged = false;
    const nextItems: SparklineItem[] = [];
    for (const item of group.sparklines) {
      let location = item.location;
      if (isSameSheet && locationInEditLane(location, edit)) {
        const shifted = shiftIndex(edit, location[edit.axis]);
        if (shifted === undefined || shifted > limit) {
          itemsChanged = true;
          changed = true;
          continue;
        }
        if (shifted !== location[edit.axis]) {
          location = { ...location, [edit.axis]: shifted };
          itemsChanged = true;
          changed = true;
        }
      }
      const formula = rewriteSparklineFormula(
        item.formula,
        source => shiftReferences(source, groupSheetName, editedSheetName, edit, sheetOrder),
      );
      if (formula !== item.formula) {
        itemsChanged = true;
        changed = true;
      }
      nextItems.push(location === item.location && formula === item.formula ? item : { location, formula });
    }
    if (nextItems.length === 0) {
      changed = true;
      continue;
    }
    const dateAxisRange = group.dateAxisRange !== undefined
      ? rewriteSparklineFormula(
        group.dateAxisRange,
        source => shiftReferences(source, groupSheetName, editedSheetName, edit, sheetOrder),
      )
      : undefined;
    const dateChanged = dateAxisRange !== group.dateAxisRange;
    if (dateChanged) changed = true;
    nextGroups.push(
      itemsChanged || dateChanged
        ? {
            ...group,
            ...(itemsChanged ? { sparklines: nextItems } : {}),
            ...(dateChanged && dateAxisRange !== undefined ? { dateAxisRange } : {}),
          }
        : group,
    );
  }
  return changed ? (nextGroups.length > 0 ? nextGroups : undefined) : groups;
}

/** Rewrites sparkline source and date-axis formulas when a worksheet is renamed or deleted. */
export function rewriteSparklineGroupsForSheetChange(
  groups: readonly SparklineGroup[] | undefined,
  targetSheetName: string,
  replacementSheetName?: string,
  sheetOrder?: readonly string[],
): readonly SparklineGroup[] | undefined {
  if (!groups || groups.length === 0) return groups;
  let changed = false;
  const next = groups.map(group => {
    const rewritten = rewriteSparklineGroupFormulas(
      group,
      source => rewriteSheetReferences(source, targetSheetName, replacementSheetName, sheetOrder),
    );
    if (rewritten !== group) changed = true;
    return rewritten;
  });
  return changed ? next : groups;
}

/** Clones sparkline groups when duplicating a worksheet, assigning fresh IDs and rewriting self-sheet references. */
export function cloneSparklineGroupsForSheetCopy(
  groups: readonly SparklineGroup[] | undefined,
  sourceSheetName: string,
  copySheetName: string,
  makeId: IdFactory,
): readonly SparklineGroup[] | undefined {
  if (!groups || groups.length === 0) return undefined;
  return groups.map(group => {
    const rewritten = rewriteSparklineGroupFormulas(
      group,
      source => rewriteSheetReferences(source, sourceSheetName, copySheetName),
    );
    return { ...rewritten, id: makeId() };
  });
}
