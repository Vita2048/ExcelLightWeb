import {
  cellKey, findCell, isCoordinate, ownDto,
  type AxisDimension, type CellDocument, type CellReference, type DocumentId, type SheetDocument, type WorkbookDocument,
} from './workbook';
import { requireDocument } from './workbook-validation';

export function equalDto(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (left === null || right === null || typeof left !== 'object' || typeof right !== 'object' ||
      Array.isArray(left) !== Array.isArray(right)) return false;
  const keys = Object.keys(left);
  return keys.length === Object.keys(right).length &&
    keys.every(key => Object.hasOwn(right, key) && equalDto(
      (left as Record<string, unknown>)[key], (right as Record<string, unknown>)[key],
    ));
}

function withoutCaches(cell: CellDocument): Omit<CellDocument, 'cache' | 'spillExtent'> {
  const { cache: _cache, spillExtent: _spillExtent, ...rest } = cell;
  if (rest.spillKind === 'formula') {
    const { spillOwner: _owner, spillKind: _kind, content: _content, ...styled } = rest;
    return { ...styled, content: { kind: 'blank' } };
  }
  return rest;
}

function isAuthoredCell(cell: CellDocument): boolean {
  return cell.spillKind !== 'formula' || cell.style !== undefined;
}

export function sameAuthoredCell(left: CellDocument, right: CellDocument): boolean {
  return left === right || equalDto(withoutCaches(left), withoutCaches(right));
}

export function sameAuthoredWorkbook(left: WorkbookDocument, right: WorkbookDocument): boolean {
  if (left === right) return true;
  if (left.id !== right.id || left.formatVersion !== right.formatVersion || left.dateSystem !== right.dateSystem ||
      !equalDto(left.names, right.names) || !equalDto(left.pivots ?? [], right.pivots ?? []) ||
      !equalDto(left.slicers ?? [], right.slicers ?? []) ||
      !equalDto(left.timelines ?? [], right.timelines ?? []) ||
      !equalDto(left.charts ?? [], right.charts ?? []) ||
      !equalDto(left.media ?? [], right.media ?? []) ||
      !equalDto(left.drawings ?? [], right.drawings ?? []) ||
      !equalDto(left.protection, right.protection) ||
      !equalDto(left.theme, right.theme) ||
      !equalDto(left.customTableStyles ?? [], right.customTableStyles ?? []) ||
      !equalDto(left.customCellStyles ?? [], right.customCellStyles ?? []) ||
      !equalDto(left.customSlicerStyles ?? [], right.customSlicerStyles ?? []) ||
      !equalDto(left.customTimelineStyles ?? [], right.customTimelineStyles ?? []) ||
      left.defaultTableStyle !== right.defaultTableStyle ||
      left.defaultSlicerStyle !== right.defaultSlicerStyle ||
      left.defaultTimelineStyle !== right.defaultTimelineStyle ||
      !equalDto(left.defaultShapeStyle, right.defaultShapeStyle) ||
      left.defaultFontFamily !== right.defaultFontFamily ||
      left.defaultFontSize !== right.defaultFontSize ||
      left.calculationMode !== right.calculationMode ||
      left.sheets.length !== right.sheets.length) return false;
  return left.sheets.every((sheet, index) => {
    const other = right.sheets[index]!;
    if (sheet === other) return true;
    const leftCells = sheet.cells.filter(isAuthoredCell);
    const rightCells = other.cells.filter(isAuthoredCell);
    if (!equalDto(sheetState(sheet), sheetState(other)) || leftCells.length !== rightCells.length) return false;
    return leftCells.every(cell => {
      const match = findCell(other, cell);
      return match !== undefined && isAuthoredCell(match) && sameAuthoredCell(cell, match);
    });
  });
}

function sheetState({ cells: _cells, rows, columns, merges, filter, conditionalFormats, sparklineGroups, dataValidations, comments, hyperlinks, inkStrokes, protectedRanges, scenarios, scenarioCurrent, scenarioShow, ...state }: SheetDocument): unknown {
  return {
    ...state,
    rows: [...rows].sort((a, b) => a.index - b.index),
    columns: [...columns].sort((a, b) => a.index - b.index),
    merges: [...merges].sort((a, b) => cellKey(a) - cellKey(b)),
    filter: filter && { ...filter, criteria: [...filter.criteria].sort((a, b) => a.column - b.column) },
    ...(conditionalFormats?.length ? { conditionalFormats } : {}),
    ...(sparklineGroups?.length ? { sparklineGroups } : {}),
    ...(dataValidations?.length ? { dataValidations } : {}),
    ...(comments?.length ? { comments: [...comments].sort((a, b) => cellKey(a) - cellKey(b)) } : {}),
    ...(hyperlinks?.length ? { hyperlinks: [...hyperlinks].sort((a, b) => cellKey(a) - cellKey(b)) } : {}),
    ...(inkStrokes?.length ? { inkStrokes } : {}),
    ...(protectedRanges?.length ? { protectedRanges } : {}),
    ...(scenarios?.length ? { scenarios } : {}),
    ...(scenarioCurrent !== undefined ? { scenarioCurrent } : {}),
    ...(scenarioShow !== undefined ? { scenarioShow } : {}),
  };
}

function exactSheetState({ cells: _cells, ...state }: SheetDocument): unknown {
  return state;
}

export interface CellChange {
  readonly target: CellReference;
  readonly before?: CellDocument;
  readonly after?: CellDocument;
  readonly beforeIndex?: number;
  readonly afterIndex?: number;
}
export interface DimensionChange {
  readonly index: number;
  readonly before?: AxisDimension;
  readonly after?: AxisDimension;
}
/**
 * Compact record of sheet-level (non-cell) edits such as row/column size, visibility and axis styles. Only the
 * changed dimension records are retained, so resizing one column of a sheet with 16,384 styled columns does not
 * copy the whole workbook into the undo history.
 */
export interface SheetPatch {
  readonly sheetId: DocumentId;
  readonly rows: readonly DimensionChange[];
  readonly columns: readonly DimensionChange[];
  readonly beforeOther?: unknown;
  readonly afterOther?: unknown;
}
type WorkbookMetaKey =
  | 'names' | 'pivots' | 'slicers' | 'timelines' | 'charts' | 'media' | 'drawings'
  | 'protection' | 'theme' | 'customTableStyles' | 'customCellStyles' | 'customSlicerStyles' | 'customTimelineStyles'
  | 'defaultTableStyle' | 'defaultSlicerStyle' | 'defaultTimelineStyle' | 'defaultShapeStyle' | 'defaultFontFamily' | 'defaultFontSize' | 'calculationMode';

const workbookMetaKeys: readonly WorkbookMetaKey[] = [
  'names', 'pivots', 'slicers', 'timelines', 'charts', 'media', 'drawings',
  'protection', 'theme', 'customTableStyles', 'customCellStyles', 'customSlicerStyles', 'customTimelineStyles',
  'defaultTableStyle', 'defaultSlicerStyle', 'defaultTimelineStyle', 'defaultShapeStyle', 'defaultFontFamily', 'defaultFontSize', 'calculationMode',
];

export interface WorkbookMetaChange {
  readonly key: WorkbookMetaKey;
  readonly before?: unknown;
  readonly after?: unknown;
}

export type WorkbookDelta =
  | { readonly kind: 'cells'; readonly changes: readonly CellChange[] }
  | { readonly kind: 'sheets'; readonly patches: readonly SheetPatch[] }
  | {
      readonly kind: 'workbook';
      readonly meta: readonly WorkbookMetaChange[];
      readonly patches: readonly SheetPatch[];
      readonly changes: readonly CellChange[];
    }
  | { readonly kind: 'structure'; readonly before: WorkbookDocument; readonly after: WorkbookDocument };

function dimensionChanges(before: readonly AxisDimension[], after: readonly AxisDimension[]): DimensionChange[] {
  const previous = new Map(before.map(item => [item.index, item]));
  const next = new Map(after.map(item => [item.index, item]));
  const changes: DimensionChange[] = [];
  for (const [index, item] of previous) {
    const other = next.get(index);
    if (other === undefined) changes.push({ index, before: item });
    else if (!equalDto(item, other)) changes.push({ index, before: item, after: other });
  }
  for (const [index, item] of next) if (!previous.has(index)) changes.push({ index, after: item });
  return changes;
}

function otherSheetState({ cells: _cells, rows: _rows, columns: _columns, ...state }: SheetDocument): unknown {
  return state;
}

function applyDimensionChanges(
  items: readonly AxisDimension[], changes: readonly DimensionChange[], forward: boolean,
): readonly AxisDimension[] {
  if (changes.length === 0) return items;
  const map = new Map(items.map(item => [item.index, item]));
  for (const change of changes) {
    const target = forward ? change.after : change.before;
    if (target === undefined) map.delete(change.index);
    else map.set(change.index, target);
  }
  return [...map.values()].sort((a, b) => a.index - b.index);
}

function applySheetPatches(
  document: WorkbookDocument, patches: readonly SheetPatch[], forward: boolean,
): WorkbookDocument {
  const byId = new Map(patches.map(patch => [patch.sheetId, patch]));
  requireDocument(byId.size === patches.length && patches.every(patch => document.sheets.some(sheet => sheet.id === patch.sheetId)),
    'Sheet delta refers to a missing sheet.');
  const sheets = document.sheets.map(sheet => {
    const patch = byId.get(sheet.id);
    if (!patch) return sheet;
    const other = (forward ? patch.afterOther : patch.beforeOther) as Partial<SheetDocument> | undefined;
    const rows = applyDimensionChanges(sheet.rows, patch.rows, forward);
    const columns = applyDimensionChanges(sheet.columns, patch.columns, forward);
    // Replace the whole non-cell sheet state rather than merging it, so properties removed by the edit (such as a
    // cleared filter) are actually deleted instead of surviving from the current document.
    const base = other !== undefined ? other : otherSheetState(sheet) as Partial<SheetDocument>;
    return {
      ...base, cells: sheet.cells, rows, columns,
    } as SheetDocument;
  });
  return ownDto({ ...document, sheets });
}

/** Returns a compact sheet-state delta when only non-cell sheet state differs, else undefined. */
function diffSheetStates(before: WorkbookDocument, after: WorkbookDocument): WorkbookDelta | undefined {
  const patches: SheetPatch[] = [];
  for (let i = 0; i < before.sheets.length; i++) {
    const sheet = before.sheets[i]!;
    const other = after.sheets[i]!;
    if (sheet.id !== other.id) return undefined;
    if (sheet === other) continue;
    if (sheet.cells !== other.cells && !equalDto(sheet.cells, other.cells)) return undefined;
    const beforeOther = otherSheetState(sheet);
    const afterOther = otherSheetState(other);
    const rows = dimensionChanges(sheet.rows, other.rows);
    const columns = dimensionChanges(sheet.columns, other.columns);
    const otherChanged = !equalDto(beforeOther, afterOther);
    if (rows.length === 0 && columns.length === 0 && !otherChanged) continue;
    patches.push({
      sheetId: sheet.id, rows, columns,
      ...(otherChanged && { beforeOther, afterOther }),
    });
  }
  return ownDto({ kind: 'sheets', patches });
}

export function applyCellChanges(document: WorkbookDocument, changes: readonly CellChange[]): WorkbookDocument {
  if (changes.length === 0) return document;
  const groups = new Map<string, Map<number, CellChange>>();
  for (const change of changes) {
    requireDocument(!change.target.invalid && isCoordinate(change.target) &&
      (!change.after || change.after.row === change.target.row && change.after.column === change.target.column),
      'Invalid coordinate in cell delta.');
    const { sheetId } = change.target;
    let group = groups.get(sheetId);
    if (!group) groups.set(sheetId, group = new Map());
    const key = cellKey(change.target);
    requireDocument(!group.has(key), 'Duplicate cell delta target.');
    group.set(key, change);
  }
  const sheets = document.sheets.map(sheet => {
    const group = groups.get(sheet.id);
    if (!group) return sheet;
    groups.delete(sheet.id);
    const remainder: CellDocument[] = [];
    const positioned: CellChange[] = [];
    for (const cell of sheet.cells) {
      const change = group.get(cellKey(cell));
      if (!change) remainder.push(cell);
      else {
        group.delete(cellKey(cell));
        if (change.afterIndex !== undefined) positioned.push(change);
        else if (change.after) remainder.push(change.after);
      }
    }
    for (const change of group.values()) {
      if (change.afterIndex !== undefined) positioned.push(change);
      else if (change.after) remainder.push(change.after);
    }
    const cells = new Array<CellDocument>(remainder.length + positioned.length);
    const overflow: CellDocument[] = [];
    for (const change of positioned) {
      const index = change.afterIndex!;
      requireDocument(Number.isInteger(index) && index >= 0 && change.after,
        'Invalid cell position in delta.');
      if (index < cells.length && !cells[index]) cells[index] = change.after;
      else overflow.push(change.after);
    }
    let next = 0;
    let nextOverflow = 0;
    for (let i = 0; i < cells.length; i++) {
      if (cells[i]) continue;
      cells[i] = next < remainder.length ? remainder[next++]! : overflow[nextOverflow++]!;
    }
    return { ...sheet, cells };
  });
  requireDocument(groups.size === 0, 'Cell delta refers to a missing sheet.');
  return ownDto({ ...document, sheets });
}

export function applyDelta(document: WorkbookDocument, delta: WorkbookDelta): WorkbookDocument {
  if (delta.kind === 'structure') return delta.after;
  if (delta.kind === 'sheets') return applySheetPatches(document, delta.patches, true);
  if (delta.kind === 'workbook') {
    const withPatches = delta.patches.length > 0 ? applySheetPatches(document, delta.patches, true) : document;
    const withCells = delta.changes.length > 0 ? applyCellChanges(withPatches, delta.changes) : withPatches;
    const next = { ...withCells } as Record<string, unknown>;
    for (const entry of delta.meta) {
      if (entry.after === undefined) delete next[entry.key];
      else next[entry.key] = entry.after;
    }
    return ownDto(next as unknown as WorkbookDocument);
  }
  return applyCellChanges(document, delta.changes);
}

export function invertDelta(delta: WorkbookDelta): WorkbookDelta {
  if (delta.kind === 'structure') return ownDto({ kind: 'structure', before: delta.after, after: delta.before });
  if (delta.kind === 'workbook') {
    return ownDto({
      kind: 'workbook',
      meta: delta.meta.map(({ key, before, after }) => ({
        key,
        ...(after !== undefined ? { before: after } : {}),
        ...(before !== undefined ? { after: before } : {}),
      })),
      patches: delta.patches.map(patch => ({
        sheetId: patch.sheetId,
        rows: patch.rows.map(({ index, before, after }) => ({
          index, ...(after && { before: after }), ...(before && { after: before }),
        })),
        columns: patch.columns.map(({ index, before, after }) => ({
          index, ...(after && { before: after }), ...(before && { after: before }),
        })),
        ...(patch.afterOther !== undefined && { beforeOther: patch.afterOther }),
        ...(patch.beforeOther !== undefined && { afterOther: patch.beforeOther }),
      })),
      changes: delta.changes.map(({ target, before, after, beforeIndex, afterIndex }) => ({
        target, ...(after && { before: after }), ...(afterIndex !== undefined && { beforeIndex: afterIndex }),
        ...(before && { after: before }), ...(beforeIndex !== undefined && { afterIndex: beforeIndex }),
      })),
    });
  }
  if (delta.kind === 'sheets') {
    return ownDto({
      kind: 'sheets',
      patches: delta.patches.map(patch => ({
        sheetId: patch.sheetId,
        rows: patch.rows.map(({ index, before, after }) => ({
          index, ...(after && { before: after }), ...(before && { after: before }),
        })),
        columns: patch.columns.map(({ index, before, after }) => ({
          index, ...(after && { before: after }), ...(before && { after: before }),
        })),
        ...(patch.afterOther !== undefined && { beforeOther: patch.afterOther }),
        ...(patch.beforeOther !== undefined && { afterOther: patch.beforeOther }),
      })),
    });
  }
  return ownDto({
    kind: 'cells',
    changes: delta.changes.map(({ target, before, after, beforeIndex, afterIndex }) => ({
      target, ...(after && { before: after }), ...(afterIndex !== undefined && { beforeIndex: afterIndex }),
      ...(before && { after: before }), ...(beforeIndex !== undefined && { afterIndex: beforeIndex }),
    })),
  });
}

export function diffWorkbook(before: WorkbookDocument, after: WorkbookDocument): WorkbookDelta {
  if (before.id === after.id && before.dateSystem === after.dateSystem && before.formatVersion === after.formatVersion &&
      before.sheets.length === after.sheets.length &&
      before.sheets.every((s, i) => s.id === after.sheets[i]!.id)) {
    const meta: WorkbookMetaChange[] = [];
    for (const key of workbookMetaKeys) {
      const bVal = before[key];
      const aVal = after[key];
      if (!equalDto(bVal, aVal)) {
        meta.push({
          key,
          ...(bVal !== undefined ? { before: bVal } : {}),
          ...(aVal !== undefined ? { after: aVal } : {}),
        });
      }
    }
    if (meta.length > 0) {
      const patches: SheetPatch[] = [];
      for (let i = 0; i < before.sheets.length; i++) {
        const sheet = before.sheets[i]!;
        const other = after.sheets[i]!;
        if (sheet === other) continue;
        const beforeOther = otherSheetState(sheet);
        const afterOther = otherSheetState(other);
        const rows = dimensionChanges(sheet.rows, other.rows);
        const columns = dimensionChanges(sheet.columns, other.columns);
        const otherChanged = !equalDto(beforeOther, afterOther);
        if (rows.length === 0 && columns.length === 0 && !otherChanged) continue;
        patches.push({
          sheetId: sheet.id, rows, columns,
          ...(otherChanged && { beforeOther, afterOther }),
        });
      }
      const changes: CellChange[] = [];
      before.sheets.forEach((sheet, i) => {
        const other = after.sheets[i]!;
        if (sheet.cells === other.cells) return;
        const nextIndexes = new Map(other.cells.map((cell, index) => [cellKey(cell), index]));
        const oldKeys = new Set<number>();
        let previous = -1;
        let reordered = false;
        const changed = new Set<number>();
        sheet.cells.forEach((cell, index) => {
          const key = cellKey(cell);
          oldKeys.add(key);
          const afterIndex = nextIndexes.get(key);
          const next = afterIndex === undefined ? undefined : other.cells[afterIndex]!;
          if (!equalDto(cell, next)) {
            changed.add(key);
            changes.push({
              target: { sheetId: sheet.id, row: cell.row, column: cell.column },
              before: cell, beforeIndex: index, ...(next && { after: next, afterIndex: afterIndex! }),
            });
          } else {
            reordered ||= afterIndex! < previous;
            previous = afterIndex!;
          }
        });
        if (reordered) sheet.cells.forEach((cell, index) => {
          const key = cellKey(cell);
          if (changed.has(key)) return;
          const afterIndex = nextIndexes.get(key)!;
          changes.push({
            target: { sheetId: sheet.id, row: cell.row, column: cell.column },
            before: cell, beforeIndex: index, after: other.cells[afterIndex]!, afterIndex,
          });
        });
        other.cells.forEach((cell, index) => {
          if (!oldKeys.has(cellKey(cell))) changes.push({
            target: { sheetId: sheet.id, row: cell.row, column: cell.column }, after: cell, afterIndex: index,
          });
        });
      });
      return ownDto({ kind: 'workbook', meta, patches, changes });
    }
  }

  if (before.id !== after.id || before.dateSystem !== after.dateSystem || before.formatVersion !== after.formatVersion ||
      !equalDto(before.names, after.names) || !equalDto(before.pivots ?? [], after.pivots ?? []) ||
      !equalDto(before.slicers ?? [], after.slicers ?? []) ||
      !equalDto(before.timelines ?? [], after.timelines ?? []) ||
      !equalDto(before.charts ?? [], after.charts ?? []) ||
      !equalDto(before.media ?? [], after.media ?? []) ||
      !equalDto(before.drawings ?? [], after.drawings ?? []) ||
      !equalDto(before.protection, after.protection) ||
      !equalDto(before.theme, after.theme) ||
      !equalDto(before.customTableStyles ?? [], after.customTableStyles ?? []) ||
      !equalDto(before.customCellStyles ?? [], after.customCellStyles ?? []) ||
      !equalDto(before.customSlicerStyles ?? [], after.customSlicerStyles ?? []) ||
      !equalDto(before.customTimelineStyles ?? [], after.customTimelineStyles ?? []) ||
      before.defaultTableStyle !== after.defaultTableStyle ||
      before.defaultSlicerStyle !== after.defaultSlicerStyle ||
      before.defaultTimelineStyle !== after.defaultTimelineStyle ||
      !equalDto(before.defaultShapeStyle, after.defaultShapeStyle) ||
      before.defaultFontFamily !== after.defaultFontFamily ||
      before.defaultFontSize !== after.defaultFontSize ||
      before.calculationMode !== after.calculationMode ||
      before.sheets.length !== after.sheets.length ||
      before.sheets.some((sheet, i) => sheet !== after.sheets[i] &&
        !equalDto(exactSheetState(sheet), exactSheetState(after.sheets[i]!)))) {
    if (before.id === after.id && before.dateSystem === after.dateSystem && before.formatVersion === after.formatVersion &&
        equalDto(before.names, after.names) && equalDto(before.pivots ?? [], after.pivots ?? []) &&
        equalDto(before.slicers ?? [], after.slicers ?? []) &&
        equalDto(before.timelines ?? [], after.timelines ?? []) &&
        equalDto(before.charts ?? [], after.charts ?? []) &&
        equalDto(before.media ?? [], after.media ?? []) &&
        equalDto(before.drawings ?? [], after.drawings ?? []) &&
        equalDto(before.protection, after.protection) &&
        equalDto(before.theme, after.theme) &&
        equalDto(before.customTableStyles ?? [], after.customTableStyles ?? []) &&
        equalDto(before.customCellStyles ?? [], after.customCellStyles ?? []) &&
        equalDto(before.customSlicerStyles ?? [], after.customSlicerStyles ?? []) &&
        equalDto(before.customTimelineStyles ?? [], after.customTimelineStyles ?? []) &&
        before.defaultTableStyle === after.defaultTableStyle &&
        before.defaultSlicerStyle === after.defaultSlicerStyle &&
        before.defaultTimelineStyle === after.defaultTimelineStyle &&
        equalDto(before.defaultShapeStyle, after.defaultShapeStyle) &&
        before.defaultFontFamily === after.defaultFontFamily &&
        before.defaultFontSize === after.defaultFontSize &&
        before.calculationMode === after.calculationMode &&
        before.sheets.length === after.sheets.length) {
      const compact = diffSheetStates(before, after);
      if (compact) return compact;
    }
    return ownDto({ kind: 'structure', before, after });
  }
  const changes: CellChange[] = [];
  before.sheets.forEach((sheet, i) => {
    const other = after.sheets[i]!;
    if (sheet.cells === other.cells) return;
    const nextIndexes = new Map(other.cells.map((cell, index) => [cellKey(cell), index]));
    const oldKeys = new Set<number>();
    let previous = -1;
    let reordered = false;
    const changed = new Set<number>();
    sheet.cells.forEach((cell, index) => {
      const key = cellKey(cell);
      oldKeys.add(key);
      const afterIndex = nextIndexes.get(key);
      const next = afterIndex === undefined ? undefined : other.cells[afterIndex]!;
      if (!equalDto(cell, next)) {
        changed.add(key);
        changes.push({
          target: { sheetId: sheet.id, row: cell.row, column: cell.column },
          before: cell, beforeIndex: index, ...(next && { after: next, afterIndex: afterIndex! }),
        });
      } else {
        reordered ||= afterIndex! < previous;
        previous = afterIndex!;
      }
    });
    if (reordered) sheet.cells.forEach((cell, index) => {
      const key = cellKey(cell);
      if (changed.has(key)) return;
      const afterIndex = nextIndexes.get(key)!;
      changes.push({
        target: { sheetId: sheet.id, row: cell.row, column: cell.column },
        before: cell, beforeIndex: index, after: other.cells[afterIndex]!, afterIndex,
      });
    });
    other.cells.forEach((cell, index) => {
      if (!oldKeys.has(cellKey(cell))) changes.push({
        target: { sheetId: sheet.id, row: cell.row, column: cell.column }, after: cell, afterIndex: index,
      });
    });
  });
  return ownDto({ kind: 'cells', changes });
}

// Conservative accounting of retained DTOs in both directions, including keys,
// strings and per-record overhead. It does not measure process memory.
export function estimateDtoBytes(value: unknown): number {
  if (typeof value === 'string') return 24 + 2 * value.length;
  if (value === null || typeof value !== 'object') return 16;
  if (Array.isArray(value)) return 64 + value.reduce<number>((size, item) => size + 16 + estimateDtoBytes(item), 0);
  return Object.entries(value).reduce((size, [key, item]) => size + 32 + estimateDtoBytes(key) + estimateDtoBytes(item), 64);
}
