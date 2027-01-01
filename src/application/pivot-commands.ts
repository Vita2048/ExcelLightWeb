import { formatNumber } from '../core/formats/cell-format';
import { isDateNumberFormat } from '../core/timeline';
import { collectFieldCollapsibleKeys, evaluatePivotTable, extractPivotCellDrillDown, type PivotEvaluationResult } from '../calculation/pivot-engine';
import { assertSheetPermission, assertSheetUnlockedForEdit } from '../core/protection';
import {
  nextPivotName,
  type PivotAxisField,
  type PivotFilterField,
  type PivotReportLayout,
  type PivotSource,
  type PivotStyleId,
  type PivotSubtotalPosition,
  type PivotTableDocument,
  type PivotValueField,
} from '../core/pivot';
import {
  cellKey,
  documentLimits,
  emptySheet,
  type CellContent,
  type CellDocument,
  type CellExtent,
  type CellReference,
  type CellStyle,
  type DocumentId,
  type IdFactory,
  type WorkbookDocument,
} from '../core/workbook';
import { ordinalNameKey, overlaps, requireDocument } from '../core/workbook-validation';
import { createTable, deleteTableSelection, nextTableName, parseNameExtent } from './table-commands';
import { unlockedRangesForSheet, type WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

export interface CreatePivotInput {
  readonly source: PivotSource;
  readonly target: CellReference;
  readonly name?: string;
  readonly filters?: readonly PivotFilterField[];
  readonly columns?: readonly PivotAxisField[];
  readonly rows?: readonly PivotAxisField[];
  readonly values?: readonly PivotValueField[];
  readonly valuesInRows?: boolean;
  readonly valuesPosition?: number | undefined;
  readonly rowHeaderCaption?: string;
  readonly colHeaderCaption?: string;
  readonly reportLayout?: PivotReportLayout;
  readonly subtotals?: PivotSubtotalPosition;
  readonly grandTotals?: { readonly rows: boolean; readonly columns: boolean };
  readonly repeatLabels?: boolean;
  readonly blankRows?: boolean;
  readonly showButtons?: boolean;
  readonly showFieldHeaders?: boolean;
  readonly emptyCellText?: string;
  readonly autoFitColumns?: boolean;
  readonly style?: PivotStyleId;
  readonly styleOptions?: {
    readonly rowHeaders: boolean;
    readonly columnHeaders: boolean;
    readonly bandedRows: boolean;
    readonly bandedColumns: boolean;
  };
}

function mergeKey(merge: CellExtent): string {
  return `${merge.row}:${merge.column}:${merge.rows}:${merge.columns}`;
}

function stripOwnedMerges(merges: readonly CellExtent[], owned: readonly CellExtent[] | undefined): CellExtent[] {
  if (!owned?.length) return [...merges];
  const ownedSet = new Set(owned.map(mergeKey));
  return merges.filter(m => !ownedSet.has(mergeKey(m)));
}

function revertPivotCellsOnSheet(document: WorkbookDocument, pivotId: DocumentId): WorkbookDocument {
  const removedPivot = (document.pivots ?? []).find(item => item.id === pivotId);
  const pivots = (document.pivots ?? []).filter(item => item.id !== pivotId);
  const charts = (document.charts ?? []).filter(chart => !(chart.source.kind === 'pivot' && chart.source.pivotId === pivotId));
  const slicers = document.slicers?.map(s => (
    s.pivotIds.includes(pivotId) ? { ...s, pivotIds: s.pivotIds.filter(id => id !== pivotId) } : s
  ));
  const timelines = document.timelines?.map(t => (
    t.pivotIds.includes(pivotId) ? { ...t, pivotIds: t.pivotIds.filter(id => id !== pivotId) } : t
  ));
  const { pivots: _prev, charts: _prevCharts, slicers: _prevSlicers, timelines: _prevTimelines, ...restDoc } = document;
  const sheets = document.sheets.map(sheet => {
    const cells = sheet.cells.filter(cell => !(cell.spillKind === 'pivot' && cell.spillOwner === pivotId));
    const merges = removedPivot && sheet.id === removedPivot.target.sheetId
      ? stripOwnedMerges(sheet.merges, removedPivot.ownedMerges)
      : sheet.merges;
    return cells.length === sheet.cells.length && merges.length === sheet.merges.length
      ? sheet
      : { ...sheet, cells, merges };
  });
  return {
    ...restDoc,
    sheets,
    ...(pivots.length > 0 && { pivots }),
    ...(charts.length > 0 && { charts }),
    ...(slicers && slicers.length > 0 && { slicers }),
    ...(timelines && timelines.length > 0 && { timelines }),
  };
}

function styleValuesEqual(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (typeof a === 'object' && a !== null && typeof b === 'object' && b !== null) {
    return JSON.stringify(a) === JSON.stringify(b);
  }
  return false;
}

function diffCellStyle(base: CellStyle | undefined, actual: CellStyle | undefined): CellStyle | undefined {
  if (!actual) return undefined;
  const diff: Record<string, unknown> = {};
  for (const [k, val] of Object.entries(actual)) {
    if (val === undefined) continue;
    const baseVal = base ? (base as Record<string, unknown>)[k] : undefined;
    if (!styleValuesEqual(baseVal, val)) {
      diff[k] = val;
    }
  }
  return Object.keys(diff).length > 0 ? (diff as CellStyle) : undefined;
}

function cellContentsEqual(a: CellContent, b: CellContent): boolean {
  if (a.kind !== b.kind) return false;
  switch (a.kind) {
    case 'blank': return true;
    case 'text': return a.value === (b as Extract<CellContent, { kind: 'text' }>).value;
    case 'number': return a.value === (b as Extract<CellContent, { kind: 'number' }>).value;
    case 'boolean': return a.value === (b as Extract<CellContent, { kind: 'boolean' }>).value;
    case 'formula': return a.source === (b as Extract<CellContent, { kind: 'formula' }>).source;
    case 'python': return a.source === (b as Extract<CellContent, { kind: 'python' }>).source;
  }
}

function prevEvalMatchesOldOwned(
  previousPivot: PivotTableDocument,
  prevEval: PivotEvaluationResult,
  oldOwned: ReadonlyMap<number, CellDocument>,
): boolean {
  if (
    previousPivot.extent &&
    (prevEval.rows !== previousPivot.extent.rows || prevEval.columns !== previousPivot.extent.columns)
  ) {
    return false;
  }
  for (const prevItem of prevEval.cells) {
    const isDataCell = prevItem.role === 'data' || prevItem.role === 'subtotal' || prevItem.role === 'grandTotal';
    if (isDataCell && prevItem.content.kind !== 'text') continue;
    const oldCell = oldOwned.get(cellKey({
      row: previousPivot.target.row + prevItem.rowOffset,
      column: previousPivot.target.column + prevItem.colOffset,
    }));
    if (!oldCell) {
      if (prevItem.content.kind !== 'blank') return false;
      continue;
    }
    if (!cellContentsEqual(prevItem.content, oldCell.content)) {
      return false;
    }
  }
  return true;
}

export function materializePivotDocument(
  document: WorkbookDocument,
  pivot: PivotTableDocument,
  makeId: IdFactory,
  options?: {
    readonly preserveColumnWidths?: boolean;
    readonly customSortLists?: readonly (readonly string[])[];
    readonly previousDocument?: WorkbookDocument;
  },
): WorkbookDocument {
  const sheetIndex = document.sheets.findIndex(sheet => sheet.id === pivot.target.sheetId);
  requireDocument(sheetIndex >= 0, 'PivotTable target worksheet no longer exists.');
  const evaluated = evaluatePivotTable(
    document,
    pivot,
    options?.customSortLists ? { customSortLists: options.customSortLists } : undefined,
  );
  const extent: CellExtent = {
    row: pivot.target.row,
    column: pivot.target.column,
    rows: evaluated.rows,
    columns: evaluated.columns,
  };
  requireDocument(
    extent.row + extent.rows - 1 <= documentLimits.rows &&
    extent.column + extent.columns - 1 <= documentLimits.columns &&
    extent.rows * extent.columns <= 100_000,
    'PivotTable exceeds worksheet limits.',
  );

  const sheet = document.sheets[sheetIndex]!;
  const previousPivot = (document.pivots ?? []).find(item => item.id === pivot.id);
  const userMerges = stripOwnedMerges(sheet.merges, previousPivot?.ownedMerges ?? pivot.ownedMerges);
  requireDocument(!userMerges.some(merge => overlaps(merge, extent)), 'PivotTable cannot overlap merged cells.');
  requireDocument(
    !document.names.some(name => name.isTable && !name.area.invalid && name.area.sheetId === sheet.id && overlaps(name.area, extent)),
    'PivotTable cannot overlap a workbook table.',
  );
  requireDocument(
    !(document.pivots ?? []).some(other => other.id !== pivot.id && other.target.sheetId === sheet.id && other.extent && overlaps(other.extent, extent)),
    'PivotTable cannot overlap another PivotTable.',
  );

  const oldOwned = new Map<number, CellDocument>();
  const retained = new Map<number, CellDocument>();
  for (const cell of sheet.cells) {
    if (cell.spillKind === 'pivot' && cell.spillOwner === pivot.id) {
      oldOwned.set(cellKey(cell), cell);
    } else {
      retained.set(cellKey(cell), cell);
    }
  }

  // Collision check against non-owned populated cells, formula spills, and Python spills inside the target rectangle.
  for (let r = extent.row; r < extent.row + extent.rows; r++) {
    for (let c = extent.column; c < extent.column + extent.columns; c++) {
      const existing = retained.get(cellKey({ row: r, column: c }));
      requireDocument(
        !existing || (existing.content.kind === 'blank' && !existing.spillOwner && existing.cache === undefined),
        'PivotTable destination overlaps existing worksheet data or spills.',
      );
    }
  }

  const preserve = pivot.preserveFormatting !== false;
  const nextOverrides: Record<string, CellStyle> = {};
  if (preserve) {
    const seed = previousPivot?.formatOverrides ?? pivot.formatOverrides;
    if (seed) {
      for (const [fk, st] of Object.entries(seed)) nextOverrides[fk] = st;
    }
    if (previousPivot && oldOwned.size > 0) {
      try {
        const prevEval = evaluatePivotTable(
          options?.previousDocument ?? document,
          previousPivot,
          options?.customSortLists ? { customSortLists: options.customSortLists } : undefined,
        );
        if (prevEvalMatchesOldOwned(previousPivot, prevEval, oldOwned)) {
          for (const prevItem of prevEval.cells) {
            if (!prevItem.formatKey) continue;
            const oldCell = oldOwned.get(cellKey({
              row: previousPivot.target.row + prevItem.rowOffset,
              column: previousPivot.target.column + prevItem.colOffset,
            }));
            if (!oldCell) continue;
            const diff = diffCellStyle(prevItem.style, oldCell.style);
            if (diff) nextOverrides[prevItem.formatKey] = diff;
            else delete nextOverrides[prevItem.formatKey];
          }
        }
      } catch {
        // Keep existing overrides if previous layout cannot be re-evaluated.
      }
    }
  }

  const desiredWidths = new Map<number, number>();
  for (const item of evaluated.cells) {
    const row = extent.row + item.rowOffset;
    const column = extent.column + item.colOffset;
    const key = cellKey({ row, column });
    const existing = retained.get(key);
    const oldCell = oldOwned.get(key);
    const override = preserve && item.formatKey ? nextOverrides[item.formatKey] : undefined;
    const mergedStyle = existing?.style || item.style || override
      ? { ...existing?.style, ...item.style, ...override }
      : undefined;
    retained.set(key, {
      id: oldCell?.id ?? existing?.id ?? makeId(),
      row,
      column,
      content: item.content,
      ...(mergedStyle && { style: mergedStyle }),
      ...(item.cache && { cache: item.cache }),
      spillOwner: pivot.id,
      spillKind: 'pivot',
    });

    let charEstimate = 0;
    if (item.content.kind === 'text') charEstimate = item.content.value.length;
    else if (item.content.kind === 'number') {
      if (item.style?.numberFormat && isDateNumberFormat(item.style.numberFormat)) {
        charEstimate = formatNumber(item.content.value, item.style.numberFormat, undefined, document.dateSystem).text.length;
      } else {
        const digits = Math.max(1, String(Math.round(Math.abs(item.content.value))).length);
        charEstimate = item.style?.numberFormat ? digits + Math.floor(digits / 3) + 5 : digits + 2;
      }
    } else if (item.cache?.kind === 'error') {
      charEstimate = item.cache.value.length;
    }
    const indentAllowance = (item.style?.indent ?? 0) * 20;
    const controlAllowance = (item.role === 'header' || (item.role === 'filter' && item.formatKey?.endsWith(':val'))) ? 24 : 0;
    const needed = Math.min(300, Math.max(96, Math.ceil(charEstimate * 7.8 + indentAllowance + controlAllowance + 18)));
    const prev = desiredWidths.get(column) ?? 96;
    if (needed > prev) desiredWidths.set(column, needed);
  }

  const nextColumns = [...sheet.columns];
  if (pivot.autoFitColumns !== false && !options?.preserveColumnWidths) {
    for (const [colIndex, width] of desiredWidths) {
      if (width <= 96) continue;
      const existingIdx = nextColumns.findIndex(col => col.index === colIndex);
      if (existingIdx >= 0) {
        const cur = nextColumns[existingIdx]!;
        const curSize = cur.size ?? 96;
        if (width > curSize) nextColumns[existingIdx] = { ...cur, size: width };
      } else {
        nextColumns.push({ index: colIndex, hidden: false, size: width });
      }
    }
    nextColumns.sort((a, b) => a.index - b.index);
  }

  const ownedMerges: CellExtent[] = (evaluated.merges ?? []).map(m => ({
    row: extent.row + m.rowOffset,
    column: extent.column + m.colOffset,
    rows: m.rows,
    columns: m.columns,
  }));
  const nextMerges = [...userMerges, ...ownedMerges];
  const nextCells = [...retained.values()].sort((a, b) => cellKey(a) - cellKey(b));
  const nextSheets = document.sheets.map((item, idx) => (
    idx === sheetIndex ? { ...item, cells: nextCells, columns: nextColumns, merges: nextMerges } : item
  ));
  const { ownedMerges: _prevOwned, formatOverrides: _prevOverrides, ...pivotBase } = pivot;
  const hasOverrides = preserve && Object.keys(nextOverrides).length > 0;
  const nextPivot: PivotTableDocument = {
    ...pivotBase,
    extent,
    ...(ownedMerges.length > 0 && { ownedMerges }),
    ...(hasOverrides && { formatOverrides: nextOverrides }),
  };
  const existingPivots = document.pivots ?? [];
  const exists = existingPivots.some(item => item.id === pivot.id);
  const nextPivots = exists
    ? existingPivots.map(item => (item.id === pivot.id ? nextPivot : item))
    : [...existingPivots, nextPivot];

  return { ...document, sheets: nextSheets, pivots: nextPivots };
}

export function createPivotTable(
  basis: WorkbookSnapshot,
  input: CreatePivotInput,
  makeId: IdFactory,
): StructureCommand {
  const name = (input.name ?? nextPivotName(basis.document)).trim();
  const targetSheet = basis.document.sheets.find(s => s.id === input.target.sheetId);
  if (targetSheet) {
    assertSheetUnlockedForEdit(
      targetSheet,
      { row: input.target.row, column: input.target.column, rows: 1, columns: 1 },
      unlockedRangesForSheet(basis, targetSheet.id),
    );
  }
  requireDocument(name.length > 0 && name.length <= 255, 'PivotTable requires a valid name.');
  const nameKey = ordinalNameKey(name);
  requireDocument(
    !(basis.document.pivots ?? []).some(
      item => item.target.sheetId === input.target.sheetId && ordinalNameKey(item.name) === nameKey,
    ),
    'A PivotTable with this name already exists on this worksheet.',
  );

  const pivot: PivotTableDocument = {
    id: makeId(),
    name,
    source: input.source,
    target: input.target,
    filters: input.filters ?? [],
    columns: input.columns ?? [],
    rows: input.rows ?? [],
    values: input.values ?? [],
    ...(input.valuesInRows !== undefined && { valuesInRows: input.valuesInRows }),
    ...(input.valuesPosition !== undefined && { valuesPosition: input.valuesPosition }),
    ...(input.rowHeaderCaption?.trim() && { rowHeaderCaption: input.rowHeaderCaption.trim() }),
    ...(input.colHeaderCaption?.trim() && { colHeaderCaption: input.colHeaderCaption.trim() }),
    reportLayout: input.reportLayout ?? 'compact',
    subtotals: input.subtotals ?? 'top',
    grandTotals: input.grandTotals ?? { rows: true, columns: true },
    ...(input.repeatLabels !== undefined && { repeatLabels: input.repeatLabels }),
    ...(input.blankRows !== undefined && { blankRows: input.blankRows }),
    showButtons: input.showButtons ?? true,
    showFieldHeaders: input.showFieldHeaders ?? true,
    ...(input.emptyCellText !== undefined && input.emptyCellText !== '' && { emptyCellText: input.emptyCellText }),
    ...(input.autoFitColumns !== undefined && { autoFitColumns: input.autoFitColumns }),
    style: input.style ?? basis.document.defaultPivotStyle ?? 'PivotStyleMedium16',
    styleOptions: input.styleOptions ?? {
      rowHeaders: true,
      columnHeaders: true,
      bandedRows: false,
      bandedColumns: false,
    },
  };

  return {
    kind: 'structure',
    label: 'Insert PivotTable',
    document: materializePivotDocument(basis.document, pivot, makeId),
  };
}

export function updatePivotLayout(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  patch: Partial<Omit<PivotTableDocument, 'id' | 'extent'>>,
  makeId: IdFactory,
  options?: { readonly customSortLists?: readonly (readonly string[])[] },
): StructureCommand {
  const current = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  requireDocument(current, 'PivotTable no longer exists.');
  const targetSheet = basis.document.sheets.find(s => s.id === current.target.sheetId);
  if (targetSheet) assertSheetPermission(targetSheet, 'pivotTables');
  const updated: PivotTableDocument = { ...current, ...patch, id: current.id };
  const cleaned = { ...updated } as { -readonly [K in keyof PivotTableDocument]: PivotTableDocument[K] };
  if (patch.name !== undefined) {
    const trimmed = patch.name.trim();
    requireDocument(trimmed.length > 0 && trimmed.length <= 255, 'PivotTable requires a valid name.');
    const key = ordinalNameKey(trimmed);
    requireDocument(
      !(basis.document.pivots ?? []).some(
        item => item.id !== pivotId && item.target.sheetId === current.target.sheetId && ordinalNameKey(item.name) === key,
      ),
      'A PivotTable with this name already exists on this worksheet.',
    );
    cleaned.name = trimmed;
  }
  if (cleaned.rowHeaderCaption !== undefined && cleaned.rowHeaderCaption.trim() === '') {
    delete cleaned.rowHeaderCaption;
  }
  if (cleaned.colHeaderCaption !== undefined && cleaned.colHeaderCaption.trim() === '') {
    delete cleaned.colHeaderCaption;
  }
  if (cleaned.altTextTitle !== undefined && cleaned.altTextTitle.trim() === '') {
    delete cleaned.altTextTitle;
  }
  if (cleaned.altTextDescription !== undefined && cleaned.altTextDescription.trim() === '') {
    delete cleaned.altTextDescription;
  }
  if (cleaned.calculatedFields !== undefined && cleaned.calculatedFields.length === 0) {
    delete cleaned.calculatedFields;
  }
  if (cleaned.fieldGroups !== undefined && cleaned.fieldGroups.length === 0) {
    delete cleaned.fieldGroups;
  }
  if (cleaned.showErrorCells === false) {
    delete cleaned.errorCellText;
  }
  if (Object.hasOwn(patch, 'valuesPosition') && patch.valuesPosition === undefined) {
    delete cleaned.valuesPosition;
  }
  if (patch.filters !== undefined) {
    const nextFilterNames = new Set(cleaned.filters.map(f => f.fieldName.toLowerCase()));
    const removedFromFilters = new Set(
      current.filters
        .map(f => f.fieldName.toLowerCase())
        .filter(name => !nextFilterNames.has(name)),
    );
    if (removedFromFilters.size > 0) {
      cleaned.rows = cleaned.rows.map(rf =>
        removedFromFilters.has(rf.fieldName.toLowerCase()) ? clearFieldHiddenItems(rf) : rf,
      );
      cleaned.columns = cleaned.columns.map(cf =>
        removedFromFilters.has(cf.fieldName.toLowerCase()) ? clearFieldHiddenItems(cf) : cf,
      );
    }
  }
  return {
    kind: 'structure',
    label: 'Update PivotTable',
    document: materializePivotDocument(
      basis.document,
      cleaned,
      makeId,
      options?.customSortLists ? { customSortLists: options.customSortLists } : undefined,
    ),
  };
}

export function refreshPivotTable(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  requireDocument(current, 'PivotTable no longer exists.');
  const targetSheet = basis.document.sheets.find(s => s.id === current.target.sheetId);
  if (targetSheet) assertSheetPermission(targetSheet, 'pivotTables');
  return {
    kind: 'structure',
    label: 'Refresh PivotTable',
    document: materializePivotDocument(basis.document, current, makeId),
  };
}

export function refreshAllPivotTables(
  basis: WorkbookSnapshot,
  makeId: IdFactory,
): StructureCommand {
  let doc = basis.document;
  for (const pivot of basis.document.pivots ?? []) {
    const latest = (doc.pivots ?? []).find(item => item.id === pivot.id) ?? pivot;
    doc = materializePivotDocument(doc, latest, makeId);
  }
  return {
    kind: 'structure',
    label: 'Refresh All PivotTables',
    document: doc,
  };
}

export function togglePivotCollapse(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  key: string,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  requireDocument(current, 'PivotTable no longer exists.');
  const collapsed = new Set(current.collapsedKeys ?? []);
  if (collapsed.has(key)) collapsed.delete(key);
  else collapsed.add(key);
  const { collapsedKeys: _prevCollapsed, ...basePivot } = current;
  const updated: PivotTableDocument = {
    ...basePivot,
    ...(collapsed.size > 0 && { collapsedKeys: [...collapsed] }),
  };
  return {
    kind: 'structure',
    label: 'Toggle PivotTable Detail',
    document: materializePivotDocument(basis.document, updated, makeId),
  };
}

export function movePivotTable(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  target: CellReference,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  requireDocument(current, 'PivotTable no longer exists.');
  // First revert cells at the previous target sheet so cross-sheet or overlapping moves validate cleanly.
  const reverted = revertPivotCellsOnSheet(basis.document, pivotId);
  return {
    kind: 'structure',
    label: 'Move PivotTable',
    document: materializePivotDocument(reverted, { ...current, target }, makeId),
  };
}

export function deletePivotTable(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
): StructureCommand {
  return {
    kind: 'structure',
    label: 'Delete PivotTable',
    document: revertPivotCellsOnSheet(basis.document, pivotId),
  };
}

export function deletePivotSelection(
  basis: WorkbookSnapshot,
  selections: readonly { readonly sheetId: DocumentId; readonly row: number; readonly column: number; readonly rows: number; readonly columns: number }[],
): StructureCommand | undefined {
  const pivots = basis.document.pivots ?? [];
  if (!pivots.length || !selections.length) return undefined;

  const encloses = (
    sel: { readonly sheetId: DocumentId; readonly row: number; readonly column: number; readonly rows: number; readonly columns: number },
    sheetId: DocumentId,
    ext: CellExtent,
  ) =>
    sel.sheetId === sheetId &&
    sel.row <= ext.row &&
    sel.row + sel.rows - 1 >= ext.row + ext.rows - 1 &&
    sel.column <= ext.column &&
    sel.column + sel.columns - 1 >= ext.column + ext.columns - 1;

  const pivotsToRemove: PivotTableDocument[] = [];
  const pivotExtent = (pivot: PivotTableDocument): CellExtent =>
    pivot.extent ?? { row: pivot.target.row, column: pivot.target.column, rows: 1, columns: 1 };

  for (const pivot of pivots) {
    const ext = pivotExtent(pivot);
    if (selections.some(sel => encloses(sel, pivot.target.sheetId, ext))) {
      pivotsToRemove.push(pivot);
    }
  }
  if (!pivotsToRemove.length) return undefined;

  const removedIds = new Set(pivotsToRemove.map(p => p.id));
  for (const other of pivots) {
    if (removedIds.has(other.id)) continue;
    const ext = pivotExtent(other);
    requireDocument(
      !selections.some(sel => sel.sheetId === other.target.sheetId && overlaps(ext, sel)),
      'Cannot change part of a PivotTable. Select the entire PivotTable to delete it.',
    );
  }

  let doc = basis.document;
  for (const pivot of pivotsToRemove) {
    doc = revertPivotCellsOnSheet(doc, pivot.id);
  }

  for (const sheet of doc.sheets) {
    const sheetSelections = selections.filter(s => s.sheetId === sheet.id);
    if (!sheetSelections.length) continue;
    for (const cell of sheet.cells) {
      const inSel = sheetSelections.some(sel =>
        cell.row >= sel.row && cell.row <= sel.row + sel.rows - 1 &&
        cell.column >= sel.column && cell.column <= sel.column + sel.columns - 1,
      );
      if (!inSel) continue;
      requireDocument(
        !cell.spillOwner && !(cell.content.kind === 'python' && cell.content.block?.spillActive),
        'Cannot clear part of a spill range.',
      );
    }
  }

  const tableCmd = deleteTableSelection({ ...basis, document: doc }, selections);
  if (tableCmd) {
    doc = tableCmd.document;
  } else {
    const sheets = doc.sheets.map(sheet => {
      const sheetSelections = selections.filter(s => s.sheetId === sheet.id);
      if (!sheetSelections.length) return sheet;
      const cells = sheet.cells.map(cell => {
        const inSel = sheetSelections.some(sel =>
          cell.row >= sel.row && cell.row <= sel.row + sel.rows - 1 &&
          cell.column >= sel.column && cell.column <= sel.column + sel.columns - 1,
        );
        if (!inSel) return cell;
        const { cache: _c, ...restCell } = cell;
        return { ...restCell, content: { kind: 'blank' as const }, requiresExternalCalculation: false };
      }).filter(cell => cell.content.kind !== 'blank' || cell.style !== undefined);
      return { ...sheet, cells };
    });
    doc = { ...doc, sheets };
  }

  return {
    kind: 'structure',
    label: pivotsToRemove.length === 1 ? 'Delete PivotTable' : 'Delete PivotTables',
    document: doc,
  };
}

export function renamePivotTable(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  name: string,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  requireDocument(current, 'PivotTable no longer exists.');
  const trimmed = name.trim();
  requireDocument(trimmed.length > 0 && trimmed.length <= 255, 'PivotTable requires a valid name.');
  const nameKey = ordinalNameKey(trimmed);
  requireDocument(
    !(basis.document.pivots ?? []).some(
      item => item.id !== pivotId && item.target.sheetId === current.target.sheetId && ordinalNameKey(item.name) === nameKey,
    ),
    'A PivotTable with this name already exists on this worksheet.',
  );
  return {
    kind: 'structure',
    label: 'Rename PivotTable',
    document: materializePivotDocument(basis.document, { ...current, name: trimmed }, makeId),
  };
}

function clearFieldHiddenItems<T extends PivotFilterField | PivotAxisField>(field: T): T {
  const { hiddenItems: _hidden, labelFilter: _lf, valueFilter: _vf, multiSelect: _ms, ...rest } = field as PivotAxisField & PivotFilterField;
  return rest as T;
}

export function clearPivotTable(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  mode: 'all' | 'filters',
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  requireDocument(current, 'PivotTable no longer exists.');
  const { collapsedKeys: _prevCollapsed, ...basePivot } = current;
  const updated: PivotTableDocument = mode === 'all'
    ? {
      ...basePivot,
      filters: [],
      columns: [],
      rows: [],
      values: [],
    }
    : {
      ...current,
      filters: current.filters.map(clearFieldHiddenItems),
      columns: current.columns.map(clearFieldHiddenItems),
      rows: current.rows.map(clearFieldHiddenItems),
    };
  return {
    kind: 'structure',
    label: mode === 'all' ? 'Clear PivotTable' : 'Clear PivotTable Filters',
    document: materializePivotDocument(basis.document, updated, makeId),
  };
}

export function expandCollapsePivotField(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  fieldName: string,
  expand: boolean,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  requireDocument(current, 'PivotTable no longer exists.');
  const keys = collectFieldCollapsibleKeys(basis.document, current, fieldName);
  const collapsed = new Set(current.collapsedKeys ?? []);
  for (const key of keys) {
    if (expand) collapsed.delete(key);
    else collapsed.add(key);
  }
  const { collapsedKeys: _prevCollapsed, ...basePivot } = current;
  const updated: PivotTableDocument = {
    ...basePivot,
    ...(collapsed.size > 0 && { collapsedKeys: [...collapsed] }),
  };
  return {
    kind: 'structure',
    label: expand ? 'Expand PivotTable Field' : 'Collapse PivotTable Field',
    document: materializePivotDocument(basis.document, updated, makeId),
  };
}

export function changePivotSource(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  source: PivotSource,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  requireDocument(current, 'PivotTable no longer exists.');
  return {
    kind: 'structure',
    label: 'Change PivotTable Data Source',
    document: materializePivotDocument(basis.document, { ...current, source }, makeId),
  };
}

export function movePivotTableWithSheet(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  input: { readonly target?: CellReference; readonly newSheet?: boolean; readonly insertBeforeSheetId?: DocumentId },
  makeId: IdFactory,
): { readonly command: StructureCommand; readonly sheetId: DocumentId } {
  const current = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  requireDocument(current, 'PivotTable no longer exists.');
  const reverted = revertPivotCellsOnSheet(basis.document, pivotId);
  if (input.newSheet) {
    requireDocument(reverted.sheets.length < documentLimits.sheets, `A workbook may contain at most ${documentLimits.sheets} worksheets.`);
    const newSheetId = makeId();
    const sheetName = nextAutoSheetName(reverted);
    const newSheet = emptySheet(newSheetId, sheetName);
    const sheets = [...reverted.sheets];
    const insertAt = input.insertBeforeSheetId ? sheets.findIndex(s => s.id === input.insertBeforeSheetId) : -1;
    if (insertAt >= 0) sheets.splice(insertAt, 0, newSheet);
    else sheets.push(newSheet);
    const target: CellReference = { sheetId: newSheetId, row: 3, column: 1 };
    return {
      command: {
        kind: 'structure',
        label: 'Move PivotTable',
        document: materializePivotDocument({ ...reverted, sheets }, { ...current, target }, makeId),
      },
      sheetId: newSheetId,
    };
  }
  requireDocument(input.target, 'PivotTable requires a destination cell.');
  return {
    command: {
      kind: 'structure',
      label: 'Move PivotTable',
      document: materializePivotDocument(reverted, { ...current, target: input.target }, makeId),
    },
    sheetId: input.target.sheetId,
  };
}

export function findPivotAt(document: WorkbookDocument, target: CellReference): PivotTableDocument | undefined {
  for (const pivot of document.pivots ?? []) {
    if (pivot.target.sheetId !== target.sheetId) continue;
    const extent = pivot.extent;
    if (extent) {
      if (target.row >= extent.row && target.row < extent.row + extent.rows &&
          target.column >= extent.column && target.column < extent.column + extent.columns) {
        return pivot;
      }
    } else if (target.row === pivot.target.row && target.column === pivot.target.column) {
      return pivot;
    }
  }
  return undefined;
}

export function parsePivotRangeReference(
  document: WorkbookDocument,
  activeSheetId: DocumentId,
  text: string,
): PivotSource | undefined {
  const trimmed = text.trim();
  if (!trimmed) return undefined;
  const key = ordinalNameKey(trimmed);
  const table = document.names.find(entry => entry.isTable && !entry.area.invalid && ordinalNameKey(entry.name) === key);
  if (table) return { kind: 'table', tableId: table.id };
  const area = parseNameExtent(document, activeSheetId, trimmed);
  return { kind: 'range', area };
}

export function parsePivotTargetCell(
  document: WorkbookDocument,
  activeSheetId: DocumentId,
  text: string,
): CellReference | undefined {
  const trimmed = text.trim();
  if (!trimmed) return undefined;
  const area = parseNameExtent(document, activeSheetId, trimmed);
  return { sheetId: area.sheetId, row: area.row, column: area.column };
}

export function createPivotTableWithSheet(
  basis: WorkbookSnapshot,
  input: Omit<CreatePivotInput, 'target'> & { readonly target?: CellReference; readonly newSheet?: boolean; readonly insertBeforeSheetId?: DocumentId },
  makeId: IdFactory,
): { readonly command: StructureCommand; readonly sheetId: DocumentId; readonly pivotId: DocumentId } {
  if (input.newSheet) {
    requireDocument(basis.document.sheets.length < documentLimits.sheets, `A workbook may contain at most ${documentLimits.sheets} worksheets.`);
    const used = new Set(basis.document.sheets.map(s => ordinalNameKey(s.name)));
    let n = basis.document.sheets.length + 1;
    while (used.has(ordinalNameKey(`Sheet${n}`))) n++;
    const newSheetId = makeId();
    const sheetName = `Sheet${n}`;
    const newSheet = emptySheet(newSheetId, sheetName);
    const sheets = [...basis.document.sheets];
    const insertAt = input.insertBeforeSheetId ? sheets.findIndex(s => s.id === input.insertBeforeSheetId) : -1;
    if (insertAt >= 0) sheets.splice(insertAt, 0, newSheet);
    else sheets.push(newSheet);
    const nextDoc = { ...basis.document, sheets };
    const command = createPivotTable(
      { ...basis, document: nextDoc },
      { ...input, target: { sheetId: newSheetId, row: 3, column: 1 } },
      makeId,
    );
    const createdPivot = command.document.pivots![command.document.pivots!.length - 1]!;
    return { command, sheetId: newSheetId, pivotId: createdPivot.id };
  }
  requireDocument(input.target, 'PivotTable requires a destination cell.');
  const command = createPivotTable(basis, { ...input, target: input.target }, makeId);
  const createdPivot = command.document.pivots![command.document.pivots!.length - 1]!;
  return { command, sheetId: input.target.sheetId, pivotId: createdPivot.id };
}

function nextAutoSheetName(document: WorkbookDocument): string {
  const used = new Set(document.sheets.map(s => ordinalNameKey(s.name)));
  let n = document.sheets.length + 1;
  while (used.has(ordinalNameKey(`Sheet${n}`))) n++;
  return `Sheet${n}`;
}

export function drillDownPivotCell(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  target: CellReference,
  makeId: IdFactory,
): { readonly command: StructureCommand; readonly sheetId: DocumentId } | undefined {
  const pivot = (basis.document.pivots ?? []).find(item => item.id === pivotId);
  if (!pivot) return undefined;
  requireDocument(pivot.enableShowDetails !== false, 'Show Details is disabled for this PivotTable.');
  const drill = extractPivotCellDrillDown(basis.document, pivot, target);
  if (!drill || drill.fields.length === 0) return undefined;

  requireDocument(basis.document.sheets.length < documentLimits.sheets, `A workbook may contain at most ${documentLimits.sheets} worksheets.`);
  const newSheetId = makeId();
  const sheetName = nextAutoSheetName(basis.document);
  const cells: CellDocument[] = [];

  for (let c = 0; c < drill.fields.length; c++) {
    cells.push({
      id: makeId(),
      row: 1,
      column: c + 1,
      content: { kind: 'text', value: drill.fields[c]! },
    });
  }

  for (let r = 0; r < drill.records.length; r++) {
    const rec = drill.records[r]!;
    for (let c = 0; c < drill.fields.length; c++) {
      const scalar = rec[drill.fields[c]!] ?? null;
      if (scalar === null || scalar === '') continue;
      if (typeof scalar === 'number') {
        const fmt = drill.fieldFormats[drill.fields[c]!];
        cells.push({
          id: makeId(),
          row: r + 2,
          column: c + 1,
          content: { kind: 'number', value: scalar },
          ...(fmt && !/^general$/iu.test(fmt) && { style: { numberFormat: fmt } }),
        });
      } else if (typeof scalar === 'boolean') {
        cells.push({ id: makeId(), row: r + 2, column: c + 1, content: { kind: 'boolean', value: scalar } });
      } else if (typeof scalar === 'object') {
        cells.push({ id: makeId(), row: r + 2, column: c + 1, content: { kind: 'blank' }, cache: scalar });
      } else {
        cells.push({ id: makeId(), row: r + 2, column: c + 1, content: { kind: 'text', value: scalar } });
      }
    }
  }

  const newSheet = { ...emptySheet(newSheetId, sheetName), cells };
  const sheets = [...basis.document.sheets];
  const insertAt = sheets.findIndex(s => s.id === pivot.target.sheetId);
  if (insertAt >= 0) sheets.splice(insertAt, 0, newSheet);
  else sheets.push(newSheet);

  const populatedBasis: WorkbookSnapshot = { ...basis, document: { ...basis.document, sheets } };
  const tableExtent = {
    sheetId: newSheetId,
    row: 1,
    column: 1,
    rows: Math.max(2, drill.records.length + 1),
    columns: Math.max(1, drill.fields.length),
  };
  const tableCmd = createTable(populatedBasis, {
    id: makeId(),
    name: nextTableName(populatedBasis.document),
    comment: '',
    area: tableExtent,
    isTable: true,
  }, true, makeId);

  return {
    command: {
      kind: 'structure',
      label: 'Show PivotTable Details',
      document: tableCmd.document,
    },
    sheetId: newSheetId,
  };
}

export function saveCustomPivotStyle(
  basis: WorkbookSnapshot,
  style: import('../core/pivot-style').CustomPivotStyle,
  makeId: IdFactory,
  options?: { readonly applyToPivotId?: DocumentId; readonly setAsDefault?: boolean },
): StructureCommand {
  const existing = basis.document.customPivotStyles ?? [];
  const exists = existing.some(s => s.id === style.id);
  const nextStyles = exists
    ? existing.map(s => (s.id === style.id ? style : s))
    : [...existing, style];
  let doc: WorkbookDocument = {
    ...basis.document,
    customPivotStyles: nextStyles,
    ...(options?.setAsDefault && { defaultPivotStyle: style.id }),
  };
  if (options?.applyToPivotId) {
    const target = (doc.pivots ?? []).find(p => p.id === options.applyToPivotId);
    if (target) {
      doc = materializePivotDocument(doc, { ...target, style: style.id }, makeId);
    }
  } else {
    for (const pivot of doc.pivots ?? []) {
      if (pivot.style === style.id) {
        doc = materializePivotDocument(doc, pivot, makeId);
      }
    }
  }
  return {
    kind: 'structure',
    label: exists ? 'Modify PivotTable Style' : 'New PivotTable Style',
    document: doc,
  };
}

export function deleteCustomPivotStyle(
  basis: WorkbookSnapshot,
  styleId: import('../core/pivot-style').CustomPivotStyleId,
  makeId: IdFactory,
): StructureCommand {
  const remaining = (basis.document.customPivotStyles ?? []).filter(s => s.id !== styleId);
  const { customPivotStyles: _prev, defaultPivotStyle: prevDefault, ...rest } = basis.document;
  let doc: WorkbookDocument = {
    ...rest,
    ...(remaining.length > 0 && { customPivotStyles: remaining }),
    ...(prevDefault !== undefined && prevDefault !== styleId && { defaultPivotStyle: prevDefault }),
  };
  for (const pivot of doc.pivots ?? []) {
    if (pivot.style === styleId) {
      doc = materializePivotDocument(doc, { ...pivot, style: 'PivotStyleMedium16' }, makeId);
    }
  }
  return {
    kind: 'structure',
    label: 'Delete PivotTable Style',
    document: doc,
  };
}

export function setDefaultPivotStyle(
  basis: WorkbookSnapshot,
  styleId: PivotStyleId,
): StructureCommand {
  return {
    kind: 'structure',
    label: 'Set Default PivotTable Style',
    document: {
      ...basis.document,
      defaultPivotStyle: styleId,
    },
  };
}
