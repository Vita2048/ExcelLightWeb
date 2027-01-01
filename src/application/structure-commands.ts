import { axisLimit, shiftBox, shiftIndex, validateAxisEdit, type Axis, type AxisEdit } from '../core/axis-edit';
import { rewriteCommentsForAxisEdit } from '../core/comment';
import {
  rewriteHyperlinksForAxisEdit,
  rewriteHyperlinksForSheetRename,
} from '../core/hyperlink';
import { nextChartName, rewriteChartFormulaRefs } from '../core/chart';
import {
  adjustDrawingPlacementForAxisEdit,
  nextPictureName,
  pruneUnreferencedMedia,
} from '../core/drawing';
import {
  cloneConditionalFormatsForSheetCopy, rewriteConditionalFormatsForSheetChange,
  shiftConditionalFormats, withConditionalFormats,
} from '../core/conditional-format';
import {
  cloneDataValidationsForSheetCopy, rewriteDataValidationsForAxisEdit,
  rewriteDataValidationsForSheetChange, withDataValidations, type DataValidationRule,
} from '../core/data-validation';
import {
  cloneSparklineGroupsForSheetCopy, rewriteSparklineGroupsForSheetChange,
  shiftSparklineGroups, withSparklineGroups,
} from '../core/sparkline';
import { intersection, rewriteSheetReferences, sameSheet, shiftReferences, type ReferenceBox } from '../core/formula-references';
import { isDimensionEmpty } from '../core/outline';
import { CSE_PARTIAL_EDIT_MESSAGE, cseExtentOf, extentsOverlap, isMultiCellCseAnchor } from '../core/cse-arrays';
import { assertSheetPermission, assertSheetUnlockedForEdit, assertWorkbookStructureUnlocked } from '../core/protection';
import type { SheetViewMode } from '../core/page-setup';
import { documentLimits, emptySheet, isChartSheet, type AxisDimension, type CellDocument, type CellExtent,
  type DocumentId, type IdFactory, type SheetDocument, type WorkbookName } from '../core/workbook';
import { ordinalNameKey, requireDocument } from '../core/workbook-validation';
import { lastColumn, lastRow, ownsTableFilter, tableDesign, tablesOnSheet } from '../core/workbook-names';
import { rewritePythonContent } from '../python/references';
import { unlockedRangesForSheet, type WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

export type SheetChange =
  | { kind: 'add'; after: boolean; viewMode?: SheetViewMode }
  | { kind: 'rename'; name: string }
  | { kind: 'delete' }
  | { kind: 'hide' }
  | { kind: 'unhide' }
  | { kind: 'place'; before: string; copy: boolean };

export function changeSheet(basis: WorkbookSnapshot, id: string, change: SheetChange, makeId: IdFactory) {
  assertWorkbookStructureUnlocked(basis.document);
  const { document } = basis;
  let sheets = [...document.sheets];
  let names = document.names;
  let pivots = document.pivots;
  let charts = document.charts;
  let drawings = document.drawings;
  let media = document.media;
  const index = sheets.findIndex(sheet => sheet.id === id);
  requireDocument(index >= 0, 'The worksheet no longer exists.');
  const target = sheets[index]!;
  let active = id;
  let label: string;
  if (change.kind === 'delete') {
    requireDocument(sheets.length > 1, 'A workbook must retain at least one worksheet.');
    requireDocument(sheets.some(sheet => sheet.id !== id && !sheet.hidden), 'A workbook must retain at least one visible worksheet.');
    const originalOrder = sheets.map(sheet => sheet.name);
    sheets.splice(index, 1);
    active = nearestVisible(sheets, Math.min(index, sheets.length - 1)).id;
    sheets = sheets.map(sheet => {
      const next = rewriteCells(sheet, source => rewriteSheetReferences(source, target.name, undefined, originalOrder));
      const updatedCf = withConditionalFormats(
        next,
        rewriteConditionalFormatsForSheetChange(next.conditionalFormats, target.name, undefined, originalOrder),
      );
      const updatedSparklines = withSparklineGroups(
        updatedCf,
        rewriteSparklineGroupsForSheetChange(updatedCf.sparklineGroups, target.name, undefined, originalOrder),
      );
      return withDataValidations(
        updatedSparklines,
        rewriteDataValidationsForSheetChange(updatedSparklines.dataValidations, target.name, undefined, originalOrder),
      );
    });
    names = names
      .filter(name => name.scopeSheetId !== id)
      .map(name => name.area.sheetId === id ? { ...name, area: { ...name.area, invalid: true } } : name);
    if (pivots) {
      const kept = pivots
        .filter(pivot => pivot.target.sheetId !== id)
        .map(pivot => pivot.source.kind === 'range' && pivot.source.area.sheetId === id
          ? { ...pivot, source: { kind: 'range' as const, area: { ...pivot.source.area, invalid: true } } }
          : pivot.source.kind === 'consolidation' && pivot.source.rangeSets.some(rs => rs.area.sheetId === id)
            ? {
              ...pivot,
              source: {
                ...pivot.source,
                rangeSets: pivot.source.rangeSets.map(rs => rs.area.sheetId === id ? { ...rs, area: { ...rs.area, invalid: true } } : rs),
              },
            }
            : pivot);
      pivots = kept.length > 0 ? kept : undefined;
    }
    if (charts) {
      const kept = charts
        .filter(chart => chart.placement.sheetId !== id)
        .map(chart => rewriteChartFormulaRefs(chart, source => rewriteSheetReferences(source, target.name, undefined, originalOrder)));
      charts = kept.length > 0 ? kept : undefined;
    }
    if (drawings) {
      const kept = drawings.filter(drawing => drawing.placement.sheetId !== id);
      drawings = kept.length > 0 ? kept : undefined;
      media = pruneUnreferencedMedia(media, drawings);
    }
    label = 'Delete Sheet';
  } else if (change.kind === 'hide') {
    requireDocument(sheets.filter(sheet => !sheet.hidden).length > 1, 'A workbook must retain at least one visible worksheet.');
    requireDocument(!target.hidden, 'The worksheet is already hidden.');
    sheets[index] = { ...target, hidden: true };
    active = nearestVisible(sheets, index).id;
    label = 'Hide Sheet';
  } else if (change.kind === 'unhide') {
    requireDocument(target.hidden, 'The worksheet is not hidden.');
    const { hidden: _hidden, ...visible } = target;
    sheets[index] = visible;
    active = id;
    label = 'Unhide Sheet';
  } else if (change.kind === 'rename') {
    const name = change.name.trim();
    requireDocument(name.length > 0 && name.length <= documentLimits.sheetNameLength &&
      !sheets.some(sheet => sheet.id !== id && sameSheet(sheet.name, name)), 'Enter a unique worksheet name of 1–31 characters.');
    if (name !== target.name) {
      sheets = sheets.map(sheet => {
        const next = rewriteCells(sheet, source => rewriteSheetReferences(source, target.name, name));
        const updatedCf = withConditionalFormats(
          next,
          rewriteConditionalFormatsForSheetChange(next.conditionalFormats, target.name, name),
        );
        const updatedSparklines = withSparklineGroups(
          updatedCf,
          rewriteSparklineGroupsForSheetChange(updatedCf.sparklineGroups, target.name, name),
        );
        const updatedValidations = withDataValidations(
          updatedSparklines,
          rewriteDataValidationsForSheetChange(updatedSparklines.dataValidations, target.name, name),
        );
        const nextHyperlinks = rewriteHyperlinksForSheetRename(updatedValidations.hyperlinks, target.name, name);
        const { hyperlinks: _prevHyperlinks, ...restUpdated } = updatedValidations;
        const withHyperlinks = nextHyperlinks?.length ? { ...restUpdated, hyperlinks: nextHyperlinks } : restUpdated;
        return sheet.id === id ? { ...withHyperlinks, name } : withHyperlinks;
      });
      if (charts) {
        charts = charts.map(chart => rewriteChartFormulaRefs(chart, source => rewriteSheetReferences(source, target.name, name)));
      }
      names = names.map(entry => {
        if (entry.formula === undefined) return entry;
        const rewritten = rewriteSheetReferences(entry.formula, target.name, name);
        return rewritten === entry.formula ? entry : { ...entry, formula: rewritten };
      });
    }
    label = 'Rename Sheet';
  } else if (change.kind === 'place' && !change.copy) {
    if (change.before !== id) {
      sheets.splice(index, 1);
      const before = change.before ? sheets.findIndex(sheet => sheet.id === change.before) : sheets.length;
      requireDocument(before >= 0, 'The destination worksheet no longer exists.');
      sheets.splice(before, 0, target);
    }
    label = 'Move Sheet';
  } else {
    requireDocument(sheets.length < documentLimits.sheets, `The workbook already has the maximum number of worksheets (${documentLimits.sheets}).`);
    let n = 1;
    while (sheets.some(sheet => sameSheet(sheet.name, 'Sheet' + n))) n++;
    const name = 'Sheet' + n;
    active = makeId();
    let next = emptySheet(active, name, change.kind === 'add' ? change.viewMode : undefined);
    let before = index;
    if (change.kind === 'add') {
      before += change.after ? 1 : 0;
      label = 'Insert Sheet';
    } else {
      before = change.before ? sheets.findIndex(sheet => sheet.id === change.before) : sheets.length;
      requireDocument(before >= 0, 'The destination worksheet no longer exists.');
      const copy = rewriteCells(target, source => rewriteSheetReferences(source, target.name, name));
      const copiedCf = cloneConditionalFormatsForSheetCopy(target.conditionalFormats, target.name, name, makeId);
      const copiedSparklines = cloneSparklineGroupsForSheetCopy(target.sparklineGroups, target.name, name, makeId);
      const copiedValidations = cloneDataValidationsForSheetCopy(target.dataValidations, target.name, name, makeId);
      const copiedHyperlinks = rewriteHyperlinksForSheetRename(target.hyperlinks, target.name, name);
      const copiedInk = target.inkStrokes?.length
        ? (() => {
            const groupMap = new Map<DocumentId, DocumentId>();
            return target.inkStrokes.map(stroke => {
              let nextGroupId: DocumentId | undefined;
              if (stroke.groupId) {
                nextGroupId = groupMap.get(stroke.groupId);
                if (!nextGroupId) {
                  nextGroupId = makeId();
                  groupMap.set(stroke.groupId, nextGroupId);
                }
              }
              const { groupId: _prevGroup, ...restStroke } = stroke;
              return {
                ...restStroke,
                id: makeId(),
                ...(nextGroupId ? { groupId: nextGroupId } : {}),
              };
            });
          })()
        : undefined;
      const { hidden: _copyHidden, hyperlinks: _origHyperlinks, inkStrokes: _origInk, ...copyVisible } = copy;
      next = withDataValidations(withSparklineGroups(
        withConditionalFormats({ ...copyVisible, id: active, name, ...(copiedHyperlinks?.length ? { hyperlinks: copiedHyperlinks } : {}), ...(copiedInk?.length ? { inkStrokes: copiedInk } : {}), cells: copy.cells.map(cell => {
          if (cell.spillKind === 'pivot') {
            const { spillOwner: _owner, spillKind: _kind, ...rest } = cell;
            return { ...rest, id: makeId() };
          }
          let content = cell.content;
          if (content.kind === 'python') {
            const blockId = makeId();
            content = { kind: 'python', blockId, source: content.source,
              ...(content.block && { block: { ...content.block, id: blockId } }) };
          }
          return { ...cell, id: makeId(), content };
        }) }, copiedCf),
        copiedSparklines,
      ), copiedValidations);
      const usedWorkbook = new Set(names.filter(e => e.scopeSheetId === undefined).map(entry => ordinalNameKey(entry.name)));
      const usedSheetLocal = new Set<string>();
      const copies = names.filter(entry => entry.scopeSheetId === id || (entry.scopeSheetId === undefined && entry.area.sheetId === id)).map(entry => {
        if (entry.scopeSheetId === id) {
          let candidate = entry.name;
          if (usedSheetLocal.has(ordinalNameKey(candidate))) {
            let suffix = 2;
            do { candidate = entry.name.slice(0, 254 - String(suffix).length) + '_' + suffix++; }
            while (usedSheetLocal.has(ordinalNameKey(candidate)));
          }
          usedSheetLocal.add(ordinalNameKey(candidate));
          return { ...entry, id: makeId(), name: candidate, scopeSheetId: active, area: { ...entry.area, sheetId: active } };
        }
        let suffix = 2;
        let candidate: string;
        do { candidate = entry.name.slice(0, 254 - String(suffix).length) + '_' + suffix++; }
        while (usedWorkbook.has(ordinalNameKey(candidate)));
        usedWorkbook.add(ordinalNameKey(candidate));
        return { ...entry, id: makeId(), name: candidate, area: { ...entry.area, sheetId: active } };
      });
      names = [...names, ...copies];
      if (charts) {
        const existingCharts = [...charts];
        const copiedCharts = existingCharts
          .filter(chart => chart.placement.sheetId === id)
          .map(chart => {
            const chartName = nextChartName({ ...document, charts: existingCharts });
            const cloned = rewriteChartFormulaRefs(
              {
                ...chart,
                id: makeId(),
                name: chartName,
                placement: { ...chart.placement, sheetId: active },
                series: chart.series.map(s => ({ ...s, id: makeId() })),
              },
              source => rewriteSheetReferences(source, target.name, name),
            );
            existingCharts.push(cloned);
            return cloned;
          });
        if (copiedCharts.length > 0) charts = existingCharts;
      }
      if (drawings) {
        const existingDrawings = [...drawings];
        const copiedDrawings = existingDrawings
          .filter(drawing => drawing.placement.sheetId === id)
          .map(drawing => {
            const drawingName = nextPictureName({ ...document, drawings: existingDrawings });
            const cloned = {
              ...drawing,
              id: makeId(),
              name: drawingName,
              placement: { ...drawing.placement, sheetId: active },
            };
            existingDrawings.push(cloned);
            return cloned;
          });
        if (copiedDrawings.length > 0) drawings = existingDrawings;
      }
      label = 'Copy Sheet';
    }
    sheets.splice(before, 0, next);
  }
  const { pivots: _oldPivots, charts: _oldCharts, drawings: _oldDrawings, media: _oldMedia, ...restDoc } = document;
  const nextDoc = {
    ...restDoc,
    sheets,
    names,
    ...(pivots ? { pivots } : {}),
    ...(charts ? { charts } : {}),
    ...(media ? { media } : {}),
    ...(drawings ? { drawings } : {}),
  };
  return { active, command: { kind: 'structure', label, document: nextDoc } satisfies StructureCommand };
}

function nearestVisible(sheets: readonly SheetDocument[], index: number): SheetDocument {
  for (let i = index; i < sheets.length; i++) if (!sheets[i]!.hidden) return sheets[i]!;
  for (let i = Math.min(index, sheets.length) - 1; i >= 0; i--) if (!sheets[i]!.hidden) return sheets[i]!;
  return sheets[0]!;
}

function rewriteCell(cell: CellDocument, rewrite: (source: string) => string): CellDocument {
  if (cell.content.kind === 'python') {
    const content = rewritePythonContent(cell.content, rewrite);
    return content === cell.content ? cell : { ...cell, content };
  }
  if (cell.content.kind !== 'formula') return cell;
  const source = rewrite(cell.content.source);
  if (source === cell.content.source) return cell;
  const { cache: _cache, ...rest } = cell;
  return { ...rest, content: { ...cell.content, source } };
}

function rewriteCells(sheet: SheetDocument, rewrite: (source: string) => string): SheetDocument {
  const cells = sheet.cells.map(cell => rewriteCell(cell, rewrite));
  return cells.some((cell, index) => cell !== sheet.cells[index]) ? { ...sheet, cells } : sheet;
}
function box(extent: CellExtent): ReferenceBox {
  return { top: extent.row, left: extent.column, bottom: extent.row + extent.rows - 1, right: extent.column + extent.columns - 1 };
}
function extent(box: ReferenceBox): CellExtent {
  return { row: box.top, column: box.left, rows: box.bottom - box.top + 1, columns: box.right - box.left + 1 };
}
function rangeShift(edit: AxisEdit, range: CellExtent) {
  const parts = shiftBox(edit, box(range));
  return parts?.length === 1 ? extent(parts[0]!) : undefined;
}

function shiftName(name: WorkbookName, id: string, edit: AxisEdit, sheetName: string): WorkbookName {
  if (name.formula !== undefined) {
    const contextSheetName = name.scopeSheetId === id ? sheetName : '';
    try {
      const shifted = shiftReferences(name.formula, contextSheetName, sheetName, edit);
      return shifted === name.formula ? name : { ...name, formula: shifted };
    } catch {
      return name;
    }
  }
  if (name.area.sheetId !== id || name.area.invalid) return name;
  const area = rangeShift(edit, name.area);
  const original = box(name.area);
  const intersectsLane = !edit.lane || original.left <= edit.lane[1] && original.right >= edit.lane[0];
  const removedHeader = name.isTable && name.design?.headerRow !== false && edit.axis === 'row' &&
    edit.delete && intersectsLane && name.area.row >= edit.start && name.area.row < edit.start + edit.count;
  if (!area || removedHeader) return { ...name, area: { ...name.area, invalid: true } };
  let next = { ...name, area: { ...name.area, ...area } };
  if (name.isTable && name.design?.headerRow === false && edit.axis === 'column' && name.headerLabels &&
      (!edit.lane || original.top >= edit.lane[0] && original.bottom <= edit.lane[1])) {
    const mapped = new Map(name.headerLabels.map((label, i) => [shiftIndex(edit, original.left + i), label]));
    const used = new Set([...mapped.values()].map(ordinalNameKey));
    const headerLabels = Array.from({ length: area.columns }, (_, i) => {
      const existing = mapped.get(area.column + i);
      if (existing !== undefined) return existing;
      const base = 'Column' + (i + 1);
      let label = base, suffix = 2;
      while (used.has(ordinalNameKey(label))) label = base + suffix++;
      used.add(ordinalNameKey(label));
      return label;
    });
    next = { ...next, headerLabels };
  }
  return next;
}

export function editAxis(basis: WorkbookSnapshot, id: string, edit: AxisEdit): StructureCommand {
  validateAxisEdit(edit);
  const target = basis.document.sheets.find(sheet => sheet.id === id);
  requireDocument(target, 'The worksheet no longer exists.');
  requireDocument(!isChartSheet(target), 'Cannot edit rows or columns on a chart sheet.');
  if (edit.axis === 'row') {
    assertSheetPermission(target, edit.delete ? 'deleteRows' : 'insertRows');
  } else {
    assertSheetPermission(target, edit.delete ? 'deleteColumns' : 'insertColumns');
  }
  const key = edit.axis === 'row' ? 'rows' : 'columns';
  const other = edit.axis === 'row' ? 'column' : 'row';
  const affected = edit.axis === 'row'
    ? { top: edit.start, bottom: axisLimit(edit.axis), left: edit.lane?.[0] ?? 1, right: edit.lane?.[1] ?? documentLimits.columns }
    : { left: edit.start, right: axisLimit(edit.axis), top: edit.lane?.[0] ?? 1, bottom: edit.lane?.[1] ?? documentLimits.rows };
  if (edit.lane) {
    assertSheetUnlockedForEdit(target, {
      row: affected.top,
      column: affected.left,
      rows: affected.bottom - affected.top + 1,
      columns: affected.right - affected.left + 1,
    }, unlockedRangesForSheet(basis, target.id));
  }
  requireDocument(!edit.lane || !target.merges.some(merge => intersection(box(merge), affected)),
    'Unmerge cells before shifting this lane.');
  if (edit.lane) {
    const affectedExtent: CellExtent = {
      row: affected.top,
      column: affected.left,
      rows: affected.bottom - affected.top + 1,
      columns: affected.right - affected.left + 1,
    };
    for (const cell of target.cells) {
      if (!isMultiCellCseAnchor(cell)) continue;
      const cseBox = cseExtentOf(cell)!;
      if (!extentsOverlap(cseBox, affectedExtent)) continue;
      const vertical = edit.axis === 'row';
      const first = vertical ? cseBox.column : cseBox.row;
      const last = vertical ? cseBox.column + cseBox.columns - 1 : cseBox.row + cseBox.rows - 1;
      requireDocument(edit.lane[0] <= first && edit.lane[1] >= last, CSE_PARTIAL_EDIT_MESSAGE);
    }
  }
  const tables = tablesOnSheet(basis.document, id);
  for (const table of tables) {
    if (!intersection(box(table.area), affected)) continue;
    const vertical = edit.axis === 'row';
    const first = vertical ? table.area.column : table.area.row;
    const last = vertical ? lastColumn(table.area) : lastRow(table.area);
    requireDocument(!edit.lane || (edit.lane[0] <= first && edit.lane[1] >= last),
      'Shift the full width or height of the table to keep its records together.');
    requireDocument(edit.delete || rangeShift(edit, table.area), 'Insertion would move a table beyond the worksheet boundary.');
    const design = tableDesign(table);
    if (edit.delete && vertical && design.totalRow) {
      const end = edit.start + edit.count - 1;
      requireDocument(end < lastRow(table.area) || edit.start > lastRow(table.area) || edit.start <= table.area.row,
        'Turn off the Total Row before deleting it.');
    }
  }
  const names = basis.document.names.map(name => shiftName(name, id, edit, target.name));
  function moved(index: number): number | undefined {
    const next = shiftIndex(edit, index);
    requireDocument(next !== undefined || edit.delete, 'Insertion would discard authored cells or dimensions at the worksheet boundary.');
    return next;
  }
  const sheetOrder = basis.document.sheets.map(sheet => sheet.name);
  const sheets = basis.document.sheets.map(sheet => {
    const nextCf = shiftConditionalFormats(
      sheet.conditionalFormats,
      sheet.name,
      target.name,
      sheet.id === id,
      edit,
      sheetOrder,
    );
    const nextSparklines = shiftSparklineGroups(
      sheet.sparklineGroups,
      sheet.name,
      target.name,
      sheet.id === id,
      edit,
      sheetOrder,
    );
    const nextValidations: readonly DataValidationRule[] | undefined = rewriteDataValidationsForAxisEdit(
      sheet.dataValidations,
      edit,
      target.name,
      sheet.name,
      sheetOrder,
    );
    const withOverlays = (s: SheetDocument) => {
      const base = withDataValidations(withSparklineGroups(withConditionalFormats(s, nextCf), nextSparklines), nextValidations);
      const nextHyperlinks = rewriteHyperlinksForAxisEdit(base.hyperlinks, edit, target.name, s.id === id, s.name);
      const { comments: _prevComments, hyperlinks: _prevHyperlinks, ...restSheet } = base;
      const nextComments = s.id === id ? rewriteCommentsForAxisEdit(base.comments, edit) : base.comments;
      return {
        ...restSheet,
        ...(nextComments?.length ? { comments: nextComments } : {}),
        ...(nextHyperlinks?.length ? { hyperlinks: nextHyperlinks } : {}),
      };
    };
    if (sheet.id !== id) {
      return withOverlays(
        rewriteCells(sheet, source => shiftReferences(source, sheet.name, target.name, edit, sheetOrder)),
      );
    }
    const cells = sheet.cells.flatMap(cell => {
      const hit = !edit.lane || cell[other] >= edit.lane[0] && cell[other] <= edit.lane[1];
      const index = hit ? moved(cell[edit.axis]) : cell[edit.axis];
      if (index === undefined) return [];
      const next = rewriteCell(cell, source => shiftReferences(source, sheet.name, target.name, edit, sheetOrder));
      return index === cell[edit.axis] ? [next] : [{ ...next, [edit.axis]: index }];
    });
    const dimensions = sheet[key].flatMap(dimension => {
      if (edit.lane) return [dimension];
      const index = moved(dimension.index);
      return index === undefined ? [] : [{ ...dimension, index }];
    });
    const merges = sheet.merges.flatMap(merge => {
      if (edit.lane) return [merge];
      const next = rangeShift(edit, merge);
      requireDocument(next || edit.delete, 'Insertion would discard a merged range at the worksheet boundary.');
      return next && next.rows * next.columns > 1 ? [next] : [];
    });
    const { filter, ...rest } = sheet;
    const owner = tables.find(table => ownsTableFilter(filter, table));
    if (edit.lane && !owner) return withOverlays({ ...sheet, cells });
    if (owner && names.find(name => name.id === owner.id)?.area.invalid) {
      return withOverlays({ ...rest, cells, merges, [key]: dimensions });
    }
    const nextFilter = filter && rangeShift(edit, filter);
    if (!filter || !nextFilter) return withOverlays({ ...rest, cells, merges, [key]: dimensions });
    const { sort, criteria } = filter;
    const shiftColumns = edit.axis === 'column' && (!edit.lane || edit.lane[0] <= filter.row && edit.lane[1] >= lastRow(filter));
    const column = sort && (shiftColumns ? shiftIndex(edit, sort.column) : sort.column);
    const nextCriteria = !shiftColumns ? criteria : criteria.flatMap(criterion => {
      const column = shiftIndex(edit, criterion.column);
      return column === undefined ? [] : [{ ...criterion, column }];
    });
    return withOverlays({ ...rest, cells, merges, [key]: dimensions, filter: {
      ...nextFilter, criteria: nextCriteria, ...(sort && column !== undefined && { sort: { ...sort, column } }),
    } });
  });
  const sheetsById = new Map(basis.document.sheets.map(sheet => [sheet.id, sheet.name]));
  const charts = basis.document.charts?.map(chart => {
    const localSheet = sheetsById.get(chart.placement.sheetId) ?? target.name;
    let next = rewriteChartFormulaRefs(
      chart,
      source => shiftReferences(source, localSheet, target.name, edit, sheetOrder),
    );
    if (next.placement.sheetId === id && next.placement.mode !== 'freeFloating' && !edit.lane) {
      const prevAxis = next.placement[edit.axis];
      const shifted = shiftIndex(edit, prevAxis);
      const nextAxis = shifted !== undefined
        ? shifted
        : Math.max(1, Math.min(axisLimit(edit.axis), edit.start));
      if (nextAxis !== prevAxis) {
        next = { ...next, placement: { ...next.placement, [edit.axis]: nextAxis } };
      }
    }
    return next;
  });
  const rawDrawings = basis.document.drawings?.flatMap(drawing => {
    if (drawing.placement.sheetId !== id || edit.lane) return [drawing];
    if (
      edit.delete &&
      drawing.kind === 'picture' &&
      drawing.inCell &&
      drawing.placement[edit.axis] >= edit.start &&
      drawing.placement[edit.axis] < edit.start + edit.count
    ) {
      return [];
    }
    const nextPlacement = adjustDrawingPlacementForAxisEdit(
      drawing.placement,
      edit.axis,
      edit.start,
      edit.delete ? -edit.count : edit.count,
    );
    return [nextPlacement === drawing.placement ? drawing : { ...drawing, placement: nextPlacement }];
  });
  const drawings = rawDrawings && rawDrawings.length > 0 ? rawDrawings : undefined;
  const media = pruneUnreferencedMedia(basis.document.media, drawings);
  const { charts: _oldCharts, media: _oldMedia, drawings: _oldDrawings, ...restBasis } = basis.document;
  return {
    kind: 'structure',
    document: {
      ...restBasis,
      sheets,
      names,
      ...(charts ? { charts } : {}),
      ...(media ? { media } : {}),
      ...(drawings ? { drawings } : {}),
    },
    label: (edit.delete ? 'Delete ' : 'Insert ') + (edit.lane ? 'cells' : edit.axis + 's'),
  };
}

export function changeDimensions(basis: WorkbookSnapshot, id: string, axis: Axis,
  changes: readonly AxisDimension[]): StructureCommand {
  const target = basis.document.sheets.find(sheet => sheet.id === id);
  requireDocument(target, 'The worksheet no longer exists.');
  requireDocument(!isChartSheet(target), 'Cannot resize rows or columns on a chart sheet.');
  assertSheetPermission(target, axis === 'row' ? 'formatRows' : 'formatColumns');
  const key = axis === 'row' ? 'rows' : 'columns';
  const dimensions = new Map(target[key].map(dimension => [dimension.index, dimension]));
  for (const patch of changes) {
    requireDocument(Number.isInteger(patch.index) && patch.index >= 1 && patch.index <= axisLimit(axis), 'Invalid dimension.');
    const next = { ...dimensions.get(patch.index), ...patch };
    if (isDimensionEmpty(next)) dimensions.delete(patch.index);
    else dimensions.set(patch.index, next);
  }
  const sheets = basis.document.sheets.map(sheet => sheet.id === id
    ? { ...sheet, [key]: [...dimensions.values()].sort((a, b) => a.index - b.index) } : sheet);
  return { kind: 'structure', document: { ...basis.document, sheets }, label: 'Size / visibility' };
}

export function setDefaultColumnWidth(basis: WorkbookSnapshot, id: string, size: number): StructureCommand {
  const target = basis.document.sheets.find(sheet => sheet.id === id);
  requireDocument(target, 'The worksheet no longer exists.');
  requireDocument(!isChartSheet(target), 'Cannot change column width on a chart sheet.');
  assertSheetPermission(target, 'formatColumns');
  requireDocument(Number.isFinite(size) && size >= 4 && size <= 4096, 'Default column width must be between 4 and 4096 pixels.');
  const sheets = basis.document.sheets.map(sheet => sheet.id === id
    ? { ...sheet, defaultColumnWidth: size } : sheet);
  return { kind: 'structure', document: { ...basis.document, sheets }, label: 'Default Width' };
}

export function setSheetTabColor(basis: WorkbookSnapshot, id: string, tabColor: string | undefined): StructureCommand {
  assertWorkbookStructureUnlocked(basis.document);
  const target = basis.document.sheets.find(sheet => sheet.id === id);
  requireDocument(target, 'The worksheet no longer exists.');
  if (tabColor !== undefined) {
    requireDocument(/^[0-9A-F]{6}$/u.test(tabColor), 'Sheet tab color must be a 6-digit uppercase hex RGB color.');
  }
  const sheets = basis.document.sheets.map(sheet => {
    if (sheet.id !== id) return sheet;
    if (tabColor === undefined) {
      const { tabColor: _removed, ...rest } = sheet;
      return rest;
    }
    return { ...sheet, tabColor };
  });
  return {
    kind: 'structure',
    document: { ...basis.document, sheets },
    label: tabColor ? 'Tab Color' : 'Clear Tab Color',
  };
}

export function unhideSheets(
  basis: WorkbookSnapshot,
  ids: readonly string[],
): { readonly command: StructureCommand; readonly active: string } {
  assertWorkbookStructureUnlocked(basis.document);
  const uniqueIds = [...new Set(ids.filter(Boolean))];
  requireDocument(uniqueIds.length > 0, 'Select at least one hidden sheet.');
  const idSet = new Set(uniqueIds);
  for (const id of uniqueIds) {
    const target = basis.document.sheets.find(sheet => sheet.id === id);
    requireDocument(target, 'The worksheet no longer exists.');
    requireDocument(Boolean(target.hidden), 'The selected worksheet is not hidden.');
  }
  const sheets = basis.document.sheets.map(sheet => {
    if (!idSet.has(sheet.id)) return sheet;
    const { hidden: _hidden, ...rest } = sheet;
    return rest;
  });
  return {
    command: {
      kind: 'structure',
      document: { ...basis.document, sheets },
      label: uniqueIds.length === 1 ? 'Unhide sheet' : 'Unhide sheets',
    },
    active: uniqueIds[0]!,
  };
}
