import {
  nextTimelineName,
  type CustomTimelineStyle,
  type CustomTimelineStyleId,
  type TimelineAnchor,
  type TimelineDocument,
  type TimelineLevel,
  type TimelineStyleId,
} from '../core/timeline';
import type { DocumentId, IdFactory, WorkbookDocument } from '../core/workbook';
import { requireDocument } from '../core/workbook-validation';
import { collectSheetFloatingRefs, reorderSheetFloating } from './drawing-commands';
import { materializePivotDocument } from './pivot-commands';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

function rematerializeConnectedPivots(
  document: WorkbookDocument,
  pivotIds: readonly DocumentId[],
  makeId: IdFactory,
  previousDocument: WorkbookDocument,
): WorkbookDocument {
  let doc = document;
  const idSet = new Set(pivotIds);
  for (const id of idSet) {
    const latest = (doc.pivots ?? []).find(p => p.id === id);
    if (!latest) continue;
    try {
      doc = materializePivotDocument(doc, latest, makeId, { previousDocument });
    } catch {
      // Keep current sheet state if a connected pivot cannot re-materialize.
    }
  }
  return doc;
}

export function insertTimelines(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  fieldNames: readonly string[],
  makeId: IdFactory,
): { readonly command: StructureCommand; readonly timelineIds: readonly DocumentId[] } {
  const pivot = (basis.document.pivots ?? []).find(p => p.id === pivotId);
  requireDocument(pivot, 'PivotTable no longer exists.');
  requireDocument(fieldNames.length > 0, 'Select at least one date field to insert a timeline.');

  const baseCol = (pivot.extent ? pivot.extent.column + pivot.extent.columns : pivot.target.column + 4) + 1;
  const baseRow = pivot.extent ? pivot.extent.row : pivot.target.row;
  const added: TimelineDocument[] = [];
  let runningDoc: WorkbookDocument = basis.document;

  for (let i = 0; i < fieldNames.length; i++) {
    const fieldName = fieldNames[i]!.trim();
    if (!fieldName) continue;
    const timeline: TimelineDocument = {
      id: makeId(),
      name: nextTimelineName(runningDoc, fieldName),
      caption: fieldName,
      sheetId: pivot.target.sheetId,
      fieldName,
      pivotIds: [pivot.id],
      anchor: {
        row: baseRow + i * 6,
        column: baseCol,
        offsetX: 0,
        offsetY: 0,
        width: 356,
        height: 144,
      },
      level: 'months',
      style: runningDoc.defaultTimelineStyle ?? 'TimeSlicerStyleLight1',
      showHeader: true,
      showSelectionLabel: true,
      showTimeLevel: true,
      showScrollbar: true,
      zIndex: collectSheetFloatingRefs(runningDoc, pivot.target.sheetId).length + 1,
    };
    added.push(timeline);
    runningDoc = { ...runningDoc, timelines: [...(runningDoc.timelines ?? []), timeline] };
  }

  return {
    command: {
      kind: 'structure',
      label: added.length === 1 ? 'Insert Timeline' : 'Insert Timelines',
      document: runningDoc,
    },
    timelineIds: added.map(t => t.id),
  };
}

export function setTimelineRange(
  basis: WorkbookSnapshot,
  timelineId: DocumentId,
  startDate: string | undefined,
  endDate: string | undefined,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.timelines ?? []).find(t => t.id === timelineId);
  requireDocument(current, 'Timeline no longer exists.');
  const { startDate: _s, endDate: _e, ...rest } = current;
  const next: TimelineDocument = startDate && endDate
    ? { ...rest, startDate, endDate }
    : rest;
  const docWithTimeline: WorkbookDocument = {
    ...basis.document,
    timelines: (basis.document.timelines ?? []).map(t => t.id === timelineId ? next : t),
  };
  return {
    kind: 'structure',
    label: 'Filter Timeline',
    document: rematerializeConnectedPivots(docWithTimeline, current.pivotIds, makeId, basis.document),
  };
}

export interface TimelinePatch {
  readonly name?: string;
  readonly caption?: string;
  readonly level?: TimelineLevel;
  readonly style?: TimelineStyleId;
  readonly anchor?: TimelineAnchor;
  readonly pivotIds?: readonly DocumentId[];
  readonly showHeader?: boolean;
  readonly showSelectionLabel?: boolean;
  readonly showTimeLevel?: boolean;
  readonly showScrollbar?: boolean;
  readonly altText?: string;
}

export function updateTimeline(
  basis: WorkbookSnapshot,
  timelineId: DocumentId,
  patch: TimelinePatch,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.timelines ?? []).find(t => t.id === timelineId);
  requireDocument(current, 'Timeline no longer exists.');
  const trimmedName = patch.name?.trim();
  const next: TimelineDocument = {
    ...current,
    ...(trimmedName ? { name: trimmedName } : {}),
    ...(patch.caption !== undefined && { caption: patch.caption }),
    ...(patch.level !== undefined && { level: patch.level }),
    ...(patch.style !== undefined && { style: patch.style }),
    ...(patch.anchor !== undefined && { anchor: patch.anchor }),
    ...(patch.pivotIds !== undefined && { pivotIds: patch.pivotIds }),
    ...(patch.showHeader !== undefined && { showHeader: patch.showHeader }),
    ...(patch.showSelectionLabel !== undefined && { showSelectionLabel: patch.showSelectionLabel }),
    ...(patch.showTimeLevel !== undefined && { showTimeLevel: patch.showTimeLevel }),
    ...(patch.showScrollbar !== undefined && { showScrollbar: patch.showScrollbar }),
    ...(patch.altText !== undefined && { altText: patch.altText }),
  };
  const docWithTimeline: WorkbookDocument = {
    ...basis.document,
    timelines: (basis.document.timelines ?? []).map(t => t.id === timelineId ? next : t),
  };
  const affectedPivots = patch.pivotIds !== undefined
    ? [...new Set([...current.pivotIds, ...patch.pivotIds])]
    : [];
  return {
    kind: 'structure',
    label: 'Update Timeline',
    document: affectedPivots.length > 0
      ? rematerializeConnectedPivots(docWithTimeline, affectedPivots, makeId, basis.document)
      : docWithTimeline,
  };
}

export type TimelineReorderAction = 'bringForward' | 'bringToFront' | 'sendBackward' | 'sendToBack';

export function reorderTimeline(
  basis: WorkbookSnapshot,
  timelineId: DocumentId,
  action: TimelineReorderAction,
): StructureCommand {
  const current = (basis.document.timelines ?? []).find(t => t.id === timelineId);
  requireDocument(current, 'Timeline no longer exists.');
  const nextDoc = reorderSheetFloating(
    basis.document,
    current.sheetId,
    entry => entry.kind === 'timeline' && entry.id === timelineId,
    action,
  );
  const label =
    action === 'bringToFront' ? 'Bring to Front' :
    action === 'bringForward' ? 'Bring Forward' :
    action === 'sendToBack' ? 'Send to Back' :
    'Send Backward';
  return {
    kind: 'structure',
    label,
    document: nextDoc,
  };
}

export function deleteTimeline(
  basis: WorkbookSnapshot,
  timelineId: DocumentId,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.timelines ?? []).find(t => t.id === timelineId);
  requireDocument(current, 'Timeline no longer exists.');
  const remaining = (basis.document.timelines ?? []).filter(t => t.id !== timelineId);
  const { timelines: _prev, ...restDoc } = basis.document;
  const docWithoutTimeline: WorkbookDocument = {
    ...restDoc,
    ...(remaining.length > 0 && { timelines: remaining }),
  };
  const wasFiltered = Boolean(current.startDate || current.endDate);
  return {
    kind: 'structure',
    label: 'Delete Timeline',
    document: wasFiltered
      ? rematerializeConnectedPivots(docWithoutTimeline, current.pivotIds, makeId, basis.document)
      : docWithoutTimeline,
  };
}

export function saveCustomTimelineStyle(
  basis: WorkbookSnapshot,
  style: CustomTimelineStyle,
  options?: { readonly applyToTimelineId?: DocumentId; readonly setAsDefault?: boolean },
): StructureCommand {
  const existing = basis.document.customTimelineStyles ?? [];
  const exists = existing.some(s => s.id === style.id);
  const customTimelineStyles = exists
    ? existing.map(s => (s.id === style.id ? style : s))
    : [...existing, style];
  const timelines = options?.applyToTimelineId && basis.document.timelines
    ? basis.document.timelines.map(t => (t.id === options.applyToTimelineId ? { ...t, style: style.id } : t))
    : basis.document.timelines;
  return {
    kind: 'structure',
    label: exists ? 'Modify Timeline Style' : 'New Timeline Style',
    document: {
      ...basis.document,
      customTimelineStyles,
      ...(timelines ? { timelines } : {}),
      ...(options?.setAsDefault ? { defaultTimelineStyle: style.id } : {}),
    },
  };
}

export function deleteCustomTimelineStyle(
  basis: WorkbookSnapshot,
  styleId: CustomTimelineStyleId,
): StructureCommand {
  const existing = basis.document.customTimelineStyles ?? [];
  requireDocument(existing.some(s => s.id === styleId), 'Custom timeline style not found.');
  const remaining = existing.filter(s => s.id !== styleId);
  const { customTimelineStyles: _c, defaultTimelineStyle: _d, ...rest } = basis.document;
  const nextDefault = basis.document.defaultTimelineStyle === styleId ? undefined : basis.document.defaultTimelineStyle;
  const nextTimelines = basis.document.timelines?.map(t =>
    t.style === styleId ? { ...t, style: 'TimeSlicerStyleLight1' as const } : t,
  );
  return {
    kind: 'structure',
    label: 'Delete Timeline Style',
    document: {
      ...rest,
      ...(remaining.length > 0 ? { customTimelineStyles: remaining } : {}),
      ...(nextDefault ? { defaultTimelineStyle: nextDefault } : {}),
      ...(nextTimelines ? { timelines: nextTimelines } : {}),
    },
  };
}

export function setDefaultTimelineStyle(
  basis: WorkbookSnapshot,
  styleId: TimelineStyleId,
): StructureCommand {
  return {
    kind: 'structure',
    label: 'Set Default Timeline Style',
    document: {
      ...basis.document,
      defaultTimelineStyle: styleId,
    },
  };
}

export function setPivotFilterConnections(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  slicerIds: readonly DocumentId[],
  timelineIds: readonly DocumentId[],
  makeId: IdFactory,
): StructureCommand {
  const pivot = (basis.document.pivots ?? []).find(p => p.id === pivotId);
  requireDocument(pivot, 'PivotTable no longer exists.');
  const slicerSet = new Set(slicerIds);
  const timelineSet = new Set(timelineIds);

  const nextSlicers = basis.document.slicers?.map(s => {
    const shouldConnect = slicerSet.has(s.id);
    const isConnected = s.pivotIds.includes(pivotId);
    if (shouldConnect === isConnected) return s;
    const pivotIds = shouldConnect
      ? [...s.pivotIds, pivotId]
      : s.pivotIds.filter(id => id !== pivotId);
    return { ...s, pivotIds };
  });

  const nextTimelines = basis.document.timelines?.map(t => {
    const shouldConnect = timelineSet.has(t.id);
    const isConnected = t.pivotIds.includes(pivotId);
    if (shouldConnect === isConnected) return t;
    const pivotIds = shouldConnect
      ? [...t.pivotIds, pivotId]
      : t.pivotIds.filter(id => id !== pivotId);
    return { ...t, pivotIds };
  });

  const updatedDoc: WorkbookDocument = {
    ...basis.document,
    ...(nextSlicers ? { slicers: nextSlicers } : {}),
    ...(nextTimelines ? { timelines: nextTimelines } : {}),
  };

  return {
    kind: 'structure',
    label: 'Filter Connections',
    document: rematerializeConnectedPivots(updatedDoc, [pivotId], makeId, basis.document),
  };
}
