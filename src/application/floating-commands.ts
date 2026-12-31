import { nextChartName, type ChartDocument, type ChartPlacement } from '../core/chart';
import {
  nextConnectorName,
  nextPictureName,
  nextShapeName,
  pruneUnreferencedMedia,
  type DrawingObject,
  type DrawingPlacement,
  type MediaAsset,
} from '../core/drawing';
import {
  inkLimits,
  nextInkName,
  simplifyInkPoints,
  translateInkPoints,
  type InkPoint,
  type InkStroke,
} from '../core/ink';
import { nextSlicerName, type SlicerAnchor, type SlicerDocument } from '../core/slicer';
import { nextTimelineName, type TimelineAnchor, type TimelineDocument } from '../core/timeline';
import type { DocumentId, IdFactory, WorkbookDocument } from '../core/workbook';
import { requireDocument } from '../core/workbook-validation';
import {
  applyOrderedZIndices,
  collectSheetFloatingRefs,
  nextSheetFloatingZIndex,
  reorderSheetFloating,
  type DrawingReorderAction,
  type FloatingRef,
} from './drawing-commands';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

export type FloatingObjectKind = 'drawing' | 'chart' | 'ink' | 'slicer' | 'timeline';

export interface FloatingObjectRef {
  readonly kind: FloatingObjectKind;
  readonly id: DocumentId;
}

export interface FloatingCapabilities {
  readonly rotate: boolean;
}

export function capabilitiesForKind(kind: FloatingObjectKind): FloatingCapabilities {
  return { rotate: kind !== 'chart' && kind !== 'slicer' && kind !== 'timeline' };
}

/**
 * Computes whether Rotate/Flip actions should be enabled for the active selection.
 * - Single group: rotation is permitted only when every member is rotatable (so any group with a chart disables rotation, matching Excel).
 * - Ungrouped multi-selection: rotation is enabled when any member is rotatable (charts are skipped).
 */
export function canRotateFloatingSelection(refs: readonly FloatingObjectRef[], isSingleGroup: boolean): boolean {
  if (refs.length === 0) return false;
  if (isSingleGroup) return refs.every(ref => capabilitiesForKind(ref.kind).rotate);
  return refs.some(ref => capabilitiesForKind(ref.kind).rotate);
}

function replaceWorkbookVisuals(
  document: WorkbookDocument,
  nextDrawings: readonly DrawingObject[] | undefined,
  nextMedia: readonly MediaAsset[] | undefined,
  nextCharts: readonly ChartDocument[] | undefined,
): WorkbookDocument {
  const { drawings: _d, media: _m, charts: _c, ...rest } = document;
  const prunedMedia = pruneUnreferencedMedia(nextMedia, nextDrawings);
  return {
    ...rest,
    ...(prunedMedia && prunedMedia.length > 0 ? { media: prunedMedia } : {}),
    ...(nextDrawings && nextDrawings.length > 0 ? { drawings: nextDrawings } : {}),
    ...(nextCharts && nextCharts.length > 0 ? { charts: nextCharts } : {}),
  };
}

function refKey(kind: FloatingObjectKind, id: DocumentId): string {
  return `${kind}:${id}`;
}

export function expandFloatingGroupRefs(
  document: WorkbookDocument,
  sheetId: DocumentId,
  refs: readonly FloatingObjectRef[],
): {
  readonly drawingIds: Set<DocumentId>;
  readonly chartIds: Set<DocumentId>;
  readonly inkIds: Set<DocumentId>;
  readonly slicerIds: Set<DocumentId>;
  readonly timelineIds: Set<DocumentId>;
} {
  const drawingIds = new Set<DocumentId>();
  const chartIds = new Set<DocumentId>();
  const inkIds = new Set<DocumentId>();
  const slicerIds = new Set<DocumentId>();
  const timelineIds = new Set<DocumentId>();
  const touchedGroups = new Set<DocumentId>();

  const existingDrawings = (document.drawings ?? []).filter(
    d => d.placement.sheetId === sheetId && !(d.kind === 'picture' && d.inCell) && !d.hidden,
  );
  const existingCharts = (document.charts ?? []).filter(c => c.placement.sheetId === sheetId);
  const sheet = document.sheets.find(s => s.id === sheetId);
  const existingInk = (sheet?.inkStrokes ?? []).filter(s => !s.hidden);
  const existingSlicers = (document.slicers ?? []).filter(s => s.sheetId === sheetId);
  const existingTimelines = (document.timelines ?? []).filter(t => t.sheetId === sheetId);

  for (const ref of refs) {
    if (ref.kind === 'drawing') {
      const d = existingDrawings.find(item => item.id === ref.id);
      if (d) {
        drawingIds.add(d.id);
        if (d.groupId) touchedGroups.add(d.groupId);
      }
    } else if (ref.kind === 'chart') {
      const c = existingCharts.find(item => item.id === ref.id);
      if (c) {
        chartIds.add(c.id);
        if (c.groupId) touchedGroups.add(c.groupId);
      }
    } else if (ref.kind === 'slicer') {
      const sl = existingSlicers.find(item => item.id === ref.id);
      if (sl) {
        slicerIds.add(sl.id);
        if (sl.groupId) touchedGroups.add(sl.groupId);
      }
    } else if (ref.kind === 'timeline') {
      const tl = existingTimelines.find(item => item.id === ref.id);
      if (tl) {
        timelineIds.add(tl.id);
        if (tl.groupId) touchedGroups.add(tl.groupId);
      }
    } else {
      const s = existingInk.find(item => item.id === ref.id);
      if (s) {
        inkIds.add(s.id);
        if (s.groupId) touchedGroups.add(s.groupId);
      }
    }
  }

  if (touchedGroups.size > 0) {
    for (const d of existingDrawings) {
      if (d.groupId && touchedGroups.has(d.groupId)) drawingIds.add(d.id);
    }
    for (const c of existingCharts) {
      if (c.groupId && touchedGroups.has(c.groupId)) chartIds.add(c.id);
    }
    for (const s of existingInk) {
      if (s.groupId && touchedGroups.has(s.groupId)) inkIds.add(s.id);
    }
    for (const sl of existingSlicers) {
      if (sl.groupId && touchedGroups.has(sl.groupId)) slicerIds.add(sl.id);
    }
    for (const tl of existingTimelines) {
      if (tl.groupId && touchedGroups.has(tl.groupId)) timelineIds.add(tl.id);
    }
  }

  return { drawingIds, chartIds, inkIds, slicerIds, timelineIds };
}

export function groupFloatingObjects(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  refs: readonly FloatingObjectRef[],
  makeId: IdFactory,
): StructureCommand {
  const { drawingIds, chartIds, inkIds, slicerIds, timelineIds } = expandFloatingGroupRefs(basis.document, sheetId, refs);
  const totalCount = drawingIds.size + chartIds.size + inkIds.size + slicerIds.size + timelineIds.size;
  requireDocument(totalCount >= 2, 'Select at least two floating objects to group.');
  requireDocument(basis.document.sheets.some(s => s.id === sheetId), 'Target worksheet no longer exists.');

  const groupId = makeId();
  const nextDrawings = (basis.document.drawings ?? []).map(item =>
    item.placement.sheetId === sheetId && drawingIds.has(item.id) ? { ...item, groupId } : item,
  );
  const nextCharts = (basis.document.charts ?? []).map(item =>
    item.placement.sheetId === sheetId && chartIds.has(item.id) ? { ...item, groupId } : item,
  );
  const nextSlicers = slicerIds.size > 0
    ? (basis.document.slicers ?? []).map(item =>
        item.sheetId === sheetId && slicerIds.has(item.id) ? { ...item, groupId } : item,
      )
    : basis.document.slicers;
  const nextTimelines = timelineIds.size > 0
    ? (basis.document.timelines ?? []).map(item =>
        item.sheetId === sheetId && timelineIds.has(item.id) ? { ...item, groupId } : item,
      )
    : basis.document.timelines;
  const nextSheets = basis.document.sheets.map(s => {
    if (s.id !== sheetId || inkIds.size === 0 || !s.inkStrokes?.length) return s;
    return {
      ...s,
      inkStrokes: s.inkStrokes.map(stroke => (inkIds.has(stroke.id) ? { ...stroke, groupId } : stroke)),
    };
  });

  const combined = collectSheetFloatingRefs(basis.document, sheetId);
  const isTarget = (entry: FloatingRef) =>
    (entry.kind === 'drawing' && drawingIds.has(entry.id)) ||
    (entry.kind === 'chart' && chartIds.has(entry.id)) ||
    (entry.kind === 'ink' && inkIds.has(entry.id)) ||
    (entry.kind === 'slicer' && slicerIds.has(entry.id)) ||
    (entry.kind === 'timeline' && timelineIds.has(entry.id));

  const unitEntries = combined.filter(isTarget);
  let lastTargetIdx = -1;
  for (let i = combined.length - 1; i >= 0; i -= 1) {
    if (isTarget(combined[i]!)) {
      lastTargetIdx = i;
      break;
    }
  }
  const rest = combined.filter(entry => !isTarget(entry));
  const insertAt = lastTargetIdx >= 0
    ? combined.slice(0, lastTargetIdx + 1).filter(entry => !isTarget(entry)).length
    : rest.length;
  const ordered = [...rest.slice(0, insertAt), ...unitEntries, ...rest.slice(insertAt)];

  const baseDoc: WorkbookDocument = {
    ...(inkIds.size > 0 ? { ...basis.document, sheets: nextSheets } : basis.document),
    ...(nextSlicers !== undefined ? { slicers: nextSlicers } : {}),
    ...(nextTimelines !== undefined ? { timelines: nextTimelines } : {}),
  };
  const docWithGroups = replaceWorkbookVisuals(
    baseDoc,
    nextDrawings,
    basis.document.media,
    nextCharts,
  );
  const nextDoc = applyOrderedZIndices(docWithGroups, sheetId, ordered);

  return {
    kind: 'structure',
    label: 'Group Objects',
    document: nextDoc,
  };
}

export function ungroupFloatingObjects(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  groupIds: readonly DocumentId[],
): StructureCommand {
  const targetGroups = new Set(groupIds);
  requireDocument(targetGroups.size > 0, 'No group selected.');
  let changed = false;

  const nextDrawings = (basis.document.drawings ?? []).map(item => {
    if (item.placement.sheetId !== sheetId || !item.groupId || !targetGroups.has(item.groupId)) return item;
    changed = true;
    const { groupId: _removed, ...rest } = item;
    return rest;
  });
  const nextCharts = (basis.document.charts ?? []).map(item => {
    if (item.placement.sheetId !== sheetId || !item.groupId || !targetGroups.has(item.groupId)) return item;
    changed = true;
    const { groupId: _removed, ...rest } = item;
    return rest;
  });
  const nextSlicers = basis.document.slicers?.map(item => {
    if (item.sheetId !== sheetId || !item.groupId || !targetGroups.has(item.groupId)) return item;
    changed = true;
    const { groupId: _removed, ...rest } = item;
    return rest;
  });
  const nextTimelines = basis.document.timelines?.map(item => {
    if (item.sheetId !== sheetId || !item.groupId || !targetGroups.has(item.groupId)) return item;
    changed = true;
    const { groupId: _removed, ...rest } = item;
    return rest;
  });
  const nextSheets = basis.document.sheets.map(s => {
    if (s.id !== sheetId || !s.inkStrokes?.length) return s;
    let sheetChanged = false;
    const nextInk = s.inkStrokes.map(stroke => {
      if (!stroke.groupId || !targetGroups.has(stroke.groupId)) return stroke;
      sheetChanged = true;
      changed = true;
      const { groupId: _removed, ...rest } = stroke;
      return rest;
    });
    return sheetChanged ? { ...s, inkStrokes: nextInk } : s;
  });

  requireDocument(changed, 'Selected group no longer exists.');
  return {
    kind: 'structure',
    label: 'Ungroup Objects',
    document: replaceWorkbookVisuals(
      {
        ...basis.document,
        sheets: nextSheets,
        ...(nextSlicers ? { slicers: nextSlicers } : {}),
        ...(nextTimelines ? { timelines: nextTimelines } : {}),
      },
      nextDrawings,
      basis.document.media,
      nextCharts,
    ),
  };
}

export function reorderFloatingObjects(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  refs: readonly FloatingObjectRef[],
  action: DrawingReorderAction,
): StructureCommand {
  const { drawingIds, chartIds, inkIds, slicerIds, timelineIds } = expandFloatingGroupRefs(basis.document, sheetId, refs);
  const totalCount = drawingIds.size + chartIds.size + inkIds.size + slicerIds.size + timelineIds.size;
  requireDocument(totalCount > 0, 'Select at least one floating object.');

  const keySet = new Set<string>([
    ...[...drawingIds].map(id => refKey('drawing', id)),
    ...[...chartIds].map(id => refKey('chart', id)),
    ...[...inkIds].map(id => refKey('ink', id)),
    ...[...slicerIds].map(id => refKey('slicer', id)),
    ...[...timelineIds].map(id => refKey('timeline', id)),
  ]);

  const nextDoc = reorderSheetFloating(
    basis.document,
    sheetId,
    entry => keySet.has(refKey(entry.kind, entry.id)),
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

export function updateFloatingPlacements(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  updates: {
    readonly drawings?: readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[];
    readonly charts?: readonly { readonly id: DocumentId; readonly patch: Partial<ChartPlacement> }[];
    readonly ink?: readonly { readonly id: DocumentId; readonly points: readonly InkPoint[] }[];
    readonly slicers?: readonly { readonly id: DocumentId; readonly patch: Partial<SlicerAnchor> }[];
    readonly timelines?: readonly { readonly id: DocumentId; readonly patch: Partial<TimelineAnchor> }[];
  },
  label = 'Move/Resize Objects',
): StructureCommand {
  const drawingMap = new Map((updates.drawings ?? []).map(u => [u.id, u.patch]));
  const chartMap = new Map((updates.charts ?? []).map(u => [u.id, u.patch]));
  const inkMap = new Map((updates.ink ?? []).map(u => [u.id, u.points]));
  const slicerMap = new Map((updates.slicers ?? []).map(u => [u.id, u.patch]));
  const timelineMap = new Map((updates.timelines ?? []).map(u => [u.id, u.patch]));
  requireDocument(
    drawingMap.size + chartMap.size + inkMap.size + slicerMap.size + timelineMap.size > 0,
    'No object placement updates supplied.',
  );

  const nextDrawings = (basis.document.drawings ?? []).map(item => {
    const patch = drawingMap.get(item.id);
    if (!patch) return item;
    const merged = { ...item.placement, ...patch } as Record<string, unknown>;
    for (const key of Object.keys(merged)) {
      if (merged[key] === undefined) delete merged[key];
    }
    return { ...item, placement: merged as unknown as DrawingPlacement };
  });

  const nextCharts = (basis.document.charts ?? []).map(item => {
    const patch = chartMap.get(item.id);
    if (!patch) return item;
    return { ...item, placement: { ...item.placement, ...patch } };
  });

  const nextSlicers = slicerMap.size > 0
    ? basis.document.slicers?.map(item => {
        const patch = slicerMap.get(item.id);
        if (!patch) return item;
        return { ...item, anchor: { ...item.anchor, ...patch } };
      })
    : basis.document.slicers;

  const nextTimelines = timelineMap.size > 0
    ? basis.document.timelines?.map(item => {
        const patch = timelineMap.get(item.id);
        if (!patch) return item;
        return { ...item, anchor: { ...item.anchor, ...patch } };
      })
    : basis.document.timelines;

  const nextSheets = inkMap.size > 0
    ? basis.document.sheets.map(s => {
        if (s.id !== sheetId || !s.inkStrokes?.length) return s;
        let sheetChanged = false;
        const nextInk = s.inkStrokes.map(stroke => {
          const pts = inkMap.get(stroke.id);
          if (!pts) return stroke;
          sheetChanged = true;
          return { ...stroke, points: simplifyInkPoints(pts, 0.25, inkLimits.maxPointsPerStroke) };
        });
        return sheetChanged ? { ...s, inkStrokes: nextInk } : s;
      })
    : basis.document.sheets;

  return {
    kind: 'structure',
    label,
    document: replaceWorkbookVisuals(
      {
        ...basis.document,
        sheets: nextSheets,
        ...(nextSlicers ? { slicers: nextSlicers } : {}),
        ...(nextTimelines ? { timelines: nextTimelines } : {}),
      },
      nextDrawings,
      basis.document.media,
      nextCharts,
    ),
  };
}

export function deleteFloatingObjects(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  refs: readonly FloatingObjectRef[],
): StructureCommand {
  const drawingSet = new Set(refs.filter(r => r.kind === 'drawing').map(r => r.id));
  const chartSet = new Set(refs.filter(r => r.kind === 'chart').map(r => r.id));
  const inkSet = new Set(refs.filter(r => r.kind === 'ink').map(r => r.id));
  const slicerSet = new Set(refs.filter(r => r.kind === 'slicer').map(r => r.id));
  const timelineSet = new Set(refs.filter(r => r.kind === 'timeline').map(r => r.id));
  requireDocument(
    drawingSet.size + chartSet.size + inkSet.size + slicerSet.size + timelineSet.size > 0,
    'Select at least one object to delete.',
  );

  const nextDrawings = (basis.document.drawings ?? []).filter(item => !drawingSet.has(item.id));
  const nextCharts = (basis.document.charts ?? []).filter(item => !chartSet.has(item.id));
  const nextSlicers = basis.document.slicers?.filter(item => !slicerSet.has(item.id));
  const nextTimelines = basis.document.timelines?.filter(item => !timelineSet.has(item.id));
  const nextSheets = inkSet.size > 0
    ? basis.document.sheets.map(s => {
        if (s.id !== sheetId || !s.inkStrokes?.length) return s;
        return { ...s, inkStrokes: s.inkStrokes.filter(stroke => !inkSet.has(stroke.id)) };
      })
    : basis.document.sheets;

  const { slicers: _s, timelines: _t, ...restDoc } = basis.document;
  return {
    kind: 'structure',
    label: 'Delete Objects',
    document: replaceWorkbookVisuals(
      {
        ...restDoc,
        sheets: nextSheets,
        ...(nextSlicers && nextSlicers.length > 0 ? { slicers: nextSlicers } : {}),
        ...(nextTimelines && nextTimelines.length > 0 ? { timelines: nextTimelines } : {}),
      },
      nextDrawings,
      basis.document.media,
      nextCharts,
    ),
  };
}

export interface FloatingClipboardPayload {
  readonly drawings: readonly DrawingObject[];
  readonly media: readonly MediaAsset[];
  readonly charts: readonly ChartDocument[];
  readonly inkStrokes: readonly InkStroke[];
  readonly slicers?: readonly SlicerDocument[];
  readonly timelines?: readonly TimelineDocument[];
}

export function pasteFloatingObjects(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  payload: FloatingClipboardPayload,
  makeId: IdFactory,
  offsetPx = 18,
  label = 'Paste Objects',
): {
  readonly command: StructureCommand;
  readonly createdDrawingIds: readonly DocumentId[];
  readonly createdChartIds: readonly DocumentId[];
  readonly createdInkIds: readonly DocumentId[];
  readonly createdSlicerIds: readonly DocumentId[];
  readonly createdTimelineIds: readonly DocumentId[];
} {
  requireDocument(basis.document.sheets.some(s => s.id === sheetId), 'Target worksheet no longer exists.');

  let nextZ = nextSheetFloatingZIndex(basis.document, sheetId);
  const groupMap = new Map<DocumentId, DocumentId>();
  const resolveGroupId = (oldGroupId: DocumentId | undefined): DocumentId | undefined => {
    if (!oldGroupId) return undefined;
    let mapped = groupMap.get(oldGroupId);
    if (!mapped) {
      mapped = makeId();
      groupMap.set(oldGroupId, mapped);
    }
    return mapped;
  };

  let workingMedia = [...(basis.document.media ?? [])];
  const mediaIdMap = new Map<DocumentId, DocumentId>();
  const ensureMedia = (oldMediaId: DocumentId): DocumentId => {
    const mapped = mediaIdMap.get(oldMediaId);
    if (mapped) return mapped;
    const srcAsset = payload.media.find(m => m.id === oldMediaId) ?? workingMedia.find(m => m.id === oldMediaId);
    if (!srcAsset) return oldMediaId;
    const existing = workingMedia.find(
      m => m.id === srcAsset.id || (m.mimeType === srcAsset.mimeType && m.dataBase64 === srcAsset.dataBase64),
    );
    if (existing) {
      mediaIdMap.set(oldMediaId, existing.id);
      return existing.id;
    }
    const createdAsset: MediaAsset = { ...srcAsset, id: makeId() };
    workingMedia.push(createdAsset);
    mediaIdMap.set(oldMediaId, createdAsset.id);
    return createdAsset.id;
  };

  const workingDrawings = [...(basis.document.drawings ?? [])];
  const createdDrawingIds: DocumentId[] = [];
  for (const src of payload.drawings) {
    const newId = makeId();
    const nextGroup = resolveGroupId(src.groupId);
    const sameSheet = src.placement.sheetId === sheetId;
    const nextOffsetX = Math.max(-4096, Math.min(4096, src.placement.offsetX + (sameSheet ? offsetPx : 0)));
    const nextOffsetY = Math.max(-4096, Math.min(4096, src.placement.offsetY + (sameSheet ? offsetPx : 0)));
    const docForName: WorkbookDocument = { ...basis.document, drawings: workingDrawings };
    const { groupId: _oldG, ...restDrawing } = src;
    let cloned: DrawingObject;
    if (src.kind === 'picture') {
      const nextMediaId = ensureMedia(src.mediaId);
      const { groupId: _g, inCell: _ic, ...restPic } = src;
      cloned = {
        ...restPic,
        id: newId,
        name: nextPictureName(docForName),
        mediaId: nextMediaId,
        placement: {
          ...src.placement,
          sheetId,
          offsetX: nextOffsetX,
          offsetY: nextOffsetY,
          zIndex: nextZ++,
        },
        ...(nextGroup ? { groupId: nextGroup } : {}),
      };
    } else if (src.kind === 'shape') {
      const { groupId: _g, ...restShape } = src;
      cloned = {
        ...restShape,
        id: newId,
        name: nextShapeName(docForName, src.preset),
        ...(src.fill?.kind === 'picture' && src.fill.mediaId
          ? { fill: { kind: 'picture', mediaId: ensureMedia(src.fill.mediaId) } }
          : {}),
        placement: {
          ...src.placement,
          sheetId,
          offsetX: nextOffsetX,
          offsetY: nextOffsetY,
          zIndex: nextZ++,
        },
        ...(nextGroup ? { groupId: nextGroup } : {}),
      };
    } else {
      const { groupId: _g, ...restConn } = src;
      cloned = {
        ...restConn,
        id: newId,
        name: nextConnectorName(docForName, src.routing),
        placement: {
          ...src.placement,
          sheetId,
          offsetX: nextOffsetX,
          offsetY: nextOffsetY,
          zIndex: nextZ++,
        },
        ...(nextGroup ? { groupId: nextGroup } : {}),
      };
    }
    void restDrawing;
    workingDrawings.push(cloned);
    createdDrawingIds.push(newId);
  }

  const workingCharts = [...(basis.document.charts ?? [])];
  const createdChartIds: DocumentId[] = [];
  for (const src of payload.charts) {
    const newId = makeId();
    const nextGroup = resolveGroupId(src.groupId);
    const sameSheet = src.placement.sheetId === sheetId;
    const nextOffsetX = Math.max(-4096, Math.min(4096, src.placement.offsetX + (sameSheet ? offsetPx : 0)));
    const nextOffsetY = Math.max(-4096, Math.min(4096, src.placement.offsetY + (sameSheet ? offsetPx : 0)));
    const docForName: WorkbookDocument = { ...basis.document, charts: workingCharts };
    const { groupId: _oldG, ...restChart } = src;
    const cloned: ChartDocument = {
      ...restChart,
      id: newId,
      name: nextChartName(docForName),
      placement: {
        ...src.placement,
        sheetId,
        offsetX: nextOffsetX,
        offsetY: nextOffsetY,
        zIndex: nextZ++,
      },
      ...(nextGroup ? { groupId: nextGroup } : {}),
    };
    workingCharts.push(cloned);
    createdChartIds.push(newId);
  }

  const targetSheet = basis.document.sheets.find(s => s.id === sheetId)!;
  const workingInk = [...(targetSheet.inkStrokes ?? [])];
  const createdInkIds: DocumentId[] = [];
  for (const src of payload.inkStrokes) {
    const newId = makeId();
    const nextGroup = resolveGroupId(src.groupId);
    const { groupId: _oldG, ...restStroke } = src;
    const cloned: InkStroke = {
      ...restStroke,
      id: newId,
      name: nextInkName(workingInk),
      points: translateInkPoints(src.points, offsetPx, offsetPx),
      zIndex: nextZ++,
      ...(nextGroup ? { groupId: nextGroup } : {}),
    };
    workingInk.push(cloned);
    createdInkIds.push(newId);
  }

  const workingSlicers = [...(basis.document.slicers ?? [])];
  const createdSlicerIds: DocumentId[] = [];
  for (const src of payload.slicers ?? []) {
    const newId = makeId();
    const nextGroup = resolveGroupId(src.groupId);
    const sameSheet = src.sheetId === sheetId;
    const { groupId: _oldG, ...restSlicer } = src;
    const cloned: SlicerDocument = {
      ...restSlicer,
      id: newId,
      name: nextSlicerName({ ...basis.document, slicers: workingSlicers }, src.name),
      sheetId,
      anchor: {
        ...src.anchor,
        offsetX: (src.anchor.offsetX ?? 0) + (sameSheet ? offsetPx : 0),
        offsetY: (src.anchor.offsetY ?? 0) + (sameSheet ? offsetPx : 0),
      },
      zIndex: nextZ++,
      ...(nextGroup ? { groupId: nextGroup } : {}),
    };
    workingSlicers.push(cloned);
    createdSlicerIds.push(newId);
  }

  const workingTimelines = [...(basis.document.timelines ?? [])];
  const createdTimelineIds: DocumentId[] = [];
  for (const src of payload.timelines ?? []) {
    const newId = makeId();
    const nextGroup = resolveGroupId(src.groupId);
    const sameSheet = src.sheetId === sheetId;
    const { groupId: _oldG, ...restTimeline } = src;
    const cloned: TimelineDocument = {
      ...restTimeline,
      id: newId,
      name: nextTimelineName({ ...basis.document, timelines: workingTimelines }, src.name),
      sheetId,
      anchor: {
        ...src.anchor,
        offsetX: (src.anchor.offsetX ?? 0) + (sameSheet ? offsetPx : 0),
        offsetY: (src.anchor.offsetY ?? 0) + (sameSheet ? offsetPx : 0),
      },
      zIndex: nextZ++,
      ...(nextGroup ? { groupId: nextGroup } : {}),
    };
    workingTimelines.push(cloned);
    createdTimelineIds.push(newId);
  }

  const nextSheets = createdInkIds.length > 0
    ? basis.document.sheets.map(s => (s.id === sheetId ? { ...s, inkStrokes: workingInk } : s))
    : basis.document.sheets;

  return {
    command: {
      kind: 'structure',
      label,
      document: replaceWorkbookVisuals(
        {
          ...basis.document,
          sheets: nextSheets,
          ...(workingSlicers.length > 0 ? { slicers: workingSlicers } : {}),
          ...(workingTimelines.length > 0 ? { timelines: workingTimelines } : {}),
        },
        workingDrawings,
        workingMedia,
        workingCharts,
      ),
    },
    createdDrawingIds,
    createdChartIds,
    createdInkIds,
    createdSlicerIds,
    createdTimelineIds,
  };
}
