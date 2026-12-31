import type { ChartDocument } from '../core/chart';
import type { SlicerAnchor } from '../core/slicer';
import { assertSheetPermission } from '../core/protection';
import {
  decodeBase64Bytes,
  encodeBase64Bytes,
  inspectMediaBytes,
  mediaLimits,
  nextConnectorName,
  nextPictureName,
  nextShapeName,
  normalizeDrawing3dEffects,
  pruneUnreferencedMedia,
  type ConnectorObject,
  type ConnectorPoint,
  type DefaultShapeStyle,
  type DrawingBorderStyle,
  type DrawingFillStyle,
  type DrawingHyperlink,
  type DrawingObject,
  type DrawingPlacement,
  type DrawingPlacementMode,
  type DrawingTextRun,
  type DrawingTextStyle,
  type MediaAsset,
  type MediaMimeType,
  type PictureAdjustments,
  type PictureCrop,
  type PictureEffects,
  type PictureObject,
  type ShapeCustomSubpath,
  type ShapeObject,
} from '../core/drawing';
import type { ConnectorArrowHead, ConnectorRouting, ShapePreset } from '../core/shape-geometry';
import {
  clearRunKeysForWholeShapePatch,
  normalizeTextRuns,
  stepWholeShapeFontSize,
  updateTextPreservingRuns,
} from '../core/shape-text-runs';
import {
  inkStrokeBounds,
  type InkStroke,
} from '../core/ink';
import type { AxisDimension, DocumentId, IdFactory, SheetDocument, WorkbookDocument } from '../core/workbook';
import { ordinalNameKey, requireDocument } from '../core/workbook-validation';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

export type DrawingReorderAction = 'bringForward' | 'bringToFront' | 'sendBackward' | 'sendToBack';

export interface InsertPictureInput {
  readonly media: {
    readonly id?: DocumentId;
    readonly mimeType: MediaMimeType;
    readonly dataBase64: string;
    readonly width?: number;
    readonly height?: number;
    readonly fileName?: string;
  };
  readonly placement: {
    readonly sheetId: DocumentId;
    readonly row: number;
    readonly column: number;
    readonly offsetX?: number;
    readonly offsetY?: number;
    readonly width?: number;
    readonly height?: number;
    readonly mode?: DrawingPlacementMode;
    readonly zIndex?: number;
    readonly rotation?: number;
    readonly flipH?: boolean;
    readonly flipV?: boolean;
  };
  readonly name?: string;
  readonly altText?: string;
  readonly inCell?: boolean;
  readonly lockAspectRatio?: boolean;
}

export interface PictureStylePatch {
  readonly name?: string;
  readonly crop?: PictureCrop | null;
  readonly border?: DrawingBorderStyle | null;
  readonly opacity?: number | null;
  readonly lockAspectRatio?: boolean;
  readonly altText?: string | null;
  readonly decorative?: boolean;
  readonly adjustments?: PictureAdjustments | null;
  readonly effects?: PictureEffectsPatch | null;
  readonly hidden?: boolean;
}

function replaceDrawingsAndMedia(
  document: WorkbookDocument,
  drawings: readonly DrawingObject[],
  media: readonly MediaAsset[] | undefined = document.media,
  charts: readonly ChartDocument[] | undefined = document.charts,
): WorkbookDocument {
  const touchedSheetIds = new Set<DocumentId>();
  const oldDrawings = new Map((document.drawings ?? []).map(d => [d.id, d]));
  const newDrawings = new Map(drawings.map(d => [d.id, d]));
  for (const [id, oldD] of oldDrawings) {
    const newD = newDrawings.get(id);
    if (!newD || newD !== oldD) {
      touchedSheetIds.add(oldD.placement.sheetId);
      if (newD) touchedSheetIds.add(newD.placement.sheetId);
    }
  }
  for (const [id, newD] of newDrawings) {
    if (!oldDrawings.has(id)) touchedSheetIds.add(newD.placement.sheetId);
  }
  if (charts !== document.charts) {
    const oldCharts = new Map((document.charts ?? []).map(c => [c.id, c]));
    const newCharts = new Map((charts ?? []).map(c => [c.id, c]));
    for (const [id, oldC] of oldCharts) {
      const newC = newCharts.get(id);
      if (!newC || newC !== oldC) {
        touchedSheetIds.add(oldC.placement.sheetId);
        if (newC) touchedSheetIds.add(newC.placement.sheetId);
      }
    }
    for (const [id, newC] of newCharts) {
      if (!oldCharts.has(id)) touchedSheetIds.add(newC.placement.sheetId);
    }
  }
  for (const sheetId of touchedSheetIds) {
    const sheet = document.sheets.find(s => s.id === sheetId);
    if (sheet) assertSheetPermission(sheet, 'objects');
  }
  const prunedMedia = pruneUnreferencedMedia(media, drawings);
  const { drawings: _prevDrawings, media: _prevMedia, charts: _prevCharts, ...rest } = document;
  return {
    ...rest,
    ...(charts && charts.length > 0 ? { charts } : {}),
    ...(prunedMedia && prunedMedia.length > 0 ? { media: prunedMedia } : {}),
    ...(drawings.length > 0 ? { drawings } : {}),
  };
}

function isFloatingDrawing(drawing: DrawingObject): boolean {
  return !(drawing.kind === 'picture' && drawing.inCell) && !drawing.hidden;
}

export function nextSheetFloatingZIndex(document: WorkbookDocument, sheetId: DocumentId): number {
  let maxZ = 0;
  for (const chart of document.charts ?? []) {
    if (chart.placement.sheetId === sheetId) {
      maxZ = Math.max(maxZ, chart.placement.zIndex ?? 0);
    }
  }
  for (const drawing of document.drawings ?? []) {
    if (drawing.placement.sheetId === sheetId && isFloatingDrawing(drawing)) {
      maxZ = Math.max(maxZ, drawing.placement.zIndex ?? 0);
    }
  }
  const sheet = document.sheets.find(s => s.id === sheetId);
  for (const stroke of sheet?.inkStrokes ?? []) {
    if (!stroke.hidden) {
      maxZ = Math.max(maxZ, stroke.zIndex ?? 0);
    }
  }
  return maxZ + 1;
}

function defaultDisplayDimensions(width: number, height: number): { readonly width: number; readonly height: number } {
  const maxInitialW = 480;
  const maxInitialH = 360;
  const scale = Math.min(1, maxInitialW / Math.max(1, width), maxInitialH / Math.max(1, height));
  return {
    width: Math.max(48, Math.round(width * scale)),
    height: Math.max(48, Math.round(height * scale)),
  };
}

export function insertPicture(
  basis: WorkbookSnapshot,
  input: InsertPictureInput,
  makeId: IdFactory,
): StructureCommand {
  const { document } = basis;
  const targetSheet = document.sheets.find(sheet => sheet.id === input.placement.sheetId);
  requireDocument(targetSheet, 'Picture target worksheet no longer exists.');
  assertSheetPermission(targetSheet, 'objects');
  const existingDrawings = document.drawings ?? [];
  requireDocument(
    existingDrawings.length < mediaLimits.maxDrawingsPerWorkbook,
    `A workbook may contain at most ${mediaLimits.maxDrawingsPerWorkbook} drawings.`,
  );

  const maxRawBytes = input.media.mimeType === 'image/svg+xml' ? mediaLimits.maxSvgBytes : mediaLimits.maxBytes;
  const rawBytes = decodeBase64Bytes(input.media.dataBase64, maxRawBytes);
  const inspected = inspectMediaBytes(input.media.mimeType, rawBytes);
  const normalizedBase64 = inspected.sanitizedBytes
    ? encodeBase64Bytes(inspected.sanitizedBytes)
    : input.media.dataBase64.replace(/\s+/gu, '');

  const existingMedia = document.media ?? [];
  const reusedAsset = existingMedia.find(
    asset =>
      (input.media.id !== undefined && asset.id === input.media.id) ||
      (asset.mimeType === input.media.mimeType && asset.dataBase64 === normalizedBase64),
  );

  let asset: MediaAsset;
  let nextMedia: readonly MediaAsset[];
  if (reusedAsset) {
    asset = reusedAsset;
    nextMedia = existingMedia;
  } else {
    requireDocument(
      existingMedia.length < mediaLimits.maxMediaAssets,
      `A workbook may contain at most ${mediaLimits.maxMediaAssets} media assets.`,
    );
    asset = {
      id: input.media.id ?? makeId(),
      mimeType: input.media.mimeType,
      dataBase64: normalizedBase64,
      width: inspected.width,
      height: inspected.height,
      ...(input.media.fileName ? { fileName: input.media.fileName.slice(0, 255) } : {}),
    };
    nextMedia = [...existingMedia, asset];
  }

  const baseDrawings = input.inCell
    ? existingDrawings.filter(item => !(
      item.kind === 'picture' &&
      item.inCell === true &&
      item.placement.sheetId === input.placement.sheetId &&
      item.placement.row === input.placement.row &&
      item.placement.column === input.placement.column
    ))
    : existingDrawings;

  const name = (input.name ?? nextPictureName({ ...document, drawings: baseDrawings })).trim();
  requireDocument(name.length > 0 && name.length <= 255, 'Picture requires a valid name.');
  const nameKey = ordinalNameKey(name);
  requireDocument(
    !baseDrawings.some(item => ordinalNameKey(item.name) === nameKey),
    'A drawing with this name already exists.',
  );

  const fallbackSize = defaultDisplayDimensions(asset.width, asset.height);
  const zIndex = input.placement.zIndex ?? nextSheetFloatingZIndex(document, input.placement.sheetId);
  const picture: PictureObject = {
    kind: 'picture',
    id: makeId(),
    name,
    mediaId: asset.id,
    placement: {
      sheetId: input.placement.sheetId,
      row: input.placement.row,
      column: input.placement.column,
      offsetX: input.inCell ? 0 : (input.placement.offsetX ?? 0),
      offsetY: input.inCell ? 0 : (input.placement.offsetY ?? 0),
      width: input.placement.width ?? fallbackSize.width,
      height: input.placement.height ?? fallbackSize.height,
      ...(input.inCell ? { mode: 'moveAndSize' as const } : (input.placement.mode !== undefined && { mode: input.placement.mode })),
      zIndex,
      ...(input.placement.rotation !== undefined && { rotation: input.placement.rotation }),
      ...(input.placement.flipH !== undefined && { flipH: input.placement.flipH }),
      ...(input.placement.flipV !== undefined && { flipV: input.placement.flipV }),
    },
    ...(input.inCell ? { inCell: true } : {}),
    lockAspectRatio: input.lockAspectRatio ?? true,
    ...(input.altText !== undefined && input.altText.length > 0 ? { altText: input.altText } : {}),
  };

  return {
    kind: 'structure',
    label: input.inCell ? 'Insert Picture in Cell' : 'Insert Picture',
    document: replaceDrawingsAndMedia(document, [...baseDrawings, picture], nextMedia),
  };
}

export function updateDrawingPlacement(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  patch: Partial<DrawingPlacement>,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current, 'Drawing no longer exists.');
  if (patch.sheetId !== undefined) {
    requireDocument(
      basis.document.sheets.some(sheet => sheet.id === patch.sheetId),
      'Target worksheet no longer exists.',
    );
  }
  const merged = { ...current.placement, ...patch } as Record<string, unknown>;
  for (const key of Object.keys(merged)) {
    if (merged[key] === undefined) delete merged[key];
  }
  const updated: DrawingObject = {
    ...current,
    placement: merged as unknown as DrawingPlacement,
  };
  return {
    kind: 'structure',
    label: 'Move/Resize Picture',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (item.id === drawingId ? updated : item)),
    ),
  };
}

export function updatePictureStyle(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  patch: PictureStylePatch,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current && current.kind === 'picture', 'Picture no longer exists.');

  let nextName = current.name;
  if (patch.name !== undefined) {
    nextName = patch.name.trim();
    requireDocument(nextName.length > 0 && nextName.length <= 255, 'Picture requires a valid name.');
    const key = ordinalNameKey(nextName);
    requireDocument(
      !existing.some(item => item.id !== drawingId && ordinalNameKey(item.name) === key),
      'A drawing with this name already exists.',
    );
  }

  const next: Record<string, unknown> = { ...current, name: nextName };
  if (patch.crop !== undefined) {
    if (patch.crop === null) delete next.crop;
    else next.crop = patch.crop;
  }
  if (patch.border !== undefined) {
    if (patch.border === null || (patch.border.colorRgb === undefined && patch.border.width === undefined && patch.border.dash === undefined)) {
      delete next.border;
    } else {
      next.border = patch.border;
    }
  }
  if (patch.opacity !== undefined) {
    if (patch.opacity === null || patch.opacity === 1) delete next.opacity;
    else next.opacity = patch.opacity;
  }
  if (patch.effects !== undefined) {
    if (patch.effects === null) delete next.effects;
    else {
      const mergedFx: Record<string, unknown> = { ...current.effects, ...patch.effects };
      if (Object.hasOwn(patch.effects, 'format3d')) {
        const norm3d = normalizeDrawing3dEffects(patch.effects.format3d);
        if (norm3d) mergedFx.format3d = norm3d;
        else delete mergedFx.format3d;
      }
      const cleaned = Object.fromEntries(Object.entries(mergedFx).filter(([, v]) => v !== undefined)) as PictureEffects;
      if (Object.keys(cleaned).length === 0) delete next.effects;
      else next.effects = cleaned;
    }
  }
  if (patch.lockAspectRatio !== undefined) {
    next.lockAspectRatio = patch.lockAspectRatio;
  }
  if (patch.altText !== undefined) {
    if (patch.altText === null || patch.altText === '') delete next.altText;
    else next.altText = patch.altText;
  }
  if (patch.decorative !== undefined) {
    if (!patch.decorative) delete next.decorative;
    else next.decorative = true;
  }
  if (patch.adjustments !== undefined) {
    const replacingBakedArtistic = Boolean(current.originalMediaId) && (
      patch.adjustments === null ||
      (Object.hasOwn(patch.adjustments, 'artisticEffect') &&
        patch.adjustments.artisticEffect !== current.adjustments?.artisticEffect)
    );
    if (replacingBakedArtistic && current.originalMediaId) {
      next.mediaId = current.originalMediaId;
      delete next.originalMediaId;
    }
    if (patch.adjustments === null || Object.values(patch.adjustments).every(v => v === undefined)) {
      delete next.adjustments;
    } else {
      const cleaned: Record<string, unknown> = {};
      for (const [k, v] of Object.entries(patch.adjustments)) {
        if (v !== undefined) cleaned[k] = v;
      }
      if (Object.keys(cleaned).length === 0) delete next.adjustments;
      else next.adjustments = cleaned;
    }
  }
  if (patch.hidden !== undefined) {
    if (!patch.hidden) delete next.hidden;
    else next.hidden = true;
  }

  const updated = next as unknown as PictureObject;
  return {
    kind: 'structure',
    label: 'Format Picture',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (item.id === drawingId ? updated : item)),
    ),
  };
}

export function resetPicture(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  resetSize = false,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current && current.kind === 'picture', 'Picture no longer exists.');

  const {
    originalMediaId: _originalMediaId,
    crop: _crop,
    border: _border,
    opacity: _opacity,
    adjustments: _adjustments,
    effects: _effects,
    ...restPicture
  } = current;
  const restoredMediaId = current.originalMediaId ?? current.mediaId;
  const { rotation: _rot, flipH: _flipH, flipV: _flipV, ...restPlacement } = current.placement;
  let nextPlacement: DrawingPlacement = restPlacement;

  if (resetSize) {
    const asset = (basis.document.media ?? []).find(item => item.id === restoredMediaId);
    requireDocument(asset, 'Picture media asset is missing.');
    const scale = Math.min(1, 4096 / Math.max(1, asset.width), 4096 / Math.max(1, asset.height));
    nextPlacement = {
      ...restPlacement,
      width: Math.max(24, Math.min(4096, Math.round(asset.width * scale))),
      height: Math.max(24, Math.min(4096, Math.round(asset.height * scale))),
    };
  }

  const updated: PictureObject = {
    ...restPicture,
    mediaId: restoredMediaId,
    placement: nextPlacement,
  };
  return {
    kind: 'structure',
    label: resetSize ? 'Reset Picture & Size' : 'Reset Picture',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (item.id === drawingId ? updated : item)),
    ),
  };
}

interface FloatingBox {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

function axisOffset(
  entries: readonly AxisDimension[] | undefined,
  defaultSize: number,
  index: number,
): number {
  let offset = Math.max(0, index - 1) * defaultSize;
  if (!entries) return offset;
  for (const entry of entries) {
    if (entry.index >= 1 && entry.index < index) {
      const actualSize = entry.hidden ? 0 : (entry.size ?? defaultSize);
      offset += actualSize - defaultSize;
    }
  }
  return offset;
}

function floatingRectForPlacement(
  sheet: SheetDocument | undefined,
  placement: Pick<DrawingPlacement, 'row' | 'column' | 'offsetX' | 'offsetY' | 'width' | 'height'>,
): FloatingBox {
  const defaultRow = sheet?.defaultRowHeight ?? 26;
  const defaultCol = sheet?.defaultColumnWidth ?? 96;
  return {
    x: axisOffset(sheet?.columns, defaultCol, placement.column) + placement.offsetX,
    y: axisOffset(sheet?.rows, defaultRow, placement.row) + placement.offsetY,
    width: Math.max(1, placement.width),
    height: Math.max(1, placement.height),
  };
}

function floatingRectForSlicer(
  sheet: SheetDocument | undefined,
  anchor: SlicerAnchor,
): FloatingBox {
  const defaultRow = sheet?.defaultRowHeight ?? 26;
  const defaultCol = sheet?.defaultColumnWidth ?? 96;
  return {
    x: axisOffset(sheet?.columns, defaultCol, anchor.column) + (anchor.offsetX ?? 0),
    y: axisOffset(sheet?.rows, defaultRow, anchor.row) + (anchor.offsetY ?? 0),
    width: Math.max(1, anchor.width),
    height: Math.max(1, anchor.height),
  };
}

function rectsOverlap(a: FloatingBox, b: FloatingBox): boolean {
  return a.x < b.x + b.width && a.x + a.width > b.x && a.y < b.y + b.height && a.y + a.height > b.y;
}

export interface FloatingRef {
  readonly kind: 'chart' | 'drawing' | 'ink' | 'slicer' | 'timeline';
  readonly id: DocumentId;
  readonly groupId?: DocumentId;
  readonly zIndex: number;
  readonly order: number;
  readonly rect: FloatingBox;
}

function unionFloatingBoxes(boxes: readonly FloatingBox[]): FloatingBox {
  let minX = boxes[0]!.x;
  let minY = boxes[0]!.y;
  let maxX = minX + boxes[0]!.width;
  let maxY = minY + boxes[0]!.height;
  for (let i = 1; i < boxes.length; i += 1) {
    const b = boxes[i]!;
    minX = Math.min(minX, b.x);
    minY = Math.min(minY, b.y);
    maxX = Math.max(maxX, b.x + b.width);
    maxY = Math.max(maxY, b.y + b.height);
  }
  return { x: minX, y: minY, width: Math.max(1, maxX - minX), height: Math.max(1, maxY - minY) };
}

export function collectSheetFloatingRefs(
  document: WorkbookDocument,
  sheetId: DocumentId,
  includeDrawingId?: DocumentId,
): FloatingRef[] {
  const existingDrawings = document.drawings ?? [];
  const existingCharts = document.charts ?? [];
  const existingSlicers = document.slicers ?? [];
  const existingTimelines = document.timelines ?? [];
  const sheet = document.sheets.find(item => item.id === sheetId);
  const existingInk = sheet?.inkStrokes ?? [];
  const combined: FloatingRef[] = [];
  existingCharts.forEach((chart, idx) => {
    if (chart.placement.sheetId === sheetId) {
      combined.push({
        kind: 'chart',
        id: chart.id,
        ...(chart.groupId !== undefined && { groupId: chart.groupId }),
        zIndex: chart.placement.zIndex ?? idx + 1,
        order: idx,
        rect: floatingRectForPlacement(sheet, chart.placement),
      });
    }
  });
  existingDrawings.forEach((drawing, idx) => {
    if (drawing.placement.sheetId === sheetId && (isFloatingDrawing(drawing) || drawing.id === includeDrawingId)) {
      combined.push({
        kind: 'drawing',
        id: drawing.id,
        ...(drawing.groupId !== undefined && { groupId: drawing.groupId }),
        zIndex: drawing.placement.zIndex ?? existingCharts.length + idx + 1,
        order: existingCharts.length + idx,
        rect: floatingRectForPlacement(sheet, drawing.placement),
      });
    }
  });
  existingInk.forEach((stroke, idx) => {
    if (!stroke.hidden) {
      const b = inkStrokeBounds(stroke);
      combined.push({
        kind: 'ink',
        id: stroke.id,
        ...(stroke.groupId !== undefined && { groupId: stroke.groupId }),
        zIndex: stroke.zIndex ?? existingCharts.length + existingDrawings.length + idx + 1,
        order: existingCharts.length + existingDrawings.length + idx,
        rect: { x: b.x, y: b.y, width: Math.max(1, b.width), height: Math.max(1, b.height) },
      });
    }
  });
  existingSlicers.forEach((slicer, idx) => {
    if (slicer.sheetId === sheetId) {
      const base = existingCharts.length + existingDrawings.length + existingInk.length;
      combined.push({
        kind: 'slicer',
        id: slicer.id,
        ...(slicer.groupId !== undefined && { groupId: slicer.groupId }),
        zIndex: slicer.zIndex ?? base + idx + 1,
        order: base + idx,
        rect: floatingRectForSlicer(sheet, slicer.anchor),
      });
    }
  });
  existingTimelines.forEach((timeline, idx) => {
    if (timeline.sheetId === sheetId) {
      const base = existingCharts.length + existingDrawings.length + existingInk.length + existingSlicers.length;
      combined.push({
        kind: 'timeline',
        id: timeline.id,
        ...(timeline.groupId !== undefined && { groupId: timeline.groupId }),
        zIndex: timeline.zIndex ?? base + idx + 1,
        order: base + idx,
        rect: floatingRectForSlicer(sheet, timeline.anchor),
      });
    }
  });
  combined.sort((a, b) => a.zIndex - b.zIndex || a.order - b.order);
  return combined;
}

export function applyOrderedZIndices(
  document: WorkbookDocument,
  sheetId: DocumentId,
  orderedIds: readonly FloatingRef[],
): WorkbookDocument {
  const existingCharts = document.charts ?? [];
  const existingDrawings = document.drawings ?? [];
  const existingSlicers = document.slicers ?? [];
  const existingTimelines = document.timelines ?? [];
  const chartZ = new Map<DocumentId, number>();
  const drawingZ = new Map<DocumentId, number>();
  const inkZ = new Map<DocumentId, number>();
  const slicerZ = new Map<DocumentId, number>();
  const timelineZ = new Map<DocumentId, number>();
  orderedIds.forEach((entry, idx) => {
    if (entry.kind === 'chart') chartZ.set(entry.id, idx + 1);
    else if (entry.kind === 'drawing') drawingZ.set(entry.id, idx + 1);
    else if (entry.kind === 'slicer') slicerZ.set(entry.id, idx + 1);
    else if (entry.kind === 'timeline') timelineZ.set(entry.id, idx + 1);
    else inkZ.set(entry.id, idx + 1);
  });

  const nextCharts = existingCharts.map(chart => {
    const z = chartZ.get(chart.id);
    if (z === undefined || z === chart.placement.zIndex) return chart;
    return { ...chart, placement: { ...chart.placement, zIndex: z } };
  });
  const nextDrawings = existingDrawings.map(drawing => {
    const z = drawingZ.get(drawing.id);
    if (z === undefined || z === drawing.placement.zIndex) return drawing;
    return { ...drawing, placement: { ...drawing.placement, zIndex: z } };
  });
  let slicersChanged = false;
  const nextSlicers = existingSlicers.map(slicer => {
    const z = slicerZ.get(slicer.id);
    if (z === undefined || z === slicer.zIndex) return slicer;
    slicersChanged = true;
    return { ...slicer, zIndex: z };
  });
  let timelinesChanged = false;
  const nextTimelines = existingTimelines.map(timeline => {
    const z = timelineZ.get(timeline.id);
    if (z === undefined || z === timeline.zIndex) return timeline;
    timelinesChanged = true;
    return { ...timeline, zIndex: z };
  });

  let inkChanged = false;
  const nextSheets = document.sheets.map(s => {
    if (s.id !== sheetId || !s.inkStrokes?.length) return s;
    const nextInk: InkStroke[] = s.inkStrokes.map(stroke => {
      const z = inkZ.get(stroke.id);
      if (z === undefined || z === stroke.zIndex) return stroke;
      inkChanged = true;
      return { ...stroke, zIndex: z };
    });
    return inkChanged ? { ...s, inkStrokes: nextInk } : s;
  });

  let baseDoc = inkChanged ? { ...document, sheets: nextSheets } : document;
  if (slicersChanged) baseDoc = { ...baseDoc, slicers: nextSlicers };
  if (timelinesChanged) baseDoc = { ...baseDoc, timelines: nextTimelines };
  return replaceDrawingsAndMedia(baseDoc, nextDrawings, document.media, nextCharts);
}

export function reorderSheetFloating(
  document: WorkbookDocument,
  sheetId: DocumentId,
  isUnit: (entry: FloatingRef) => boolean,
  action: DrawingReorderAction,
  includeDrawingId?: DocumentId,
): WorkbookDocument {
  const combined = collectSheetFloatingRefs(document, sheetId, includeDrawingId);
  const unitEntries = combined.filter(isUnit);
  const rest = combined.filter(entry => !isUnit(entry));

  let ordered: FloatingRef[] = combined;
  if (unitEntries.length > 0 && rest.length > 0) {
    const unitBox = unionFloatingBoxes(unitEntries.map(e => e.rect));
    if (action === 'bringToFront') {
      ordered = [...rest, ...unitEntries];
    } else if (action === 'sendToBack') {
      ordered = [...unitEntries, ...rest];
    } else if (action === 'bringForward') {
      let lastUnitIdx = -1;
      for (let i = combined.length - 1; i >= 0; i -= 1) {
        if (isUnit(combined[i]!)) {
          lastUnitIdx = i;
          break;
        }
      }
      const aboveStart = combined.slice(0, lastUnitIdx + 1).filter(e => !isUnit(e)).length;
      const overlapIdx = rest.findIndex((entry, idx) => idx >= aboveStart && rectsOverlap(unitBox, entry.rect));
      let dest: number;
      if (overlapIdx >= 0) {
        dest = overlapIdx + 1;
        const targetGroup = rest[overlapIdx]!.groupId;
        while (dest < rest.length && targetGroup && rest[dest]!.groupId === targetGroup) {
          dest += 1;
        }
      } else {
        dest = Math.min(rest.length, aboveStart + 1);
      }
      ordered = [...rest.slice(0, dest), ...unitEntries, ...rest.slice(dest)];
    } else {
      const firstUnitIdx = combined.findIndex(isUnit);
      const belowCount = combined.slice(0, firstUnitIdx).filter(e => !isUnit(e)).length;
      let overlapIdx = -1;
      for (let idx = belowCount - 1; idx >= 0; idx -= 1) {
        if (rectsOverlap(unitBox, rest[idx]!.rect)) {
          overlapIdx = idx;
          break;
        }
      }
      let dest: number;
      if (overlapIdx >= 0) {
        dest = overlapIdx;
        const targetGroup = rest[overlapIdx]!.groupId;
        while (dest > 0 && targetGroup && rest[dest - 1]!.groupId === targetGroup) {
          dest -= 1;
        }
      } else {
        dest = Math.max(0, belowCount - 1);
      }
      ordered = [...rest.slice(0, dest), ...unitEntries, ...rest.slice(dest)];
    }
  }

  return applyOrderedZIndices(document, sheetId, ordered);
}

export function reorderDrawing(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  action: DrawingReorderAction,
): StructureCommand {
  const existingDrawings = basis.document.drawings ?? [];
  const current = existingDrawings.find(item => item.id === drawingId);
  requireDocument(current, 'Drawing no longer exists.');
  const sheetId = current.placement.sheetId;
  const combined = collectSheetFloatingRefs(basis.document, sheetId, drawingId);
  const unitIdSet = new Set<DocumentId>(
    current.groupId
      ? combined.filter(e => e.kind === 'drawing' && e.groupId === current.groupId).map(e => e.id)
      : [drawingId],
  );
  const nextDoc = reorderSheetFloating(
    basis.document,
    sheetId,
    entry => entry.kind === 'drawing' && unitIdSet.has(entry.id),
    action,
    drawingId,
  );
  return {
    kind: 'structure',
    label: 'Reorder Drawing',
    document: nextDoc,
  };
}

export function deleteDrawing(basis: WorkbookSnapshot, drawingId: DocumentId): StructureCommand {
  const existing = basis.document.drawings ?? [];
  requireDocument(existing.some(item => item.id === drawingId), 'Drawing no longer exists.');
  return {
    kind: 'structure',
    label: 'Delete Picture',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.filter(item => item.id !== drawingId),
    ),
  };
}

export interface InsertShapeInput {
  readonly preset: ShapePreset;
  readonly placement: {
    readonly sheetId: DocumentId;
    readonly row: number;
    readonly column: number;
    readonly offsetX?: number;
    readonly offsetY?: number;
    readonly width?: number;
    readonly height?: number;
    readonly mode?: DrawingPlacementMode;
    readonly zIndex?: number;
    readonly rotation?: number;
    readonly flipH?: boolean;
    readonly flipV?: boolean;
  };
  readonly name?: string;
  readonly fill?: DrawingFillStyle;
  readonly outline?: DrawingBorderStyle;
  readonly opacity?: number;
  readonly adjustments?: Readonly<Record<string, number>>;
  readonly text?: string;
  readonly textStyle?: DrawingTextStyle;
  readonly effects?: PictureEffects;
  readonly lockAspectRatio?: boolean;
  readonly altText?: string;
}

export type DrawingTextStylePatch = {
  readonly [K in keyof DrawingTextStyle]?: DrawingTextStyle[K] | undefined;
};

export type PictureEffectsPatch = {
  readonly [K in keyof PictureEffects]?: PictureEffects[K] | undefined;
};

export interface ShapeStylePatch {
  readonly name?: string;
  readonly fill?: DrawingFillStyle | null;
  readonly outline?: DrawingBorderStyle | null;
  readonly opacity?: number | null;
  readonly effects?: PictureEffectsPatch | null;
  readonly adjustments?: Readonly<Record<string, number>> | null;
  readonly customPaths?: readonly ShapeCustomSubpath[] | null;
  readonly text?: string;
  readonly textStyle?: DrawingTextStylePatch | null;
  readonly textRuns?: readonly DrawingTextRun[] | null;
  readonly lockAspectRatio?: boolean;
  readonly altText?: string | null;
  readonly decorative?: boolean;
  readonly hidden?: boolean;
}

export interface DrawingMetaPatch {
  readonly name?: string;
  readonly altText?: string | null;
  readonly decorative?: boolean;
  readonly hyperlink?: DrawingHyperlink | null;
  readonly hidden?: boolean;
}

export interface InsertConnectorInput {
  readonly routing: ConnectorRouting;
  readonly placement: {
    readonly sheetId: DocumentId;
    readonly row: number;
    readonly column: number;
    readonly offsetX?: number;
    readonly offsetY?: number;
    readonly width?: number;
    readonly height?: number;
    readonly mode?: DrawingPlacementMode;
    readonly zIndex?: number;
    readonly rotation?: number;
    readonly flipH?: boolean;
    readonly flipV?: boolean;
  };
  readonly name?: string;
  readonly startPoint?: ConnectorPoint;
  readonly endPoint?: ConnectorPoint;
  readonly startArrow?: ConnectorArrowHead;
  readonly endArrow?: ConnectorArrowHead;
  readonly outline?: DrawingBorderStyle;
  readonly opacity?: number;
  readonly adjustments?: Readonly<Record<string, number>>;
  readonly altText?: string;
}

export interface ConnectorPatch {
  readonly name?: string;
  readonly routing?: ConnectorRouting;
  readonly placement?: Partial<DrawingPlacement>;
  readonly startPoint?: ConnectorPoint;
  readonly endPoint?: ConnectorPoint;
  readonly startArrow?: ConnectorArrowHead;
  readonly endArrow?: ConnectorArrowHead;
  readonly outline?: DrawingBorderStyle | null;
  readonly opacity?: number | null;
  readonly effects?: PictureEffectsPatch | null;
  readonly adjustments?: Readonly<Record<string, number>> | null;
  readonly altText?: string | null;
  readonly decorative?: boolean;
  readonly hidden?: boolean;
}

function defaultShapeAppearance(preset: ShapePreset): {
  readonly fill: DrawingFillStyle;
  readonly outline: DrawingBorderStyle;
  readonly textStyle: DrawingTextStyle;
  readonly width: number;
  readonly height: number;
} {
  if (preset === 'textBox') {
    return {
      fill: { kind: 'solid', colorRgb: '202020' },
      outline: { colorRgb: '5A6678', width: 1, dash: 'solid' },
      textStyle: { fontFamily: 'Calibri', fontSize: 11, colorRgb: 'F0F0F0', align: 'left', verticalAlign: 'top' },
      width: 160,
      height: 80,
    };
  }
  if (preset === 'curve' || preset === 'scribble' || preset === 'arc') {
    return {
      fill: { kind: 'none' },
      outline: { colorRgb: '5B9BD5', width: 2, dash: 'solid' },
      textStyle: { fontFamily: 'Calibri', fontSize: 11, colorRgb: 'FFFFFF', align: 'center', verticalAlign: 'middle' },
      width: 120,
      height: 72,
    };
  }
  return {
    fill: { kind: 'solid', colorRgb: '4472C4' },
    outline: { colorRgb: '2F5597', width: 1.5, dash: 'solid' },
    textStyle: { fontFamily: 'Calibri', fontSize: 11, colorRgb: 'FFFFFF', align: 'center', verticalAlign: 'middle' },
    width: 120,
    height: 72,
  };
}

function buildFloatingPlacement(
  document: WorkbookDocument,
  input: InsertShapeInput['placement'] | InsertConnectorInput['placement'],
  fallbackWidth: number,
  fallbackHeight: number,
): DrawingPlacement {
  return {
    sheetId: input.sheetId,
    row: input.row,
    column: input.column,
    offsetX: input.offsetX ?? 0,
    offsetY: input.offsetY ?? 0,
    width: input.width ?? fallbackWidth,
    height: input.height ?? fallbackHeight,
    ...(input.mode !== undefined && { mode: input.mode }),
    zIndex: input.zIndex ?? nextSheetFloatingZIndex(document, input.sheetId),
    ...(input.rotation !== undefined && { rotation: input.rotation }),
    ...(input.flipH !== undefined && { flipH: input.flipH }),
    ...(input.flipV !== undefined && { flipV: input.flipV }),
  };
}

function validateUniqueDrawingName(
  existing: readonly DrawingObject[],
  candidateName: string,
  excludeId?: DocumentId,
): string {
  const name = candidateName.trim();
  requireDocument(name.length > 0 && name.length <= 255, 'Drawing requires a valid name.');
  const nameKey = ordinalNameKey(name);
  requireDocument(
    !existing.some(item => item.id !== excludeId && ordinalNameKey(item.name) === nameKey),
    'A drawing with this name already exists.',
  );
  return name;
}

export function insertShape(
  basis: WorkbookSnapshot,
  input: InsertShapeInput,
  makeId: IdFactory,
): StructureCommand {
  const { document } = basis;
  requireDocument(
    document.sheets.some(sheet => sheet.id === input.placement.sheetId),
    'Shape target worksheet no longer exists.',
  );
  const existing = document.drawings ?? [];
  requireDocument(
    existing.length < mediaLimits.maxDrawingsPerWorkbook,
    `A workbook may contain at most ${mediaLimits.maxDrawingsPerWorkbook} drawings.`,
  );

  const name = validateUniqueDrawingName(
    existing,
    input.name ?? nextShapeName(document, input.preset),
  );
  const defaults = defaultShapeAppearance(input.preset);
  const shape: ShapeObject = {
    kind: 'shape',
    id: makeId(),
    name,
    preset: input.preset,
    placement: buildFloatingPlacement(document, input.placement, defaults.width, defaults.height),
    fill: input.fill ?? defaults.fill,
    outline: input.outline ?? defaults.outline,
    ...(input.opacity !== undefined && input.opacity !== 1 && { opacity: input.opacity }),
    ...(input.adjustments !== undefined && { adjustments: input.adjustments }),
    ...(input.text !== undefined && input.text.length > 0 && { text: input.text }),
    textStyle: input.textStyle ?? defaults.textStyle,
    ...(input.effects !== undefined && { effects: input.effects }),
    ...(input.lockAspectRatio !== undefined && { lockAspectRatio: input.lockAspectRatio }),
    ...(input.altText !== undefined && input.altText.length > 0 && { altText: input.altText }),
  };

  return {
    kind: 'structure',
    label: input.preset === 'textBox' ? 'Insert Text Box' : 'Insert Shape',
    document: replaceDrawingsAndMedia(document, [...existing, shape]),
  };
}

export function insertConnector(
  basis: WorkbookSnapshot,
  input: InsertConnectorInput,
  makeId: IdFactory,
): StructureCommand {
  const { document } = basis;
  requireDocument(
    document.sheets.some(sheet => sheet.id === input.placement.sheetId),
    'Connector target worksheet no longer exists.',
  );
  const existing = document.drawings ?? [];
  requireDocument(
    existing.length < mediaLimits.maxDrawingsPerWorkbook,
    `A workbook may contain at most ${mediaLimits.maxDrawingsPerWorkbook} drawings.`,
  );

  const name = validateUniqueDrawingName(
    existing,
    input.name ?? nextConnectorName(document, input.routing),
  );
  const connector: ConnectorObject = {
    kind: 'connector',
    id: makeId(),
    name,
    routing: input.routing,
    placement: buildFloatingPlacement(document, input.placement, 120, 60),
    startPoint: input.startPoint ?? { x: 0, y: 0 },
    endPoint: input.endPoint ?? { x: 1, y: 1 },
    ...(input.startArrow && input.startArrow !== 'none' && { startArrow: input.startArrow }),
    ...(input.endArrow && input.endArrow !== 'none' && { endArrow: input.endArrow }),
    outline: input.outline ?? { colorRgb: '5B9BD5', width: 2, dash: 'solid' },
    ...(input.opacity !== undefined && input.opacity !== 1 && { opacity: input.opacity }),
    ...(input.adjustments !== undefined && { adjustments: input.adjustments }),
    ...(input.altText !== undefined && input.altText.length > 0 && { altText: input.altText }),
  };

  return {
    kind: 'structure',
    label: 'Insert Line',
    document: replaceDrawingsAndMedia(document, [...existing, connector]),
  };
}

export function updateShapeStyle(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  patch: ShapeStylePatch,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current && current.kind === 'shape', 'Shape no longer exists.');

  const nextName = patch.name !== undefined
    ? validateUniqueDrawingName(existing, patch.name, drawingId)
    : current.name;

  const next: Record<string, unknown> = { ...current, name: nextName };
  if (patch.fill !== undefined) {
    if (patch.fill === null) delete next.fill;
    else next.fill = patch.fill;
  }
  if (patch.outline !== undefined) {
    if (
      patch.outline === null ||
      (patch.outline.colorRgb === undefined &&
        patch.outline.width === undefined &&
        patch.outline.dash === undefined &&
        patch.outline.sketch === undefined)
    ) {
      delete next.outline;
    } else {
      next.outline = patch.outline;
    }
  }
  if (patch.opacity !== undefined) {
    if (patch.opacity === null || patch.opacity === 1) delete next.opacity;
    else next.opacity = patch.opacity;
  }
  if (patch.effects !== undefined) {
    if (patch.effects === null) delete next.effects;
    else {
      const mergedFx: Record<string, unknown> = { ...current.effects, ...patch.effects };
      if (Object.hasOwn(patch.effects, 'format3d')) {
        const norm3d = normalizeDrawing3dEffects(patch.effects.format3d);
        if (norm3d) mergedFx.format3d = norm3d;
        else delete mergedFx.format3d;
      }
      const cleaned = Object.fromEntries(Object.entries(mergedFx).filter(([, v]) => v !== undefined)) as PictureEffects;
      if (Object.keys(cleaned).length === 0) delete next.effects;
      else next.effects = cleaned;
    }
  }
  if (patch.adjustments !== undefined) {
    if (patch.adjustments === null || Object.keys(patch.adjustments).length === 0) delete next.adjustments;
    else next.adjustments = patch.adjustments;
  }
  if (patch.customPaths !== undefined) {
    if (patch.customPaths === null || patch.customPaths.length === 0) delete next.customPaths;
    else next.customPaths = patch.customPaths;
  }
  if (patch.text !== undefined) {
    if (patch.text.length === 0) delete next.text;
    else next.text = patch.text;
  }
  if (patch.textStyle !== undefined) {
    if (patch.textStyle === null) delete next.textStyle;
    else {
      const mergedTs = { ...current.textStyle, ...patch.textStyle };
      const cleanedTs = Object.fromEntries(Object.entries(mergedTs).filter(([, v]) => v !== undefined)) as DrawingTextStyle;
      if (Object.keys(cleanedTs).length === 0) delete next.textStyle;
      else next.textStyle = cleanedTs;
    }
    if (patch.textRuns === undefined && current.textRuns && current.textRuns.length > 0 && patch.textStyle) {
      const cleanedRuns = clearRunKeysForWholeShapePatch(current.textRuns, patch.textStyle);
      if (cleanedRuns && cleanedRuns.length > 0) next.textRuns = cleanedRuns;
      else delete next.textRuns;
    }
  }
  if (patch.textRuns !== undefined) {
    if (patch.textRuns === null || patch.textRuns.length === 0) delete next.textRuns;
    else next.textRuns = normalizeTextRuns(patch.textRuns);
  }
  if (patch.lockAspectRatio !== undefined) {
    next.lockAspectRatio = patch.lockAspectRatio;
  }
  if (patch.altText !== undefined) {
    if (patch.altText === null || patch.altText === '') delete next.altText;
    else next.altText = patch.altText;
  }
  if (patch.decorative !== undefined) {
    if (!patch.decorative) delete next.decorative;
    else next.decorative = true;
  }
  if (patch.hidden !== undefined) {
    if (!patch.hidden) delete next.hidden;
    else next.hidden = true;
  }

  const updated = next as unknown as ShapeObject;
  return {
    kind: 'structure',
    label: 'Format Shape',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (item.id === drawingId ? updated : item)),
    ),
  };
}

export function updateShapesStyle(
  basis: WorkbookSnapshot,
  drawingIds: readonly DocumentId[],
  patch: ShapeStylePatch,
): StructureCommand {
  let currentDoc = basis.document;
  for (const drawingId of drawingIds) {
    const item = currentDoc.drawings?.find(d => d.id === drawingId);
    if (!item) continue;
    if (item.kind === 'shape') {
      currentDoc = updateShapeStyle({ ...basis, document: currentDoc }, drawingId, patch).document;
    } else if (item.kind === 'connector') {
      const connPatch: ConnectorPatch = {
        ...(patch.outline !== undefined && { outline: patch.outline }),
        ...(patch.opacity !== undefined && { opacity: patch.opacity }),
        ...(patch.effects !== undefined && { effects: patch.effects }),
        ...(patch.altText !== undefined && { altText: patch.altText }),
        ...(patch.decorative !== undefined && { decorative: patch.decorative }),
        ...(patch.hidden !== undefined && { hidden: patch.hidden }),
      };
      if (Object.keys(connPatch).length > 0) {
        currentDoc = updateConnector({ ...basis, document: currentDoc }, drawingId, connPatch).document;
      }
    }
  }
  return {
    kind: 'structure',
    label: 'Format Shape',
    document: currentDoc,
  };
}

export function updateDrawingMeta(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  patch: DrawingMetaPatch,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current, 'Drawing no longer exists.');
  const nextName = patch.name !== undefined
    ? validateUniqueDrawingName(existing, patch.name, drawingId)
    : current.name;

  const next: Record<string, unknown> = { ...current, name: nextName };
  if (patch.altText !== undefined) {
    if (patch.altText === null || patch.altText === '') delete next.altText;
    else next.altText = patch.altText;
  }
  if (patch.decorative !== undefined) {
    if (!patch.decorative) delete next.decorative;
    else next.decorative = true;
  }
  if (patch.hyperlink !== undefined) {
    if (patch.hyperlink === null || (!patch.hyperlink.target && !patch.hyperlink.location)) delete next.hyperlink;
    else {
      next.hyperlink = {
        ...(patch.hyperlink.target ? { target: patch.hyperlink.target } : {}),
        ...(patch.hyperlink.location ? { location: patch.hyperlink.location } : {}),
        ...(patch.hyperlink.tooltip ? { tooltip: patch.hyperlink.tooltip } : {}),
      };
    }
  }
  if (patch.hidden !== undefined) {
    if (!patch.hidden) delete next.hidden;
    else next.hidden = true;
  }

  const updated = next as unknown as DrawingObject;
  const label = patch.hidden !== undefined
    ? (patch.hidden ? 'Hide Object' : 'Show Object')
    : patch.hyperlink !== undefined
      ? (patch.hyperlink === null ? 'Remove Link' : 'Set Object Link')
      : 'Update Object';
  return {
    kind: 'structure',
    label,
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (item.id === drawingId ? updated : item)),
    ),
  };
}

export function setAllDrawingsHidden(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  hidden: boolean,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const nextDrawings = existing.map(item => {
    if (item.placement.sheetId !== sheetId || (item.kind === 'picture' && item.inCell)) return item;
    if (hidden) {
      return item.hidden ? item : { ...item, hidden: true };
    }
    if (!item.hidden) return item;
    const { hidden: _prev, ...rest } = item;
    return rest as DrawingObject;
  });
  return {
    kind: 'structure',
    label: hidden ? 'Hide All Objects' : 'Show All Objects',
    document: replaceDrawingsAndMedia(basis.document, nextDrawings),
  };
}

export function updateShapesTextStyle(
  basis: WorkbookSnapshot,
  drawingIds: readonly DocumentId[],
  textStyle: DrawingTextStylePatch,
): StructureCommand {
  let currentDoc = basis.document;
  for (const drawingId of drawingIds) {
    currentDoc = updateShapeStyle({ ...basis, document: currentDoc }, drawingId, { textStyle }).document;
  }
  return {
    kind: 'structure',
    label: 'Format Shape Text',
    document: currentDoc,
  };
}

export function stepShapesFontSize(
  basis: WorkbookSnapshot,
  drawingIds: readonly DocumentId[],
  direction: 1 | -1,
): StructureCommand {
  let currentDoc = basis.document;
  for (const drawingId of drawingIds) {
    const shape = (currentDoc.drawings ?? []).find(
      (item): item is ShapeObject => item.id === drawingId && item.kind === 'shape',
    );
    if (!shape) continue;
    const stepped = stepWholeShapeFontSize(
      shape.text ?? '',
      shape.textRuns,
      shape.textStyle,
      direction,
    );
    currentDoc = updateShapeStyle({ ...basis, document: currentDoc }, drawingId, {
      textStyle: stepped.textStyle,
      textRuns: stepped.textRuns ?? null,
    }).document;
  }
  return {
    kind: 'structure',
    label: direction > 0 ? 'Increase Font Size' : 'Decrease Font Size',
    document: currentDoc,
  };
}

export function updateShapeText(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  text: string,
  textStyle?: DrawingTextStyle,
  textRuns?: readonly DrawingTextRun[] | null,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current && current.kind === 'shape', 'Shape no longer exists.');
  requireDocument(text.length <= 32_767, 'Shape text exceeds maximum length.');

  const { text: _prevText, textRuns: _prevRuns, ...rest } = current;
  const mergedTextStyle = textStyle ? { ...current.textStyle, ...textStyle } : current.textStyle;
  let nextRuns: DrawingTextRun[] | undefined;
  if (textRuns === null) {
    nextRuns = undefined;
  } else if (textRuns !== undefined) {
    const normalized = normalizeTextRuns(textRuns);
    nextRuns = normalized.length > 0 ? normalized : undefined;
  } else if (current.textRuns && current.textRuns.length > 0) {
    const preserved = updateTextPreservingRuns(current.text ?? '', current.textRuns, text);
    nextRuns = preserved.some(r => r.style && Object.keys(r.style).length > 0) ? preserved : undefined;
  }
  const updated: ShapeObject = {
    ...rest,
    ...(text.length > 0 ? { text } : {}),
    ...(mergedTextStyle ? { textStyle: mergedTextStyle } : {}),
    ...(nextRuns ? { textRuns: nextRuns } : {}),
  };

  return {
    kind: 'structure',
    label: 'Edit Shape Text',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (item.id === drawingId ? updated : item)),
    ),
  };
}

export function convertShapePreset(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  nextPreset: ShapePreset,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current && current.kind === 'shape', 'Shape no longer exists.');
  const { adjustments: _prevAdj, customPaths: _prevCustomPaths, ...rest } = current;
  const updated: ShapeObject = {
    ...rest,
    preset: nextPreset,
  };
  return {
    kind: 'structure',
    label: 'Change Shape',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (item.id === drawingId ? updated : item)),
    ),
  };
}

export function updateConnector(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  patch: ConnectorPatch,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current && current.kind === 'connector', 'Connector no longer exists.');

  const nextName = patch.name !== undefined
    ? validateUniqueDrawingName(existing, patch.name, drawingId)
    : current.name;

  let nextPlacement = current.placement;
  if (patch.placement) {
    if (patch.placement.sheetId !== undefined) {
      requireDocument(
        basis.document.sheets.some(sheet => sheet.id === patch.placement!.sheetId),
        'Target worksheet no longer exists.',
      );
    }
    const merged = { ...current.placement, ...patch.placement } as Record<string, unknown>;
    for (const key of Object.keys(merged)) {
      if (merged[key] === undefined) delete merged[key];
    }
    nextPlacement = merged as unknown as DrawingPlacement;
  }

  const next: Record<string, unknown> = {
    ...current,
    name: nextName,
    placement: nextPlacement,
    ...(patch.routing !== undefined && { routing: patch.routing }),
    ...(patch.startPoint !== undefined && { startPoint: patch.startPoint }),
    ...(patch.endPoint !== undefined && { endPoint: patch.endPoint }),
  };

  if (patch.startArrow !== undefined) {
    if (patch.startArrow === 'none') delete next.startArrow;
    else next.startArrow = patch.startArrow;
  }
  if (patch.endArrow !== undefined) {
    if (patch.endArrow === 'none') delete next.endArrow;
    else next.endArrow = patch.endArrow;
  }
  if (patch.outline !== undefined) {
    if (
      patch.outline === null ||
      (patch.outline.colorRgb === undefined &&
        patch.outline.width === undefined &&
        patch.outline.dash === undefined &&
        patch.outline.sketch === undefined)
    ) {
      delete next.outline;
    } else {
      next.outline = patch.outline;
    }
  }
  if (patch.opacity !== undefined) {
    if (patch.opacity === null || patch.opacity === 1) delete next.opacity;
    else next.opacity = patch.opacity;
  }
  if (patch.effects !== undefined) {
    if (patch.effects === null) delete next.effects;
    else {
      const mergedFx: Record<string, unknown> = { ...current.effects, ...patch.effects };
      if (Object.hasOwn(patch.effects, 'format3d')) {
        const norm3d = normalizeDrawing3dEffects(patch.effects.format3d);
        if (norm3d) mergedFx.format3d = norm3d;
        else delete mergedFx.format3d;
      }
      const cleaned = Object.fromEntries(Object.entries(mergedFx).filter(([, v]) => v !== undefined)) as PictureEffects;
      if (Object.keys(cleaned).length === 0) delete next.effects;
      else next.effects = cleaned;
    }
  }
  if (patch.adjustments !== undefined) {
    if (patch.adjustments === null || Object.keys(patch.adjustments).length === 0) delete next.adjustments;
    else next.adjustments = patch.adjustments;
  }
  if (patch.altText !== undefined) {
    if (patch.altText === null || patch.altText === '') delete next.altText;
    else next.altText = patch.altText;
  }
  if (patch.decorative !== undefined) {
    if (!patch.decorative) delete next.decorative;
    else next.decorative = true;
  }
  if (patch.hidden !== undefined) {
    if (!patch.hidden) delete next.hidden;
    else next.hidden = true;
  }

  const updated = next as unknown as ConnectorObject;
  return {
    kind: 'structure',
    label: 'Update Connector',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (item.id === drawingId ? updated : item)),
    ),
  };
}

export function duplicateDrawing(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  makeId: IdFactory,
  target?: {
    readonly sheetId?: DocumentId;
    readonly row?: number;
    readonly column?: number;
    readonly offsetX?: number;
    readonly offsetY?: number;
  },
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const source = existing.find(item => item.id === drawingId);
  requireDocument(source, 'Drawing no longer exists.');
  requireDocument(
    existing.length < mediaLimits.maxDrawingsPerWorkbook,
    `A workbook may contain at most ${mediaLimits.maxDrawingsPerWorkbook} drawings.`,
  );
  const targetSheetId = target?.sheetId ?? source.placement.sheetId;
  requireDocument(
    basis.document.sheets.some(sheet => sheet.id === targetSheetId),
    'Target worksheet no longer exists.',
  );

  const name = source.kind === 'picture'
    ? nextPictureName(basis.document)
    : source.kind === 'shape'
      ? nextShapeName(basis.document, source.preset)
      : nextConnectorName(basis.document, source.routing);
  const zIndex = nextSheetFloatingZIndex(basis.document, targetSheetId);
  const sameSheet = targetSheetId === source.placement.sheetId && target?.row === undefined && target?.column === undefined;
  const cloned: DrawingObject = {
    ...source,
    id: makeId(),
    name,
    placement: {
      ...source.placement,
      sheetId: targetSheetId,
      row: target?.row ?? source.placement.row,
      column: target?.column ?? source.placement.column,
      offsetX: target?.offsetX ?? (sameSheet ? Math.min(4096, source.placement.offsetX + 18) : 0),
      offsetY: target?.offsetY ?? (sameSheet ? Math.min(4096, source.placement.offsetY + 18) : 0),
      zIndex,
    },
  };

  return {
    kind: 'structure',
    label: source.kind === 'picture' ? 'Duplicate Picture' : 'Duplicate Shape',
    document: replaceDrawingsAndMedia(basis.document, [...existing, cloned]),
  };
}

export function setPictureInCell(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  inCell: boolean,
  targetCell?: { readonly row: number; readonly column: number },
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current && current.kind === 'picture', 'Picture no longer exists.');

  const targetRow = targetCell?.row ?? current.placement.row;
  const targetColumn = targetCell?.column ?? current.placement.column;
  const nextList = existing
    .filter(item => {
      if (!inCell || item.id === drawingId) return true;
      return !(
        item.kind === 'picture' &&
        item.inCell === true &&
        item.placement.sheetId === current.placement.sheetId &&
        item.placement.row === targetRow &&
        item.placement.column === targetColumn
      );
    })
    .map(item => {
      if (item.id !== drawingId || item.kind !== 'picture') return item;
      const { inCell: _prevInCell, ...rest } = item;
      if (inCell) {
        return {
          ...rest,
          inCell: true,
          placement: {
            ...item.placement,
            row: targetRow,
            column: targetColumn,
            offsetX: 0,
            offsetY: 0,
            mode: 'moveAndSize' as const,
          },
        };
      }
      return {
        ...rest,
        placement: {
          ...item.placement,
          zIndex: nextSheetFloatingZIndex(basis.document, item.placement.sheetId),
        },
      };
    });

  return {
    kind: 'structure',
    label: inCell ? 'Place Picture in Cell' : 'Place Picture over Cells',
    document: replaceDrawingsAndMedia(basis.document, nextList),
  };
}

function resolveOrAddMediaAsset(
  document: WorkbookDocument,
  mediaInput: InsertPictureInput['media'],
  makeId: IdFactory,
): { readonly asset: MediaAsset; readonly nextMedia: readonly MediaAsset[] } {
  const maxRawBytes = mediaInput.mimeType === 'image/svg+xml' ? mediaLimits.maxSvgBytes : mediaLimits.maxBytes;
  const rawBytes = decodeBase64Bytes(mediaInput.dataBase64, maxRawBytes);
  const inspected = inspectMediaBytes(mediaInput.mimeType, rawBytes);
  const normalizedBase64 = inspected.sanitizedBytes
    ? encodeBase64Bytes(inspected.sanitizedBytes)
    : mediaInput.dataBase64.replace(/\s+/gu, '');

  const existingMedia = document.media ?? [];
  const reusedAsset = existingMedia.find(
    asset =>
      (mediaInput.id !== undefined && asset.id === mediaInput.id) ||
      (asset.mimeType === mediaInput.mimeType && asset.dataBase64 === normalizedBase64),
  );
  if (reusedAsset) {
    return { asset: reusedAsset, nextMedia: existingMedia };
  }
  requireDocument(
    existingMedia.length < mediaLimits.maxMediaAssets,
    `A workbook may contain at most ${mediaLimits.maxMediaAssets} media assets.`,
  );
  const asset: MediaAsset = {
    id: mediaInput.id ?? makeId(),
    mimeType: mediaInput.mimeType,
    dataBase64: normalizedBase64,
    width: inspected.width,
    height: inspected.height,
    ...(mediaInput.fileName ? { fileName: mediaInput.fileName.slice(0, 255) } : {}),
  };
  return { asset, nextMedia: [...existingMedia, asset] };
}

export function replacePictureMedia(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  mediaInput: InsertPictureInput['media'],
  makeId: IdFactory,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const current = existing.find(item => item.id === drawingId);
  requireDocument(current && current.kind === 'picture', 'Picture no longer exists.');
  const { asset, nextMedia } = resolveOrAddMediaAsset(basis.document, mediaInput, makeId);
  const { crop: _oldCrop, ...restCurrent } = current;
  const updated: PictureObject = {
    ...restCurrent,
    mediaId: asset.id,
  };
  return {
    kind: 'structure',
    label: 'Change Picture',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (item.id === drawingId ? updated : item)),
      nextMedia,
    ),
  };
}

export interface CompressPictureUpdate {
  readonly drawingId: DocumentId;
  readonly media?: InsertPictureInput['media'];
  readonly clearCrop?: boolean;
}

export function compressPictures(
  basis: WorkbookSnapshot,
  updates: readonly CompressPictureUpdate[],
  makeId: IdFactory,
): StructureCommand {
  let nextDoc = basis.document;
  for (const update of updates) {
    const existing = nextDoc.drawings ?? [];
    const current = existing.find(item => item.id === update.drawingId);
    requireDocument(current && current.kind === 'picture', 'Picture no longer exists.');
    let nextMedia = nextDoc.media;
    let nextMediaId = current.mediaId;
    if (update.media) {
      const resolved = resolveOrAddMediaAsset(nextDoc, update.media, makeId);
      nextMedia = resolved.nextMedia;
      nextMediaId = resolved.asset.id;
    }
    const updated: PictureObject = (() => {
      if (update.clearCrop) {
        const { crop: _crop, ...rest } = current;
        return { ...rest, mediaId: nextMediaId };
      }
      return { ...current, mediaId: nextMediaId };
    })();
    nextDoc = replaceDrawingsAndMedia(
      nextDoc,
      existing.map(item => (item.id === update.drawingId ? updated : item)),
      nextMedia,
    );
  }
  return {
    kind: 'structure',
    label: 'Compress Pictures',
    document: nextDoc,
  };
}

export function updateDrawingsPlacement(
  basis: WorkbookSnapshot,
  updates: readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[],
  label = 'Move/Resize Pictures',
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const updateMap = new Map(updates.map(entry => [entry.id, entry.patch]));
  requireDocument(updateMap.size > 0, 'Select at least one picture.');
  for (const [id, patch] of updateMap) {
    requireDocument(existing.some(item => item.id === id), 'Drawing no longer exists.');
    if (patch.sheetId !== undefined) {
      requireDocument(
        basis.document.sheets.some(sheet => sheet.id === patch.sheetId),
        'Target worksheet no longer exists.',
      );
    }
  }
  const nextDrawings = existing.map(item => {
    const patch = updateMap.get(item.id);
    if (!patch) return item;
    const merged = { ...item.placement, ...patch } as Record<string, unknown>;
    for (const key of Object.keys(merged)) {
      if (merged[key] === undefined) delete merged[key];
    }
    return {
      ...item,
      placement: merged as unknown as DrawingPlacement,
    };
  });
  return {
    kind: 'structure',
    label,
    document: replaceDrawingsAndMedia(basis.document, nextDrawings),
  };
}

export function deleteDrawings(
  basis: WorkbookSnapshot,
  drawingIds: readonly DocumentId[],
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const toDelete = new Set(drawingIds);
  requireDocument(toDelete.size > 0, 'Select at least one picture.');
  const remaining = existing.filter(item => !toDelete.has(item.id));
  requireDocument(remaining.length < existing.length, 'Drawing no longer exists.');
  return {
    kind: 'structure',
    label: toDelete.size > 1 ? 'Delete Pictures' : 'Delete Picture',
    document: replaceDrawingsAndMedia(basis.document, remaining),
  };
}

export function groupDrawings(
  basis: WorkbookSnapshot,
  drawingIds: readonly DocumentId[],
  makeId: IdFactory,
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const existingCharts = basis.document.charts ?? [];
  const targetSet = new Set(drawingIds);
  const targets = existing.filter(item => targetSet.has(item.id) && (item.kind !== 'picture' || !item.inCell));
  requireDocument(targets.length >= 2, 'Select at least two floating objects to group.');
  const sheetId = targets[0]!.placement.sheetId;
  requireDocument(targets.every(item => item.placement.sheetId === sheetId), 'Grouped objects must belong to the same sheet.');
  const groupId = makeId();

  const groupedDrawings = existing.map(item => (targetSet.has(item.id) ? { ...item, groupId } : item));
  const combined = collectSheetFloatingRefs(basis.document, sheetId);
  const isTarget = (entry: FloatingRef) => entry.kind === 'drawing' && targetSet.has(entry.id);
  const unitEntries = combined.filter(isTarget);
  let lastTargetIdx = -1;
  for (let i = combined.length - 1; i >= 0; i -= 1) {
    if (isTarget(combined[i]!)) {
      lastTargetIdx = i;
      break;
    }
  }
  const rest = combined.filter(entry => !isTarget(entry));
  const insertAt = combined.slice(0, lastTargetIdx + 1).filter(entry => !isTarget(entry)).length;
  const ordered = [...rest.slice(0, insertAt), ...unitEntries, ...rest.slice(insertAt)];
  const docWithGroups = replaceDrawingsAndMedia(basis.document, groupedDrawings, basis.document.media, existingCharts);
  const nextDoc = applyOrderedZIndices(docWithGroups, sheetId, ordered);

  return {
    kind: 'structure',
    label: 'Group Objects',
    document: nextDoc,
  };
}

export function ungroupDrawings(
  basis: WorkbookSnapshot,
  groupIds: readonly DocumentId[],
): StructureCommand {
  const existing = basis.document.drawings ?? [];
  const targetGroups = new Set(groupIds);
  requireDocument(targetGroups.size > 0, 'No group selected.');
  let changed = false;
  const nextDrawings = existing.map(item => {
    if (!item.groupId || !targetGroups.has(item.groupId)) return item;
    changed = true;
    const { groupId: _removed, ...rest } = item;
    return rest;
  });
  requireDocument(changed, 'Selected group no longer exists.');
  return {
    kind: 'structure',
    label: 'Ungroup Pictures',
    document: replaceDrawingsAndMedia(basis.document, nextDrawings),
  };
}

export function setShapePictureFill(
  basis: WorkbookSnapshot,
  drawingIds: readonly DocumentId[],
  media: InsertPictureInput['media'],
  makeId: IdFactory,
): StructureCommand {
  const targetIds = new Set(drawingIds);
  const existingDrawings = basis.document.drawings ?? [];
  requireDocument(
    existingDrawings.some(item => item.kind === 'shape' && targetIds.has(item.id)),
    'Shape no longer exists.',
  );

  const maxRawBytes = media.mimeType === 'image/svg+xml' ? mediaLimits.maxSvgBytes : mediaLimits.maxBytes;
  const rawBytes = decodeBase64Bytes(media.dataBase64, maxRawBytes);
  const inspected = inspectMediaBytes(media.mimeType, rawBytes);
  const normalizedBase64 = inspected.sanitizedBytes
    ? encodeBase64Bytes(inspected.sanitizedBytes)
    : media.dataBase64.replace(/\s+/gu, '');

  const existingMedia = basis.document.media ?? [];
  const reused = existingMedia.find(
    asset =>
      (media.id !== undefined && asset.id === media.id) ||
      (asset.mimeType === media.mimeType && asset.dataBase64 === normalizedBase64),
  );
  let asset: MediaAsset;
  let nextMedia: readonly MediaAsset[];
  if (reused) {
    asset = reused;
    nextMedia = existingMedia;
  } else {
    requireDocument(
      existingMedia.length < mediaLimits.maxMediaAssets,
      `A workbook may contain at most ${mediaLimits.maxMediaAssets} media assets.`,
    );
    asset = {
      id: media.id ?? makeId(),
      mimeType: media.mimeType,
      dataBase64: normalizedBase64,
      width: inspected.width,
      height: inspected.height,
      ...(media.fileName ? { fileName: media.fileName.slice(0, 255) } : {}),
    };
    nextMedia = [...existingMedia, asset];
  }

  let currentDoc = replaceDrawingsAndMedia(basis.document, existingDrawings, nextMedia);
  for (const drawingId of drawingIds) {
    const item = currentDoc.drawings?.find(d => d.id === drawingId);
    if (item && item.kind === 'shape') {
      currentDoc = updateShapeStyle(
        { ...basis, document: currentDoc },
        drawingId,
        { fill: { kind: 'picture', mediaId: asset.id } },
      ).document;
    }
  }
  return {
    kind: 'structure',
    label: 'Shape Picture Fill',
    document: replaceDrawingsAndMedia(currentDoc, currentDoc.drawings ?? [], nextMedia),
  };
}

export function setDefaultShapeStyle(
  basis: WorkbookSnapshot,
  style: DefaultShapeStyle | undefined,
): StructureCommand {
  const { defaultShapeStyle: _prev, ...rest } = basis.document;
  return {
    kind: 'structure',
    label: 'Set Default Shape Style',
    document: {
      ...rest,
      ...(style !== undefined ? { defaultShapeStyle: style } : {}),
    },
  };
}
