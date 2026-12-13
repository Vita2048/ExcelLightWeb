import type { ChartDocument } from '../core/chart';
import {
  decodeBase64Bytes,
  encodeBase64Bytes,
  inspectMediaBytes,
  mediaLimits,
  nextPictureName,
  pruneUnreferencedMedia,
  type DrawingBorderStyle,
  type DrawingObject,
  type DrawingPlacement,
  type DrawingPlacementMode,
  type MediaAsset,
  type MediaMimeType,
  type PictureAdjustments,
  type PictureCrop,
  type PictureEffects,
  type PictureObject,
} from '../core/drawing';
import type { DocumentId, IdFactory, WorkbookDocument } from '../core/workbook';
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
  readonly effects?: PictureEffects | null;
  readonly hidden?: boolean;
}

function replaceDrawingsAndMedia(
  document: WorkbookDocument,
  drawings: readonly DrawingObject[],
  media: readonly MediaAsset[] | undefined = document.media,
  charts: readonly ChartDocument[] | undefined = document.charts,
): WorkbookDocument {
  const prunedMedia = pruneUnreferencedMedia(media, drawings);
  const { drawings: _prevDrawings, media: _prevMedia, charts: _prevCharts, ...rest } = document;
  return {
    ...rest,
    ...(charts && charts.length > 0 ? { charts } : {}),
    ...(prunedMedia && prunedMedia.length > 0 ? { media: prunedMedia } : {}),
    ...(drawings.length > 0 ? { drawings } : {}),
  };
}

export function nextSheetFloatingZIndex(document: WorkbookDocument, sheetId: DocumentId): number {
  let maxZ = 0;
  for (const chart of document.charts ?? []) {
    if (chart.placement.sheetId === sheetId) {
      maxZ = Math.max(maxZ, chart.placement.zIndex ?? 0);
    }
  }
  for (const drawing of document.drawings ?? []) {
    if (drawing.placement.sheetId === sheetId) {
      maxZ = Math.max(maxZ, drawing.placement.zIndex ?? 0);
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
  requireDocument(
    document.sheets.some(sheet => sheet.id === input.placement.sheetId),
    'Picture target worksheet no longer exists.',
  );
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
  if (patch.effects !== undefined) {
    if (patch.effects === null || Object.values(patch.effects).every(v => v === undefined)) {
      delete next.effects;
    } else {
      const cleaned: Record<string, unknown> = {};
      for (const [k, v] of Object.entries(patch.effects)) {
        if (v !== undefined) cleaned[k] = v;
      }
      if (Object.keys(cleaned).length === 0) delete next.effects;
      else next.effects = cleaned;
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
    crop: _crop,
    border: _border,
    opacity: _opacity,
    adjustments: _adjustments,
    effects: _effects,
    ...restPicture
  } = current;
  const { rotation: _rot, flipH: _flipH, flipV: _flipV, ...restPlacement } = current.placement;
  let nextPlacement: DrawingPlacement = restPlacement;

  if (resetSize) {
    const asset = (basis.document.media ?? []).find(item => item.id === current.mediaId);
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

export function reorderDrawing(
  basis: WorkbookSnapshot,
  drawingId: DocumentId,
  action: DrawingReorderAction,
): StructureCommand {
  const existingDrawings = basis.document.drawings ?? [];
  const existingCharts = basis.document.charts ?? [];
  const current = existingDrawings.find(item => item.id === drawingId);
  requireDocument(current, 'Drawing no longer exists.');
  const sheetId = current.placement.sheetId;

  type FloatingRef = {
    readonly kind: 'chart' | 'drawing';
    readonly id: DocumentId;
    readonly zIndex: number;
    readonly order: number;
  };

  const combined: FloatingRef[] = [];
  existingCharts.forEach((chart, idx) => {
    if (chart.placement.sheetId === sheetId) {
      combined.push({ kind: 'chart', id: chart.id, zIndex: chart.placement.zIndex ?? idx + 1, order: idx });
    }
  });
  existingDrawings.forEach((drawing, idx) => {
    if (drawing.placement.sheetId === sheetId) {
      combined.push({
        kind: 'drawing',
        id: drawing.id,
        zIndex: drawing.placement.zIndex ?? existingCharts.length + idx + 1,
        order: existingCharts.length + idx,
      });
    }
  });

  combined.sort((a, b) => a.zIndex - b.zIndex || a.order - b.order);
  const orderedIds = combined.map(entry => ({ kind: entry.kind, id: entry.id }));
  const pos = orderedIds.findIndex(entry => entry.kind === 'drawing' && entry.id === drawingId);
  if (pos >= 0 && orderedIds.length > 1) {
    const [moved] = orderedIds.splice(pos, 1);
    if (action === 'bringToFront') orderedIds.push(moved!);
    else if (action === 'sendToBack') orderedIds.unshift(moved!);
    else if (action === 'bringForward') orderedIds.splice(Math.min(orderedIds.length, pos + 1), 0, moved!);
    else orderedIds.splice(Math.max(0, pos - 1), 0, moved!);
  }

  const chartZ = new Map<DocumentId, number>();
  const drawingZ = new Map<DocumentId, number>();
  orderedIds.forEach((entry, idx) => {
    if (entry.kind === 'chart') chartZ.set(entry.id, idx + 1);
    else drawingZ.set(entry.id, idx + 1);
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

  return {
    kind: 'structure',
    label: 'Reorder Picture',
    document: replaceDrawingsAndMedia(basis.document, nextDrawings, basis.document.media, nextCharts),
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

  const name = nextPictureName(basis.document);
  const zIndex = nextSheetFloatingZIndex(basis.document, targetSheetId);
  const sameSheet = targetSheetId === source.placement.sheetId && target?.row === undefined && target?.column === undefined;
  const cloned: PictureObject = {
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
    label: 'Duplicate Picture',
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
      if (item.id !== drawingId) return item;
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
  const targetSet = new Set(drawingIds);
  const targets = existing.filter(item => targetSet.has(item.id) && item.kind === 'picture' && !item.inCell);
  requireDocument(targets.length >= 2, 'Select at least two floating pictures to group.');
  const sheetId = targets[0]!.placement.sheetId;
  requireDocument(targets.every(item => item.placement.sheetId === sheetId), 'Grouped pictures must belong to the same sheet.');
  const groupId = makeId();
  return {
    kind: 'structure',
    label: 'Group Pictures',
    document: replaceDrawingsAndMedia(
      basis.document,
      existing.map(item => (targetSet.has(item.id) ? { ...item, groupId } : item)),
    ),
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
