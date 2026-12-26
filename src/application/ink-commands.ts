import type { DrawingLineDash } from '../core/drawing';
import {
  inkLimits,
  nextInkName,
  simplifyInkPoints,
  translateInkPoints,
  type InkEffect,
  type InkPoint,
  type InkStroke,
  type InkTool,
} from '../core/ink';
import type { DocumentId, IdFactory, SheetDocument } from '../core/workbook';
import { assertSheetPermission } from '../core/protection';
import { requireDocument } from '../core/workbook-validation';
import { nextSheetFloatingZIndex, reorderSheetFloating } from './drawing-commands';
import type { WorkbookSession } from './workbook-session';

export interface AddInkStrokeInput {
  readonly id?: DocumentId;
  readonly name?: string;
  readonly tool: InkTool;
  readonly colorRgb: string;
  readonly effect?: InkEffect;
  readonly width: number;
  readonly opacity: number;
  readonly dash?: DrawingLineDash;
  readonly points: readonly InkPoint[];
  readonly zIndex?: number;
  readonly groupId?: DocumentId;
}

export interface InkStrokePatch {
  readonly name?: string;
  readonly tool?: InkTool;
  readonly colorRgb?: string;
  readonly effect?: InkEffect | null;
  readonly width?: number;
  readonly opacity?: number;
  readonly dash?: DrawingLineDash | null;
  readonly points?: readonly InkPoint[];
  readonly zIndex?: number;
  readonly rotation?: number | null;
  readonly groupId?: DocumentId | null;
  readonly hidden?: boolean | null;
  readonly lockAspectRatio?: boolean | null;
  readonly altText?: string | null;
  readonly decorative?: boolean | null;
}

export type InkReorderAction = 'bringForward' | 'bringToFront' | 'sendBackward' | 'sendToBack';

function getSheet(session: WorkbookSession, sheetId: DocumentId): SheetDocument {
  const sheet = session.active.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'Target worksheet was not found.');
  return sheet;
}

function applyStrokePatch(stroke: InkStroke, patch: InkStrokePatch): InkStroke {
  const nextName = patch.name !== undefined ? patch.name.trim() || stroke.name : stroke.name;
  const nextEffect = patch.effect === null ? undefined : (patch.effect ?? stroke.effect);
  const nextDash = patch.dash === null ? undefined : (patch.dash ?? stroke.dash);
  const rawRotation = patch.rotation === null
    ? undefined
    : (patch.rotation ?? stroke.rotation);
  const nextRotation = rawRotation !== undefined && Number.isFinite(rawRotation)
    ? ((Math.round(rawRotation * 100) / 100) % 360 + 360) % 360
    : undefined;
  const nextGroupId = patch.groupId === null ? undefined : (patch.groupId ?? stroke.groupId);
  const nextHidden = patch.hidden === null ? undefined : (patch.hidden ?? stroke.hidden);
  const nextLockAspect = patch.lockAspectRatio === null ? undefined : (patch.lockAspectRatio ?? stroke.lockAspectRatio);
  const nextAltText = patch.altText === null ? undefined : (patch.altText ?? stroke.altText);
  const nextDecorative = patch.decorative === null ? undefined : (patch.decorative ?? stroke.decorative);
  const nextPoints = patch.points !== undefined
    ? simplifyInkPoints(patch.points, 0.25, inkLimits.maxPointsPerStroke)
    : stroke.points;

  const {
    name: _oldName,
    effect: _oldEffect,
    dash: _oldDash,
    rotation: _oldRotation,
    groupId: _oldGroupId,
    hidden: _oldHidden,
    lockAspectRatio: _oldLock,
    altText: _oldAlt,
    decorative: _oldDec,
    ...base
  } = stroke;

  return {
    ...base,
    ...(nextName !== undefined ? { name: nextName } : {}),
    tool: patch.tool ?? stroke.tool,
    colorRgb: (patch.colorRgb ?? stroke.colorRgb).toUpperCase(),
    ...(nextEffect !== undefined && nextEffect !== 'solid' ? { effect: nextEffect } : {}),
    width: patch.width ?? stroke.width,
    opacity: patch.opacity ?? stroke.opacity,
    ...(nextDash !== undefined ? { dash: nextDash } : {}),
    points: nextPoints,
    ...(patch.zIndex !== undefined ? { zIndex: patch.zIndex } : {}),
    ...(nextRotation !== undefined && nextRotation !== 0 ? { rotation: nextRotation } : {}),
    ...(nextGroupId !== undefined ? { groupId: nextGroupId } : {}),
    ...(nextHidden ? { hidden: true } : {}),
    ...(nextLockAspect ? { lockAspectRatio: true } : {}),
    ...(nextAltText !== undefined && nextAltText.length > 0 ? { altText: nextAltText } : {}),
    ...(nextDecorative ? { decorative: true } : {}),
  };
}

export function addInkStroke(
  session: WorkbookSession,
  sheetId: DocumentId,
  input: AddInkStrokeInput,
  makeId: IdFactory,
): InkStroke {
  const sheet = getSheet(session, sheetId);
  assertSheetPermission(sheet, 'objects');
  const existing = sheet.inkStrokes ?? [];
  const simplified = simplifyInkPoints(input.points, 1.25, inkLimits.maxPointsPerStroke);
  requireDocument(simplified.length >= 1, 'Ink stroke requires at least one point.');
  const stroke: InkStroke = {
    id: input.id ?? makeId(),
    name: input.name?.trim() || nextInkName(existing),
    tool: input.tool,
    colorRgb: input.colorRgb.toUpperCase(),
    ...(input.effect && input.effect !== 'solid' ? { effect: input.effect } : {}),
    width: Math.max(inkLimits.minWidth, Math.min(inkLimits.maxWidth, Math.round(input.width * 100) / 100)),
    opacity: Math.max(inkLimits.minOpacity, Math.min(inkLimits.maxOpacity, Math.round(input.opacity * 1000) / 1000)),
    ...(input.dash ? { dash: input.dash } : {}),
    points: simplified,
    zIndex: input.zIndex ?? nextSheetFloatingZIndex(session.active, sheetId),
    ...(input.groupId ? { groupId: input.groupId } : {}),
  };
  session.execute({
    kind: 'set-cells',
    label: 'Draw Ink',
    edits: [],
    inkStrokes: [{ sheetId, inkStrokes: [...existing, stroke] }],
  });
  return stroke;
}

export function eraseInkStrokes(
  session: WorkbookSession,
  sheetId: DocumentId,
  strokeIds: readonly DocumentId[],
  label = 'Erase Ink',
): boolean {
  if (strokeIds.length === 0) return false;
  const sheet = getSheet(session, sheetId);
  assertSheetPermission(sheet, 'objects');
  const existing = sheet.inkStrokes ?? [];
  const remove = new Set(strokeIds);
  const next = existing.filter(s => !remove.has(s.id));
  if (next.length === existing.length) return false;
  const outcome = session.execute({
    kind: 'set-cells',
    label,
    edits: [],
    inkStrokes: [{ sheetId, inkStrokes: next }],
  });
  return outcome.changed;
}

export function clearSheetInk(session: WorkbookSession, sheetId: DocumentId): boolean {
  const sheet = getSheet(session, sheetId);
  assertSheetPermission(sheet, 'objects');
  const existing = sheet.inkStrokes ?? [];
  if (existing.length === 0) return false;
  const outcome = session.execute({
    kind: 'set-cells',
    label: 'Clear Ink',
    edits: [],
    inkStrokes: [{ sheetId, inkStrokes: [] }],
  });
  return outcome.changed;
}

export function clearWorkbookInk(session: WorkbookSession): boolean {
  const affected = session.active.sheets.filter(s => (s.inkStrokes?.length ?? 0) > 0);
  if (affected.length === 0) return false;
  for (const sheet of affected) {
    assertSheetPermission(sheet, 'objects');
  }
  const outcome = session.execute({
    kind: 'set-cells',
    label: 'Delete All Ink in Workbook',
    edits: [],
    inkStrokes: affected.map(sheet => ({ sheetId: sheet.id, inkStrokes: [] })),
  });
  return outcome.changed;
}

export function updateInkStrokes(
  session: WorkbookSession,
  sheetId: DocumentId,
  updates: readonly { readonly id: DocumentId; readonly patch: InkStrokePatch }[],
  label = 'Format Ink',
): boolean {
  if (updates.length === 0) return false;
  const sheet = getSheet(session, sheetId);
  assertSheetPermission(sheet, 'objects');
  const existing = sheet.inkStrokes ?? [];
  const patchMap = new Map(updates.map(u => [u.id, u.patch]));
  let touched = false;
  const next = existing.map(stroke => {
    const patch = patchMap.get(stroke.id);
    if (!patch) return stroke;
    touched = true;
    return applyStrokePatch(stroke, patch);
  });
  if (!touched) return false;
  const outcome = session.execute({
    kind: 'set-cells',
    label,
    edits: [],
    inkStrokes: [{ sheetId, inkStrokes: next }],
  });
  return outcome.changed;
}

export function reorderInkStrokes(
  session: WorkbookSession,
  sheetId: DocumentId,
  strokeIds: readonly DocumentId[],
  action: InkReorderAction,
): boolean {
  if (strokeIds.length === 0) return false;
  getSheet(session, sheetId);
  const selectedSet = new Set(strokeIds);
  const nextDoc = reorderSheetFloating(
    session.active,
    sheetId,
    entry => entry.kind === 'ink' && selectedSet.has(entry.id),
    action,
  );
  const label =
    action === 'bringToFront' ? 'Bring Ink to Front' :
    action === 'bringForward' ? 'Bring Ink Forward' :
    action === 'sendToBack' ? 'Send Ink to Back' :
    'Send Ink Backward';
  const outcome = session.execute({
    kind: 'structure',
    label,
    document: nextDoc,
  });
  return outcome.changed;
}

export function groupInkStrokes(
  session: WorkbookSession,
  sheetId: DocumentId,
  strokeIds: readonly DocumentId[],
  makeId: IdFactory,
): DocumentId | undefined {
  if (strokeIds.length < 2) return undefined;
  const sheet = getSheet(session, sheetId);
  assertSheetPermission(sheet, 'objects');
  const existing = sheet.inkStrokes ?? [];
  const targetSet = new Set(strokeIds);
  const targets = existing.filter(s => targetSet.has(s.id));
  if (targets.length < 2) return undefined;
  const groupId = makeId();
  const next = existing.map(s => (targetSet.has(s.id) ? { ...s, groupId } : s));
  session.execute({
    kind: 'set-cells',
    label: 'Group Ink',
    edits: [],
    inkStrokes: [{ sheetId, inkStrokes: next }],
  });
  return groupId;
}

export function ungroupInkStrokes(
  session: WorkbookSession,
  sheetId: DocumentId,
  strokeIds: readonly DocumentId[],
): boolean {
  if (strokeIds.length === 0) return false;
  const sheet = getSheet(session, sheetId);
  assertSheetPermission(sheet, 'objects');
  const existing = sheet.inkStrokes ?? [];
  const targetSet = new Set(strokeIds);
  const groupIds = new Set(
    existing.filter(s => targetSet.has(s.id) && s.groupId !== undefined).map(s => s.groupId!),
  );
  if (groupIds.size === 0) return false;
  const next = existing.map(s => {
    if (!targetSet.has(s.id) && !(s.groupId && groupIds.has(s.groupId))) return s;
    const { groupId: _prev, ...rest } = s;
    return rest;
  });
  const outcome = session.execute({
    kind: 'set-cells',
    label: 'Ungroup Ink',
    edits: [],
    inkStrokes: [{ sheetId, inkStrokes: next }],
  });
  return outcome.changed;
}

export function pasteInkStrokes(
  session: WorkbookSession,
  sheetId: DocumentId,
  strokes: readonly InkStroke[],
  makeId: IdFactory,
  offsetX = 18,
  offsetY = 18,
  label = 'Paste Ink',
): readonly InkStroke[] {
  if (strokes.length === 0) return [];
  const sheet = getSheet(session, sheetId);
  const existing = [...(sheet.inkStrokes ?? [])];
  let nextZ = nextSheetFloatingZIndex(session.active, sheetId);
  const groupMap = new Map<DocumentId, DocumentId>();
  const created: InkStroke[] = [];
  for (const src of strokes) {
    let nextGroupId: DocumentId | undefined;
    if (src.groupId) {
      nextGroupId = groupMap.get(src.groupId);
      if (!nextGroupId) {
        nextGroupId = makeId();
        groupMap.set(src.groupId, nextGroupId);
      }
    }
    const { groupId: _oldGroup, ...restSrc } = src;
    const clone: InkStroke = {
      ...restSrc,
      id: makeId(),
      name: nextInkName(existing),
      points: translateInkPoints(src.points, offsetX, offsetY),
      zIndex: nextZ++,
      ...(nextGroupId ? { groupId: nextGroupId } : {}),
    };
    existing.push(clone);
    created.push(clone);
  }
  session.execute({
    kind: 'set-cells',
    label,
    edits: [],
    inkStrokes: [{ sheetId, inkStrokes: existing }],
  });
  return created;
}

export function duplicateInkStrokes(
  session: WorkbookSession,
  sheetId: DocumentId,
  strokeIds: readonly DocumentId[],
  makeId: IdFactory,
  offsetX = 18,
  offsetY = 18,
): readonly InkStroke[] {
  if (strokeIds.length === 0) return [];
  const sheet = getSheet(session, sheetId);
  const targetSet = new Set(strokeIds);
  const sources = (sheet.inkStrokes ?? []).filter(s => targetSet.has(s.id));
  return pasteInkStrokes(session, sheetId, sources, makeId, offsetX, offsetY, 'Duplicate Ink');
}
