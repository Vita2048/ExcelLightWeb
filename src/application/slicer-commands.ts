import { nextSlicerName, type SlicerAnchor, type SlicerDocument, type SlicerStyleId } from '../core/slicer';
import type { DocumentId, IdFactory, WorkbookDocument } from '../core/workbook';
import { requireDocument } from '../core/workbook-validation';
import { materializePivotDocument } from './pivot-commands';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

function rematerializeConnectedPivots(
  document: WorkbookDocument,
  pivotIds: readonly DocumentId[],
  makeId: IdFactory,
): WorkbookDocument {
  let doc = document;
  const idSet = new Set(pivotIds);
  for (const id of idSet) {
    const latest = (doc.pivots ?? []).find(p => p.id === id);
    if (!latest) continue;
    try {
      doc = materializePivotDocument(doc, latest, makeId);
    } catch {
      // Keep current sheet state if a connected pivot cannot re-materialize.
    }
  }
  return doc;
}

export function insertSlicers(
  basis: WorkbookSnapshot,
  pivotId: DocumentId,
  fieldNames: readonly string[],
  makeId: IdFactory,
): { readonly command: StructureCommand; readonly slicerIds: readonly DocumentId[] } {
  const pivot = (basis.document.pivots ?? []).find(p => p.id === pivotId);
  requireDocument(pivot, 'PivotTable no longer exists.');
  requireDocument(fieldNames.length > 0, 'Select at least one field to insert a slicer.');

  const baseCol = (pivot.extent ? pivot.extent.column + pivot.extent.columns : pivot.target.column + 4) + 1;
  const baseRow = pivot.extent ? pivot.extent.row : pivot.target.row;
  const added: SlicerDocument[] = [];
  let runningDoc: WorkbookDocument = basis.document;

  for (let i = 0; i < fieldNames.length; i++) {
    const fieldName = fieldNames[i]!.trim();
    if (!fieldName) continue;
    const slicer: SlicerDocument = {
      id: makeId(),
      name: nextSlicerName(runningDoc, fieldName),
      caption: fieldName,
      sheetId: pivot.target.sheetId,
      fieldName,
      pivotIds: [pivot.id],
      anchor: {
        row: baseRow + i,
        column: baseCol + i,
        offsetX: 0,
        offsetY: 0,
        width: 185,
        height: 220,
      },
      columns: 1,
      style: 'SlicerStyleLight1',
    };
    added.push(slicer);
    runningDoc = { ...runningDoc, slicers: [...(runningDoc.slicers ?? []), slicer] };
  }

  return {
    command: {
      kind: 'structure',
      label: added.length === 1 ? 'Insert Slicer' : 'Insert Slicers',
      document: runningDoc,
    },
    slicerIds: added.map(s => s.id),
  };
}

export function setSlicerSelection(
  basis: WorkbookSnapshot,
  slicerId: DocumentId,
  selectedItems: readonly string[] | undefined,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.slicers ?? []).find(s => s.id === slicerId);
  requireDocument(current, 'Slicer no longer exists.');
  const { selectedItems: _prev, ...rest } = current;
  const next: SlicerDocument = selectedItems && selectedItems.length > 0
    ? { ...rest, selectedItems }
    : rest;
  const docWithSlicer: WorkbookDocument = {
    ...basis.document,
    slicers: (basis.document.slicers ?? []).map(s => s.id === slicerId ? next : s),
  };
  return {
    kind: 'structure',
    label: 'Filter Slicer',
    document: rematerializeConnectedPivots(docWithSlicer, current.pivotIds, makeId),
  };
}

export interface SlicerPatch {
  readonly name?: string;
  readonly caption?: string;
  readonly columns?: number;
  readonly style?: SlicerStyleId;
  readonly anchor?: SlicerAnchor;
  readonly pivotIds?: readonly DocumentId[];
  readonly showHeader?: boolean;
  readonly sortOrder?: 'asc' | 'desc';
  readonly buttonHeight?: number;
}

export function updateSlicer(
  basis: WorkbookSnapshot,
  slicerId: DocumentId,
  patch: SlicerPatch,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.slicers ?? []).find(s => s.id === slicerId);
  requireDocument(current, 'Slicer no longer exists.');
  const trimmedName = patch.name?.trim();
  const next: SlicerDocument = {
    ...current,
    ...(trimmedName ? { name: trimmedName } : {}),
    ...(patch.caption !== undefined && { caption: patch.caption }),
    ...(patch.columns !== undefined && { columns: Math.max(1, Math.min(8, Math.round(patch.columns))) }),
    ...(patch.style !== undefined && { style: patch.style }),
    ...(patch.anchor !== undefined && { anchor: patch.anchor }),
    ...(patch.pivotIds !== undefined && { pivotIds: patch.pivotIds }),
    ...(patch.showHeader !== undefined && { showHeader: patch.showHeader }),
    ...(patch.sortOrder !== undefined && { sortOrder: patch.sortOrder }),
    ...(patch.buttonHeight !== undefined && { buttonHeight: Math.max(16, Math.min(120, Math.round(patch.buttonHeight))) }),
  };
  const docWithSlicer: WorkbookDocument = {
    ...basis.document,
    slicers: (basis.document.slicers ?? []).map(s => s.id === slicerId ? next : s),
  };
  const affectedPivots = patch.pivotIds !== undefined
    ? [...new Set([...current.pivotIds, ...patch.pivotIds])]
    : [];
  return {
    kind: 'structure',
    label: 'Update Slicer',
    document: affectedPivots.length > 0
      ? rematerializeConnectedPivots(docWithSlicer, affectedPivots, makeId)
      : docWithSlicer,
  };
}

export type SlicerReorderAction = 'bringForward' | 'bringToFront' | 'sendBackward' | 'sendToBack';

export function reorderSlicer(
  basis: WorkbookSnapshot,
  slicerId: DocumentId,
  direction: SlicerReorderAction,
): StructureCommand {
  const list = [...(basis.document.slicers ?? [])];
  const idx = list.findIndex(s => s.id === slicerId);
  requireDocument(idx >= 0, 'Slicer no longer exists.');
  const target =
    direction === 'bringToFront' ? list.length - 1
      : direction === 'sendToBack' ? 0
        : direction === 'bringForward' ? Math.min(list.length - 1, idx + 1)
          : Math.max(0, idx - 1);
  if (target !== idx) {
    const [moved] = list.splice(idx, 1);
    list.splice(target, 0, moved!);
  }
  const label =
    direction === 'bringToFront' ? 'Bring Slicer to Front'
      : direction === 'sendToBack' ? 'Send Slicer to Back'
        : direction === 'bringForward' ? 'Bring Slicer Forward'
          : 'Send Slicer Backward';
  return {
    kind: 'structure',
    label,
    document: { ...basis.document, slicers: list },
  };
}

export function deleteSlicer(
  basis: WorkbookSnapshot,
  slicerId: DocumentId,
  makeId: IdFactory,
): StructureCommand {
  const current = (basis.document.slicers ?? []).find(s => s.id === slicerId);
  requireDocument(current, 'Slicer no longer exists.');
  const remaining = (basis.document.slicers ?? []).filter(s => s.id !== slicerId);
  const { slicers: _prev, ...restDoc } = basis.document;
  const docWithout: WorkbookDocument = {
    ...restDoc,
    ...(remaining.length > 0 && { slicers: remaining }),
  };
  return {
    kind: 'structure',
    label: 'Delete Slicer',
    document: rematerializeConnectedPivots(docWithout, current.pivotIds, makeId),
  };
}
