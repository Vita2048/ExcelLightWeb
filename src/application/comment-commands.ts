import {
  commentDefaults,
  commentLimits,
  extentContainsCoord,
  findCommentAt,
  normalizeComment,
  sortComments,
  type CellComment,
} from '../core/comment';
import { assertSheetPermission } from '../core/protection';
import {
  isCoordinate,
  type CellExtent,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { requireDocument } from '../core/workbook-validation';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

export interface CommentInput {
  readonly author: string;
  readonly text: string;
  readonly visible?: boolean;
  readonly offsetX?: number;
  readonly offsetY?: number;
  readonly width?: number;
  readonly height?: number;
}

export interface CommentGeometry {
  readonly offsetX: number;
  readonly offsetY: number;
  readonly width: number;
  readonly height: number;
}

function sheetById(document: WorkbookDocument, sheetId: DocumentId): SheetDocument {
  const sheet = document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  return sheet;
}

function replaceSheetComments(
  document: WorkbookDocument,
  sheetId: DocumentId,
  comments: readonly CellComment[] | undefined,
): WorkbookDocument {
  return {
    ...document,
    sheets: document.sheets.map(sheet => {
      if (sheet.id !== sheetId) return sheet;
      const { comments: _prev, ...rest } = sheet;
      return comments && comments.length > 0 ? { ...rest, comments: sortComments(comments) } : rest;
    }),
  };
}

export function resolveCommentAnchor(sheet: Pick<SheetDocument, 'merges'>, coord: Coordinate): Coordinate {
  const merge = sheet.merges.find(m =>
    coord.row >= m.row && coord.row < m.row + m.rows &&
    coord.column >= m.column && coord.column < m.column + m.columns);
  return merge ? { row: merge.row, column: merge.column } : coord;
}

export function setCellComment(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  coord: Coordinate,
  input: CommentInput,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  assertSheetPermission(sheet, 'objects');
  const anchor = resolveCommentAnchor(sheet, coord);
  requireDocument(isCoordinate(anchor), 'Comment coordinate is outside workbook limits.');
  const existing = findCommentAt(sheet, anchor);
  const visible = input.visible ?? existing?.visible;
  const offsetX = input.offsetX ?? existing?.offsetX;
  const offsetY = input.offsetY ?? existing?.offsetY;
  const width = input.width ?? existing?.width;
  const height = input.height ?? existing?.height;
  const nextComment = normalizeComment({
    row: anchor.row,
    column: anchor.column,
    author: input.author.slice(0, commentLimits.authorLength),
    text: input.text.slice(0, commentLimits.textLength),
    ...(visible !== undefined && { visible }),
    ...(offsetX !== undefined && { offsetX }),
    ...(offsetY !== undefined && { offsetY }),
    ...(width !== undefined && { width }),
    ...(height !== undefined && { height }),
  });
  const prior = sheet.comments ?? [];
  const nextComments = existing
    ? prior.map(item => (item.row === anchor.row && item.column === anchor.column ? nextComment : item))
    : [...prior, nextComment];
  return {
    kind: 'structure',
    label: existing ? 'Edit Comment' : 'New Comment',
    document: replaceSheetComments(basis.document, sheetId, nextComments),
  };
}

export function deleteComments(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  extents: readonly CellExtent[],
): StructureCommand | undefined {
  const sheet = sheetById(basis.document, sheetId);
  assertSheetPermission(sheet, 'objects');
  if (!sheet.comments?.length || extents.length === 0) return undefined;
  const remaining = sheet.comments.filter(comment => !extents.some(extent => extentContainsCoord(extent, comment)));
  if (remaining.length === sheet.comments.length) return undefined;
  return {
    kind: 'structure',
    label: 'Delete Comment',
    document: replaceSheetComments(basis.document, sheetId, remaining),
  };
}

export function setCommentVisibility(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  coord: Coordinate,
  visible: boolean,
): StructureCommand | undefined {
  const sheet = sheetById(basis.document, sheetId);
  assertSheetPermission(sheet, 'objects');
  const anchor = resolveCommentAnchor(sheet, coord);
  const existing = findCommentAt(sheet, anchor);
  if (!existing || Boolean(existing.visible) === visible) return undefined;
  const updated = normalizeComment({ ...existing, visible });
  const nextComments = (sheet.comments ?? []).map(item =>
    item.row === anchor.row && item.column === anchor.column ? updated : item);
  return {
    kind: 'structure',
    label: visible ? 'Show Comment' : 'Hide Comment',
    document: replaceSheetComments(basis.document, sheetId, nextComments),
  };
}

export function setAllCommentsVisibility(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  visible: boolean,
  exceptCoord?: Coordinate,
): StructureCommand | undefined {
  const sheet = sheetById(basis.document, sheetId);
  if (!sheet.comments?.length) return undefined;
  const exceptAnchor = exceptCoord ? resolveCommentAnchor(sheet, exceptCoord) : undefined;
  let changed = false;
  const nextComments = sheet.comments.map(item => {
    const isExcept = Boolean(exceptAnchor && item.row === exceptAnchor.row && item.column === exceptAnchor.column);
    const targetVisible = isExcept ? !visible : visible;
    if (Boolean(item.visible) === targetVisible) return item;
    changed = true;
    return normalizeComment({ ...item, visible: targetVisible });
  });
  if (!changed) return undefined;
  return {
    kind: 'structure',
    label: visible ? 'Show All Comments' : 'Hide All Comments',
    document: replaceSheetComments(basis.document, sheetId, nextComments),
  };
}

export function moveResizeComment(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  coord: Coordinate,
  geometry: Partial<CommentGeometry>,
): StructureCommand | undefined {
  const sheet = sheetById(basis.document, sheetId);
  assertSheetPermission(sheet, 'objects');
  const anchor = resolveCommentAnchor(sheet, coord);
  const existing = findCommentAt(sheet, anchor);
  if (!existing) return undefined;
  const width = Math.max(
    commentLimits.minWidth,
    Math.min(commentLimits.maxDimension, geometry.width ?? existing.width ?? commentDefaults.width),
  );
  const height = Math.max(
    commentLimits.minHeight,
    Math.min(commentLimits.maxDimension, geometry.height ?? existing.height ?? commentDefaults.height),
  );
  const offsetX = Math.max(
    -commentLimits.maxOffset,
    Math.min(commentLimits.maxOffset, geometry.offsetX ?? existing.offsetX ?? commentDefaults.offsetX),
  );
  const offsetY = Math.max(
    -commentLimits.maxOffset,
    Math.min(commentLimits.maxOffset, geometry.offsetY ?? existing.offsetY ?? commentDefaults.offsetY),
  );
  const updated = normalizeComment({ ...existing, offsetX, offsetY, width, height });
  if (
    updated.offsetX === existing.offsetX &&
    updated.offsetY === existing.offsetY &&
    updated.width === existing.width &&
    updated.height === existing.height
  ) {
    return undefined;
  }
  const nextComments = (sheet.comments ?? []).map(item =>
    item.row === anchor.row && item.column === anchor.column ? updated : item);
  return {
    kind: 'structure',
    label: 'Move/Resize Comment',
    document: replaceSheetComments(basis.document, sheetId, nextComments),
  };
}
