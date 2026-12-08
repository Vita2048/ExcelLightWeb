import { shiftIndex, type AxisEdit } from './axis-edit';
import {
  cellKey,
  inRange,
  type CellExtent,
  type Coordinate,
  type SheetDocument,
} from './workbook';

export interface CellComment {
  readonly row: number;
  readonly column: number;
  readonly author: string;
  readonly text: string;
  readonly visible?: boolean;
  readonly offsetX?: number;
  readonly offsetY?: number;
  readonly width?: number;
  readonly height?: number;
}

export const commentLimits = Object.freeze({
  commentsPerSheet: 50_000,
  authorLength: 200,
  textLength: 32_767,
  minWidth: 60,
  minHeight: 36,
  maxDimension: 1200,
  maxOffset: 20_000,
});

export const commentDefaults = Object.freeze({
  width: 180,
  height: 96,
  offsetX: 14,
  offsetY: -10,
});

export function normalizeComment(comment: CellComment): CellComment {
  return {
    row: comment.row,
    column: comment.column,
    author: comment.author,
    text: comment.text,
    ...(comment.visible ? { visible: true } : {}),
    ...(comment.offsetX !== undefined && comment.offsetX !== commentDefaults.offsetX
      ? { offsetX: Math.round(comment.offsetX * 100) / 100 }
      : {}),
    ...(comment.offsetY !== undefined && comment.offsetY !== commentDefaults.offsetY
      ? { offsetY: Math.round(comment.offsetY * 100) / 100 }
      : {}),
    ...(comment.width !== undefined && comment.width !== commentDefaults.width
      ? { width: Math.round(comment.width * 100) / 100 }
      : {}),
    ...(comment.height !== undefined && comment.height !== commentDefaults.height
      ? { height: Math.round(comment.height * 100) / 100 }
      : {}),
  };
}

export function sortComments(comments: readonly CellComment[]): readonly CellComment[] {
  return [...comments].sort((a, b) => (a.row !== b.row ? a.row - b.row : a.column - b.column));
}

export function findCommentAt(
  sheet: Pick<SheetDocument, 'comments'>,
  coord: Coordinate,
): CellComment | undefined {
  return sheet.comments?.find(item => item.row === coord.row && item.column === coord.column);
}

export function extentContainsCoord(extent: CellExtent, coord: Coordinate): boolean {
  return coord.row >= extent.row &&
    coord.row < extent.row + extent.rows &&
    coord.column >= extent.column &&
    coord.column < extent.column + extent.columns;
}

export function commentsInExtents(
  sheet: Pick<SheetDocument, 'comments'>,
  extents: readonly CellExtent[],
): readonly CellComment[] {
  if (!sheet.comments?.length || extents.length === 0) return [];
  return sheet.comments.filter(comment => extents.some(extent => extentContainsCoord(extent, comment)));
}

export function hasCommentInExtents(
  sheet: Pick<SheetDocument, 'comments'>,
  extents: readonly CellExtent[],
): boolean {
  if (!sheet.comments?.length || extents.length === 0) return false;
  return sheet.comments.some(comment => extents.some(extent => extentContainsCoord(extent, comment)));
}

export function nextCommentInSheet(
  sheet: Pick<SheetDocument, 'comments'>,
  from: Coordinate,
  direction: 'next' | 'previous',
): CellComment | undefined {
  const comments = sheet.comments;
  if (!comments?.length) return undefined;
  const sorted = sortComments(comments);
  const fromKey = cellKey(from);
  if (direction === 'next') {
    return sorted.find(item => cellKey(item) > fromKey) ?? sorted[0];
  }
  for (let index = sorted.length - 1; index >= 0; index--) {
    if (cellKey(sorted[index]!) < fromKey) return sorted[index];
  }
  return sorted[sorted.length - 1];
}

export function rewriteCommentsForAxisEdit(
  comments: readonly CellComment[] | undefined,
  edit: AxisEdit,
): readonly CellComment[] | undefined {
  if (!comments?.length) return comments;
  const next: CellComment[] = [];
  for (const comment of comments) {
    const laneCoord = edit.axis === 'row' ? comment.column : comment.row;
    const axisCoord = edit.axis === 'row' ? comment.row : comment.column;
    if (edit.lane && (laneCoord < edit.lane[0] || laneCoord > edit.lane[1])) {
      next.push(comment);
      continue;
    }
    const shifted = shiftIndex(edit, axisCoord);
    if (shifted === undefined) continue;
    next.push(
      edit.axis === 'row'
        ? { ...comment, row: shifted }
        : { ...comment, column: shifted },
    );
  }
  return next.length > 0 ? sortComments(next) : undefined;
}

export function remapCommentsForSort(
  comments: readonly CellComment[] | undefined,
  extent: CellExtent,
  oldRowToNewRow: ReadonlyMap<number, number>,
): readonly CellComment[] | undefined {
  if (!comments?.length) return comments;
  let changed = false;
  const next = comments.map(comment => {
    if (!extentContainsCoord(extent, comment)) return comment;
    const targetRow = oldRowToNewRow.get(comment.row);
    if (targetRow === undefined || targetRow === comment.row) return comment;
    changed = true;
    return { ...comment, row: targetRow };
  });
  return changed ? sortComments(next) : comments;
}

export function compactCommentsForDeletedRows(
  comments: readonly CellComment[] | undefined,
  extent: CellExtent,
  oldRowToNewRow: ReadonlyMap<number, number | undefined>,
): readonly CellComment[] | undefined {
  if (!comments?.length) return comments;
  let changed = false;
  const next: CellComment[] = [];
  for (const comment of comments) {
    if (!extentContainsCoord(extent, comment)) {
      next.push(comment);
      continue;
    }
    const targetRow = oldRowToNewRow.get(comment.row);
    if (targetRow === undefined) {
      changed = true;
      continue;
    }
    if (targetRow !== comment.row) changed = true;
    next.push(targetRow === comment.row ? comment : { ...comment, row: targetRow });
  }
  if (!changed) return comments;
  return next.length > 0 ? sortComments(next) : undefined;
}

export function isValidCommentGeometry(comment: CellComment): boolean {
  if (comment.visible !== undefined && typeof comment.visible !== 'boolean') return false;
  if (comment.offsetX !== undefined && (!Number.isFinite(comment.offsetX) || Math.abs(comment.offsetX) > commentLimits.maxOffset)) return false;
  if (comment.offsetY !== undefined && (!Number.isFinite(comment.offsetY) || Math.abs(comment.offsetY) > commentLimits.maxOffset)) return false;
  if (comment.width !== undefined && (!Number.isFinite(comment.width) || !inRange(comment.width, commentLimits.minWidth, commentLimits.maxDimension))) return false;
  if (comment.height !== undefined && (!Number.isFinite(comment.height) || !inRange(comment.height, commentLimits.minHeight, commentLimits.maxDimension))) return false;
  return true;
}
