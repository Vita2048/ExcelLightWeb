import type { CellDocument, CellExtent, CellStyle, SheetDocument } from '../core/workbook';
import type { GridAxis } from './grid-geometry';

export type OverflowDirection = 'left' | 'right' | 'center';

export interface OverflowClipBounds {
  readonly clipX: number;
  readonly clipWidth: number;
}

export interface OverflowClipParams {
  readonly row: number;
  readonly column: number;
  readonly direction: OverflowDirection;
  readonly minPaneCol: number;
  readonly maxPaneCol: number;
  readonly paneStart: number;
  readonly paneEnd: number;
  readonly columnAxis: GridAxis;
  readonly trackOffset: number;
  readonly cellX: number;
  readonly cellWidth: number;
  readonly rowBlockers: readonly CellDocument[] | undefined;
  readonly rowMerges: readonly CellExtent[] | undefined;
}

const rowBlockersCache = new WeakMap<SheetDocument, ReadonlyMap<number, readonly CellDocument[]>>();
const rowMergesCache = new WeakMap<SheetDocument, ReadonlyMap<number, readonly CellExtent[]>>();

/**
 * Returns true if a cell acts as an overflow blocker (non-blank content or spill child).
 * Formatting-only blank cells do not block adjacent overflow, matching Excel.
 */
export function isOverflowBlocker(cell: CellDocument | undefined): boolean {
  return cell !== undefined && (cell.content.kind !== 'blank' || Boolean(cell.spillOwner));
}

/**
 * Determines whether and in which horizontal direction a cell's text can overflow
 * into adjacent empty cells, matching Excel's rendering rules.
 *
 * Returns `'left'` (overflows to the right), `'right'` (overflows to the left),
 * `'center'` (overflows symmetrically both left and right), or `null` when clipped.
 */
export function canCellOverflow(
  style: CellStyle | undefined,
  valueKind: string,
  isMerged: boolean,
  showFormulas: boolean,
): OverflowDirection | null {
  if (isMerged || valueKind === 'blank') return null;
  if (valueKind === 'number' && !showFormulas) return null;
  if (style?.wrap || style?.shrinkToFit || style?.textRotation) return null;
  const alignment = style?.alignment;
  if (
    alignment === 'fill' ||
    alignment === 'justify' ||
    alignment === 'distributed' ||
    alignment === 'centerContinuous'
  ) {
    return null;
  }
  const vertical = style?.verticalAlignment;
  if (vertical === 'justify' || vertical === 'distributed') return null;

  const effectiveAlign =
    alignment ??
    (valueKind === 'number' || style?.readingOrder === 'rtl'
      ? 'right'
      : valueKind === 'boolean' || valueKind === 'error'
        ? 'center'
        : 'left');

  if (effectiveAlign === 'right') return 'right';
  if (effectiveAlign === 'center') return 'center';
  return 'left';
}

function buildRowBlockers(sheet: SheetDocument): ReadonlyMap<number, readonly CellDocument[]> {
  const byRow = new Map<number, CellDocument[]>();
  for (const cell of sheet.cells) {
    if (!isOverflowBlocker(cell)) continue;
    let list = byRow.get(cell.row);
    if (!list) {
      list = [];
      byRow.set(cell.row, list);
    }
    list.push(cell);
  }
  for (const list of byRow.values()) {
    list.sort((a, b) => a.column - b.column);
  }
  return byRow;
}

/** Returns a row-indexed map of sorted overflow-blocking cells for a sheet. */
export function getSheetRowBlockers(sheet: SheetDocument): ReadonlyMap<number, readonly CellDocument[]> {
  const cacheable = Object.isFrozen(sheet) && Object.isFrozen(sheet.cells);
  if (cacheable) {
    const cached = rowBlockersCache.get(sheet);
    if (cached) return cached;
  }
  const result = buildRowBlockers(sheet);
  if (cacheable) rowBlockersCache.set(sheet, result);
  return result;
}

function buildRowMerges(sheet: SheetDocument): ReadonlyMap<number, readonly CellExtent[]> {
  const byRow = new Map<number, CellExtent[]>();
  if (!sheet.merges.length) return byRow;
  for (const merge of sheet.merges) {
    const endRow = merge.row + merge.rows;
    for (let r = merge.row; r < endRow; r++) {
      let list = byRow.get(r);
      if (!list) {
        list = [];
        byRow.set(r, list);
      }
      list.push(merge);
    }
  }
  for (const list of byRow.values()) {
    list.sort((a, b) => a.column - b.column);
  }
  return byRow;
}

/** Returns a row-indexed map of sorted merged extents intersecting each row. */
export function getSheetRowMerges(sheet: SheetDocument): ReadonlyMap<number, readonly CellExtent[]> {
  const cacheable = Object.isFrozen(sheet) && Object.isFrozen(sheet.merges);
  if (cacheable) {
    const cached = rowMergesCache.get(sheet);
    if (cached) return cached;
  }
  const result = buildRowMerges(sheet);
  if (cacheable) rowMergesCache.set(sheet, result);
  return result;
}

/** Binary search for the largest cell column strictly less than `column`. */
function findPrevCellCol(rowBlockers: readonly CellDocument[], column: number): number | undefined {
  let lo = 0;
  let hi = rowBlockers.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (rowBlockers[mid]!.column < column) lo = mid + 1;
    else hi = mid;
  }
  return lo > 0 ? rowBlockers[lo - 1]!.column : undefined;
}

/** Binary search for the smallest cell column strictly greater than `column`. */
function findNextCellCol(rowBlockers: readonly CellDocument[], column: number): number | undefined {
  let lo = 0;
  let hi = rowBlockers.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (rowBlockers[mid]!.column <= column) lo = mid + 1;
    else hi = mid;
  }
  return lo < rowBlockers.length ? rowBlockers[lo]!.column : undefined;
}

function findPrevMergeEnd(rowMerges: readonly CellExtent[], column: number): number | undefined {
  let best: number | undefined;
  for (const merge of rowMerges) {
    const end = merge.column + merge.columns - 1;
    if (end < column && (best === undefined || end > best)) best = end;
  }
  return best;
}

function findNextMergeStart(rowMerges: readonly CellExtent[], column: number): number | undefined {
  let best: number | undefined;
  for (const merge of rowMerges) {
    if (merge.column > column && (best === undefined || merge.column < best)) best = merge.column;
  }
  return best;
}

/**
 * Computes horizontal clip bounds `[clipX, clipX + clipWidth]` for an overflowing cell,
 * stopping at any adjacent populated cell, spill child, merged range, or pane edge.
 */
export function findOverflowClipBounds(params: OverflowClipParams): OverflowClipBounds {
  const {
    column,
    direction,
    minPaneCol,
    maxPaneCol,
    paneStart,
    paneEnd,
    columnAxis,
    trackOffset,
    cellX,
    cellWidth,
    rowBlockers,
    rowMerges,
  } = params;

  let clipLeft: number;
  if (direction === 'left') {
    clipLeft = cellX;
  } else {
    const prevCell = rowBlockers ? findPrevCellCol(rowBlockers, column) : undefined;
    const prevMerge = rowMerges ? findPrevMergeEnd(rowMerges, column) : undefined;
    let blockerCol: number | undefined;
    if (prevCell !== undefined && prevCell >= minPaneCol) blockerCol = prevCell;
    if (prevMerge !== undefined && prevMerge >= minPaneCol) {
      blockerCol = blockerCol !== undefined ? Math.max(blockerCol, prevMerge) : prevMerge;
    }
    if (blockerCol !== undefined) {
      const track = columnAxis.track(blockerCol);
      let edge: number;
      if (track) {
        edge = trackOffset + track.start + track.size;
      } else {
        const after = columnAxis.trackAtOrAfter(blockerCol);
        edge = after ? trackOffset + after.start : paneStart;
      }
      clipLeft = Math.max(paneStart, edge);
    } else {
      clipLeft = paneStart;
    }
  }

  let clipRight: number;
  if (direction === 'right') {
    clipRight = cellX + cellWidth;
  } else {
    const nextCell = rowBlockers ? findNextCellCol(rowBlockers, column) : undefined;
    const nextMerge = rowMerges ? findNextMergeStart(rowMerges, column) : undefined;
    let blockerCol: number | undefined;
    if (nextCell !== undefined && nextCell <= maxPaneCol) blockerCol = nextCell;
    if (nextMerge !== undefined && nextMerge <= maxPaneCol) {
      blockerCol = blockerCol !== undefined ? Math.min(blockerCol, nextMerge) : nextMerge;
    }
    if (blockerCol !== undefined) {
      const after = columnAxis.trackAtOrAfter(blockerCol);
      const edge = after ? trackOffset + after.start : paneEnd;
      clipRight = Math.min(paneEnd, edge);
    } else {
      clipRight = paneEnd;
    }
  }

  return {
    clipX: clipLeft,
    clipWidth: Math.max(0, clipRight - clipLeft),
  };
}

/**
 * Finds the nearest populated cells immediately outside the visible column window
 * (within `[minPaneCol, maxPaneCol]`) that could overflow horizontally into the viewport.
 */
export function findOffscreenOverflowCandidates(
  rowBlockers: readonly CellDocument[] | undefined,
  firstVisibleCol: number,
  lastVisibleCol: number,
  minPaneCol: number,
  maxPaneCol: number,
): readonly CellDocument[] {
  if (!rowBlockers?.length) return [];
  const candidates: CellDocument[] = [];

  // Nearest blocker strictly to the left of firstVisibleCol (within pane).
  let lo = 0;
  let hi = rowBlockers.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (rowBlockers[mid]!.column < firstVisibleCol) lo = mid + 1;
    else hi = mid;
  }
  if (lo > 0) {
    const leftCell = rowBlockers[lo - 1]!;
    if (leftCell.column >= minPaneCol) candidates.push(leftCell);
  }

  // Nearest blocker strictly to the right of lastVisibleCol (within pane).
  lo = 0;
  hi = rowBlockers.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (rowBlockers[mid]!.column <= lastVisibleCol) lo = mid + 1;
    else hi = mid;
  }
  if (lo < rowBlockers.length) {
    const rightCell = rowBlockers[lo]!;
    if (rightCell.column <= maxPaneCol) candidates.push(rightCell);
  }

  return candidates;
}
