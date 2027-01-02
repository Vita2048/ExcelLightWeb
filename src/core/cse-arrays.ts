import {
  DocumentError,
  type CellDocument,
  type CellExtent,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
} from './workbook';
import { DATA_TABLE_PARTIAL_EDIT_MESSAGE, isDataTableAnchor } from './what-if';

export const CSE_PARTIAL_EDIT_MESSAGE = "You can't change part of an array.";

/** Excel words the refusal differently for data tables ({=TABLE(...)}) than for ordinary arrays. */
export function csePartialEditMessage(anchor: CellDocument | undefined): string {
  return isDataTableAnchor(anchor) ? DATA_TABLE_PARTIAL_EDIT_MESSAGE : CSE_PARTIAL_EDIT_MESSAGE;
}

export function isCseFormulaAnchor(cell: CellDocument | undefined): boolean {
  return cell?.content.kind === 'formula' && cell.content.arrayExtent !== undefined;
}

export function isMultiCellCseAnchor(cell: CellDocument | undefined): boolean {
  if (cell?.content.kind !== 'formula' || !cell.content.arrayExtent) return false;
  return cell.content.arrayExtent.rows * cell.content.arrayExtent.columns > 1;
}

export function cseExtentOf(cell: CellDocument): CellExtent | undefined {
  if (cell.content.kind !== 'formula' || !cell.content.arrayExtent) return undefined;
  return {
    row: cell.row,
    column: cell.column,
    rows: cell.content.arrayExtent.rows,
    columns: cell.content.arrayExtent.columns,
  };
}

export function extentsOverlap(a: CellExtent, b: CellExtent): boolean {
  return (
    a.row < b.row + b.rows &&
    b.row < a.row + a.rows &&
    a.column < b.column + b.columns &&
    b.column < a.column + a.columns
  );
}

export function extentContainsExtent(outer: CellExtent, inner: CellExtent): boolean {
  return (
    inner.row >= outer.row &&
    inner.column >= outer.column &&
    inner.row + inner.rows <= outer.row + outer.rows &&
    inner.column + inner.columns <= outer.column + outer.columns
  );
}

export function extentContainsPoint(extent: CellExtent, point: Coordinate): boolean {
  return (
    point.row >= extent.row &&
    point.row < extent.row + extent.rows &&
    point.column >= extent.column &&
    point.column < extent.column + extent.columns
  );
}

export function findCseAnchorAt(sheet: SheetDocument, point: Coordinate): CellDocument | undefined {
  for (const cell of sheet.cells) {
    if (cell.content.kind !== 'formula' || !cell.content.arrayExtent) continue;
    const extent = cseExtentOf(cell)!;
    if (extentContainsPoint(extent, point)) return cell;
  }
  return undefined;
}

export function findMultiCellCseAnchorAt(sheet: SheetDocument, point: Coordinate): CellDocument | undefined {
  for (const cell of sheet.cells) {
    if (!isMultiCellCseAnchor(cell)) continue;
    const extent = cseExtentOf(cell)!;
    if (extentContainsPoint(extent, point)) return cell;
  }
  return undefined;
}

export function assertNoCseOverlap(
  sheet: SheetDocument,
  extent: CellExtent,
  ignoreAnchorId?: DocumentId,
): void {
  for (const cell of sheet.cells) {
    if (!isMultiCellCseAnchor(cell)) continue;
    if (ignoreAnchorId !== undefined && cell.id === ignoreAnchorId) continue;
    const cseBox = cseExtentOf(cell)!;
    if (extentsOverlap(cseBox, extent)) {
      throw new DocumentError(csePartialEditMessage(cell));
    }
  }
}

export function assertNoPartialCseOverlap(
  sheet: SheetDocument,
  extents: readonly CellExtent[],
): void {
  if (extents.length === 0) return;
  for (const cell of sheet.cells) {
    if (!isMultiCellCseAnchor(cell)) continue;
    const cseBox = cseExtentOf(cell)!;
    const overlapping = extents.filter(ext => extentsOverlap(ext, cseBox));
    if (overlapping.length === 0) continue;
    if (overlapping.some(ext => extentContainsExtent(ext, cseBox))) continue;
    // Check if the union of overlapping extents covers every cell of cseBox (bounded).
    const area = cseBox.rows * cseBox.columns;
    if (area <= 10_000) {
      let allCovered = true;
      for (let r = cseBox.row; r < cseBox.row + cseBox.rows && allCovered; r++) {
        for (let c = cseBox.column; c < cseBox.column + cseBox.columns; c++) {
          if (!overlapping.some(ext => extentContainsPoint(ext, { row: r, column: c }))) {
            allCovered = false;
            break;
          }
        }
      }
      if (allCovered) continue;
    }
    throw new DocumentError(csePartialEditMessage(cell));
  }
}
