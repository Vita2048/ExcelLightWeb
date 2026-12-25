import type { SheetPagination } from '../core/page-setup';
import { documentLimits, type CellExtent } from '../core/workbook';
import type { GridAxis } from './grid-geometry';

export type PageBreakHandle =
  | { readonly kind: 'rowBreak'; readonly index: number; readonly manual: boolean }
  | { readonly kind: 'colBreak'; readonly index: number; readonly manual: boolean }
  | { readonly kind: 'printEdge'; readonly edge: 'top' | 'bottom' | 'left' | 'right' };

export interface PageBreakDragPreview {
  readonly handle: PageBreakHandle;
  readonly targetIndex: number;
}

export interface PageBreakPreviewState {
  readonly mode?: 'pageBreakPreview' | 'pageLayout' | undefined;
  readonly pagination: SheetPagination;
  readonly manualRowBreaks: ReadonlySet<number>;
  readonly manualColBreaks: ReadonlySet<number>;
  readonly dragPreview?: PageBreakDragPreview | undefined;
  readonly headerText?: string | undefined;
  readonly footerText?: string | undefined;
}

export interface PageBreakLayoutParams {
  readonly preview: PageBreakPreviewState;
  readonly rowAxis: GridAxis;
  readonly columnAxis: GridAxis;
  readonly scrollX: number;
  readonly scrollY: number;
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
  readonly scale: number;
  readonly forced: boolean;
  readonly fontFamily: string;
}

function rowStartScreen(rowAxis: GridAxis, scrollY: number, top: number, index: number): number {
  const start = rowAxis.trackAtOrAfter(index)?.start ?? rowAxis.total;
  return top + start - scrollY;
}

function colStartScreen(columnAxis: GridAxis, scrollX: number, left: number, index: number): number {
  const start = columnAxis.trackAtOrAfter(index)?.start ?? columnAxis.total;
  return left + start - scrollX;
}

function printAreaBounds(params: PageBreakLayoutParams): {
  readonly leftPx: number;
  readonly topPx: number;
  readonly rightPx: number;
  readonly bottomPx: number;
} {
  const { preview, rowAxis, columnAxis, scrollX, scrollY, left, top } = params;
  const area = preview.pagination.printableArea;
  const endRow = area.row + area.rows - 1;
  const endCol = area.column + area.columns - 1;
  return {
    leftPx: colStartScreen(columnAxis, scrollX, left, area.column),
    topPx: rowStartScreen(rowAxis, scrollY, top, area.row),
    rightPx: colStartScreen(columnAxis, scrollX, left, endCol + 1),
    bottomPx: rowStartScreen(rowAxis, scrollY, top, endRow + 1),
  };
}

/**
 * Pure helper computing the resized print area extent when dragging one of its four edges.
 * Returns undefined if the target edge is invalid or results in an empty extent.
 */
export function computeDraggedPrintArea(
  printableArea: CellExtent,
  edge: 'top' | 'bottom' | 'left' | 'right',
  targetIndex: number,
): CellExtent | undefined {
  const endRow = printableArea.row + printableArea.rows - 1;
  const endCol = printableArea.column + printableArea.columns - 1;
  let r1 = printableArea.row;
  let r2 = endRow;
  let c1 = printableArea.column;
  let c2 = endCol;

  if (edge === 'top') {
    r1 = Math.max(1, Math.min(r2, targetIndex));
  } else if (edge === 'bottom') {
    // targetIndex is the line index AFTER the last included row, so inclusive end is targetIndex - 1
    r2 = Math.max(r1, Math.min(documentLimits.rows, targetIndex - 1));
  } else if (edge === 'left') {
    c1 = Math.max(1, Math.min(c2, targetIndex));
  } else {
    c2 = Math.max(c1, Math.min(documentLimits.columns, targetIndex - 1));
  }

  if (r2 < r1 || c2 < c1) return undefined;
  return {
    row: r1,
    column: c1,
    rows: r2 - r1 + 1,
    columns: c2 - c1 + 1,
  };
}

/**
 * Hit-tests internal page break lines and outer print-area edges in canvas CSS coordinates.
 */
export function hitTestPageBreakHandle(
  pointX: number,
  pointY: number,
  params: PageBreakLayoutParams,
): PageBreakHandle | undefined {
  const tolerance = 6;
  const { preview, rowAxis, columnAxis, scrollX, scrollY, left, top } = params;
  if (preview.mode === 'pageBreakPreview' && preview.pagination.isEmpty) return undefined;
  const bounds = printAreaBounds(params);
  const area = preview.pagination.printableArea;
  const endRow = area.row + area.rows - 1;
  const endCol = area.column + area.columns - 1;

  const withinY = pointY >= bounds.topPx - tolerance && pointY <= bounds.bottomPx + tolerance;
  const withinX = pointX >= bounds.leftPx - tolerance && pointX <= bounds.rightPx + tolerance;

  // Prefer internal break lines over outer edges when both are close.
  if (withinX) {
    for (const r of preview.manualRowBreaks) {
      if (r <= area.row || r > endRow) continue;
      const y = rowStartScreen(rowAxis, scrollY, top, r);
      if (Math.abs(pointY - y) <= tolerance) {
        return { kind: 'rowBreak', index: r, manual: true };
      }
    }
    for (const r of preview.pagination.autoRowBreaks) {
      if (preview.manualRowBreaks.has(r) || r <= area.row || r > endRow) continue;
      const y = rowStartScreen(rowAxis, scrollY, top, r);
      if (Math.abs(pointY - y) <= tolerance) {
        return { kind: 'rowBreak', index: r, manual: false };
      }
    }
  }

  if (withinY) {
    for (const c of preview.manualColBreaks) {
      if (c <= area.column || c > endCol) continue;
      const x = colStartScreen(columnAxis, scrollX, left, c);
      if (Math.abs(pointX - x) <= tolerance) {
        return { kind: 'colBreak', index: c, manual: true };
      }
    }
    for (const c of preview.pagination.autoColBreaks) {
      if (preview.manualColBreaks.has(c) || c <= area.column || c > endCol) continue;
      const x = colStartScreen(columnAxis, scrollX, left, c);
      if (Math.abs(pointX - x) <= tolerance) {
        return { kind: 'colBreak', index: c, manual: false };
      }
    }
  }

  if (withinX && Math.abs(pointY - bounds.topPx) <= tolerance) {
    return { kind: 'printEdge', edge: 'top' };
  }
  if (withinX && Math.abs(pointY - bounds.bottomPx) <= tolerance) {
    return { kind: 'printEdge', edge: 'bottom' };
  }
  if (withinY && Math.abs(pointX - bounds.leftPx) <= tolerance) {
    return { kind: 'printEdge', edge: 'left' };
  }
  if (withinY && Math.abs(pointX - bounds.rightPx) <= tolerance) {
    return { kind: 'printEdge', edge: 'right' };
  }

  return undefined;
}

/**
 * Draws the Page Break Preview overlay (dimmed non-print regions, "Page N" watermarks,
 * dashed auto breaks, solid manual breaks, solid outer print border, and active drag guide).
 * Assumes the caller has clipped the canvas context to the worksheet body region.
 */
export function drawPageBreakPreviewOverlay(
  ctx: CanvasRenderingContext2D,
  params: PageBreakLayoutParams,
): void {
  const { preview, rowAxis, columnAxis, scrollX, scrollY, left, top, width, height, scale, forced, fontFamily } = params;
  const { pagination, manualRowBreaks, manualColBreaks, dragPreview } = preview;
  const area = pagination.printableArea;
  const endRow = area.row + area.rows - 1;
  const endCol = area.column + area.columns - 1;
  const bounds = printAreaBounds(params);

  const clampedLeft = Math.max(left, Math.min(width, bounds.leftPx));
  const clampedRight = Math.max(left, Math.min(width, bounds.rightPx));
  const clampedTop = Math.max(top, Math.min(height, bounds.topPx));
  const clampedBottom = Math.max(top, Math.min(height, bounds.bottomPx));

  ctx.save();

  // 1. Dimmed non-print regions outside printableArea
  ctx.fillStyle = forced ? 'GrayText' : 'rgba(0, 0, 0, 0.52)';
  if (forced) ctx.globalAlpha = 0.25;
  if (preview.mode === 'pageBreakPreview' && pagination.isEmpty) {
    ctx.fillRect(left, top, Math.max(0, width - left), Math.max(0, height - top));
    ctx.restore();
    return;
  }
  if (clampedTop > top) {
    ctx.fillRect(left, top, width - left, clampedTop - top);
  }
  if (clampedBottom < height) {
    ctx.fillRect(left, clampedBottom, width - left, height - clampedBottom);
  }
  if (clampedBottom > clampedTop) {
    if (clampedLeft > left) {
      ctx.fillRect(left, clampedTop, clampedLeft - left, clampedBottom - clampedTop);
    }
    if (clampedRight < width) {
      ctx.fillRect(clampedRight, clampedTop, width - clampedRight, clampedBottom - clampedTop);
    }
  }
  if (forced) ctx.globalAlpha = 1;

  // 2. Centered "Page N" watermarks (Page Break Preview) or page borders & header/footer strips (Page Layout)
  if (preview.mode === 'pageLayout') {
    const frameColor = forced ? 'CanvasText' : '#6c6c6c';
    const dividerColor = forced ? 'GrayText' : '#4a4a4a';
    const stripBg = forced ? 'Canvas' : 'rgba(255, 255, 255, 0.06)';
    const stripText = forced ? 'GrayText' : 'rgba(255, 255, 255, 0.58)';
    const labelSize = Math.max(9, Math.min(13, 11 * scale));
    const stripH = Math.max(16, 20 * scale);
    ctx.font = `400 ${labelSize}px ${fontFamily}`;
    ctx.textBaseline = 'middle';

    for (const page of pagination.pages) {
      const px1 = colStartScreen(columnAxis, scrollX, left, page.extent.column);
      const px2 = colStartScreen(columnAxis, scrollX, left, page.extent.column + page.extent.columns);
      const py1 = rowStartScreen(rowAxis, scrollY, top, page.extent.row);
      const py2 = rowStartScreen(rowAxis, scrollY, top, page.extent.row + page.extent.rows);
      if (px2 <= left || px1 >= width || py2 <= top || py1 >= height) continue;

      ctx.save();
      ctx.strokeStyle = frameColor;
      ctx.lineWidth = Math.max(1, 1.5 * scale);
      ctx.setLineDash([]);
      ctx.strokeRect(px1, py1, px2 - px1, py2 - py1);

      // Subtle header strip along the top edge of each page
      ctx.fillStyle = stripBg;
      ctx.fillRect(px1 + 1, py1 + 1, Math.max(0, px2 - px1 - 2), stripH);
      ctx.fillStyle = stripText;
      ctx.textAlign = 'left';
      const headerLabel = preview.headerText || `Header · Page ${page.pageNumber} of ${pagination.pages.length}`;
      ctx.fillText(headerLabel, px1 + 8 * scale, py1 + stripH / 2 + 0.5);

      // Subtle footer strip when configured
      if (preview.footerText && py2 - py1 > stripH * 2.5) {
        ctx.fillStyle = stripBg;
        ctx.fillRect(px1 + 1, py2 - stripH - 1, Math.max(0, px2 - px1 - 2), stripH);
        ctx.fillStyle = stripText;
        ctx.textAlign = 'center';
        ctx.fillText(preview.footerText, (px1 + px2) / 2, py2 - stripH / 2);
      }

      // Page divider ticks
      ctx.strokeStyle = dividerColor;
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(px1, py1 + stripH);
      ctx.lineTo(px2, py1 + stripH);
      ctx.stroke();
      ctx.restore();
    }

    ctx.restore();
    return;
  }

  const watermarkSize = Math.max(14, Math.min(48, 28 * scale));
  ctx.font = `700 ${watermarkSize}px ${fontFamily}`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = forced ? 'GrayText' : 'rgba(255, 255, 255, 0.16)';

  for (const page of pagination.pages) {
    const px1 = colStartScreen(columnAxis, scrollX, left, page.extent.column);
    const px2 = colStartScreen(columnAxis, scrollX, left, page.extent.column + page.extent.columns);
    const py1 = rowStartScreen(rowAxis, scrollY, top, page.extent.row);
    const py2 = rowStartScreen(rowAxis, scrollY, top, page.extent.row + page.extent.rows);
    if (px2 <= left || px1 >= width || py2 <= top || py1 >= height) continue;

    ctx.save();
    ctx.beginPath();
    ctx.rect(px1, py1, px2 - px1, py2 - py1);
    ctx.clip();
    const cx = (px1 + px2) / 2;
    const cy = (py1 + py2) / 2;
    ctx.fillText(`Page ${page.pageNumber}`, cx, cy);
    ctx.restore();
  }

  // 3. Internal break lines (dashed auto, solid manual)
  const autoColor = forced ? 'Highlight' : '#4ea1ff';
  const manualColor = forced ? 'Highlight' : '#2b7cd3';
  const lineStart = Math.max(left, bounds.leftPx);
  const lineEnd = Math.min(width, bounds.rightPx);
  const vStart = Math.max(top, bounds.topPx);
  const vEnd = Math.min(height, bounds.bottomPx);

  if (lineEnd > lineStart) {
    ctx.strokeStyle = autoColor;
    ctx.lineWidth = Math.max(1.5, 2 * scale);
    ctx.setLineDash([6 * scale, 4 * scale]);
    for (const r of pagination.autoRowBreaks) {
      if (manualRowBreaks.has(r) || r <= area.row || r > endRow) continue;
      const y = rowStartScreen(rowAxis, scrollY, top, r);
      if (y < top - 2 || y > height + 2) continue;
      ctx.beginPath();
      ctx.moveTo(lineStart, y);
      ctx.lineTo(lineEnd, y);
      ctx.stroke();
    }

    ctx.strokeStyle = manualColor;
    ctx.lineWidth = Math.max(2, 2.5 * scale);
    ctx.setLineDash([]);
    for (const r of manualRowBreaks) {
      if (r <= area.row || r > endRow) continue;
      const y = rowStartScreen(rowAxis, scrollY, top, r);
      if (y < top - 2 || y > height + 2) continue;
      ctx.beginPath();
      ctx.moveTo(lineStart, y);
      ctx.lineTo(lineEnd, y);
      ctx.stroke();
    }
  }

  if (vEnd > vStart) {
    ctx.strokeStyle = autoColor;
    ctx.lineWidth = Math.max(1.5, 2 * scale);
    ctx.setLineDash([6 * scale, 4 * scale]);
    for (const c of pagination.autoColBreaks) {
      if (manualColBreaks.has(c) || c <= area.column || c > endCol) continue;
      const x = colStartScreen(columnAxis, scrollX, left, c);
      if (x < left - 2 || x > width + 2) continue;
      ctx.beginPath();
      ctx.moveTo(x, vStart);
      ctx.lineTo(x, vEnd);
      ctx.stroke();
    }

    ctx.strokeStyle = manualColor;
    ctx.lineWidth = Math.max(2, 2.5 * scale);
    ctx.setLineDash([]);
    for (const c of manualColBreaks) {
      if (c <= area.column || c > endCol) continue;
      const x = colStartScreen(columnAxis, scrollX, left, c);
      if (x < left - 2 || x > width + 2) continue;
      ctx.beginPath();
      ctx.moveTo(x, vStart);
      ctx.lineTo(x, vEnd);
      ctx.stroke();
    }
  }

  // 4. Solid outer print-area border
  ctx.strokeStyle = manualColor;
  ctx.lineWidth = Math.max(2, 2.5 * scale);
  ctx.setLineDash([]);
  ctx.strokeRect(
    bounds.leftPx,
    bounds.topPx,
    bounds.rightPx - bounds.leftPx,
    bounds.bottomPx - bounds.topPx,
  );

  // 5. Active drag guide
  if (dragPreview) {
    ctx.strokeStyle = forced ? 'Highlight' : '#8cc8ff';
    ctx.lineWidth = Math.max(2, 2.5 * scale);
    ctx.setLineDash([5 * scale, 3 * scale]);
    const isHorizontal =
      dragPreview.handle.kind === 'rowBreak' ||
      (dragPreview.handle.kind === 'printEdge' && (dragPreview.handle.edge === 'top' || dragPreview.handle.edge === 'bottom'));
    if (isHorizontal) {
      const y = rowStartScreen(rowAxis, scrollY, top, dragPreview.targetIndex);
      ctx.beginPath();
      ctx.moveTo(lineStart, y);
      ctx.lineTo(lineEnd, y);
      ctx.stroke();
    } else {
      const x = colStartScreen(columnAxis, scrollX, left, dragPreview.targetIndex);
      ctx.beginPath();
      ctx.moveTo(x, vStart);
      ctx.lineTo(x, vEnd);
      ctx.stroke();
    }
  }

  ctx.restore();
}
