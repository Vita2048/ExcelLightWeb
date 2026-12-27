import type { Axis } from '../core/axis-edit';
import { resolvedCellStyle, type AxisDimension, type SheetDocument } from '../core/workbook';
import { gridMetrics, clamp } from './grid-geometry';
import { cellFont, measureRichTextDimensions, type DefaultCellFont } from './cell-appearance';
import { cellDisplay } from './grid-selection';

export function fitDimensions(sheet: SheetDocument, axis: Axis, indexes: readonly number[], showFormulas = false,
  separator: ',' | ';' = ',', defaultFont?: DefaultCellFont): AxisDimension[] {
  const context = document.createElement('canvas').getContext('2d')!;
  const font = getComputedStyle(document.documentElement).fontFamily;
  const sizes = new Map(indexes.map(index => [index, 0]));
  const columns = new Map(sheet.columns.map(column => [column.index, column]));
  const rows = new Map(sheet.rows.map(row => [row.index, row]));
  const defaultColSize = sheet.defaultColumnWidth ?? gridMetrics.column;
  const defaultRowSize = sheet.defaultRowHeight ?? gridMetrics.row;
  for (const cell of sheet.cells) {
    const index = cell[axis];
    const previous = sizes.get(index);
    if (previous === undefined) continue;
    const style = resolvedCellStyle(sheet, cell, cell);
    const value = cellDisplay(cell, showFormulas, separator, style?.numberFormat);
    if (!value) continue;
    const merge = sheet.merges.find(merge =>
      cell.row >= merge.row && cell.row < merge.row + merge.rows &&
      cell.column >= merge.column && cell.column < merge.column + merge.columns);
    if (merge && (merge.row !== cell.row || merge.column !== cell.column)) continue;
    if (axis === 'column' && merge && merge.columns > 1) continue;
    const measured = cellFont(style, font, 1, defaultFont);
    context.font = measured.css;
    const size = measured.size + Math.abs(measured.shift);
    const indent = (style?.indent ?? 0) * size * 1.5;
    const isRichText = !showFormulas && cell.content.kind === 'text' && Boolean(cell.richText?.length) && value === cell.content.value;
    const lines = value.split(/\r\n|\r|\n/u);
    let needed: number;
    if (axis === 'column') {
      if (isRichText) {
        const rich = measureRichTextDimensions(context, cell.richText!, style, font, Number.POSITIVE_INFINITY, false);
        needed = rich.maxLineWidth + 10 + indent;
      } else {
        needed = Math.max(...lines.map(line => context.measureText(line).width)) + 10 + indent;
      }
    } else {
      let width = 0;
      for (let column = cell.column; column < cell.column + (merge?.columns ?? 1); column++) {
        const track = columns.get(column);
        if (!track?.hidden) width += track?.size ?? defaultColSize;
      }
      if (isRichText) {
        const rich = measureRichTextDimensions(context, cell.richText!, style, font, Math.max(1, width - 10 - indent), Boolean(style?.wrap));
        needed = rich.totalHeight + 6;
      } else {
        let lineCount = 0;
        for (const line of lines) {
          lineCount += style?.wrap ? Math.max(1, Math.ceil(context.measureText(line).width / Math.max(1, width - 10 - indent))) : 1;
        }
        needed = size * 1.25 * lineCount + 6;
      }
      for (let row = cell.row + 1; row < cell.row + (merge?.rows ?? 1); row++) {
        const track = rows.get(row);
        if (!track?.hidden) needed -= track?.size ?? defaultRowSize;
      }
    }
    sizes.set(index, Math.max(previous, needed));
  }
  const fallbackSize = axis === 'row' ? defaultRowSize : defaultColSize;
  const existingMap = axis === 'row' ? rows : columns;
  return [...sizes].map(([index, size]) => {
    const existing = existingMap.get(index);
    return {
      index,
      size: clamp(Math.ceil(size || fallbackSize), axis === 'row' ? 16 : 12, 4096),
      ...(existing?.outlineLevel !== undefined && { outlineLevel: existing.outlineLevel }),
      ...(existing?.collapsed && { collapsed: true }),
    };
  });
}
