import type { EvaluatedCellConditionalFormat, SheetConditionalFormatResult } from '../calculation/conditional-format';
import type { AuditArrow } from '../calculation/formula-auditing';
import type { EvaluatedSparkline, SheetSparklineResult } from '../calculation/sparkline';
import { findSparklineAt } from '../core/sparkline';
import { defaultHyperlinkTextRgb } from '../core/hyperlink';
import { isCellFormulaHidden } from '../core/protection';
import { cellKey, findCell, findColumnStyle, findRowStyle, type CellBorder, type CellDocument, type CellExtent, type CellStyle, type SheetDocument, type WorkbookName } from '../core/workbook';
import type { CustomTableStyle } from '../core/table-style';
import type { WorkbookTheme } from '../core/theme';
import { extentContains, tableDesign } from '../core/workbook-names';
import { mergeAt } from '../application/border-commands';
import { cellBorders, type BorderSegment } from '../core/formats/borders';
import { displayCellValue, getNumberSeparatorOverride } from '../core/formats/cell-format';
import { drawBorder } from './border-rendering';
import {
  applyConditionalFormatStyle, cellFont, drawCellFill, drawAlignedText, effectiveCellStyle,
  usesLightPaper, type DefaultCellFont, type RichTextDrawOptions,
} from './cell-appearance';
import { drawConditionalIcon, drawDataBar } from './conditional-format-rendering';
import { drawSparkline } from './sparkline-rendering';
import {
  canCellOverflow,
  findOffscreenOverflowCandidates,
  findOverflowClipBounds,
  getSheetRowBlockers,
  getSheetRowMerges,
} from './cell-overflow';
import { columnName, gridMetrics, type GridAxis, type Track } from './grid-geometry';
import { formulaSpillArea, presentCell, includes, type Area, type GridSelection } from './grid-selection';
import { drawPageBreakPreviewOverlay, type PageBreakPreviewState } from './page-break-preview';

export interface GridViewport {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

interface GridFrame {
  readonly sheet: SheetDocument;
  readonly view: GridViewport;
  readonly rows: readonly Track[];
  readonly columns: readonly Track[];
  readonly rowAxis: GridAxis;
  readonly columnAxis: GridAxis;
  readonly selection: GridSelection;
  readonly areas: readonly Area[];
  readonly scale: number;
  readonly headings: boolean;
  readonly gridlines: boolean;
  readonly gridlineColor?: string | undefined;
  readonly showFormulas: boolean;
  readonly numberSeparatorsKey?: string | undefined;
  readonly staleCells: ReadonlySet<string>;
  readonly calculatingCells: ReadonlySet<string>;
  readonly separator: ',' | ';';
  readonly referenceArea?: Area | undefined;
  readonly copyArea?: Area | undefined;
  readonly marqueeAreas?: readonly Area[] | undefined;
  readonly copyDashOffset?: number | undefined;
  readonly formulaHighlights?: readonly { readonly area: Area; readonly color: string }[] | undefined;
  readonly borderPreview?: { readonly area: Area } | { readonly segments: readonly BorderSegment[]; readonly pen: CellBorder } | undefined;
  readonly resizePreview?: Area | undefined;
  readonly fillPreview?: Area | undefined;
  readonly tables?: readonly WorkbookName[] | undefined;
  readonly conditionalFormats?: SheetConditionalFormatResult | undefined;
  readonly sparklines?: SheetSparklineResult | undefined;
  readonly invalidValidationCells?: ReadonlySet<number> | undefined;
  readonly errorIndicatorCells?: ReadonlySet<number> | undefined;
  readonly filterButtonCells?: ReadonlySet<number> | undefined;
  readonly errorIndicatorColor?: string | undefined;
  readonly auditArrows?: readonly AuditArrow[] | undefined;
  readonly frozenRows: number;
  readonly frozenColumns: number;
  readonly frozenHeight: number;
  readonly frozenWidth: number;
  /** CSS pixel width of the row-number column, already scaled. */
  readonly rowHeaderWidth: number;
  /** Incremented only when theme/forced-colors palette changes. */
  readonly themeVersion?: number;
  readonly workbookTheme?: WorkbookTheme | undefined;
  readonly customTableStyles?: readonly CustomTableStyle[] | undefined;
  readonly defaultFont?: DefaultCellFont | undefined;
  readonly pageBreakPreview?: PageBreakPreviewState | undefined;
}

interface CachedTheme {
  readonly version: number;
  readonly forced: boolean;
  readonly sheetColor: string;
  readonly headerColor: string;
  readonly gridColor: string;
  readonly textColor: string;
  readonly accent: string;
  readonly tint: string;
  readonly staleColor: string;
  readonly freezeColor: string;
  readonly referenceColor: string;
  readonly fontFamily: string;
}

const themeCache = new WeakMap<HTMLCanvasElement, CachedTheme>();

interface BodyCacheKey {
  readonly pixelsWide: number;
  readonly pixelsHigh: number;
  readonly ratio: number;
  readonly sheet: SheetDocument;
  readonly viewX: number;
  readonly viewY: number;
  readonly viewWidth: number;
  readonly viewHeight: number;
  readonly rowAxis: GridAxis;
  readonly columnAxis: GridAxis;
  readonly scale: number;
  readonly headings: boolean;
  readonly gridlines: boolean;
  readonly gridlineColor: string | undefined;
  readonly showFormulas: boolean;
  readonly numberSeparatorsKey: string | undefined;
  readonly separator: ',' | ';';
  readonly staleCells: ReadonlySet<string>;
  readonly calculatingCells: ReadonlySet<string>;
  readonly tables: readonly WorkbookName[] | undefined;
  readonly conditionalFormats: SheetConditionalFormatResult | undefined;
  readonly sparklines: SheetSparklineResult | undefined;
  readonly invalidValidationCells: ReadonlySet<number> | undefined;
  readonly errorIndicatorCells: ReadonlySet<number> | undefined;
  readonly errorIndicatorColor: string | undefined;
  readonly frozenRows: number;
  readonly frozenColumns: number;
  readonly frozenHeight: number;
  readonly frozenWidth: number;
  readonly rowHeaderWidth: number;
  readonly theme: CachedTheme;
  readonly workbookTheme: WorkbookTheme | undefined;
  readonly customTableStyles: readonly CustomTableStyle[] | undefined;
  readonly defaultFontFamily: string | undefined;
  readonly defaultFontSize: number | undefined;
}

interface CachedBodyState {
  lastKey?: BodyCacheKey;
  bodyCanvas?: HTMLCanvasElement;
  scratchCanvas?: HTMLCanvasElement;
  bodyKey?: BodyCacheKey | undefined;
}

const bodyCache = new WeakMap<HTMLCanvasElement, CachedBodyState>();

function bodySceneEqual(a: BodyCacheKey, b: BodyCacheKey): boolean {
  return a.pixelsWide === b.pixelsWide
    && a.pixelsHigh === b.pixelsHigh
    && a.ratio === b.ratio
    && a.sheet === b.sheet
    && a.viewWidth === b.viewWidth
    && a.viewHeight === b.viewHeight
    && a.rowAxis === b.rowAxis
    && a.columnAxis === b.columnAxis
    && a.scale === b.scale
    && a.headings === b.headings
    && a.gridlines === b.gridlines
    && a.gridlineColor === b.gridlineColor
    && a.showFormulas === b.showFormulas
    && a.numberSeparatorsKey === b.numberSeparatorsKey
    && a.separator === b.separator
    && a.staleCells === b.staleCells
    && a.calculatingCells === b.calculatingCells
    && a.tables === b.tables
    && a.conditionalFormats === b.conditionalFormats
    && a.sparklines === b.sparklines
    && a.invalidValidationCells === b.invalidValidationCells
    && a.errorIndicatorCells === b.errorIndicatorCells
    && a.errorIndicatorColor === b.errorIndicatorColor
    && a.frozenRows === b.frozenRows
    && a.frozenColumns === b.frozenColumns
    && a.frozenHeight === b.frozenHeight
    && a.frozenWidth === b.frozenWidth
    && a.rowHeaderWidth === b.rowHeaderWidth
    && a.theme === b.theme
    && a.workbookTheme === b.workbookTheme
    && a.customTableStyles === b.customTableStyles
    && a.defaultFontFamily === b.defaultFontFamily
    && a.defaultFontSize === b.defaultFontSize;
}

function bodyKeysEqual(a: BodyCacheKey, b: BodyCacheKey): boolean {
  return a.viewX === b.viewX
    && a.viewY === b.viewY
    && bodySceneEqual(a, b);
}

function resolveTheme(canvas: HTMLCanvasElement, version: number | undefined): CachedTheme {
  if (version !== undefined) {
    const cached = themeCache.get(canvas);
    if (cached && cached.version === version) return cached;
  }
  const styles = getComputedStyle(canvas);
  const token = (key: string) => styles.getPropertyValue(key).trim();
  const forced = matchMedia('(forced-colors: active)').matches;
  const theme: CachedTheme = {
    version: version ?? -1,
    forced,
    sheetColor: forced ? 'Canvas' : token('--sheet'),
    headerColor: forced ? 'Canvas' : token('--grid-header'),
    gridColor: forced ? 'GrayText' : token('--gridline'),
    textColor: forced ? 'CanvasText' : token('--text'),
    accent: forced ? 'Highlight' : token('--accent'),
    tint: forced ? 'Highlight' : token('--grid-selection'),
    staleColor: forced ? 'CanvasText' : token('--stale-calculation'),
    freezeColor: forced ? 'CanvasText' : token('--freeze-line'),
    referenceColor: forced ? 'CanvasText' : token('--formula-reference'),
    fontFamily: styles.fontFamily,
  };
  if (version !== undefined) themeCache.set(canvas, theme);
  return theme;
}

export interface HeaderCornerPoint { readonly x: number; readonly y: number }

/** Returns the centered 45° select-all marker as an isosceles right triangle. */
export function filterButtonWidthAtCell(
  sheet: Pick<SheetDocument, 'id' | 'filter'>,
  tables: readonly WorkbookName[] | undefined,
  row: number,
  column: number,
  cellWidth: number,
  scale: number,
): number {
  const filter = sheet.filter;
  const inAutoFilter = Boolean(
    filter && filter.row === row && column >= filter.column && column < filter.column + filter.columns,
  );
  const inTableFilter = Boolean(
    tables?.some(table =>
      !table.area.invalid &&
      table.area.sheetId === sheet.id &&
      table.area.row === row &&
      extentContains(table.area, { row, column }) &&
      tableDesign(table).headerRow &&
      tableDesign(table).filterButton,
    ),
  );
  if (!inAutoFilter && !inTableFilter) return 0;
  const sortEntry = filter && filter.row === row
    ? (filter.sortLevels?.find(level => level.column === column)
        ?? (filter.sort?.column === column ? filter.sort : undefined))
    : undefined;
  const width = Math.min(cellWidth, (sortEntry ? 27.5 : 18) * scale);
  return width >= 8 ? width : 0;
}

export function selectAllCornerTriangle(width: number, height: number): readonly [HeaderCornerPoint, HeaderCornerPoint, HeaderCornerPoint] {
  const size = Math.min(width, height) * 0.64;
  const right = width * 0.8;
  const bottom = height * 0.75;
  return [
    { x: right - size, y: bottom },
    { x: right, y: bottom },
    { x: right, y: bottom - size },
  ];
}

export function fitGeneralNumberToWidth(
  value: number,
  text: string,
  ctx: CanvasRenderingContext2D,
  maxWidth: number,
): string {
  if (maxWidth <= 0 || !Number.isFinite(value) || /[eE]/u.test(text)) return text;
  const decimal = getNumberSeparatorOverride()?.decimal ?? '.';
  const dotIdx = text.indexOf(decimal);
  if (dotIdx < 0) return text;
  if (ctx.measureText(text).width <= maxWidth) return text;
  const intPart = text.slice(0, dotIdx);
  if (ctx.measureText(intPart).width > maxWidth) return text;
  const maxDecimals = text.length - dotIdx - 1;
  for (let d = maxDecimals - 1; d >= 0; d--) {
    const rounded = Number(value.toFixed(d));
    const raw = String(rounded);
    const candidate = decimal !== '.' ? raw.replace('.', decimal) : raw;
    if (ctx.measureText(candidate).width <= maxWidth) return candidate;
  }
  return String(Math.round(value));
}

export function drawWorksheet(canvas: HTMLCanvasElement, frame: GridFrame): void {
  const painting = canvas.getContext('2d');
  const { width, height } = frame.view;
  if (!painting || width === 0 || height === 0) return;
  const context = painting;
  const ratio = window.devicePixelRatio || 1;
  const pixelsWide = Math.round(width * ratio);
  const pixelsHigh = Math.round(height * ratio);
  if (canvas.width !== pixelsWide) canvas.width = pixelsWide;
  if (canvas.height !== pixelsHigh) canvas.height = pixelsHigh;
  context.setTransform(ratio, 0, 0, ratio, 0, 0);

  const theme = resolveTheme(canvas, frame.themeVersion);
  const { forced, sheetColor, headerColor, gridColor, textColor, accent, tint, staleColor, freezeColor, referenceColor, fontFamily } = theme;
  const { selection, areas, scale, headings } = frame;
  const left = headings ? frame.rowHeaderWidth : 0;
  const top = headings ? gridMetrics.columnHeader * scale : 0;
  const x = (track: Track) => left + track.start;
  const y = (track: Track) => top + track.start;
  const snap = (position: number) => Math.round(position * ratio) / ratio;
  const line = (position: number) => Math.round(position * ratio) / ratio - 1 / ratio;
  const font = (size: number, weight = '') => `${weight ? weight + ' ' : ''}${size * scale}px ${fontFamily}`;

  const hideSelection = Boolean(
    frame.sheet.protection?.enabled &&
    !frame.sheet.protection.selectLockedCells &&
    !frame.sheet.protection.selectUnlockedCells,
  );
  const singleCellSelection = areas.length === 1 && areas[0]!.top === areas[0]!.bottom && areas[0]!.left === areas[0]!.right;
  const canUseBodyCache = !forced && (hideSelection || singleCellSelection) && typeof document !== 'undefined';
  const currentKey: BodyCacheKey | undefined = canUseBodyCache ? {
    pixelsWide,
    pixelsHigh,
    ratio,
    sheet: frame.sheet,
    viewX: frame.view.x,
    viewY: frame.view.y,
    viewWidth: frame.view.width,
    viewHeight: frame.view.height,
    rowAxis: frame.rowAxis,
    columnAxis: frame.columnAxis,
    scale,
    headings,
    gridlines: frame.gridlines,
    gridlineColor: frame.gridlineColor,
    showFormulas: frame.showFormulas,
    numberSeparatorsKey: frame.numberSeparatorsKey,
    separator: frame.separator,
    staleCells: frame.staleCells,
    calculatingCells: frame.calculatingCells,
    tables: frame.tables,
    conditionalFormats: frame.conditionalFormats,
    sparklines: frame.sparklines,
    invalidValidationCells: frame.invalidValidationCells,
    errorIndicatorCells: frame.errorIndicatorCells,
    errorIndicatorColor: frame.errorIndicatorColor,
    frozenRows: frame.frozenRows,
    frozenColumns: frame.frozenColumns,
    frozenHeight: frame.frozenHeight,
    frozenWidth: frame.frozenWidth,
    rowHeaderWidth: frame.rowHeaderWidth,
    theme,
    workbookTheme: frame.workbookTheme,
    customTableStyles: frame.customTableStyles,
    defaultFontFamily: frame.defaultFont?.fontFamily,
    defaultFontSize: frame.defaultFont?.fontSize,
  } : undefined;
  const entry = currentKey ? bodyCache.get(canvas) : undefined;
  const bodyCacheHit = Boolean(currentKey && entry?.bodyCanvas && entry.bodyKey && bodyKeysEqual(entry.bodyKey, currentKey));

  const splitX = Math.min(width, left + frame.frozenWidth), splitY = Math.min(height, top + frame.frozenHeight);
  const groups = (tracks: readonly Track[], frozen: number, start: number, split: number, end: number) =>
    [{ tracks: tracks.filter(track => track.index <= frozen), start, end: split },
      { tracks: tracks.filter(track => track.index > frozen), start: split, end }].filter(group => group.tracks.length && group.start < group.end);
  const rowGroups = groups(frame.rows, frame.frozenRows, top, splitY, height);
  const columnGroups = groups(frame.columns, frame.frozenColumns, left, splitX, width);
  if (!bodyCacheHit) {
    context.fillStyle = sheetColor;
    context.fillRect(0, 0, width, height);
  }
  const firstVisibleRow = frame.rows[0]?.index ?? 0;
  const lastVisibleRow = frame.rows.at(-1)?.index ?? 0;
  const firstVisibleCol = frame.columns[0]?.index ?? 0;
  const lastVisibleCol = frame.columns.at(-1)?.index ?? 0;
  const visibleTables = frame.tables?.length
    ? frame.tables.filter(t => !t.area.invalid &&
      t.area.row <= lastVisibleRow && t.area.row + t.area.rows - 1 >= firstVisibleRow &&
      t.area.column <= lastVisibleCol && t.area.column + t.area.columns - 1 >= firstVisibleCol)
    : [];
  const rowBlockersMap = getSheetRowBlockers(frame.sheet);
  const rowMergesMap = getSheetRowMerges(frame.sheet);
  const commentKeys = frame.sheet.comments?.length
    ? new Set(frame.sheet.comments.map(comment => cellKey(comment)))
    : undefined;
  const hyperlinkKeys = frame.sheet.hyperlinks?.length
    ? new Set(frame.sheet.hyperlinks.map(link => cellKey(link)))
    : undefined;

  function clip(target: CanvasRenderingContext2D, x: number, y: number, w: number, h: number) {
    target.save();
    target.beginPath();
    target.rect(x, y, w, h);
    target.clip();
  }

  function extentRect(merge: CellExtent, row: Track, column: Track) {
    const firstRow = frame.rowAxis.trackAtOrAfter(merge.row)!;
    const firstColumn = frame.columnAxis.trackAtOrAfter(merge.column)!;
    return { x: x(column) + firstColumn.start - frame.columnAxis.track(column.index)!.start,
      y: y(row) + firstRow.start - frame.rowAxis.track(row.index)!.start,
      width: frame.columnAxis.span(merge.column, merge.column + merge.columns - 1),
      height: frame.rowAxis.span(merge.row, merge.row + merge.rows - 1) };
  }

  function drawPaneBody(
    target: CanvasRenderingContext2D,
    rows: readonly Track[],
    columns: readonly Track[],
    includeSelectionTint: boolean,
    paneStart: number,
    paneEnd: number,
    minPaneCol: number,
    maxPaneCol: number,
  ) {
    target.textBaseline = 'middle';

    const firstVisCol = columns[0]!.index;
    const lastVisCol = columns.at(-1)!.index;
    const trackOffset = x(columns[0]!) - frame.columnAxis.track(firstVisCol)!.start;

    const drawn = new Set<CellExtent>();
    const centered = new Set<CellDocument>();
    const entries: {
      cell: CellDocument;
      style: CellStyle | undefined;
      numberFormat: string | undefined;
      cf?: EvaluatedCellConditionalFormat | undefined;
      x: number;
      y: number;
      width: number;
      height: number;
      selected: boolean;
      active: boolean;
      isMerged: boolean;
      isCenterContinuous: boolean;
    }[] = [];
    const bordered: { style: CellStyle; merge: CellExtent | undefined; row: Track; column: Track; rect: { x: number; y: number; width: number; height: number } }[] = [];
    const sparklineEntries: { sparkline: EvaluatedSparkline; rect: { x: number; y: number; width: number; height: number } }[] = [];
    const invalidValidationRects: { x: number; y: number; width: number; height: number }[] = [];
    const commentIndicatorRects: { x: number; y: number; width: number; height: number }[] = [];
    const errorIndicatorRects: { x: number; y: number; width: number; height: number }[] = [];
    const singleArea = areas.length === 1 ? areas[0] : undefined;
    const hideSelection = Boolean(
      frame.sheet.protection?.enabled &&
      !frame.sheet.protection.selectLockedCells &&
      !frame.sheet.protection.selectUnlockedCells,
    );
    const drawSelectionTint = includeSelectionTint && !hideSelection;
    if (frame.gridlines) {
      target.fillStyle = forced ? 'GrayText' : (frame.gridlineColor ? '#' + frame.gridlineColor : gridColor);
      if (!frame.sheet.merges.length) {
        for (const row of rows) target.fillRect(left, line(y(row) + row.size), width - left, 1 / ratio);
        for (const column of columns) target.fillRect(line(x(column) + column.size), top, 1 / ratio, height - top);
      } else {
        for (const row of rows) for (const column of columns) {
          const merge = mergeAt(frame.sheet, row.index, column.index);
          const nextRow = frame.rowAxis.step(row.index, 1);
          const nextColumn = frame.columnAxis.step(column.index, 1);
          if (!merge || nextRow === row.index || nextRow >= merge.row + merge.rows) {
            target.fillRect(x(column), line(y(row) + row.size), column.size, 1 / ratio);
          }
          if (!merge || nextColumn === column.index || nextColumn >= merge.column + merge.columns) {
            target.fillRect(line(x(column) + column.size), y(row), 1 / ratio, row.size);
          }
        }
      }
    }
    for (const row of rows) {
      const rowStyle = findRowStyle(frame.sheet, row.index);
      for (const column of columns) {
        const point = { row: row.index, column: column.index };
        const merge = mergeAt(frame.sheet, point.row, point.column);
        if (merge && drawn.has(merge)) continue;
        if (merge) drawn.add(merge);
        const cellPoint = merge ?? point;
        const cell = findCell(frame.sheet, cellPoint);
        const authoredStyle = cell?.style !== undefined ? cell.style :
          (merge ? findRowStyle(frame.sheet, cellPoint.row) : rowStyle) ?? findColumnStyle(frame.sheet, cellPoint.column);
        const tableCellStyle = effectiveCellStyle(authoredStyle, cellPoint, visibleTables, frame.workbookTheme, frame.customTableStyles);
        const cf = frame.conditionalFormats?.get(cellPoint.row, cellPoint.column);
        const cellStyle = applyConditionalFormatStyle(tableCellStyle, cf);
        const borderStyle = cf?.dxf?.borders || cf?.dxf?.borderDetails
          ? applyConditionalFormatStyle(authoredStyle, cf)
          : authoredStyle;
        const selected = drawSelectionTint ? (singleArea ? includes(singleArea, cellPoint) : areas.some(area => includes(area, cellPoint))) : false;
        const active = drawSelectionTint ? (cellPoint.row === selection.anchor.row && cellPoint.column === selection.anchor.column) : false;
        const rect = merge ? extentRect(merge, row, column) :
          { x: x(column), y: y(row), width: column.size, height: row.size };
        if (borderStyle && (borderStyle.borders || borderStyle.borderDetails)) {
          bordered.push({ style: borderStyle, merge, row, column, rect });
        }
        if (!forced) {
          const fillX = snap(rect.x);
          const fillY = snap(rect.y);
          drawCellFill(target, cellStyle, fillX, fillY, snap(rect.x + rect.width) - fillX, snap(rect.y + rect.height) - fillY, scale);
        }
        if (cf?.dataBar) drawDataBar(target, cf.dataBar, rect, scale, forced);
        if (selected && !active) {
          target.fillStyle = tint;
          target.fillRect(rect.x, rect.y, rect.width, rect.height);
        }
        const sparkline = frame.sparklines?.get(cellPoint.row, cellPoint.column);
        if (sparkline) sparklineEntries.push({ sparkline, rect });
        if (frame.invalidValidationCells?.has(cellKey(cellPoint))) {
          invalidValidationRects.push(rect);
        }
        if (commentKeys?.has(cellKey(cellPoint))) {
          const rightCol = merge ? merge.column + merge.columns - 1 : cellPoint.column;
          const filterWidth = filterButtonWidthAtCell(frame.sheet, visibleTables, cellPoint.row, rightCol, rect.width, scale);
          const availableWidth = Math.max(0, rect.width - filterWidth);
          commentIndicatorRects.push({ x: rect.x, y: rect.y, width: availableWidth, height: rect.height });
        }
        if (frame.errorIndicatorCells?.has(cellKey(cellPoint))) {
          errorIndicatorRects.push(rect);
        }
        if (!cell) continue;
        if (!merge && cellStyle?.alignment === 'centerContinuous') {
          const hasText = (item: CellDocument, itemStyle: CellStyle | undefined) =>
            !!presentCell(item, frame.showFormulas, frame.separator, itemStyle?.numberFormat).text;
          const across = (index: number): { cell: CellDocument; style: CellStyle | undefined; rawStyle: CellStyle | undefined } | undefined => {
            const candidate = findCell(frame.sheet, { row: row.index, column: index });
            const rawStyle = candidate?.style !== undefined ? candidate.style : rowStyle ?? findColumnStyle(frame.sheet, index);
            const candidateStyle = effectiveCellStyle(rawStyle, { row: row.index, column: index }, visibleTables, frame.workbookTheme, frame.customTableStyles);
            return candidate && candidateStyle?.alignment === 'centerContinuous' && !mergeAt(frame.sheet, row.index, index) ?
              { cell: candidate, style: candidateStyle, rawStyle } : undefined;
          };
          let anchor = cell;
          let anchorStyle: CellStyle | undefined = cellStyle;
          let anchorRawStyle: CellStyle | undefined = authoredStyle;
          if (!hasText(anchor, anchorRawStyle)) {
            for (let prior = column.index - 1; prior >= 1; prior--) {
              const candidate = across(prior);
              if (!candidate) break;
              if (hasText(candidate.cell, candidate.rawStyle)) {
                anchor = candidate.cell; anchorStyle = candidate.style; anchorRawStyle = candidate.rawStyle; break;
              }
            }
          }
          if (!hasText(anchor, anchorRawStyle) || centered.has(anchor)) continue;
          centered.add(anchor);
          let end = anchor.column;
          const lastIndex = frame.columnAxis.last?.index ?? end;
          for (let next = end + 1; next <= lastIndex; next++) {
            const candidate = across(next);
            if (!candidate || hasText(candidate.cell, candidate.rawStyle)) break;
            end = next;
          }
          const bounds = extentRect({ row: row.index, column: anchor.column, rows: 1, columns: end - anchor.column + 1 }, row, column);
          entries.push({
            cell: anchor,
            style: anchorStyle,
            numberFormat: anchorRawStyle?.numberFormat,
            cf,
            ...bounds,
            selected,
            active,
            isMerged: false,
            isCenterContinuous: true,
          });
        } else {
          entries.push({
            cell,
            style: cellStyle,
            numberFormat: cf?.dxf?.numberFormat ?? authoredStyle?.numberFormat,
            cf,
            ...rect,
            selected,
            active,
            isMerged: Boolean(merge),
            isCenterContinuous: false,
          });
        }
      }
      const offscreenCandidates = findOffscreenOverflowCandidates(
        rowBlockersMap.get(row.index),
        firstVisCol,
        lastVisCol,
        minPaneCol,
        maxPaneCol,
      );
      for (const candidate of offscreenCandidates) {
        if (mergeAt(frame.sheet, row.index, candidate.column)) continue;
        const track = frame.columnAxis.track(candidate.column);
        if (!track) continue;
        const authoredStyle = candidate.style !== undefined ? candidate.style : rowStyle ?? findColumnStyle(frame.sheet, candidate.column);
        const tableCellStyle = effectiveCellStyle(authoredStyle, { row: row.index, column: candidate.column }, visibleTables, frame.workbookTheme, frame.customTableStyles);
        const candidateCf = frame.conditionalFormats?.get(row.index, candidate.column);
        const cellStyle = applyConditionalFormatStyle(tableCellStyle, candidateCf);
        const value = displayCellValue(candidate, frame.showFormulas);
        const direction = canCellOverflow(cellStyle, value?.kind ?? 'blank', false, frame.showFormulas);
        if (!direction) continue;
        if (candidate.column < firstVisCol && direction === 'right') continue;
        if (candidate.column > lastVisCol && direction === 'left') continue;
        entries.push({
          cell: candidate,
          style: cellStyle,
          numberFormat: candidateCf?.dxf?.numberFormat ?? authoredStyle?.numberFormat,
          cf: candidateCf,
          x: trackOffset + track.start,
          y: y(row),
          width: track.size,
          height: row.size,
          selected: false,
          active: false,
          isMerged: false,
          isCenterContinuous: false,
        });
      }
    }
    for (const entry of sparklineEntries) {
      drawSparkline(target, entry.sparkline, entry.rect, scale, forced);
    }
    const defaultFontInfo = cellFont(undefined, fontFamily, scale, frame.defaultFont);
    const defaultFont = defaultFontInfo.css;
    target.font = defaultFont;
    target.direction = 'ltr';
    target.textBaseline = 'middle';
    for (const { cell, style, numberFormat, cf, x: cellX, y: cellY, width, height, selected, active, isMerged, isCenterContinuous } of entries) {
      const cellShowFormulas = frame.showFormulas && !isCellFormulaHidden(frame.sheet, cell, cell);
      const { text: label, color } = presentCell(cell, cellShowFormulas, frame.separator, numberFormat);
      const value = displayCellValue(cell, cellShowFormulas);
      const hasIcon = Boolean(cf?.icon);
      const hideValue = Boolean(cf?.icon?.showIconOnly || cf?.dataBar?.showValue === false);
      const isCalculating = frame.calculatingCells.has(cell.id);
      const isStale = frame.staleCells.has(cell.id);
      if (hideValue && !hasIcon && !isCalculating && !isStale) continue;
      const direction = isCenterContinuous || hasIcon
        ? null
        : canCellOverflow(style, value?.kind ?? 'blank', isMerged, frame.showFormulas);
      let clipX = cellX;
      let clipWidth = width;
      if (direction) {
        const bounds = findOverflowClipBounds({
          row: cell.row,
          column: cell.column,
          direction,
          minPaneCol,
          maxPaneCol,
          paneStart,
          paneEnd,
          columnAxis: frame.columnAxis,
          trackOffset,
          cellX,
          cellWidth: width,
          rowBlockers: rowBlockersMap.get(cell.row),
          rowMerges: rowMergesMap.get(cell.row),
        });
        clipX = bounds.clipX;
        clipWidth = bounds.clipWidth;
        if (clipWidth <= 0) continue;
      }
      const hasDefaultHyperlinkLook = cell.style === undefined && Boolean(hyperlinkKeys?.has(cellKey(cell)));
      const renderStyle = hasDefaultHyperlinkLook
        ? { ...(style ?? {}), underline: true, textRgb: style?.textRgb ?? defaultHyperlinkTextRgb }
        : style;
      const authoredColor = color ?? renderStyle?.textRgb;
      const fillColor = forced
        ? (selected && !active ? 'HighlightText' : hasDefaultHyperlinkLook ? 'LinkText' : textColor)
        : authoredColor ? '#' + authoredColor : usesLightPaper(renderStyle) ? '#1b1b1b' : textColor;
      const richOptions: RichTextDrawOptions | undefined =
        !frame.showFormulas && cell.content.kind === 'text' && cell.richText?.length && label === cell.content.value
          ? { runs: cell.richText, defaultColor: fillColor, forcedColors: forced }
          : undefined;
      const needsClip = Boolean(
        hasIcon ||
        direction ||
        hideValue ||
        richOptions ||
        renderStyle?.textRotation ||
        renderStyle?.wrap ||
        renderStyle?.shrinkToFit ||
        renderStyle?.underline ||
        renderStyle?.strikethrough ||
        renderStyle?.fontFamily ||
        renderStyle?.fontSize ||
        renderStyle?.bold ||
        renderStyle?.italic ||
        renderStyle?.script ||
        renderStyle?.readingOrder ||
        (renderStyle?.alignment && renderStyle.alignment !== 'left' && renderStyle.alignment !== 'right' && renderStyle.alignment !== 'center') ||
        (renderStyle?.verticalAlignment && renderStyle.verticalAlignment !== 'top' && renderStyle.verticalAlignment !== 'center' && renderStyle.verticalAlignment !== 'bottom') ||
        isCalculating ||
        isStale ||
        !/^[\x20-\x7e]*$/u.test(label) ||
        label.length * defaultFontInfo.size * 0.72 > width - 6 * scale ||
        defaultFontInfo.size * 1.2 > height,
      );
      if (needsClip) clip(target, clipX, cellY, clipWidth, height);
      const iconSize = cf?.icon ? Math.max(8, Math.min(14 * scale, height - 4 * scale, width - 4 * scale)) : 0;
      if (cf?.icon && iconSize >= 4) {
        const iconX = cf.icon.showIconOnly ? cellX + (width - iconSize) / 2 : cellX + 3 * scale;
        const iconY = cellY + (height - iconSize) / 2;
        drawConditionalIcon(target, cf.icon, iconX, iconY, iconSize, forced);
      }
      let displayLabel = label;
      const isGeneralNumber =
        !cellShowFormulas &&
        value?.kind === 'number' &&
        (!numberFormat || /^general$/iu.test(numberFormat)) &&
        !renderStyle?.wrap &&
        !renderStyle?.shrinkToFit &&
        !renderStyle?.textRotation &&
        !hideValue;
      if (isGeneralNumber && label.includes(getNumberSeparatorOverride()?.decimal ?? '.') && !/[eE]/u.test(label)) {
        const iconSizeGuess = cf?.icon ? Math.max(8, Math.min(14 * scale, height - 4 * scale, width - 4 * scale)) : 0;
        const availW = (cf?.icon && iconSizeGuess >= 4 ? Math.max(0, width - iconSizeGuess - 4 * scale) : width) - 6 * scale;
        const activeFont = cellFont(renderStyle, fontFamily, scale, frame.defaultFont);
        target.font = activeFont.css;
        displayLabel = fitGeneralNumberToWidth(value.value, label, target, availW);
      }
      if (!hideValue) {
        const rawTextBox = cf?.icon && iconSize >= 4
          ? { x: cellX + iconSize + 4 * scale, y: cellY, width: Math.max(0, width - iconSize - 4 * scale), height }
          : { x: cellX, y: cellY, width, height };
        const textBox = frame.filterButtonCells?.has(cellKey(cell)) && value?.kind !== 'text'
          ? { ...rawTextBox, width: Math.max(0, rawTextBox.width - Math.round(18 * scale)) }
          : rawTextBox;
        const overflowsLightPaper = Boolean(
          direction && !forced && usesLightPaper(renderStyle) &&
          (clipX < cellX || clipX + clipWidth > cellX + width),
        );
        if (overflowsLightPaper) {
          // Draw in-cell portion with dark ink on light fill, overflowing tail(s) with light ink on dark canvas.
          clip(target, cellX, cellY, width, height);
          target.fillStyle = fillColor;
          drawAlignedText(target, displayLabel, renderStyle, fontFamily, scale,
            textBox, value?.kind ?? 'blank', defaultFont, 'ltr', richOptions, frame.defaultFont);
          target.restore();
          const rightTailWidth = (clipX + clipWidth) - (cellX + width);
          if (rightTailWidth > 0) {
            clip(target, cellX + width, cellY, rightTailWidth, height);
            target.fillStyle = textColor;
            drawAlignedText(target, displayLabel, renderStyle, fontFamily, scale,
              textBox, value?.kind ?? 'blank', defaultFont, 'ltr', richOptions, frame.defaultFont);
            target.restore();
          }
          const leftTailWidth = cellX - clipX;
          if (leftTailWidth > 0) {
            clip(target, clipX, cellY, leftTailWidth, height);
            target.fillStyle = textColor;
            drawAlignedText(target, displayLabel, renderStyle, fontFamily, scale,
              textBox, value?.kind ?? 'blank', defaultFont, 'ltr', richOptions, frame.defaultFont);
            target.restore();
          }
        } else {
          target.fillStyle = fillColor;
          if (renderStyle?.textRotation) {
            target.save();
            drawAlignedText(target, displayLabel, renderStyle, fontFamily, scale,
              textBox, value?.kind ?? 'blank', defaultFont, 'ltr', richOptions, frame.defaultFont);
            target.restore();
          } else {
            drawAlignedText(target, displayLabel, renderStyle, fontFamily, scale,
              textBox, value?.kind ?? 'blank', defaultFont, 'ltr', richOptions, frame.defaultFont);
          }
        }
      }
      if (isCalculating) {
        target.strokeStyle = accent;
        target.lineWidth = 1.6;
        target.setLineDash([]);
        target.beginPath();
        target.arc(cellX + width - 7, cellY + 7, 3, -Math.PI * 0.42, Math.PI * 1.28);
        target.stroke();
      }
      if (isStale) {
        target.strokeStyle = forced ? target.fillStyle : staleColor;
        target.lineWidth = 1;
        target.setLineDash([3, 2]);
        target.beginPath();
        target.moveTo(cellX + 2, cellY + height - 3);
        target.lineTo(cellX + width - 2, cellY + height - 3);
        target.stroke();
      }
      if (needsClip) target.restore();
    }

    if (bordered.length) {
      const painted = new Map<string, { pen: CellBorder; x: number; y: number; x2: number; y2: number }>();
      const add = (pen: CellBorder | undefined, x: number, y: number, x2: number, y2: number) => {
        if (pen) painted.set([x, y, x2, y2].join(','), { pen, x, y, x2, y2 });
      };
      for (const { style, merge, row, column, rect } of bordered) {
        const borders = cellBorders(style);
        const a = rect.x, b = rect.y, c = a + rect.width, d = b + rect.height;
        const cellRows = merge ? rows.filter(track => track.index >= merge.row && track.index < merge.row + merge.rows) : [row];
        const cellColumns = merge ? columns.filter(track => track.index >= merge.column && track.index < merge.column + merge.columns) : [column];
        // Shared worksheet edges use the same segment keys as the adjoining cells.
        for (const track of cellColumns) {
          add(borders.top, x(track), b, x(track) + track.size, b);
          add(borders.bottom, x(track), d, x(track) + track.size, d);
        }
        for (const track of cellRows) {
          add(borders.left, a, y(track), a, y(track) + track.size);
          add(borders.right, c, y(track), c, y(track) + track.size);
        }
        add(borders.diagonalUp, a, d, c, b);
        add(borders.diagonalDown, a, b, c, d);
      }
      for (const segment of painted.values()) drawBorder(target, segment.pen, segment.x, segment.y, segment.x2, segment.y2, scale, textColor, forced);
    }

    if (errorIndicatorRects.length) {
      const size = Math.max(5, 6.5 * scale);
      target.save();
      target.fillStyle = forced ? 'Highlight' : `#${frame.errorIndicatorColor ?? '00B050'}`;
      for (const rect of errorIndicatorRects) {
        if (rect.width < 4 || rect.height < 4) continue;
        const rx = rect.x;
        const ry = rect.y;
        target.beginPath();
        target.moveTo(rx, ry);
        target.lineTo(rx + size, ry);
        target.lineTo(rx, ry + size);
        target.closePath();
        target.fill();
      }
      target.restore();
    }

    if (commentIndicatorRects.length) {
      const leg = Math.max(5, Math.round(6 * scale));
      target.save();
      target.fillStyle = forced ? 'Highlight' : '#ff0000';
      for (const rect of commentIndicatorRects) {
        if (rect.width < 4 || rect.height < 4) continue;
        const size = Math.min(leg, rect.width, rect.height);
        const rx = rect.x + rect.width;
        const ry = rect.y;
        target.beginPath();
        target.moveTo(rx - size, ry);
        target.lineTo(rx, ry);
        target.lineTo(rx, ry + size);
        target.closePath();
        target.fill();
      }
      target.restore();
    }

    if (invalidValidationRects.length) {
      target.save();
      target.strokeStyle = forced ? 'Highlight' : '#e03e3e';
      target.lineWidth = Math.max(1.5, 2 * scale);
      target.setLineDash([]);
      for (const rect of invalidValidationRects) {
        if (rect.width < 6 || rect.height < 6) continue;
        target.beginPath();
        target.ellipse(
          rect.x + rect.width / 2,
          rect.y + rect.height / 2,
          Math.max(3, rect.width / 2 - 2 * scale),
          Math.max(3, rect.height / 2 - 2 * scale),
          0,
          0,
          Math.PI * 2,
        );
        target.stroke();
      }
      target.restore();
    }
  }

  function drawPaneOverlay(rows: readonly Track[], columns: readonly Track[]) {

    const outline = (area: Area, width = 1 / ratio) => {
      const firstRow = rows.find(row => row.index >= area.top);
      const lastRow = lastTrack(rows, area.bottom);
      const firstColumn = columns.find(column => column.index >= area.left);
      const lastColumn = lastTrack(columns, area.right);
      if (!(firstRow && lastRow && firstColumn && lastColumn) ||
          firstRow.index > lastRow.index || firstColumn.index > lastColumn.index) return;
      const leftEdge = x(firstColumn), rightEdge = x(lastColumn) + lastColumn.size;
      const topEdge = y(firstRow), bottomEdge = y(lastRow) + lastRow.size;
      context.lineWidth = width;
      context.beginPath();
      if (firstRow.index === area.top) { context.moveTo(leftEdge, topEdge); context.lineTo(rightEdge, topEdge); }
      if (lastRow.index === area.bottom) { context.moveTo(leftEdge, bottomEdge); context.lineTo(rightEdge, bottomEdge); }
      if (firstColumn.index === area.left) { context.moveTo(leftEdge, topEdge); context.lineTo(leftEdge, bottomEdge); }
      if (lastColumn.index === area.right) { context.moveTo(rightEdge, topEdge); context.lineTo(rightEdge, bottomEdge); }
      context.stroke();
    };
    const hideSelection = Boolean(
      frame.sheet.protection?.enabled &&
      !frame.sheet.protection.selectLockedCells &&
      !frame.sheet.protection.selectUnlockedCells,
    );
    const spillArea = hideSelection ? undefined : formulaSpillArea(frame.sheet, selection.anchor);
    if (spillArea) {
      context.save();
      context.strokeStyle = forced ? 'Highlight' : accent;
      context.globalAlpha = forced ? 1 : 0.65;
      outline(spillArea, 1.5);
      context.restore();
    }
    const activeSparkline = !hideSelection && frame.sparklines ? findSparklineAt(frame.sheet, selection.anchor) : undefined;
    if (activeSparkline && activeSparkline.group.sparklines.length > 1) {
      context.save();
      context.strokeStyle = forced ? 'Highlight' : '#5B9BD5';
      context.globalAlpha = forced ? 1 : 0.75;
      for (const item of activeSparkline.group.sparklines) {
        if (item.location.row === selection.anchor.row && item.location.column === selection.anchor.column) continue;
        outline({
          top: item.location.row,
          left: item.location.column,
          bottom: item.location.row,
          right: item.location.column,
        }, 1.5);
      }
      context.restore();
    }
    if (!hideSelection) {
      context.strokeStyle = accent;
      for (const area of areas) outline(area);
      const activeRow = rows.find(row => row.index === selection.anchor.row);
      const activeColumn = columns.find(column => column.index === selection.anchor.column);
      const activeMerge = mergeAt(frame.sheet, selection.anchor.row, selection.anchor.column);
      const mergeRow = activeMerge && rows.find(track => track.index >= activeMerge.row && track.index < activeMerge.row + activeMerge.rows);
      const mergeColumn = activeMerge && columns.find(track => track.index >= activeMerge.column && track.index < activeMerge.column + activeMerge.columns);
      const activeRect = activeMerge ? mergeRow && mergeColumn && extentRect(activeMerge, mergeRow, mergeColumn) :
        activeRow && activeColumn && { x: x(activeColumn), y: y(activeRow), width: activeColumn.size, height: activeRow.size };
      if (activeRect) {
        context.lineWidth = 2;
        context.strokeRect(activeRect.x + 1, activeRect.y + 1, Math.max(0, activeRect.width - 2), Math.max(0, activeRect.height - 2));
      }
    }
    if (frame.formulaHighlights?.length) {
      for (const highlight of frame.formulaHighlights) {
        const { area, color } = highlight;
        const firstRow = rows.find(row => row.index >= area.top);
        const lastRow = lastTrack(rows, area.bottom);
        const firstColumn = columns.find(column => column.index >= area.left);
        const lastColumn = lastTrack(columns, area.right);
        if (!(firstRow && lastRow && firstColumn && lastColumn) ||
            firstRow.index > lastRow.index || firstColumn.index > lastColumn.index) continue;
        const leftEdge = x(firstColumn), rightEdge = x(lastColumn) + lastColumn.size;
        const topEdge = y(firstRow), bottomEdge = y(lastRow) + lastRow.size;
        const paint = forced ? 'Highlight' : color;
        context.save();
        context.fillStyle = paint;
        context.globalAlpha = forced ? 0.15 : 0.14;
        context.fillRect(leftEdge, topEdge, rightEdge - leftEdge, bottomEdge - topEdge);
        context.globalAlpha = 1;
        context.strokeStyle = paint;
        outline(area, 2);
        const handleSize = 4;
        const half = handleSize / 2;
        if (firstRow.index === area.top && firstColumn.index === area.left) {
          context.fillRect(leftEdge - half, topEdge - half, handleSize, handleSize);
        }
        if (firstRow.index === area.top && lastColumn.index === area.right) {
          context.fillRect(rightEdge - half, topEdge - half, handleSize, handleSize);
        }
        if (lastRow.index === area.bottom && firstColumn.index === area.left) {
          context.fillRect(leftEdge - half, bottomEdge - half, handleSize, handleSize);
        }
        if (lastRow.index === area.bottom && lastColumn.index === area.right) {
          context.fillRect(rightEdge - half, bottomEdge - half, handleSize, handleSize);
        }
        context.restore();
      }
    }
    if (frame.referenceArea) {
      context.strokeStyle = referenceColor;
      context.setLineDash([4 * scale, 2 * scale]);
      outline(frame.referenceArea);
      context.setLineDash([]);
    }
    const drawMarquee = (area: Area) => {
      context.save();
      context.strokeStyle = forced ? 'Canvas' : '#ffffff';
      context.setLineDash([]);
      outline(area, 2);
      context.strokeStyle = forced ? 'Highlight' : '#217346';
      context.setLineDash([5 * scale, 3 * scale]);
      context.lineDashOffset = -(frame.copyDashOffset ?? 0) * scale;
      outline(area, 2);
      context.lineDashOffset = 0;
      context.setLineDash([]);
      context.restore();
    };
    if (frame.copyArea) drawMarquee(frame.copyArea);
    if (frame.marqueeAreas?.length) {
      for (const area of frame.marqueeAreas) drawMarquee(area);
    }
    if (frame.resizePreview) {
      context.save();
      context.strokeStyle = accent;
      context.setLineDash([6 * scale, 4 * scale]);
      outline(frame.resizePreview, 2);
      context.restore();
    }
    if (frame.fillPreview) {
      context.save();
      context.strokeStyle = forced ? 'Highlight' : accent;
      context.setLineDash([4 * scale, 3 * scale]);
      outline(frame.fillPreview, 2);
      context.restore();
    }
    const preview = frame.borderPreview;
    if (preview) {
      context.strokeStyle = accent;
      context.setLineDash([4 * scale, 2 * scale]);
      if ('area' in preview) outline(preview.area);
      else for (const segment of preview.segments) {
        const row = rows.find(track => track.index === segment.row);
        const column = columns.find(track => track.index === segment.column);
        if (segment.edge === 'top' && column) {
          const previous = rows.find(track => track.index === segment.row - 1);
          const lineY = row ? y(row) : previous && y(previous) + previous.size;
          if (lineY !== undefined) drawBorder(context, preview.pen, x(column), lineY, x(column) + column.size, lineY, scale, accent, forced);
        }
        if (segment.edge === 'left' && row) {
          const previous = columns.find(track => track.index === segment.column - 1);
          const lineX = column ? x(column) : previous && x(previous) + previous.size;
          if (lineX !== undefined) drawBorder(context, preview.pen, lineX, y(row), lineX, y(row) + row.size, scale, accent, forced);
        }
      }
    }
  }

  let bodyBlitted = false;
  if (currentKey && bodyCacheHit && entry?.bodyCanvas) {
    context.setTransform(1, 0, 0, 1, 0, 0);
    context.drawImage(entry.bodyCanvas, 0, 0);
    context.setTransform(ratio, 0, 0, ratio, 0, 0);
    bodyBlitted = true;
  } else if (currentKey && entry?.bodyCanvas && entry.bodyKey && bodySceneEqual(entry.bodyKey, currentKey)) {
    const dx = currentKey.viewX - entry.bodyKey.viewX;
    const dy = currentKey.viewY - entry.bodyKey.viewY;
    const isSingleAxisScroll = (dx !== 0 && dy === 0) || (dy !== 0 && dx === 0);
    const isAligned = Math.abs(dx * ratio - Math.round(dx * ratio)) < 1e-3
      && Math.abs(dy * ratio - Math.round(dy * ratio)) < 1e-3;
    const withinViewport = dx !== 0
      ? Math.abs(dx) < width - splitX
      : Math.abs(dy) < height - splitY;
    const dstCanvas = (isSingleAxisScroll && frame.sheet.merges.length === 0 && isAligned && withinViewport)
      ? (entry.scratchCanvas ?? document.createElement('canvas'))
      : null;
    if (dstCanvas) {
      if (dstCanvas.width !== pixelsWide) dstCanvas.width = pixelsWide;
      if (dstCanvas.height !== pixelsHigh) dstCanvas.height = pixelsHigh;
    }
    const dstCtx = dstCanvas ? dstCanvas.getContext('2d') : null;
    if (dstCanvas && dstCtx) {
      let scrollOk = true;
      if (dx !== 0) {
        const dirtyStart = dx > 0 ? Math.max(splitX, width - dx - 2) : splitX;
        const dirtyEnd = dx > 0 ? width : Math.min(width, splitX - dx + 2);
        const nonFrozenColGroups = columnGroups.filter(g => g.tracks[0]!.index > frame.frozenColumns);
        const firstDirtyCol = nonFrozenColGroups
          .flatMap(g => g.tracks.filter(c => x(c) + c.size >= dirtyStart && x(c) <= dirtyEnd))[0];
        if (dx > 0 && firstDirtyCol) {
          for (const rowGroup of rowGroups) {
            for (const row of rowGroup.tracks) {
              const cell = findCell(frame.sheet, { row: row.index, column: firstDirtyCol.index });
              const isBlank = !cell || (cell.content.kind === 'blank' && !(cell.spillKind === 'formula' && cell.cache));
              if (!isBlank) continue;
              const blockers = rowBlockersMap.get(row.index);
              if (blockers?.some(blocker => blocker.column < firstDirtyCol.index)) {
                scrollOk = false;
                break;
              }
            }
            if (!scrollOk) break;
          }
        }
        if (scrollOk) {
          const dxPx = Math.round(dx * ratio);
          const splitXPx = Math.round(splitX * ratio);
          const topPx = Math.round(top * ratio);
          const wPx = pixelsWide - splitXPx;
          const hPx = pixelsHigh - topPx;
          const copyW = wPx - Math.abs(dxPx);
          const srcX = dxPx > 0 ? splitXPx + dxPx : splitXPx;
          const dstX = dxPx > 0 ? splitXPx : splitXPx - dxPx;
          const rawDirtyStart = dx > 0 ? Math.max(splitX, width - dx - 2) : splitX;
          const rawDirtyEnd = dx > 0 ? width : Math.min(width, splitX - dx + 2);
          const dirtyStartPx = Math.max(splitXPx, Math.floor(rawDirtyStart * ratio));
          const dirtyEndPx = Math.min(pixelsWide, Math.ceil(rawDirtyEnd * ratio));
          const dirtyStart = dirtyStartPx / ratio;
          const dirtyEnd = dirtyEndPx / ratio;
          dstCtx.setTransform(1, 0, 0, 1, 0, 0);
          const leftPx = Math.round(left * ratio);
          if (frame.frozenColumns > 0 && splitXPx > leftPx) {
            dstCtx.drawImage(entry.bodyCanvas, leftPx, topPx, splitXPx - leftPx, hPx, leftPx, topPx, splitXPx - leftPx, hPx);
          }
          dstCtx.drawImage(entry.bodyCanvas, srcX, topPx, copyW, hPx, dstX, topPx, copyW, hPx);
          dstCtx.fillStyle = sheetColor;
          dstCtx.fillRect(dirtyStartPx, topPx, dirtyEndPx - dirtyStartPx, hPx);
          dstCtx.setTransform(ratio, 0, 0, ratio, 0, 0);
          const maxPaneCol = frame.columnAxis.last?.index ?? frame.columns.at(-1)?.index ?? 1;
          for (const rowGroup of rowGroups) for (const columnGroup of nonFrozenColGroups) {
            const dirtyCols = columnGroup.tracks.filter(c => x(c) + c.size >= dirtyStart && x(c) <= dirtyEnd);
            if (!dirtyCols.length) continue;
            clip(dstCtx, dirtyStart, rowGroup.start, dirtyEnd - dirtyStart, rowGroup.end - rowGroup.start);
            drawPaneBody(dstCtx, rowGroup.tracks, dirtyCols, false, columnGroup.start, columnGroup.end, frame.frozenColumns + 1, maxPaneCol);
            dstCtx.restore();
          }
        }
      } else {
        const dyPx = Math.round(dy * ratio);
        const leftPx = Math.round(left * ratio);
        const splitYPx = Math.round(splitY * ratio);
        const wPx = pixelsWide - leftPx;
        const hPx = pixelsHigh - splitYPx;
        const copyH = hPx - Math.abs(dyPx);
        const srcY = dyPx > 0 ? splitYPx + dyPx : splitYPx;
        const dstY = dyPx > 0 ? splitYPx : splitYPx - dyPx;
        const rawDirtyStart = dy > 0 ? Math.max(splitY, height - dy - 2) : splitY;
        const rawDirtyEnd = dy > 0 ? height : Math.min(height, splitY - dy + 2);
        const dirtyStartPx = Math.max(splitYPx, Math.floor(rawDirtyStart * ratio));
        const dirtyEndPx = Math.min(pixelsHigh, Math.ceil(rawDirtyEnd * ratio));
        const dirtyStart = dirtyStartPx / ratio;
        const dirtyEnd = dirtyEndPx / ratio;
        dstCtx.setTransform(1, 0, 0, 1, 0, 0);
        const topPx = Math.round(top * ratio);
        if (frame.frozenRows > 0 && splitYPx > topPx) {
          dstCtx.drawImage(entry.bodyCanvas, leftPx, topPx, wPx, splitYPx - topPx, leftPx, topPx, wPx, splitYPx - topPx);
        }
        dstCtx.drawImage(entry.bodyCanvas, leftPx, srcY, wPx, copyH, leftPx, dstY, wPx, copyH);
        dstCtx.fillStyle = sheetColor;
        dstCtx.fillRect(leftPx, dirtyStartPx, wPx, dirtyEndPx - dirtyStartPx);
        dstCtx.setTransform(ratio, 0, 0, ratio, 0, 0);
        const nonFrozenRowGroups = rowGroups.filter(g => g.tracks[0]!.index > frame.frozenRows);
        for (const rowGroup of nonFrozenRowGroups) for (const columnGroup of columnGroups) {
          const dirtyRows = rowGroup.tracks.filter(r => y(r) + r.size >= dirtyStart && y(r) <= dirtyEnd);
          if (!dirtyRows.length) continue;
          const isFrozenColPane = columnGroup.tracks[0]!.index <= frame.frozenColumns;
          const minPaneCol = isFrozenColPane ? 1 : frame.frozenColumns + 1;
          const maxPaneCol = isFrozenColPane
            ? frame.frozenColumns
            : (frame.columnAxis.last?.index ?? columnGroup.tracks.at(-1)!.index);
          clip(dstCtx, columnGroup.start, dirtyStart, columnGroup.end - columnGroup.start, dirtyEnd - dirtyStart);
          drawPaneBody(dstCtx, dirtyRows, columnGroup.tracks, false, columnGroup.start, columnGroup.end, minPaneCol, maxPaneCol);
          dstCtx.restore();
        }
      }
      if (scrollOk) {
        entry.scratchCanvas = entry.bodyCanvas;
        entry.bodyCanvas = dstCanvas;
        entry.bodyKey = currentKey;
        entry.lastKey = currentKey;
        context.setTransform(1, 0, 0, 1, 0, 0);
        context.drawImage(entry.bodyCanvas, 0, 0);
        context.setTransform(ratio, 0, 0, ratio, 0, 0);
        bodyBlitted = true;
      }
    }
    if (!bodyBlitted) {
      entry.lastKey = currentKey;
      entry.bodyKey = undefined;
    }
  } else if (currentKey && entry?.lastKey && bodySceneEqual(entry.lastKey, currentKey)) {
    const bodyCanvas = entry.bodyCanvas ?? document.createElement('canvas');
    if (bodyCanvas.width !== pixelsWide) bodyCanvas.width = pixelsWide;
    if (bodyCanvas.height !== pixelsHigh) bodyCanvas.height = pixelsHigh;
    const bodyCtx = bodyCanvas.getContext('2d');
    if (bodyCtx) {
      bodyCtx.setTransform(ratio, 0, 0, ratio, 0, 0);
      bodyCtx.fillStyle = sheetColor;
      bodyCtx.fillRect(0, 0, width, height);
      for (const rowGroup of rowGroups) for (const columnGroup of columnGroups) {
        const isFrozenColPane = columnGroup.tracks[0]!.index <= frame.frozenColumns;
        const minPaneCol = isFrozenColPane ? 1 : frame.frozenColumns + 1;
        const maxPaneCol = isFrozenColPane
          ? frame.frozenColumns
          : (frame.columnAxis.last?.index ?? columnGroup.tracks.at(-1)!.index);
        clip(bodyCtx, columnGroup.start, rowGroup.start, columnGroup.end - columnGroup.start, rowGroup.end - rowGroup.start);
        drawPaneBody(bodyCtx, rowGroup.tracks, columnGroup.tracks, false, columnGroup.start, columnGroup.end, minPaneCol, maxPaneCol);
        bodyCtx.restore();
      }
      entry.bodyCanvas = bodyCanvas;
      entry.bodyKey = currentKey;
      entry.lastKey = currentKey;
      context.setTransform(1, 0, 0, 1, 0, 0);
      context.drawImage(bodyCanvas, 0, 0);
      context.setTransform(ratio, 0, 0, ratio, 0, 0);
      bodyBlitted = true;
    } else {
      entry.lastKey = currentKey;
      entry.bodyKey = undefined;
    }
  } else if (currentKey) {
    if (entry) {
      entry.lastKey = currentKey;
      entry.bodyKey = undefined;
    } else {
      bodyCache.set(canvas, { lastKey: currentKey });
    }
  }

  for (const rowGroup of rowGroups) for (const columnGroup of columnGroups) {
    const isFrozenColPane = columnGroup.tracks[0]!.index <= frame.frozenColumns;
    const minPaneCol = isFrozenColPane ? 1 : frame.frozenColumns + 1;
    const maxPaneCol = isFrozenColPane
      ? frame.frozenColumns
      : (frame.columnAxis.last?.index ?? columnGroup.tracks.at(-1)!.index);
    clip(context, columnGroup.start, rowGroup.start, columnGroup.end - columnGroup.start, rowGroup.end - rowGroup.start);
    if (!bodyBlitted) {
      drawPaneBody(context, rowGroup.tracks, columnGroup.tracks, true, columnGroup.start, columnGroup.end, minPaneCol, maxPaneCol);
    }
    drawPaneOverlay(rowGroup.tracks, columnGroup.tracks);
    if (frame.pageBreakPreview) {
      drawPageBreakPreviewOverlay(context, {
        preview: frame.pageBreakPreview,
        rowAxis: frame.rowAxis,
        columnAxis: frame.columnAxis,
        scrollX: frame.view.x,
        scrollY: frame.view.y,
        left,
        top,
        width,
        height,
        scale,
        forced,
        fontFamily,
      });
    }
    context.restore();
  }

  // Desktop DrawFrozenDividers paints a 2px divider over content and headings at each frozen edge.
  function drawFrozenDividers() {
    const thickness = Math.max(1, 2 * scale);
    context.fillStyle = freezeColor;
    if (frame.frozenRows > 0 && splitY > top) context.fillRect(0, splitY - thickness, width, thickness);
    if (frame.frozenColumns > 0 && splitX > left) context.fillRect(splitX - thickness, 0, thickness, height);
  }

  if (!headings) {
    drawFrozenDividers();
    return;
  }
  context.fillStyle = headerColor;
  context.fillRect(0, 0, width, top);
  context.fillRect(0, top, left, height - top);
  context.font = font(12);
  context.textAlign = 'center';
  context.textBaseline = 'middle';
  for (const group of columnGroups) {
    clip(context, group.start, 0, group.end - group.start, top);
    for (const column of group.tracks) {
      const start = x(column);
      const selected = areas.some(area => column.index >= area.left && column.index <= area.right);
      context.fillStyle = selected ? tint : headerColor;
      context.fillRect(start, 0, column.size, top);
      context.fillStyle = selected && forced ? 'HighlightText' : textColor;
      context.fillText(columnName(column.index), start + column.size / 2, top / 2);
      context.fillStyle = gridColor;
      context.fillRect(line(start + column.size), 0, 1 / ratio, top);
    }
    context.restore();
  }
  for (const group of rowGroups) {
    clip(context, 0, group.start, left, group.end - group.start);
    for (const row of group.tracks) {
      const start = y(row);
      const selected = areas.some(area => row.index >= area.top && row.index <= area.bottom);
      context.fillStyle = selected ? tint : headerColor;
      context.fillRect(0, start, left, row.size);
      context.fillStyle = selected && forced ? 'HighlightText' : textColor;
      context.fillText(String(row.index), left / 2, start + row.size / 2);
      context.fillStyle = gridColor;
      context.fillRect(0, line(start + row.size), left, 1 / ratio);
    }
    context.restore();
  }
  context.fillStyle = gridColor;
  context.fillRect(line(left), 0, 1 / ratio, height);
  context.fillRect(0, line(top), width, 1 / ratio);
  context.fillStyle = textColor;
  const [bottomLeft, bottomRight, topRight] = selectAllCornerTriangle(left, top);
  context.beginPath();
  context.moveTo(bottomLeft.x, bottomLeft.y);
  context.lineTo(bottomRight.x, bottomRight.y);
  context.lineTo(topRight.x, topRight.y);
  context.fill();
  drawFrozenDividers();
  drawAuditArrows(context, frame, theme, left, top, width, height);
}

export interface CrossSheetBadge {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly localPoint: { readonly x: number; readonly y: number };
  readonly direction: 'incoming' | 'outgoing';
  readonly isError: boolean;
  readonly arrows: readonly AuditArrow[];
}

function projectAuditCellRect(
  rowAxis: GridAxis,
  columnAxis: GridAxis,
  view: GridViewport,
  left: number,
  top: number,
  row: number,
  column: number,
): { readonly x: number; readonly y: number; readonly width: number; readonly height: number } | undefined {
  const rTrack = rowAxis.track(row) ?? rowAxis.trackAtOrAfter(row);
  const cTrack = columnAxis.track(column) ?? columnAxis.trackAtOrAfter(column);
  if (!rTrack || !cTrack) return undefined;
  const cx = left + (cTrack.index <= columnAxis.frozen ? cTrack.start : cTrack.start - view.x);
  const cy = top + (rTrack.index <= rowAxis.frozen ? rTrack.start : rTrack.start - view.y);
  return {
    x: cx,
    y: cy,
    width: cTrack.index === column ? cTrack.size : 0,
    height: rTrack.index === row ? rTrack.size : 0,
  };
}

/** Computes screen-space hit boxes and anchor points for cross-sheet Formula Auditing badges. */
export function computeCrossSheetBadges(params: {
  readonly sheetId: string;
  readonly arrows: readonly AuditArrow[];
  readonly rowAxis: GridAxis;
  readonly columnAxis: GridAxis;
  readonly view: GridViewport;
  readonly scale: number;
  readonly left: number;
  readonly top: number;
}): readonly CrossSheetBadge[] {
  const { sheetId, arrows, rowAxis, columnAxis, view, scale, left, top } = params;
  const groups = new Map<string, {
    readonly row: number;
    readonly column: number;
    readonly direction: 'incoming' | 'outgoing';
    isError: boolean;
    readonly arrows: AuditArrow[];
  }>();

  for (const arrow of arrows) {
    if (!arrow.crossSheet) continue;
    let row: number;
    let column: number;
    let direction: 'incoming' | 'outgoing';
    if (arrow.to.sheetId === sheetId) {
      row = arrow.to.row;
      column = arrow.to.column;
      direction = 'incoming';
    } else if (arrow.from.sheetId === sheetId) {
      row = arrow.from.top;
      column = arrow.from.left;
      direction = 'outgoing';
    } else {
      continue;
    }
    const key = `${direction}:${row}:${column}`;
    const existing = groups.get(key);
    if (existing) {
      existing.arrows.push(arrow);
      if (arrow.isError) existing.isError = true;
    } else {
      groups.set(key, { row, column, direction, isError: arrow.isError, arrows: [arrow] });
    }
  }

  const badgeSize = Math.max(10, Math.round(14 * scale));
  const badges: CrossSheetBadge[] = [];
  for (const group of groups.values()) {
    const rect = projectAuditCellRect(rowAxis, columnAxis, view, left, top, group.row, group.column);
    if (!rect) continue;
    const localPoint = {
      x: rect.x + Math.min(Math.max(rect.width * 0.5, 10 * scale), 26 * scale),
      y: rect.y + Math.max(rect.height * 0.55, 8 * scale),
    };
    const bx = group.direction === 'incoming'
      ? Math.max(left + 2 * scale, rect.x - badgeSize - 6 * scale)
      : Math.min(Math.max(left + 2 * scale, view.width - badgeSize - 4 * scale), rect.x + rect.width + 6 * scale);
    const by = Math.max(top + 2 * scale, rect.y - Math.round(badgeSize * 0.35));
    badges.push({
      x: bx,
      y: by,
      width: badgeSize,
      height: badgeSize,
      localPoint,
      direction: group.direction,
      isError: group.isError,
      arrows: group.arrows,
    });
  }
  return badges;
}

function drawArrowHead(
  context: CanvasRenderingContext2D,
  fromX: number,
  fromY: number,
  tipX: number,
  tipY: number,
  size: number,
): void {
  const angle = Math.atan2(tipY - fromY, tipX - fromX);
  context.beginPath();
  context.moveTo(tipX, tipY);
  context.lineTo(tipX - size * Math.cos(angle - Math.PI / 6), tipY - size * Math.sin(angle - Math.PI / 6));
  context.lineTo(tipX - size * Math.cos(angle + Math.PI / 6), tipY - size * Math.sin(angle + Math.PI / 6));
  context.closePath();
  context.fill();
}

function drawAuditArrows(
  context: CanvasRenderingContext2D,
  frame: GridFrame,
  theme: CachedTheme,
  left: number,
  top: number,
  width: number,
  height: number,
): void {
  const arrows = frame.auditArrows;
  if (!arrows?.length || width <= left || height <= top) return;
  const { scale, rowAxis, columnAxis, view, sheet } = frame;
  const normalColor = theme.forced ? 'Highlight' : '#4a9eff';
  const errorColor = theme.forced ? 'Highlight' : '#e03e3e';
  const dotRadius = Math.max(2.5, 3.2 * scale);
  const headSize = Math.max(6, 7.5 * scale);

  context.save();
  context.beginPath();
  context.rect(left, top, width - left, height - top);
  context.clip();

  for (const arrow of arrows) {
    if (arrow.crossSheet || arrow.from.sheetId !== sheet.id || arrow.to.sheetId !== sheet.id) continue;
    const tlRect = projectAuditCellRect(rowAxis, columnAxis, view, left, top, arrow.from.top, arrow.from.left);
    const toRect = projectAuditCellRect(rowAxis, columnAxis, view, left, top, arrow.to.row, arrow.to.column);
    if (!tlRect || !toRect) continue;

    const color = arrow.isError ? errorColor : normalColor;
    context.strokeStyle = color;
    context.fillStyle = color;
    context.lineWidth = Math.max(1.2, 1.5 * scale);
    context.setLineDash([]);

    const isRange = arrow.from.top !== arrow.from.bottom || arrow.from.left !== arrow.from.right;
    if (isRange) {
      const brRect = projectAuditCellRect(rowAxis, columnAxis, view, left, top, arrow.from.bottom, arrow.from.right);
      if (brRect) {
        const rx = tlRect.x + 1;
        const ry = tlRect.y + 1;
        const rw = Math.max(0, brRect.x + brRect.width - tlRect.x - 2);
        const rh = Math.max(0, brRect.y + brRect.height - tlRect.y - 2);
        context.strokeRect(rx, ry, rw, rh);
      }
    }

    const fromX = tlRect.x + Math.min(Math.max(tlRect.width * 0.25, 8 * scale), 16 * scale);
    const fromY = tlRect.y + Math.max(tlRect.height * 0.5, 6 * scale);
    const toX = toRect.x + Math.min(Math.max(toRect.width * 0.25, 8 * scale), 16 * scale);
    const toY = toRect.y + Math.max(toRect.height * 0.5, 6 * scale);

    context.beginPath();
    context.arc(fromX, fromY, dotRadius, 0, Math.PI * 2);
    context.fill();

    if (Math.hypot(toX - fromX, toY - fromY) < 2) {
      // Self-referencing circular arrow loop
      const r = 7 * scale;
      context.beginPath();
      context.arc(fromX + r, fromY - r * 0.4, r, 0, Math.PI * 1.6);
      context.stroke();
      drawArrowHead(context, fromX + r, fromY - r * 1.4, toX + 2, toY - 1, headSize * 0.85);
    } else {
      context.beginPath();
      context.moveTo(fromX, fromY);
      context.lineTo(toX, toY);
      context.stroke();
      drawArrowHead(context, fromX, fromY, toX, toY, headSize);
    }
  }

  const badges = computeCrossSheetBadges({
    sheetId: sheet.id,
    arrows,
    rowAxis,
    columnAxis,
    view,
    scale,
    left,
    top,
  });

  for (const badge of badges) {
    const color = badge.isError ? errorColor : normalColor;
    const bxCenter = badge.x + badge.width / 2;
    const byCenter = badge.y + badge.height / 2;

    context.strokeStyle = color;
    context.fillStyle = color;
    context.lineWidth = Math.max(1.2, 1.5 * scale);
    context.setLineDash([4 * scale, 3 * scale]);

    context.beginPath();
    if (badge.direction === 'incoming') {
      context.moveTo(bxCenter, byCenter);
      context.lineTo(badge.localPoint.x, badge.localPoint.y);
      context.stroke();
      context.setLineDash([]);
      drawArrowHead(context, bxCenter, byCenter, badge.localPoint.x, badge.localPoint.y, headSize);
    } else {
      context.moveTo(badge.localPoint.x, badge.localPoint.y);
      context.lineTo(bxCenter, byCenter);
      context.stroke();
      context.setLineDash([]);
      context.beginPath();
      context.arc(badge.localPoint.x, badge.localPoint.y, dotRadius, 0, Math.PI * 2);
      context.fill();
      drawArrowHead(context, badge.localPoint.x, badge.localPoint.y, bxCenter, byCenter, headSize);
    }

    // Small worksheet grid icon badge
    context.setLineDash([]);
    context.fillStyle = theme.forced ? 'Canvas' : '#1f2328';
    context.fillRect(badge.x, badge.y, badge.width, badge.height);
    context.strokeStyle = color;
    context.lineWidth = Math.max(1, 1.25 * scale);
    context.strokeRect(badge.x, badge.y, badge.width, badge.height);
    const midX = badge.x + badge.width / 2;
    const midY = badge.y + badge.height / 2;
    context.beginPath();
    context.moveTo(badge.x, midY);
    context.lineTo(badge.x + badge.width, midY);
    context.moveTo(midX, badge.y);
    context.lineTo(midX, badge.y + badge.height);
    context.stroke();
  }

  context.restore();
}

function lastTrack(tracks: readonly Track[], index: number): Track | undefined {
  for (let offset = tracks.length - 1; offset >= 0; offset--) {
    if (tracks[offset]!.index <= index) return tracks[offset];
  }
}
